# -*- coding: utf-8 -*-
from __future__ import annotations

import argparse
import json
import mimetypes
import os
import re
import time
from dataclasses import dataclass
from pathlib import Path
from typing import Any
from urllib.parse import parse_qs, urlparse
from urllib.request import Request, urlopen

from docx import Document
from docx.oxml.ns import qn
from docx.shared import Inches, Pt
from selenium import webdriver
from selenium.common.exceptions import TimeoutException, WebDriverException
from selenium.webdriver.chrome.options import Options as ChromeOptions
from selenium.webdriver.chrome.service import Service as ChromeService
from selenium.webdriver.common.by import By
from selenium.webdriver.edge.options import Options as EdgeOptions
from selenium.webdriver.edge.service import Service as EdgeService
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import WebDriverWait

from . import __version__


XTBZ_HEADER = "ykt"


@dataclass
class Settings:
    browser: str
    browser_binary: str | None
    driver_path: str | None
    user_data_dir: str
    profile_directory: str
    course_url: str
    classroom_id: str
    output_dir: Path
    docx_name: str
    limit_lessons: int | None
    limit_exercises: int | None
    headless: bool
    wait_seconds: float
    save_raw: bool


def infer_classroom_id(course_url: str) -> str | None:
    parsed = urlparse(course_url)
    query = parse_qs(parsed.query)
    for key in ("classroom_id", "cid"):
        values = query.get(key)
        if values and values[0]:
            return values[0]

    match = re.search(r"/studentLog/(\d+)", parsed.path)
    if match:
        return match.group(1)
    return None


def default_user_data_dir(browser: str) -> str | None:
    local_appdata = os.environ.get("LOCALAPPDATA")
    if not local_appdata:
        return None
    if browser == "edge":
        return str(Path(local_appdata) / "Microsoft" / "Edge" / "User Data")
    return str(Path(local_appdata) / "Google" / "Chrome" / "User Data")


def normalize_docx_name(value: str) -> str:
    return value if value.lower().endswith(".docx") else f"{value}.docx"


def safe_name(value: str) -> str:
    value = re.sub(r'[\\/:*?"<>|]+', "_", value.strip())
    value = re.sub(r"\s+", " ", value)
    return value[:90] or "untitled"


def parse_args(argv: list[str] | None = None) -> Settings:
    parser = argparse.ArgumentParser(
        description="Export exercises from Yuketang lesson report pages to Word."
    )
    parser.add_argument(
        "--version",
        action="version",
        version=f"yuketang-lesson-report-exporter {__version__}",
    )
    parser.add_argument("--course-url", required=True, help="studentLog course URL after login.")
    parser.add_argument("--classroom-id", help="Optional. Inferred from --course-url when omitted.")
    parser.add_argument("--browser", choices=("chrome", "edge"), default="chrome")
    parser.add_argument("--browser-binary", help="Optional browser executable path.")
    parser.add_argument("--driver-path", help="Optional chromedriver/msedgedriver executable path.")
    parser.add_argument("--user-data-dir", help="Browser User Data directory that is already logged in.")
    parser.add_argument("--profile-directory", default="Default")
    parser.add_argument("--output-dir", default="lesson-report-output")
    parser.add_argument("--docx-name", default="yuketang_lesson_report_export.docx")
    parser.add_argument("--limit-lessons", type=int, help="Only process first N lesson leaves.")
    parser.add_argument("--limit-exercises", type=int, help="Only export first N exercises per lesson.")
    parser.add_argument(
        "--headless",
        action="store_true",
        help="Use headless browser. Visible mode is more reliable for this page.",
    )
    parser.add_argument("--wait-seconds", type=float, default=14.0)
    parser.add_argument("--save-raw", action="store_true", help="Save raw JSON for debugging.")
    args = parser.parse_args(argv)

    classroom_id = args.classroom_id or infer_classroom_id(args.course_url)
    if not classroom_id:
        parser.error("Cannot infer classroom_id. Pass --classroom-id explicitly.")

    user_data_dir = args.user_data_dir or default_user_data_dir(args.browser)
    if not user_data_dir:
        parser.error("Cannot infer browser user data dir. Pass --user-data-dir explicitly.")

    return Settings(
        browser=args.browser,
        browser_binary=args.browser_binary,
        driver_path=args.driver_path,
        user_data_dir=user_data_dir,
        profile_directory=args.profile_directory,
        course_url=args.course_url,
        classroom_id=classroom_id,
        output_dir=Path(args.output_dir).resolve(),
        docx_name=normalize_docx_name(args.docx_name),
        limit_lessons=args.limit_lessons,
        limit_exercises=args.limit_exercises,
        headless=args.headless,
        wait_seconds=args.wait_seconds,
        save_raw=args.save_raw,
    )


def build_options(settings: Settings):
    options = EdgeOptions() if settings.browser == "edge" else ChromeOptions()
    if settings.browser_binary:
        options.binary_location = settings.browser_binary
    if settings.headless:
        options.add_argument("--headless=new")
    options.add_argument("--disable-gpu")
    options.add_argument("--disable-dev-shm-usage")
    options.add_argument("--window-size=1500,1200")
    options.add_argument("--log-level=3")
    options.add_argument(f"--user-data-dir={settings.user_data_dir}")
    options.add_argument(f"--profile-directory={settings.profile_directory}")
    return options


def open_driver(settings: Settings):
    options = build_options(settings)
    if settings.browser == "edge":
        service = EdgeService(executable_path=settings.driver_path) if settings.driver_path else None
        return webdriver.Edge(service=service, options=options)
    service = ChromeService(executable_path=settings.driver_path) if settings.driver_path else None
    return webdriver.Chrome(service=service, options=options)


def fetch_json(driver, path: str) -> dict[str, Any]:
    data = driver.execute_async_script(
        """
        const [path, xtbzHeader, done] = arguments;
        fetch(path, {
          credentials: "include",
          headers: { XTBZ: xtbzHeader || "ykt" }
        })
          .then(async (response) => {
            const text = await response.text();
            let payload = null;
            try {
              payload = JSON.parse(text);
            } catch (error) {
              done({ ok: false, status: response.status, raw: text, parseError: String(error) });
              return;
            }
            done({ ok: response.ok, status: response.status, payload });
          })
          .catch((error) => done({ ok: false, error: String(error) }));
        """,
        path,
        XTBZ_HEADER,
    )
    if not data.get("ok"):
        raise RuntimeError(f"API request failed: {path}\n{json.dumps(data, ensure_ascii=False)}")

    payload = data["payload"]
    if payload.get("success") is False:
        raise RuntimeError(f"API returned failure: {path}\n{json.dumps(payload, ensure_ascii=False)}")
    return payload


def collect_lesson_leaves(course_chapter_payload: dict[str, Any]) -> list[dict[str, Any]]:
    course_chapter = course_chapter_payload.get("data", {}).get("course_chapter", [])
    lessons: list[dict[str, Any]] = []
    for chapter_index, chapter in enumerate(course_chapter):
        chapter_name = chapter.get("name") or f"Chapter {chapter_index + 1}"
        for section_index, item in enumerate(chapter.get("section_leaf_list", [])):
            if item.get("leaf_type") != 8:
                continue
            lessons.append(
                {
                    "chapter_index": chapter_index,
                    "section_index": section_index,
                    "chapter_name": chapter_name,
                    "leaf_id": item.get("id"),
                    "leafinfo_id": item.get("leafinfo_id"),
                    "name": item.get("name") or f"Lesson {len(lessons) + 1}",
                    "order": item.get("order", section_index),
                }
            )
    return lessons


def get_leaf_level_info(driver, lesson: dict[str, Any]) -> dict[str, Any]:
    leaf_level_id = lesson.get("leaf_id")
    payload = fetch_json(driver, f"/edu_admin/leaf_level_info/?leaf_level_id={leaf_level_id}&no_loading=false")
    data = payload.get("data") or payload
    if not data.get("courseware_id") or not data.get("activity_id"):
        raise RuntimeError(
            f"Missing courseware/activity for lesson leaf {leaf_level_id}: "
            f"{json.dumps(payload, ensure_ascii=False)}"
        )
    return data


def lesson_report_url(classroom_id: str, courseware_id: str, activity_id: str | int) -> str:
    return f"https://changjiang.yuketang.cn/v2/web/student-lesson-report/{classroom_id}/{courseware_id}/{activity_id}"


def click_lesson_filters(driver) -> None:
    driver.execute_script(
        """
        const normalize = (text) => (text || "").replace(/\\s+/g, " ").trim();
        const clickText = (text) => {
          const candidates = Array.from(document.querySelectorAll("button, a, div, span, li"));
          const target = candidates.find((el) => normalize(el.innerText) === text);
          if (target) {
            target.click();
            return true;
          }
          return false;
        };
        clickText("课堂回顾");
        setTimeout(() => clickText("习题"), 250);
        """
    )
    time.sleep(0.8)


def open_lesson_iframe(driver, url: str, wait_seconds: float) -> bool:
    driver.switch_to.default_content()
    driver.get(url)
    wait = WebDriverWait(driver, wait_seconds)
    try:
        frame = wait.until(
            EC.presence_of_element_located(
                (By.CSS_SELECTOR, "iframe.lesson-report-mobile, iframe[src*='/m/v2/lesson/student/']")
            )
        )
        driver.switch_to.frame(frame)
        wait.until(EC.presence_of_element_located((By.TAG_NAME, "body")))
        click_lesson_filters(driver)
        return True
    except TimeoutException:
        return False


def wait_for_exercises_or_empty(driver, wait_seconds: float) -> None:
    start = time.time()
    end = time.time() + wait_seconds
    last_counts: tuple[int, int] | None = None
    stable_since: float | None = None
    while time.time() < end:
        counts = driver.execute_script(
            """
            return {
              exercises: document.querySelectorAll('.slide-exercise').length,
              slides: document.querySelectorAll('.slide-item').length
            };
            """
        )
        exercise_count = int(counts.get("exercises") or 0)
        slide_count = int(counts.get("slides") or 0)
        if exercise_count:
            return

        current_counts = (exercise_count, slide_count)
        if current_counts == last_counts:
            stable_since = stable_since or time.time()
        else:
            stable_since = None
            last_counts = current_counts

        waited = time.time() - start
        stable_for = time.time() - stable_since if stable_since else 0
        if slide_count and waited >= 6 and stable_for >= 2:
            return
        time.sleep(0.5)


def extract_exercises(driver) -> list[dict[str, Any]]:
    return driver.execute_script(
        """
        const normalize = (text) => (text || "").replace(/\\s+/g, " ").trim();
        const slideItems = Array.from(document.querySelectorAll(".slide-item"));
        return Array.from(document.querySelectorAll(".slide-exercise")).map((exerciseEl, index) => {
          const slide = exerciseEl.closest(".slide-item") || exerciseEl.parentElement;
          if (slide) slide.setAttribute("data-yre-slide-exercise-index", String(index));
          exerciseEl.setAttribute("data-yre-exercise-index", String(index));
          const image = slide ? slide.querySelector("img") : exerciseEl.querySelector("img");
          const slideText = normalize(slide ? slide.innerText : exerciseEl.innerText);
          const exerciseText = normalize(exerciseEl.innerText);
          const pageMatch = slideText.match(/P\\s*\\d+/i);
          const answerMatch = slideText.match(/提交答案[:：]\\s*([^\\s]+)/);
          const scoreMatch = slideText.match(/得分[:：]\\s*([^\\s]+)/);
          const durationMatch = slideText.match(/用时\\s*([^\\s]+)/);
          const timeMatch = slideText.match(/\\b\\d{1,2}:\\d{2}\\b/);
          return {
            index,
            slide_index: slide ? slideItems.indexOf(slide) : -1,
            page: pageMatch ? pageMatch[0].replace(/\\s+/g, "") : "",
            shown_at: timeMatch ? timeMatch[0] : "",
            answer: answerMatch ? answerMatch[1] : "",
            score: scoreMatch ? scoreMatch[1] : "",
            duration: durationMatch ? durationMatch[1] : "",
            exercise_text: exerciseText,
            slide_text: slideText,
            image_url: image ? (image.currentSrc || image.src || image.getAttribute("src") || "") : "",
            image_alt: image ? (image.alt || "") : ""
          };
        });
        """
    )


def extension_from_response(url: str, content_type: str | None) -> str:
    if content_type:
        media_type = content_type.split(";", 1)[0].strip().lower()
        extension = mimetypes.guess_extension(media_type)
        if extension:
            return ".jpg" if extension == ".jpe" else extension
    path_extension = Path(urlparse(url).path).suffix.lower()
    if path_extension in {".jpg", ".jpeg", ".png", ".gif", ".webp"}:
        return path_extension
    return ".jpg"


def cookie_header(driver) -> str:
    cookies = []
    for cookie in driver.get_cookies():
        name = cookie.get("name")
        value = cookie.get("value")
        if name and value:
            cookies.append(f"{name}={value}")
    return "; ".join(cookies)


def download_image(driver, image_url: str, image_path_without_suffix: Path) -> Path | None:
    if not image_url:
        return None
    headers = {
        "User-Agent": driver.execute_script("return navigator.userAgent;") or "Mozilla/5.0",
        "Referer": "https://changjiang.yuketang.cn/",
    }
    cookies = cookie_header(driver)
    if cookies:
        headers["Cookie"] = cookies

    request = Request(image_url, headers=headers)
    with urlopen(request, timeout=30) as response:
        content_type = response.headers.get("Content-Type")
        extension = extension_from_response(image_url, content_type)
        image_path = image_path_without_suffix.with_suffix(extension)
        image_path.parent.mkdir(parents=True, exist_ok=True)
        image_path.write_bytes(response.read())
        return image_path


def screenshot_exercise_image(driver, exercise_index: int, image_path: Path) -> Path | None:
    element = driver.execute_script(
        """
        const index = arguments[0];
        const slide = document.querySelector(`[data-yre-slide-exercise-index="${index}"]`);
        if (!slide) return null;
        return slide.querySelector("img") || slide;
        """,
        exercise_index,
    )
    if element is None:
        return None
    image_path.parent.mkdir(parents=True, exist_ok=True)
    element.screenshot(str(image_path))
    return image_path


def set_document_font(document: Document, font_name: str = "Microsoft YaHei") -> None:
    style = document.styles["Normal"]
    style.font.name = font_name
    style.font.size = Pt(10.5)
    style._element.rPr.rFonts.set(qn("w:eastAsia"), font_name)


def add_metadata_paragraph(document: Document, label: str, value: str) -> None:
    paragraph = document.add_paragraph()
    run = paragraph.add_run(f"{label}: ")
    run.bold = True
    paragraph.add_run(value or "-")


def add_exercise_to_doc(document: Document, exercise: dict[str, Any], image_path: Path | None) -> None:
    title_bits = [exercise.get("page") or f"Exercise {exercise.get('index', 0) + 1}"]
    if exercise.get("shown_at"):
        title_bits.append(exercise["shown_at"])
    document.add_heading("  ".join(title_bits), level=3)

    info_bits = []
    if exercise.get("answer"):
        info_bits.append(f"提交答案: {exercise['answer']}")
    if exercise.get("score"):
        info_bits.append(f"得分: {exercise['score']}")
    if exercise.get("duration"):
        info_bits.append(f"用时: {exercise['duration']}")
    if info_bits:
        document.add_paragraph("    ".join(info_bits))

    if exercise.get("exercise_text"):
        document.add_paragraph(exercise["exercise_text"])

    if image_path and image_path.exists():
        try:
            document.add_picture(str(image_path), width=Inches(6.2))
        except Exception as error:
            document.add_paragraph(f"[图片插入失败: {error}]")
    else:
        document.add_paragraph("[未抓到题目图片]")


def save_json(path: Path, data: Any) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


def export_course(settings: Settings) -> Path:
    settings.output_dir.mkdir(parents=True, exist_ok=True)
    image_dir = settings.output_dir / "images"
    raw_dir = settings.output_dir / "raw_json"

    document = Document()
    set_document_font(document)
    document.add_heading("雨课堂课堂回顾习题导出", level=1)
    add_metadata_paragraph(document, "课程页面", settings.course_url)
    add_metadata_paragraph(document, "课堂 ID", settings.classroom_id)

    exported_exercises = 0
    processed_lessons = 0
    skipped_lessons: list[dict[str, Any]] = []

    driver = open_driver(settings)
    try:
        driver.get(settings.course_url)
        time.sleep(2)
        course_chapter = fetch_json(driver, f"/mooc-api/v1/lms/learn/course/chapter?cid={settings.classroom_id}")
        if settings.save_raw:
            save_json(raw_dir / "course_chapter.json", course_chapter)

        lessons = collect_lesson_leaves(course_chapter)
        if settings.limit_lessons:
            lessons = lessons[: settings.limit_lessons]

        print(f"Found {len(lessons)} lesson leaves.")
        for lesson_number, lesson in enumerate(lessons, start=1):
            lesson_name = lesson.get("name") or f"Lesson {lesson_number}"
            print(f"[{lesson_number}/{len(lessons)}] {lesson_name}")
            try:
                level_info = get_leaf_level_info(driver, lesson)
                if settings.save_raw:
                    save_json(raw_dir / f"lesson_{lesson_number:03d}_leaf_level_info.json", level_info)

                url = lesson_report_url(
                    settings.classroom_id,
                    str(level_info["courseware_id"]),
                    level_info["activity_id"],
                )
                if not open_lesson_iframe(driver, url, settings.wait_seconds):
                    skipped_lessons.append({"lesson": lesson_name, "reason": "lesson iframe not found"})
                    print("  skipped: lesson iframe not found")
                    continue

                wait_for_exercises_or_empty(driver, settings.wait_seconds)
                exercises = extract_exercises(driver)
                if settings.limit_exercises:
                    exercises = exercises[: settings.limit_exercises]

                print(f"  exercises: {len(exercises)}")
                if not exercises:
                    skipped_lessons.append({"lesson": lesson_name, "reason": "no .slide-exercise elements"})
                    continue

                document.add_heading(lesson_name, level=2)
                add_metadata_paragraph(document, "课堂报告", url)

                for exercise in exercises:
                    image_base = image_dir / f"lesson_{lesson_number:03d}_exercise_{exercise['index'] + 1:03d}"
                    image_path = None
                    try:
                        image_path = download_image(driver, exercise.get("image_url") or "", image_base)
                    except Exception as error:
                        print(f"    image download failed for exercise {exercise['index'] + 1}: {error}")
                        try:
                            image_path = screenshot_exercise_image(
                                driver,
                                exercise["index"],
                                image_base.with_suffix(".png"),
                            )
                        except WebDriverException as screenshot_error:
                            print(f"    screenshot fallback failed: {screenshot_error}")

                    add_exercise_to_doc(document, exercise, image_path)
                    exported_exercises += 1

                processed_lessons += 1
            except Exception as error:
                skipped_lessons.append({"lesson": lesson_name, "reason": str(error)})
                print(f"  skipped: {error}")
            finally:
                driver.switch_to.default_content()
    finally:
        driver.quit()

    add_metadata_paragraph(document, "已处理课堂", str(processed_lessons))
    add_metadata_paragraph(document, "已导出习题", str(exported_exercises))
    if skipped_lessons:
        document.add_heading("跳过的课堂", level=2)
        for item in skipped_lessons:
            document.add_paragraph(f"{item['lesson']}: {item['reason']}")

    output_path = settings.output_dir / settings.docx_name
    document.save(output_path)
    if settings.save_raw:
        save_json(
            raw_dir / "summary.json",
            {"exported_exercises": exported_exercises, "skipped_lessons": skipped_lessons},
        )
    return output_path


def main(argv: list[str] | None = None) -> int:
    settings = parse_args(argv)
    output_path = export_course(settings)
    print(f"Saved: {output_path}")
    return 0
