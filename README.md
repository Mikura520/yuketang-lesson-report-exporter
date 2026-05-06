# yuketang-lesson-report-exporter

把雨课堂 / 长江雨课堂学习日志里的“课堂回顾 → 习题”导出为 Word 文档。

这个工具适合这类页面：

```text
https://changjiang.yuketang.cn/v2/web/studentLog/<classroom_id>?...
```

它会复用本机已登录的 Chrome 或 Edge 浏览器资料目录，逐个打开课堂报告页，抓取课堂回顾里的习题图片、提交答案、得分和用时，并生成 `.docx`。

## 功能

- 扫描课程学习日志里的课堂 `leaf_type=8`。
- 自动解析每个课堂对应的 `student-lesson-report` 页面。
- 进入课堂报告 iframe，抓取 `.slide-exercise` 习题卡片。
- 下载题目图片并内嵌到 Word。
- 记录提交答案、得分、用时和课堂报告链接。
- 支持 Chrome / Edge，支持显式传入 WebDriver 路径。

## 安装

建议使用 Python 3.10+。

```powershell
py -m pip install -e .
```

如果只想直接运行源码：

```powershell
py -m pip install -r requirements.txt
```

## 登录准备

工具不会要求你输入账号密码，也不会保存 cookie。它只复用你本机浏览器里已经登录的状态。

推荐创建一个专门给导出使用的 Chrome 资料目录：

```powershell
$profile = "$PWD\yuketang-chrome-profile"
Start-Process "C:\Program Files\Google\Chrome\Application\chrome.exe" -ArgumentList @(
  "--user-data-dir=$profile",
  "--profile-directory=Default",
  "https://changjiang.yuketang.cn/"
)
```

在弹出的 Chrome 窗口里登录雨课堂，确认能打开课程学习日志页面。登录完成后关闭这个窗口，再运行导出命令。

## 使用

```powershell
py -m yuketang_lesson_report_exporter `
  --browser chrome `
  --browser-binary "C:\Program Files\Google\Chrome\Application\chrome.exe" `
  --user-data-dir "$PWD\yuketang-chrome-profile" `
  --profile-directory Default `
  --course-url "https://changjiang.yuketang.cn/v2/web/studentLog/23882393?university_id=3194&platform_id=3&classroom_id=23882393&content_url=" `
  --output-dir lesson-report-output
```

安装为可执行命令后也可以这样运行：

```powershell
yuketang-lesson-export --course-url "<studentLog URL>" --user-data-dir "$PWD\yuketang-chrome-profile"
```

如果 Selenium 自动下载驱动失败，可以手动下载与浏览器版本匹配的 `chromedriver.exe` 或 `msedgedriver.exe`，然后传入：

```powershell
--driver-path "D:\drivers\chromedriver.exe"
```

## 常用参数

```text
--course-url          已登录后可打开的 studentLog 课程页面
--classroom-id        可选；默认从 course-url 推断
--browser             chrome 或 edge，默认 chrome
--browser-binary      浏览器程序路径
--driver-path         WebDriver 程序路径
--user-data-dir       已登录的浏览器 User Data 目录
--profile-directory   浏览器配置目录名，默认 Default
--output-dir          输出目录，默认 lesson-report-output
--docx-name           输出 Word 文件名
--limit-lessons       只导出前 N 个课堂，便于测试
--limit-exercises     每个课堂只导出前 N 道题，便于测试
--headless            使用无头模式；此类页面可视模式更稳定
--save-raw            保存调试 JSON
```

## 注意

- 请只导出你自己有权限访问的课程数据。
- 输出的 Word 和图片可能包含课程内容、答题记录和课程链接，不要直接提交到 GitHub。
- 本项目不绕过平台鉴权，只使用你本机浏览器的正常登录状态访问页面。
- 页面结构如果变动，可能需要更新选择器。

## License

MIT
