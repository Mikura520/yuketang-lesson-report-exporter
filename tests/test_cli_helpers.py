from yuketang_lesson_report_exporter.cli import infer_classroom_id, normalize_docx_name, safe_name


def test_infer_classroom_id_from_query():
    url = "https://changjiang.yuketang.cn/v2/web/studentLog/23882393?classroom_id=23882393"
    assert infer_classroom_id(url) == "23882393"


def test_infer_classroom_id_from_path():
    url = "https://changjiang.yuketang.cn/v2/web/studentLog/12345?content_url="
    assert infer_classroom_id(url) == "12345"


def test_normalize_docx_name():
    assert normalize_docx_name("export") == "export.docx"
    assert normalize_docx_name("export.docx") == "export.docx"


def test_safe_name_removes_windows_reserved_characters():
    assert safe_name('A/B:C*D?"E<>|') == "A_B_C_D_E_"
