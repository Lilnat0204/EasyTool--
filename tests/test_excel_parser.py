import pytest
from core.excel_parser import parse_roster


def test_parse_roster_returns_list_of_dicts():
    students = parse_roster("tests/fixtures/sample_roster.xlsx")
    assert isinstance(students, list)
    assert len(students) == 5
    assert students[0] == {"student_id": "2024001", "name": "张三"}


def test_parse_roster_preserves_order():
    students = parse_roster("tests/fixtures/sample_roster.xlsx")
    ids = [s["student_id"] for s in students]
    assert ids == ["2024001", "2024002", "2024003", "2024004", "2024005"]


def test_parse_roster_with_variant_headers(tmp_path):
    """表头为'学生学号'、'学生姓名'时也能识别"""
    import openpyxl
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["序号", "学生学号", "学生姓名", "班级"])
    ws.append([1, "2024001", "张三", "计科1班"])
    path = str(tmp_path / "variant.xlsx")
    wb.save(path)

    students = parse_roster(path)
    assert len(students) == 1
    assert students[0] == {"student_id": "2024001", "name": "张三"}


def test_parse_roster_skips_empty_rows(tmp_path):
    """跳过空行"""
    import openpyxl
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["学号", "姓名"])
    ws.append(["2024001", "张三"])
    ws.append([None, None])
    ws.append(["2024002", "李四"])
    path = str(tmp_path / "gaps.xlsx")
    wb.save(path)

    students = parse_roster(path)
    assert len(students) == 2


def test_parse_roster_missing_columns(tmp_path):
    """缺少学号或姓名列时抛出 ValueError"""
    import openpyxl
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["编号", "名字"])
    ws.append(["1", "张三"])
    path = str(tmp_path / "bad.xlsx")
    wb.save(path)

    with pytest.raises(ValueError, match="未找到学号或姓名列"):
        parse_roster(path)
