import os
import pytest
from core.pdf_splitter import split_and_rename


def test_split_produces_correct_files(tmp_path):
    """5个学生每人3页，应生成5个PDF"""
    pdf_path = "tests/fixtures/sample_exam.pdf"
    students = [
        {"student_id": "2024001", "name": "张三"},
        {"student_id": "2024002", "name": "李四"},
        {"student_id": "2024003", "name": "王五"},
        {"student_id": "2024004", "name": "赵六"},
        {"student_id": "2024005", "name": "孙七"},
    ]
    page_ranges = [(1, 3), (4, 6), (7, 9), (10, 12), (13, 15)]

    results = split_and_rename(pdf_path, students, page_ranges, str(tmp_path))

    assert len(results) == 5
    expected_names = [
        "2024001_张三.pdf",
        "2024002_李四.pdf",
        "2024003_王五.pdf",
        "2024004_赵六.pdf",
        "2024005_孙七.pdf",
    ]
    actual_names = [os.path.basename(r) for r in results]
    assert actual_names == expected_names


def test_split_file_page_count(tmp_path):
    """每个拆分后的文件应包含正确页数"""
    from PyPDF2 import PdfReader

    pdf_path = "tests/fixtures/sample_exam.pdf"
    students = [
        {"student_id": "2024001", "name": "张三"},
        {"student_id": "2024002", "name": "李四"},
    ]
    page_ranges = [(1, 3), (4, 6)]

    results = split_and_rename(pdf_path, students, page_ranges, str(tmp_path))

    assert len(PdfReader(results[0]).pages) == 3
    assert len(PdfReader(results[1]).pages) == 3


def test_split_raises_on_insufficient_pages(tmp_path):
    """PDF页数不足时抛出 ValueError"""
    pdf_path = "tests/fixtures/sample_exam.pdf"  # 15页
    students = [{"student_id": "2024001", "name": "张三"}]
    page_ranges = [(1, 20)]  # 需要20页

    with pytest.raises(ValueError, match="PDF共15页"):
        split_and_rename(pdf_path, students, page_ranges, str(tmp_path))


def test_split_raises_on_invalid_range(tmp_path):
    """起始页>结束页时抛出 ValueError"""
    pdf_path = "tests/fixtures/sample_exam.pdf"
    students = [{"student_id": "2024001", "name": "张三"}]
    page_ranges = [(5, 3)]

    with pytest.raises(ValueError, match="页码范围无效"):
        split_and_rename(pdf_path, students, page_ranges, str(tmp_path))


def test_split_handles_special_chars_in_name(tmp_path):
    """姓名含特殊字符时自动过滤"""
    pdf_path = "tests/fixtures/sample_exam.pdf"
    students = [{"student_id": "2024001", "name": "张/三"}]
    page_ranges = [(1, 3)]

    results = split_and_rename(pdf_path, students, page_ranges, str(tmp_path))
    assert os.path.basename(results[0]) == "2024001_张三.pdf"


def test_split_handles_duplicate_names(tmp_path):
    """完全重名的文件（学号+姓名相同）自动加序号"""
    pdf_path = "tests/fixtures/sample_exam.pdf"
    students = [
        {"student_id": "2024001", "name": "张三"},
        {"student_id": "2024001", "name": "张三"},
    ]
    page_ranges = [(1, 3), (4, 6)]

    results = split_and_rename(pdf_path, students, page_ranges, str(tmp_path))
    names = [os.path.basename(r) for r in results]
    assert names[0] == "2024001_张三.pdf"
    assert names[1] == "2024001_张三(2).pdf"
