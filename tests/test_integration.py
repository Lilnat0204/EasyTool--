"""端到端测试：Excel解析 → 页码分配 → PDF拆分"""
import os
from core.excel_parser import parse_roster
from core.pdf_splitter import split_and_rename
from PyPDF2 import PdfReader


def test_full_workflow(tmp_path):
    """完整流程测试：解析名单 → 拆分PDF → 验证输出"""
    # 1. 解析名单
    students = parse_roster("tests/fixtures/sample_roster.xlsx")
    assert len(students) == 5

    # 2. 计算页码范围（默认每人3页）
    page_ranges = []
    start = 1
    for _ in students:
        page_ranges.append((start, start + 2))
        start += 3

    # 3. 执行拆分
    results = split_and_rename(
        "tests/fixtures/sample_exam.pdf",
        students,
        page_ranges,
        str(tmp_path),
    )

    # 4. 验证输出
    assert len(results) == 5
    for path in results:
        assert os.path.exists(path)
        reader = PdfReader(path)
        assert len(reader.pages) == 3

    # 5. 验证文件名
    names = sorted(os.path.basename(r) for r in results)
    assert names[0] == "2024001_张三.pdf"
    assert names[-1] == "2024005_孙七.pdf"
