import os
import re
from PyPDF2 import PdfReader, PdfWriter


def split_and_rename(
    pdf_path: str,
    students: list[dict],
    page_ranges: list[tuple[int, int]],
    output_dir: str,
) -> list[str]:
    """拆分PDF并按学生命名，返回生成的文件路径列表"""
    reader = PdfReader(pdf_path)
    total_pages = len(reader.pages)

    # 校验页数
    needed_pages = max(end for _, end in page_ranges)
    if needed_pages > total_pages:
        raise ValueError(
            f"PDF共{total_pages}页，但分配需要{needed_pages}页，请检查页码分配"
        )

    os.makedirs(output_dir, exist_ok=True)

    output_paths = []
    for student, (start, end) in zip(students, page_ranges):
        if start > end or start < 1:
            raise ValueError(
                f"学生 {student['student_id']}_{student['name']} "
                f"的页码范围无效：{start}-{end}"
            )

        filename = _build_filename(student, output_dir)
        filepath = os.path.join(output_dir, filename)

        writer = PdfWriter()
        for page_num in range(start - 1, end):  # 转为0-based索引
            writer.add_page(reader.pages[page_num])

        with open(filepath, "wb") as f:
            writer.write(f)

        output_paths.append(filepath)

    return output_paths


def _build_filename(student: dict, output_dir: str) -> str:
    """生成文件名，处理特殊字符和重名"""
    sid = student["student_id"]
    name = student["name"]
    # 过滤特殊字符
    safe_name = re.sub(r'[\\/:*?"<>|]', "", name)
    base = f"{sid}_{safe_name}.pdf"

    # 处理重名
    filepath = os.path.join(output_dir, base)
    if not os.path.exists(filepath):
        return base

    counter = 2
    while True:
        candidate = f"{sid}_{safe_name}({counter}).pdf"
        if not os.path.exists(os.path.join(output_dir, candidate)):
            return candidate
        counter += 1
