"""Run this script once to generate test fixture files."""
import openpyxl
import os
from PyPDF2 import PdfWriter


def create_sample_roster():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws.append(["学号", "姓名"])
    ws.append(["2024001", "张三"])
    ws.append(["2024002", "李四"])
    ws.append(["2024003", "王五"])
    ws.append(["2024004", "赵六"])
    ws.append(["2024005", "孙七"])
    os.makedirs("tests/fixtures", exist_ok=True)
    wb.save("tests/fixtures/sample_roster.xlsx")
    print("Created sample_roster.xlsx")


def create_sample_exam():
    writer = PdfWriter()
    for i in range(15):  # 5个学生，每人3页
        writer.add_blank_page(width=595, height=842)  # A4
    os.makedirs("tests/fixtures", exist_ok=True)
    with open("tests/fixtures/sample_exam.pdf", "wb") as f:
        writer.write(f)
    print("Created sample_exam.pdf (15 pages)")


if __name__ == "__main__":
    create_sample_roster()
    create_sample_exam()
