"""Run this script once to generate test fixture files."""
import openpyxl
import os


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


if __name__ == "__main__":
    create_sample_roster()
