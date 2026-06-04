# 试卷PDF拆分与命名工具 实现计划

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** 构建一个基于 CustomTkinter 的桌面应用，将扫描的全班试卷PDF按学生名单自动拆分并以学号_姓名命名。

**Architecture:** core/ 目录放纯业务逻辑（Excel解析、PDF拆分），ui/ 目放GUI组件和主窗口。core 不依赖任何GUI库，可独立测试。ui 调用 core 完成实际工作。

**Tech Stack:** Python 3.10+, CustomTkinter, PyPDF2, openpyxl, pytest

---

## 文件结构总览

```
D:\AI_Code\EasyTool\
├── main.py                   # 入口
├── requirements.txt          # 依赖
├── core/
│   ├── __init__.py
│   ├── excel_parser.py       # Excel名单解析
│   └── pdf_splitter.py       # PDF拆分与命名
├── ui/
│   ├── __init__.py
│   ├── app.py                # 主窗口
│   └── components.py         # 可复用UI组件
├── tests/
│   ├── __init__.py
│   ├── test_excel_parser.py
│   ├── test_pdf_splitter.py
│   └── fixtures/             # 测试用的假数据文件
│       ├── sample_roster.xlsx
│       └── sample_exam.pdf
└── docs/
    └── superpowers/
        ├── specs/
        │   └── 2026-06-04-pdf-splitter-design.md
        └── plans/
            └── 2026-06-04-pdf-splitter.md  # 本文档
```

---

## Task 1: 项目初始化

**Files:**
- Create: `requirements.txt`
- Create: `core/__init__.py`
- Create: `ui/__init__.py`
- Create: `tests/__init__.py`
- Create: `main.py`

- [ ] **Step 1: 创建 requirements.txt**

```
customtkinter>=5.2.0
PyPDF2>=3.0.0
openpyxl>=3.1.0
pytest>=7.0.0
```

- [ ] **Step 2: 创建目录和 __init__.py**

创建以下空文件（内容为空）：
- `core/__init__.py`
- `ui/__init__.py`
- `tests/__init__.py`

- [ ] **Step 3: 创建 main.py 入口文件**

```python
import customtkinter as ctk
from ui.app import App

def main():
    ctk.set_appearance_mode("system")
    ctk.set_default_color_theme("blue")
    app = App()
    app.mainloop()

if __name__ == "__main__":
    main()
```

- [ ] **Step 4: 安装依赖并验证**

```bash
cd /d/AI_Code/EasyTool
pip install -r requirements.txt
python -c "import customtkinter, PyPDF2, openpyxl; print('All imports OK')"
```

Expected: `All imports OK`

- [ ] **Step 5: Commit**

```bash
git init
git add requirements.txt main.py core/__init__.py ui/__init__.py tests/__init__.py
git commit -m "chore: initialize project structure and dependencies"
```

---

## Task 2: Excel名单解析器（core）

**Files:**
- Create: `tests/fixtures/sample_roster.xlsx`
- Create: `tests/test_excel_parser.py`
- Create: `core/excel_parser.py`

- [ ] **Step 1: 创建测试用 Excel fixture**

```python
# tests/create_fixtures.py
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
```

运行：`python tests/create_fixtures.py`

- [ ] **Step 2: 编写测试 — 正常解析**

```python
# tests/test_excel_parser.py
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
```

- [ ] **Step 3: 运行测试确认失败**

```bash
pytest tests/test_excel_parser.py -v
```

Expected: FAIL — `ModuleNotFoundError: No module named 'core.excel_parser'`

- [ ] **Step 4: 实现 excel_parser.py**

```python
# core/excel_parser.py
import openpyxl


def parse_roster(file_path: str) -> list[dict]:
    """解析Excel学生名单，返回 [{"student_id": str, "name": str}, ...]"""
    wb = openpyxl.load_workbook(file_path, read_only=True, data_only=True)
    ws = wb.active

    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        raise ValueError("Excel文件为空")

    header = [str(h).strip() if h else "" for h in rows[0]]
    id_col = _find_column(header, ["学号", "学生学号", "学号/ID"])
    name_col = _find_column(header, ["姓名", "学生姓名", "名字"])

    students = []
    for row in rows[1:]:
        sid = row[id_col]
        name = row[name_col]
        if sid is None and name is None:
            continue
        students.append({
            "student_id": str(sid).strip(),
            "name": str(name).strip(),
        })

    wb.close()
    return students


def _find_column(header: list[str], candidates: list[str]) -> int:
    """在表头中模糊匹配列名，返回列索引"""
    for i, h in enumerate(header):
        for c in candidates:
            if c in h:
                return i
    raise ValueError(
        f"未找到学号或姓名列。表头内容：{header}。"
        f"请确保表头包含'学号'和'姓名'字样。"
    )
```

- [ ] **Step 5: 运行测试确认通过**

```bash
pytest tests/test_excel_parser.py -v
```

Expected: 2 passed

- [ ] **Step 6: 补充边界测试**

在 `tests/test_excel_parser.py` 末尾追加：

```python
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
```

- [ ] **Step 7: 运行全部测试**

```bash
pytest tests/test_excel_parser.py -v
```

Expected: 5 passed

- [ ] **Step 8: Commit**

```bash
git add core/excel_parser.py tests/test_excel_parser.py tests/create_fixtures.py tests/fixtures/
git commit -m "feat: implement Excel roster parser with fuzzy header matching"
```

---

## Task 3: PDF拆分与命名器（core）

**Files:**
- Create: `tests/fixtures/sample_exam.pdf`
- Create: `tests/test_pdf_splitter.py`
- Create: `core/pdf_splitter.py`

- [ ] **Step 1: 创建测试用 PDF fixture**

在 `tests/create_fixtures.py` 末尾追加：

```python
from PyPDF2 import PdfWriter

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
```

运行：`python tests/create_fixtures.py`

- [ ] **Step 2: 编写测试 — 拆分PDF**

```python
# tests/test_pdf_splitter.py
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
```

- [ ] **Step 3: 运行测试确认失败**

```bash
pytest tests/test_pdf_splitter.py -v
```

Expected: FAIL — `ModuleNotFoundError: No module named 'core.pdf_splitter'`

- [ ] **Step 4: 实现 pdf_splitter.py**

```python
# core/pdf_splitter.py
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
```

- [ ] **Step 5: 运行测试确认通过**

```bash
pytest tests/test_pdf_splitter.py -v
```

Expected: 2 passed

- [ ] **Step 6: 补充错误处理测试**

在 `tests/test_pdf_splitter.py` 末尾追加：

```python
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
    """重名文件自动加序号"""
    pdf_path = "tests/fixtures/sample_exam.pdf"
    students = [
        {"student_id": "2024001", "name": "张三"},
        {"student_id": "2024002", "name": "张三"},
    ]
    page_ranges = [(1, 3), (4, 6)]

    results = split_and_rename(pdf_path, students, page_ranges, str(tmp_path))
    names = [os.path.basename(r) for r in results]
    assert names[0] == "2024001_张三.pdf"
    assert names[1] == "2024002_张三(2).pdf"
```

- [ ] **Step 7: 运行全部测试**

```bash
pytest tests/test_pdf_splitter.py -v
```

Expected: 6 passed

- [ ] **Step 8: Commit**

```bash
git add core/pdf_splitter.py tests/test_pdf_splitter.py tests/create_fixtures.py
git commit -m "feat: implement PDF splitter with validation and special char handling"
```

---

## Task 4: UI可复用组件

**Files:**
- Create: `ui/components.py`

- [ ] **Step 1: 实现 FileSelector 组件**

```python
# ui/components.py
import customtkinter as ctk
from tkinter import filedialog


class FileSelector(ctk.CTkFrame):
    """文件选择行：标签 + 选择按钮 + 文件名显示"""

    def __init__(self, master, label: str, file_types: list[tuple[str, str]], **kwargs):
        super().__init__(master, **kwargs)
        self.file_types = file_types
        self.file_path = None

        self.label = ctk.CTkLabel(self, text=label, width=120, anchor="w")
        self.label.pack(side="left", padx=(0, 10))

        self.btn = ctk.CTkButton(self, text="选择文件", width=100, command=self._select)
        self.btn.pack(side="left", padx=(0, 10))

        self.file_label = ctk.CTkLabel(self, text="未选择文件", anchor="w",
                                        text_color="gray")
        self.file_label.pack(side="left", fill="x", expand=True)

    def _select(self):
        path = filedialog.askopenfilename(filetypes=self.file_types)
        if path:
            self.file_path = path
            # 只显示文件名，不显示完整路径
            filename = path.split("/")[-1].split("\\")[-1]
            self.file_label.configure(text=filename, text_color="white")

    def get_path(self) -> str | None:
        return self.file_path
```

- [ ] **Step 2: 实现 EditableTable 组件**

在 `ui/components.py` 末尾追加：

```python
class EditableTable(ctk.CTkFrame):
    """可编辑的预览表格，基于CTkTextbox实现"""

    COLUMNS = ["序号", "学号", "姓名", "起始页", "结束页"]

    def __init__(self, master, **kwargs):
        super().__init__(master, **kwargs)
        self._rows: list[dict] = []
        self._build_header()
        self._build_scrollable_body()

    def _build_header(self):
        header_frame = ctk.CTkFrame(self)
        header_frame.pack(fill="x", padx=2, pady=(2, 0))
        widths = [50, 100, 100, 80, 80]
        for col, w in zip(self.COLUMNS, widths):
            ctk.CTkLabel(header_frame, text=col, width=w, anchor="center",
                         font=("", 13, "bold")).pack(side="left", padx=1)

    def _build_scrollable_body(self):
        self.body = ctk.CTkScrollableFrame(self)
        self.body.pack(fill="both", expand=True, padx=2, pady=2)

    def load_data(self, students: list[dict], default_pages: int = 3):
        """加载学生数据，自动计算页码范围"""
        # 清空现有行
        for widget in self.body.winfo_children():
            widget.destroy()
        self._rows.clear()

        page_start = 1
        for i, stu in enumerate(students):
            page_end = page_start + default_pages - 1
            row = {
                "index": i + 1,
                "student_id": stu["student_id"],
                "name": stu["name"],
                "start": page_start,
                "end": page_end,
            }
            self._rows.append(row)
            self._add_row_widget(row)
            page_start = page_end + 1

    def _add_row_widget(self, row: dict):
        frame = ctk.CTkFrame(self.body)
        frame.pack(fill="x", padx=2, pady=1)
        widths = [50, 100, 100, 80, 80]

        values = [row["index"], row["student_id"], row["name"],
                  row["start"], row["end"]]

        for val, w in zip(values, widths):
            ctk.CTkLabel(frame, text=str(val), width=w, anchor="center"
                         ).pack(side="left", padx=1)

        # 起始页和结束页用输入框，允许编辑
        # 替换最后两个Label为Entry
        children = frame.winfo_children()
        # 移除刚添加的起始页和结束页Label
        children[-1].destroy()
        children[-2].destroy()

        self._start_entry = ctk.CTkEntry(frame, width=80, justify="center")
        self._start_entry.insert(0, str(row["start"]))
        self._start_entry.pack(side="left", padx=1)

        self._end_entry = ctk.CTkEntry(frame, width=80, justify="center")
        self._end_entry.insert(0, str(row["end"]))
        self._end_entry.pack(side="left", padx=1)

        # 保存entry引用，方便后续读取
        row["start_entry"] = self._start_entry
        row["end_entry"] = self._end_entry

    def get_page_ranges(self) -> list[tuple[int, int]]:
        """读取所有行的页码范围"""
        ranges = []
        for row in self._rows:
            try:
                start = int(row["start_entry"].get())
                end = int(row["end_entry"].get())
                ranges.append((start, end))
            except ValueError:
                ranges.append((0, 0))  # 无效输入标记
        return ranges

    def get_total_pages(self) -> int:
        """计算总分配页数"""
        ranges = self.get_page_ranges()
        if not ranges:
            return 0
        return max(end for _, end in ranges)
```

- [ ] **Step 3: Commit**

```bash
git add ui/components.py
git commit -m "feat: add FileSelector and EditableTable UI components"
```

---

## Task 5: 主窗口集成

**Files:**
- Create: `ui/app.py`

- [ ] **Step 1: 实现主窗口**

```python
# ui/app.py
import customtkinter as ctk
from tkinter import filedialog, messagebox
from ui.components import FileSelector, EditableTable
from core.excel_parser import parse_roster
from core.pdf_splitter import split_and_rename


class App(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("EasyTool — 试卷PDF拆分器")
        self.geometry("700x600")
        self.minsize(600, 500)
        self.students = []
        self._build_ui()

    def _build_ui(self):
        # ===== 顶部：输入区 =====
        input_frame = ctk.CTkFrame(self)
        input_frame.pack(fill="x", padx=10, pady=(10, 5))

        self.pdf_selector = FileSelector(
            input_frame, label="试卷PDF：",
            file_types=[("PDF文件", "*.pdf")])
        self.pdf_selector.pack(fill="x", padx=5, pady=2)

        self.excel_selector = FileSelector(
            input_frame, label="学生名单：",
            file_types=[("Excel文件", "*.xlsx")])
        self.excel_selector.pack(fill="x", padx=5, pady=2)

        pages_frame = ctk.CTkFrame(input_frame)
        pages_frame.pack(fill="x", padx=5, pady=2)
        ctk.CTkLabel(pages_frame, text="默认每人页数：", width=120,
                     anchor="w").pack(side="left", padx=(0, 10))
        self.pages_entry = ctk.CTkEntry(pages_frame, width=60)
        self.pages_entry.insert(0, "3")
        self.pages_entry.pack(side="left", padx=(0, 10))
        ctk.CTkButton(pages_frame, text="应用", width=70,
                      command=self._apply_pages).pack(side="left")

        # ===== 中间：预览表格 =====
        self.table = EditableTable(self)
        self.table.pack(fill="both", expand=True, padx=10, pady=5)

        # 页数信息
        self.page_info_label = ctk.CTkLabel(
            self, text="", anchor="w", text_color="gray")
        self.page_info_label.pack(fill="x", padx=15)

        # ===== 底部：操作区 =====
        bottom_frame = ctk.CTkFrame(self)
        bottom_frame.pack(fill="x", padx=10, pady=(5, 10))

        output_row = ctk.CTkFrame(bottom_frame)
        output_row.pack(fill="x", padx=5, pady=2)
        ctk.CTkLabel(output_row, text="输出目录：", width=80,
                     anchor="w").pack(side="left")
        self.output_entry = ctk.CTkEntry(output_row)
        self.output_entry.insert(0, ".")
        self.output_entry.pack(side="left", fill="x", expand=True, padx=5)
        ctk.CTkButton(output_row, text="选择", width=60,
                      command=self._select_output_dir).pack(side="left")

        ctk.CTkButton(bottom_frame, text="拆分并命名", height=40,
                      font=("", 15, "bold"),
                      command=self._execute_split).pack(fill="x", padx=5, pady=5)

        self.status_label = ctk.CTkLabel(
            bottom_frame, text="就绪", anchor="w", text_color="gray")
        self.status_label.pack(fill="x", padx=5, pady=(0, 5))

    def _select_output_dir(self):
        path = filedialog.askdirectory()
        if path:
            self.output_entry.delete(0, "end")
            self.output_entry.insert(0, path)

    def _apply_pages(self):
        """读取Excel并按默认页数填充表格"""
        excel_path = self.excel_selector.get_path()
        if not excel_path:
            messagebox.showwarning("提示", "请先选择学生名单文件")
            return

        try:
            self.students = parse_roster(excel_path)
        except Exception as e:
            messagebox.showerror("解析失败", str(e))
            return

        try:
            default_pages = int(self.pages_entry.get())
        except ValueError:
            messagebox.showwarning("提示", "请输入有效的页数")
            return

        self.table.load_data(self.students, default_pages)
        self._update_page_info()
        self.status_label.configure(
            text=f"已加载 {len(self.students)} 名学生", text_color="green")

    def _update_page_info(self):
        """更新页数统计信息"""
        pdf_path = self.pdf_selector.get_path()
        if not pdf_path:
            return
        try:
            from PyPDF2 import PdfReader
            total = len(PdfReader(pdf_path).pages)
            allocated = self.table.get_total_pages()
            self.page_info_label.configure(
                text=f"PDF共 {total} 页，已分配 {allocated} 页")
        except Exception:
            pass

    def _execute_split(self):
        """执行拆分操作"""
        pdf_path = self.pdf_selector.get_path()
        if not pdf_path:
            messagebox.showwarning("提示", "请选择试卷PDF文件")
            return
        if not self.students:
            messagebox.showwarning("提示", "请先加载学生名单并点击'应用'")
            return

        page_ranges = self.table.get_page_ranges()
        if any(start > end or start < 1 for start, end in page_ranges):
            messagebox.showerror("错误", "存在无效的页码范围，请检查")
            return

        output_dir = self.output_entry.get()
        self.status_label.configure(text="正在拆分...", text_color="yellow")
        self.update()

        try:
            results = split_and_rename(
                pdf_path, self.students, page_ranges, output_dir)
            self.status_label.configure(
                text=f"完成！共拆分 {len(results)} 份PDF", text_color="green")
            messagebox.showinfo("完成", f"已成功拆分 {len(results)} 份PDF\n输出目录：{output_dir}")
        except ValueError as e:
            messagebox.showerror("拆分失败", str(e))
            self.status_label.configure(text="拆分失败", text_color="red")
        except Exception as e:
            messagebox.showerror("未知错误", str(e))
            self.status_label.configure(text="发生错误", text_color="red")
```

- [ ] **Step 2: 运行应用验证界面**

```bash
cd /d/AI_Code/EasyTool
python main.py
```

手动验证：
- 窗口能正常显示
- 能选择PDF和Excel文件
- 点"应用"后表格正确填充
- 页码可以编辑
- 点"拆分并命名"能正常执行

- [ ] **Step 3: Commit**

```bash
git add ui/app.py
git commit -m "feat: implement main application window with full workflow"
```

---

## Task 6: 端到端集成测试

**Files:**
- Create: `tests/test_integration.py`

- [ ] **Step 1: 编写集成测试**

```python
# tests/test_integration.py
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
```

- [ ] **Step 2: 运行全部测试**

```bash
pytest tests/ -v
```

Expected: All tests passed (约 12-13 个测试)

- [ ] **Step 3: Commit**

```bash
git add tests/test_integration.py
git commit -m "test: add end-to-end integration test"
```

---

## Task 7: 最终收尾

- [ ] **Step 1: 运行完整应用进行手动测试**

```bash
python main.py
```

使用 `tests/fixtures/` 中的测试文件执行一次完整流程，确认：
- [ ] 文件选择正常
- [ ] 表格加载正常
- [ ] 页码可编辑
- [ ] 拆分输出正确
- [ ] 状态提示正确

- [ ] **Step 2: 最终 Commit**

```bash
git add -A
git commit -m "chore: finalize PDF splitter tool"
```
