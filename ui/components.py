"""可复用的 UI 组件：FileSelector 与 EditableTable"""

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
            filename = path.split("/")[-1].split("\\")[-1]
            self.file_label.configure(text=filename, text_color="white")

    def get_path(self) -> str | None:
        return self.file_path


class EditableTable(ctk.CTkFrame):
    """可编辑的预览表格"""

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

        # 序号、学号、姓名 — 固定Label
        widths = [50, 100, 100]
        for val, w in zip([row["index"], row["student_id"], row["name"]], widths):
            ctk.CTkLabel(frame, text=str(val), width=w, anchor="center"
                         ).pack(side="left", padx=1)

        # 起始页、结束页 — 可编辑Entry
        start_entry = ctk.CTkEntry(frame, width=80, justify="center")
        start_entry.insert(0, str(row["start"]))
        start_entry.pack(side="left", padx=1)

        end_entry = ctk.CTkEntry(frame, width=80, justify="center")
        end_entry.insert(0, str(row["end"]))
        end_entry.pack(side="left", padx=1)

        row["start_entry"] = start_entry
        row["end_entry"] = end_entry

    def get_page_ranges(self) -> list[tuple[int, int]]:
        """读取所有行的页码范围"""
        ranges = []
        for row in self._rows:
            try:
                start = int(row["start_entry"].get())
                end = int(row["end_entry"].get())
                ranges.append((start, end))
            except ValueError:
                ranges.append((0, 0))
        return ranges

    def get_total_pages(self) -> int:
        """计算总分配页数（最大结束页）"""
        ranges = self.get_page_ranges()
        if not ranges:
            return 0
        return max(end for _, end in ranges)
