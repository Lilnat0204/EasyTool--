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
