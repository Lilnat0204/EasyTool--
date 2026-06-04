# EasyTool

面向高校教师的本地化桌面工具集，用于快速解决日常重复性工作。

## 功能

### 试卷PDF拆分与命名器

将扫描全班试卷的单一PDF按学生名单自动拆分为独立PDF，并以 `学号_姓名.pdf` 格式命名。

**使用场景：** 期末考试后，全班试卷扫描到一个PDF里，需要按学生拆分并重命名。

**操作流程：**

1. 选择试卷PDF文件
2. 选择学生名单Excel文件（.xlsx）
3. 设置默认每人页数，点击"应用"
4. 在预览表格中检查页码分配，必要时微调
5. 点击"拆分并命名"
6. 完成，拆分好的文件在输出目录中

**特性：**
- 班级人数不固定，由Excel名单自动决定
- 每人页数可不同，支持逐个微调
- 自动识别Excel表头（兼容"学号"、"学生学号"等变体）
- 自动过滤文件名中的特殊字符
- 重名文件自动加序号

## 快速开始

### 方式一：直接使用（推荐）

下载 `dist/试卷PDF拆分器.exe`，双击即可运行，无需安装Python。

> Windows Defender 可能弹出安全警告，点"更多信息"→"仍要运行"即可。这是因为exe未签名，不是病毒。

### 方式二：从源码运行

```bash
# 克隆仓库
git clone https://github.com/你的用户名/EasyTool.git
cd EasyTool

# 安装依赖
pip install -r requirements.txt

# 运行
python main.py
```

## 打包为exe

```bash
pip install pyinstaller
cd EasyTool
python -m PyInstaller --onefile --windowed --name "试卷PDF拆分器" main.py
```

生成的exe在 `dist/` 目录中。

## 项目结构

```
EasyTool/
├── main.py              # 入口
├── core/
│   ├── excel_parser.py  # Excel名单解析
│   └── pdf_splitter.py  # PDF拆分与命名
├── ui/
│   ├── app.py           # 主窗口
│   └── components.py    # 可复用UI组件
├── tests/               # 测试用例
└── requirements.txt     # 依赖
```

## 技术栈

- Python 3.10+
- CustomTkinter - GUI框架
- PyPDF2 - PDF处理
- openpyxl - Excel读取

## 运行测试

```bash
python -m pytest tests/ -v
```

## 后续计划

- 批量处理多个PDF文件
- 从PDF中提取成绩自动录入
- 课表生成工具
- 科研统计报表工具
