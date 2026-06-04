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
