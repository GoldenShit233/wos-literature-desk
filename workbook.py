"""Export an atomic Excel snapshot with traceable values and source records."""
import json
import os
import re
import tempfile
from contextlib import closing
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.cell.cell import Cell, ILLEGAL_CHARACTERS_RE

from store import LABELS, connect, metrics_list, sources_for


def write_line(sheet, values):
    cells = []
    for value in values:
        if isinstance(value, str):
            cell = Cell(sheet, value=ILLEGAL_CHARACTERS_RE.sub("", value))
            cell.data_type = "s"  # Bibliographic text may start with an equals sign.
            cells.append(cell)
        else:
            cells.append(value)
    sheet.append(cells)


def add_sheet(book, name, names, widths):
    sheet = book.create_sheet(name)
    write_line(sheet, names)
    sheet.freeze_panes = "B2"
    sheet.sheet_view.showGridLines = False
    for index, width in enumerate(widths, 1):
        sheet.column_dimensions[get_column_letter(index)].width = width
    return sheet


def scalar_number(raw):
    if not re.fullmatch(r"[-+−]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][-+]?\d+)?", raw):
        return None
    if len(re.sub(r"\D", "", raw)) > 15:
        return None
    value = float(raw.replace("−", "-"))
    return value if abs(value) < float("inf") else None


def summarize(items):
    values = []
    for x in items:
        if x["status"] == "已定位原文":
            part = " ".join(filter(None, [x["value"], x["unit"]]))
            if x["condition"]:
                part += "（" + x["condition"] + "）"
            values.append(part)
        else:
            values.append(x["status"])
    return "\n".join(values)


def export_excel(path, database, job):
    book = Workbook()
    book.remove(book.active)
    with closing(connect(database)) as db:
        db.execute("BEGIN")  # All sheets represent the same checkpoint.
        rule = db.execute("SELECT * FROM jobs WHERE id=?", (job,)).fetchone()
        names = metrics_list(rule["metrics"])
        cols = ["记录号", "题名", "DOI", "年份", "期刊", "作者", "判断理由", "判断原文", *names, "摘要", "来源文件与记录序号"]
        widths = [10, 55, 32, 12, 32, 32, 48, 65, *([32] * len(names)), 80, 45]
        review_cols = ["星标", "人工判定", "自动状态"]
        review_widths = [10, 15, 15]
        yes = add_sheet(book, "符合文献", cols + review_cols, widths + review_widths)
        review = add_sheet(book, "待复核", cols + review_cols, widths + review_widths)
        detail = add_sheet(book, "指标明细", ["记录号", "结论", "题名", "DOI", "指标", "摘录状态", "原始值",
                "可计算数值", "原始单位", "材料或测试条件", "摘要原文"], [10, 12, 45, 30, 28, 22, 25, 16, 20, 45, 85])
        all_rows = add_sheet(book, "全部记录", ["记录号", "状态", "题名", "DOI", "入藏号", "年份", "期刊",
            "作者", "判断理由或错误", "判断原文", "摘要", "来源文件与记录序号", *review_cols],
            [10, 12, 55, 32, 26, 12, 32, 32, 48, 64, 80, 45, *review_widths])
        info = add_sheet(book, "任务设置", ["项目", "内容"], [22, 100])
        for label, value in [("任务", rule["name"]), ("筛选条件", rule["criteria"]), ("摘录指标", rule["metrics"]),
                             ("WoS 检索式", rule["query"]), ("DeepSeek 模型", rule["model"]),
                             ("摘录口径", "每种材料或工况的值单独成行。可计算数值仅填写无修饰的单个数值，原始值和单位照录。"),
                             ("来源序号", "Excel 来源显示工作表名称和原始行号。文本表格从表头后的第一条非空记录开始计数。"),
                             ("人工判定", "设置后用于文献分组和结论。判断理由、原文及指标来自自动筛选。")]:
            write_line(info, [label, value])
        for r in db.execute("SELECT * FROM reviewed_papers WHERE job=? ORDER BY id", (job,)):
            out = json.loads(r["result"])
            source = sources_for(db, r["id"])
            reason = r["error"] or out.get("reason", "")
            quotes = "\n".join(out.get("quotes", []))
            obs = out.get("observations", [])
            status = r["effective_status"]
            audit = ["★" if r["starred"] else "", LABELS.get(r["manual_status"], ""), LABELS[r["status"]]]
            if status in ("include", "review"):
                sheet = yes if status == "include" else review
                write_line(sheet, [r["id"], r["title"], r["doi"], r["year"], r["journal"], r["authors"], reason,
                    quotes, *(summarize([x for x in obs if x["name"] == n]) for n in names), r["abstract"], source, *audit])
            for x in obs:
                raw = x.get("value", "")
                write_line(detail, [r["id"], LABELS[status], r["title"], r["doi"], x["name"], x["status"],
                    raw, scalar_number(raw), x.get("unit", ""), x.get("condition", ""), x.get("evidence", "")])
            write_line(all_rows, [r["id"], LABELS[status], r["title"], r["doi"], r["uid"], r["year"],
                r["journal"], r["authors"], reason, quotes, r["abstract"], source, *audit])
    for sheet in book:
        sheet.auto_filter.ref = sheet.dimensions
        sheet.sheet_properties.pageSetUpPr.fitToPage = True
        sheet.row_dimensions[1].height = 30
        sheet.sheet_properties.tabColor = "168079" if sheet == yes else "668580"
        for cell in sheet[1]:
            cell.fill = PatternFill("solid", fgColor="22574F")
            cell.font = Font(name="Microsoft YaHei", size=10, bold=True, color="FFFFFF")
            cell.alignment = Alignment(vertical="center", wrap_text=True)
        for cells in sheet.iter_rows(min_row=2):
            for cell in cells:
                cell.alignment = Alignment(vertical="top", wrap_text=True)
            sheet.row_dimensions[cells[0].row].height = 58
    path = Path(path)
    fd, tmp = tempfile.mkstemp(prefix=".wos-", suffix=".xlsx", dir=path.parent)
    os.close(fd)
    try:
        book.save(tmp)
        os.replace(tmp, path)
    finally:
        Path(tmp).unlink(missing_ok=True)
        book.close()
