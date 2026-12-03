"""索引表 题库索引.xlsx 的读写。题库的权威数据都在这张表里。

工作表：
  全部题目    每题一行，同一份试卷的题挨在一起、按题号排列。是否可出卷只看「星级」和「重复于」：
              星级 ≥ 入库阈值且没有重复标记就算入库。「状态」列是 Excel 公式，只供浏览，程序不读它。
              用户在 Excel 里直接改星级即可，不需要挪动行。
  已处理试卷  extract 据此跳过已处理过的试卷。
  统计        按章 × 星级统计题数（不含重复题），全部用公式，随表格内容自动变化；每次写入时重建。

读取时按表头名取列，用户调整列顺序、改数值、删行都不影响。写入只追加或改动涉及的单元格。
旧版的「题库」「落选题目」两张表会在第一次写入时自动合并成「全部题目」。
"""
import datetime
import os

import openpyxl
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from common import CONFIG, INDEX_PATH

QUESTION_SHEET = "全部题目"
PAPER_SHEET = "已处理试卷"
STATS_SHEET = "统计"
LEGACY_SHEETS = ("题库", "落选题目")

# 常改的列放前面
Q_COLUMNS = ["题目编号", "学校", "原题号", "题型", "星级", "状态", "重复于", "章", "主知识点", "其他知识点", "思想方法",
             "难度", "评分理由", "题干摘要", "答案", "提示", "年级", "学期", "学年", "考试类型", "来源试卷", "原大题",
             "原分值", "小问数", "留白行数", "片段文件", "预览图", "入库日期", "转写", "图形"]
PAPER_COLUMNS = ["文件名", "SHA1", "试卷编号", "年级", "学期", "题数", "入库数", "处理日期"]

WIDTHS = {"题目编号": 30, "学校": 16, "重复于": 28, "主知识点": 16, "其他知识点": 28, "思想方法": 18, "评分理由": 40,
          "题干摘要": 50, "答案": 30, "提示": 40, "来源试卷": 30, "原大题": 22, "转写": 50, "图形": 30, "片段文件": 34,
          "预览图": 34, "文件名": 40, "SHA1": 42, "试卷编号": 30}
HEADER_FILL = PatternFill("solid", fgColor="DDEBF7")


class IndexLocked(Exception):
    pass


def min_stars():
    return CONFIG.get("min_stars", 3)


def status_of(row):
    """入库 / 落选 / 重复（与表格里「状态」公式的逻辑一致）。"""
    if row.get("重复于"):
        return "重复"
    try:
        return "入库" if int(row.get("星级")) >= min_stars() else "落选"
    except (TypeError, ValueError):
        return "落选"


def _after_write():
    """索引表写入后自动刷新审核清单 题库/review/packet.json，失败不影响主流程。"""
    try:
        from review_packet import export_packet
        export_packet(quiet=True)
    except Exception as e:
        print(f"   ! 审核清单没能自动更新（可手动运行 review_packet.py）：{e}")


def check_writable(path=INDEX_PATH):
    """文件被 Excel / WPS 打开时会被锁住，提前报错而不是写到一半失败。"""
    lock = os.path.join(os.path.dirname(path), "~$" + os.path.basename(path))
    if os.path.exists(lock):
        raise IndexLocked(f"索引表正被打开（发现 {lock}），请先在 Excel/WPS 里关闭 {path}")
    if os.path.exists(path):
        try:
            with open(path, "r+b"):
                pass
        except PermissionError:
            raise IndexLocked(f"索引表被占用，请先关闭 {path}")


# ---------------------------------------------------------------- 工作簿结构

def _style_header(ws, cols):
    for i, c in enumerate(cols, 1):
        cell = ws.cell(row=1, column=i, value=c)
        cell.font = Font(bold=True)
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.column_dimensions[get_column_letter(i)].width = WIDTHS.get(c, 9)
    ws.freeze_panes = "B2"


def _new_workbook():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    _style_header(wb.create_sheet(QUESTION_SHEET), Q_COLUMNS)
    _style_header(wb.create_sheet(PAPER_SHEET), PAPER_COLUMNS)
    return wb


def _headers(ws):
    return [c.value for c in ws[1]]


def _col(ws):
    return {h: i + 1 for i, h in enumerate(_headers(ws)) if h}


def _sheet_rows(ws):
    headers = _headers(ws)
    out = []
    for r in ws.iter_rows(min_row=2, values_only=True):
        if r and not all(v in (None, "") for v in r):
            out.append({h: v for h, v in zip(headers, r) if h})
    return out


def _paper_order(wb):
    order = {}
    if PAPER_SHEET in wb.sheetnames:
        for i, r in enumerate(_sheet_rows(wb[PAPER_SHEET])):
            order.setdefault(str(r.get("试卷编号")), i)
    return order


def _qid_key(qid, order):
    paper, _, no = str(qid).rpartition("-")
    return (order.get(paper, 10 ** 6), paper, int(no) if no.isdigit() else 0)


def _write_question_row(ws, r, row):
    col = _col(ws)
    for h, v in row.items():
        if h in col and h != "状态" and v is not None:
            ws.cell(row=r, column=col[h], value=v)
    _set_status_formula(ws, r, col)


def _set_status_formula(ws, r, col):
    if "状态" not in col:
        return
    star = f"{get_column_letter(col['星级'])}{r}"
    dup = f"{get_column_letter(col['重复于'])}{r}"
    ws.cell(row=r, column=col["状态"]).value = \
        f'=IF({dup}<>"","重复",IF(N({star})>={min_stars()},"入库","落选"))'


def _finish_question_sheet(ws):
    ws.auto_filter.ref = ws.dimensions
    col = _col(ws)
    if "状态" in col:
        letter = get_column_letter(col["状态"])
        rng = f"{letter}2:{letter}{max(ws.max_row, 2)}"
        ws.conditional_formatting = type(ws.conditional_formatting)()
        ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"入库"'],
                                                      fill=PatternFill("solid", fgColor="C6EFCE")))
        ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"重复"'],
                                                      fill=PatternFill("solid", fgColor="EDEDED")))


def _migrate(wb):
    """旧版「题库」「落选题目」两张表 → 「全部题目」一张表（按试卷、题号排序）。"""
    if not any(s in wb.sheetnames for s in LEGACY_SHEETS):
        return False
    rows = []
    for s in LEGACY_SHEETS:
        if s in wb.sheetnames:
            rows += _sheet_rows(wb[s])
    if QUESTION_SHEET in wb.sheetnames:
        rows += _sheet_rows(wb[QUESTION_SHEET])
        del wb[QUESTION_SHEET]
    order = _paper_order(wb)
    rows.sort(key=lambda r: _qid_key(r.get("题目编号"), order))
    extra = [k for r in rows for k in r if k not in Q_COLUMNS]
    cols = Q_COLUMNS + list(dict.fromkeys(extra))
    ws = wb.create_sheet(QUESTION_SHEET, 0)
    _style_header(ws, cols)
    for i, row in enumerate(rows, 2):
        _write_question_row(ws, i, row)
    for s in LEGACY_SHEETS:
        if s in wb.sheetnames:
            del wb[s]
    return True


def _build_stats(wb):
    """统计表：章 × 星级的题数（不含重复题），全部是公式。"""
    if STATS_SHEET in wb.sheetnames:
        del wb[STATS_SHEET]
    ws = wb.create_sheet(STATS_SHEET)
    q = wb[QUESTION_SHEET]
    col = _col(q)
    chapters = list(dict.fromkeys(str(r.get("章")) for r in _sheet_rows(q) if r.get("章")))
    ref = lambda h: f"'{QUESTION_SHEET}'!${get_column_letter(col[h])}:${get_column_letter(col[h])}"
    head = ["章（不含重复题）"] + [f"{s}★" for s in range(1, 6)] + ["合计", f"其中 ≥{min_stars()}★（可出卷）"]
    _style_header(ws, head)
    ws.column_dimensions["A"].width = 20
    ws.column_dimensions[get_column_letter(len(head))].width = 18
    for i, ch in enumerate(chapters + ["合计"], 2):
        ws.cell(row=i, column=1, value=ch)
        for s in range(1, 6):
            if ch == "合计":
                f = f"=SUM({get_column_letter(s + 1)}2:{get_column_letter(s + 1)}{i - 1})"
            else:
                f = f'=COUNTIFS({ref("章")},$A{i},{ref("星级")},{s},{ref("重复于")},"")'
            ws.cell(row=i, column=s + 1, value=f)
        ws.cell(row=i, column=7, value=f"=SUM(B{i}:F{i})")
        ws.cell(row=i, column=8, value=f"=SUM({get_column_letter(min_stars() + 1)}{i}:F{i})")
    last = len(chapters) + 2
    for c in range(1, 9):
        ws.cell(row=last, column=c).font = Font(bold=True)
    ws.cell(row=last + 2, column=1, value="说明：改了「全部题目」里的星级、章或重复于，本表会自动更新；"
                                         "「状态」列同理。程序判断是否可出卷只看星级和重复于两列。")


def _open(path=INDEX_PATH):
    if os.path.exists(path):
        wb = openpyxl.load_workbook(path)
        _migrate(wb)
        return wb
    return _new_workbook()


def _save(wb, path):
    if QUESTION_SHEET in wb.sheetnames:
        _finish_question_sheet(wb[QUESTION_SHEET])
        _build_stats(wb)
    os.makedirs(os.path.dirname(path), exist_ok=True)
    wb.save(path)
    _after_write()


# ---------------------------------------------------------------- 读

def read_sheet(sheet=QUESTION_SHEET, path=INDEX_PATH):
    """返回 [dict]，键为表头。空行跳过。"""
    if not os.path.exists(path):
        return []
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    names = [sheet] if sheet in wb.sheetnames else []
    if sheet == QUESTION_SHEET:  # 未迁移的旧表也能读
        names += [s for s in LEGACY_SHEETS if s in wb.sheetnames]
    out = []
    for name in names:
        ws = wb[name]
        rows = ws.iter_rows(values_only=True)
        headers = list(next(rows, []))
        for r in rows:
            if r is None or all(v in (None, "") for v in r):
                continue
            out.append({h: v for h, v in zip(headers, r) if h})
    wb.close()
    return out


def read_questions(path=INDEX_PATH):
    """全部题目行，每行附带 _status（入库 / 落选 / 重复，由星级和重复于算出）。"""
    out = [r for r in read_sheet(QUESTION_SHEET, path) if r.get("题目编号")]
    for r in out:
        r["_status"] = status_of(r)
    return out


def existing_qids(path=INDEX_PATH):
    return {str(r["题目编号"]) for r in read_questions(path)}


def processed_papers(path=INDEX_PATH):
    return {str(r.get("SHA1")): r for r in read_sheet(PAPER_SHEET, path)}


# ---------------------------------------------------------------- 写

def append_questions(questions, paper=None, path=INDEX_PATH):
    """追加一份试卷的全部题目（按题号顺序）和一条「已处理试卷」记录。"""
    check_writable(path)
    wb = _open(path)
    ws = wb[QUESTION_SHEET]
    for row in questions:
        for k in row:
            _ensure_column(ws, k)
        _write_question_row(ws, ws.max_row + 1, row)
    if paper:
        pws = wb[PAPER_SHEET]
        pcol = _col(pws)
        r = pws.max_row + 1
        for h, v in paper.items():
            if h in pcol:
                pws.cell(row=r, column=pcol[h], value=v)
    _save(wb, path)


def _ensure_column(ws, name):
    headers = _headers(ws)
    if name in headers:
        return headers.index(name) + 1
    c = len(headers) + 1
    cell = ws.cell(row=1, column=c, value=name)
    cell.font = Font(bold=True)
    cell.fill = HEADER_FILL
    ws.column_dimensions[get_column_letter(c)].width = WIDTHS.get(name, 9)
    return c


def update_questions(changes, min_stars_=None, exists=lambda rel: True, path=INDEX_PATH):
    """原地修改题目行：changes = {题目编号: {列名: 新值}}，可以为空（只做检查和刷新）。

    只改涉及的单元格，不移动任何行。exists(片段相对路径) 用来检查可出卷的题是否有片段文件。
    返回 (报告行列表, 未找到的题目编号)。
    """
    check_writable(path)
    wb = _open(path)
    ws = wb[QUESTION_SHEET]
    for k in {k for c in changes.values() for k in c}:
        _ensure_column(ws, k)
    col = _col(ws)
    report, found = [], set()
    for r in range(2, ws.max_row + 1):
        qid = ws.cell(row=r, column=col["题目编号"]).value
        if qid in (None, ""):
            continue
        qid = str(qid)
        if qid not in changes:
            continue
        found.add(qid)
        old = ws.cell(row=r, column=col["星级"]).value
        for k, v in changes[qid].items():
            ws.cell(row=r, column=col[k]).value = v  # value=None 时 cell(...) 不会写入，必须直接赋值
        _set_status_formula(ws, r, col)
        new = ws.cell(row=r, column=col["星级"]).value
        row = {h: ws.cell(row=r, column=c).value for h, c in col.items()}
        note = f"{qid}：" + (f"{old}★ → {new}★" if old != new else "已更新") + f"（{status_of(row)}）"
        frag = row.get("片段文件")
        if status_of(row) == "入库" and not (frag and exists(frag)):
            note += "（缺少片段文件，暂不能出卷：PDF 题请用 rerate.py 补 content 转写，docx 题请重新 extract 后 ingest --backfill）"
        report.append(note)
    _save(wb, path)
    return report, sorted(set(changes) - found)


def missing_fragments(exists, path=INDEX_PATH):
    """星级够、没有重复标记、却缺少片段文件的题（例如在 Excel 里把低星 PDF 题改成了 3★）。"""
    return [str(r["题目编号"]) for r in read_questions(path)
            if r["_status"] == "入库" and not (r.get("片段文件") and exists(r["片段文件"]))]


def remove_paper(paper_id, path=INDEX_PATH):
    """撤销一份试卷的入库：删除它的所有题目行和「已处理试卷」记录，返回被删除的题目编号。"""
    check_writable(path)
    wb = _open(path)
    removed = []
    for sheet, key in ((QUESTION_SHEET, "题目编号"), (PAPER_SHEET, "试卷编号")):
        ws = wb[sheet]
        k = _col(ws)[key]
        for r in range(ws.max_row, 1, -1):
            v = str(ws.cell(row=r, column=k).value or "")
            if (sheet == PAPER_SHEET and v == paper_id) or (sheet == QUESTION_SHEET and v.startswith(paper_id + "-")):
                if sheet == QUESTION_SHEET:
                    removed.append(v)
                ws.delete_rows(r)
    ws = wb[QUESTION_SHEET]  # 删行后公式里的行号要重写
    col = _col(ws)
    for r in range(2, ws.max_row + 1):
        _set_status_formula(ws, r, col)
    _save(wb, path)
    return removed


def migrate(path=INDEX_PATH):
    """把旧版两张表的索引合并成一张；已经是新格式时只重建统计表。"""
    check_writable(path)
    _save(_open(path), path)


def today():
    return datetime.date.today().isoformat()


if __name__ == "__main__":
    from common import utf8_stdout
    utf8_stdout()
    migrate()
    print(f"已整理：{INDEX_PATH}")
