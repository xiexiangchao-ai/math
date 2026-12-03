"""索引表 题库索引.xlsx 的读写。题库的权威数据都在这张表里。

读取时按表头名取列，用户在 Excel 里调整列顺序、改数值、删行都不影响。
写入只做追加，不会覆盖用户在表里的其它修改。
"""
import datetime
import os

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from common import INDEX_PATH

BANK_SHEET = "题库"
REJECT_SHEET = "落选题目"
PAPER_SHEET = "已处理试卷"

Q_COLUMNS = ["题目编号", "年级", "学期", "来源试卷", "学校", "学年", "考试类型", "原大题", "原题号", "原分值",
             "题型", "小问数", "留白行数", "星级", "难度", "章", "主知识点", "其他知识点", "思想方法", "评分理由", "题干摘要",
             "答案", "提示", "重复于", "片段文件", "预览图", "入库日期", "转写", "图形"]
PAPER_COLUMNS = ["文件名", "SHA1", "试卷编号", "年级", "学期", "题数", "入库数", "处理日期"]

WIDTHS = {"题目编号": 28, "来源试卷": 30, "原大题": 22, "主知识点": 16, "其他知识点": 28, "思想方法": 18,
          "评分理由": 40, "题干摘要": 60, "答案": 30, "提示": 40, "重复于": 28, "转写": 60, "图形": 30, "片段文件": 34, "预览图": 34, "文件名": 40, "SHA1": 42, "试卷编号": 28}


class IndexLocked(Exception):
    pass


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


def _new_workbook():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for name, cols in ((BANK_SHEET, Q_COLUMNS), (REJECT_SHEET, Q_COLUMNS), (PAPER_SHEET, PAPER_COLUMNS)):
        ws = wb.create_sheet(name)
        ws.append(cols)
        for i, c in enumerate(cols, 1):
            cell = ws.cell(row=1, column=i)
            cell.font = Font(bold=True)
            cell.fill = PatternFill("solid", fgColor="DDEBF7")
            cell.alignment = Alignment(horizontal="center", vertical="center")
            ws.column_dimensions[get_column_letter(i)].width = WIDTHS.get(c, 10)
        ws.freeze_panes = "B2"
    return wb


def _open(path=INDEX_PATH):
    if os.path.exists(path):
        return openpyxl.load_workbook(path)
    return _new_workbook()


def _headers(ws):
    return [c.value for c in ws[1]]


def read_sheet(sheet=BANK_SHEET, path=INDEX_PATH):
    """返回 [dict]，键为表头。空行跳过。"""
    if not os.path.exists(path):
        return []
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    if sheet not in wb.sheetnames:
        return []
    ws = wb[sheet]
    rows = ws.iter_rows(values_only=True)
    headers = list(next(rows, []))
    out = []
    for r in rows:
        if r is None or all(v in (None, "") for v in r):
            continue
        out.append({h: v for h, v in zip(headers, r) if h})
    wb.close()
    return out


def append_rows(sheet_rows, path=INDEX_PATH):
    """sheet_rows: {sheet名: [dict]}，一次性追加并保存。"""
    check_writable(path)
    wb = _open(path)
    for sheet, rows in sheet_rows.items():
        if sheet not in wb.sheetnames:
            tmp = _new_workbook()[sheet]
            ws = wb.create_sheet(sheet)
            ws.append(_headers(tmp))
        ws = wb[sheet]
        headers = _headers(ws)
        for row in rows:
            missing = [k for k in row if k not in headers]
            for k in missing:  # 兼容旧表：缺少的列补到最后
                ws.cell(row=1, column=len(headers) + 1, value=k).font = Font(bold=True)
                headers.append(k)
            r = ws.max_row + 1
            for i, h in enumerate(headers, 1):
                v = row.get(h)
                if v is not None:
                    c = ws.cell(row=r, column=i, value=v)
                    if h in ("评分理由", "题干摘要"):
                        c.alignment = Alignment(wrap_text=False)
        ws.auto_filter.ref = ws.dimensions
    os.makedirs(os.path.dirname(path), exist_ok=True)
    wb.save(path)
    _after_write()


def _ensure_column(ws, name):
    headers = _headers(ws)
    if name in headers:
        return headers.index(name) + 1
    c = len(headers) + 1
    cell = ws.cell(row=1, column=c, value=name)
    cell.font = Font(bold=True)
    cell.fill = PatternFill("solid", fgColor="DDEBF7")
    ws.column_dimensions[get_column_letter(c)].width = WIDTHS.get(name, 10)
    return c


def update_questions(changes, min_stars, exists=lambda rel: True, path=INDEX_PATH):
    """原地修改题目行，并同步两张表：changes = {题目编号: {列名: 新值}}，可以为空（只做同步）。

    修改后，凡是星级与所在工作表不符的行（包括用户在 Excel 里直接改过星级的），
    都在「题库」和「落选题目」之间移动。只改动涉及的行，表里其它内容保持不变。
    exists(片段相对路径) 用来检查提升入库的题是否有片段文件。
    返回 (报告行列表, 未找到的题目编号)。
    """
    check_writable(path)
    wb = _open(path)
    report, found = [], set()
    keys = {k for c in changes.values() for k in c}
    for sheet in (BANK_SHEET, REJECT_SHEET):
        for k in keys:
            _ensure_column(wb[sheet], k)

    moves = []  # (源表, 行号, 目标表)
    for sheet in (BANK_SHEET, REJECT_SHEET):
        ws = wb[sheet]
        col = {h: i + 1 for i, h in enumerate(_headers(ws)) if h}
        for r in range(2, ws.max_row + 1):
            qid = ws.cell(row=r, column=col["题目编号"]).value
            if qid in (None, ""):
                continue
            qid = str(qid)
            old = ws.cell(row=r, column=col["星级"]).value
            note = None
            if qid in changes:
                found.add(qid)
                for k, v in changes[qid].items():
                    ws.cell(row=r, column=col[k]).value = v  # value=None 时 cell(...) 不会写入，必须直接赋值
                new = ws.cell(row=r, column=col["星级"]).value
                note = f"{qid}：" + (f"{old}★ → {new}★" if old != new else "已更新")
            try:
                stars = int(ws.cell(row=r, column=col["星级"]).value)
            except (TypeError, ValueError):
                continue
            target = BANK_SHEET if stars >= min_stars else REJECT_SHEET
            if target != sheet:
                note = note or f"{qid}：{stars}★"
                frag = ws.cell(row=r, column=col["片段文件"]).value if "片段文件" in col else None
                is_dup = "重复于" in col and ws.cell(row=r, column=col["重复于"]).value
                if target == BANK_SHEET and not (frag and exists(frag)) and is_dup:
                    continue  # 重复题不出卷，没有片段也无所谓，留在原表即可
                if target == BANK_SHEET and not (frag and exists(frag)):
                    note += "（缺少片段文件，暂不能出卷：PDF 题请用 rerate.py 补 content 转写，docx 题请重新 extract 后 ingest --backfill）"
                else:
                    moves.append((sheet, r, target))
                    note += f"，移到「{target}」"
            if note:
                report.append(note)
    # 先追加到目标表，再从后往前删除源行，避免行号错位
    for sheet, r, target in moves:
        src, dst = wb[sheet], wb[target]
        values = {h: src.cell(row=r, column=i + 1).value for i, h in enumerate(_headers(src)) if h}
        for h in values:
            _ensure_column(dst, h)
        nr = dst.max_row + 1
        for i, h in enumerate(_headers(dst), 1):
            if values.get(h) is not None:
                dst.cell(row=nr, column=i, value=values[h])
    for sheet, r, _ in sorted(moves, key=lambda m: (m[0], -m[1])):
        wb[sheet].delete_rows(r)
    for name in (BANK_SHEET, REJECT_SHEET):
        wb[name].auto_filter.ref = wb[name].dimensions
    wb.save(path)
    _after_write()
    return report, sorted(set(changes) - found)


def remove_paper(paper_id, path=INDEX_PATH):
    """撤销一份试卷的入库：删除它在三张表里的所有行，返回被删除的题目编号。"""
    check_writable(path)
    wb = _open(path)
    removed = []
    for sheet in (BANK_SHEET, REJECT_SHEET, PAPER_SHEET):
        ws = wb[sheet]
        headers = _headers(ws)
        key = headers.index("试卷编号" if sheet == PAPER_SHEET else "题目编号") + 1
        for r in range(ws.max_row, 1, -1):
            v = str(ws.cell(row=r, column=key).value or "")
            if (sheet == PAPER_SHEET and v == paper_id) or (sheet != PAPER_SHEET and v.startswith(paper_id + "-")):
                if sheet != PAPER_SHEET:
                    removed.append(v)
                ws.delete_rows(r)
    wb.save(path)
    _after_write()
    return removed


def read_questions(path=INDEX_PATH):
    """两张表的全部题目行，每行附带 _sheet 字段。"""
    out = []
    for sheet in (BANK_SHEET, REJECT_SHEET):
        for r in read_sheet(sheet, path):
            if r.get("题目编号"):
                r["_sheet"] = sheet
                out.append(r)
    return out


def existing_qids(path=INDEX_PATH):
    ids = set()
    for sheet in (BANK_SHEET, REJECT_SHEET):
        ids.update(str(r.get("题目编号")) for r in read_sheet(sheet, path))
    return ids


def processed_papers(path=INDEX_PATH):
    return {str(r.get("SHA1")): r for r in read_sheet(PAPER_SHEET, path)}


def today():
    return datetime.date.today().isoformat()
