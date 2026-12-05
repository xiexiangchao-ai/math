"""PDF 试卷切题：按文字位置识别题号和大题标题，把每道题裁成 PNG，并把题中的图形单独裁出来。

PDF 里的公式只是拆散的文字和线条，无法还原成可编辑公式，所以 PDF 来源的题在评分时
由 Claude 看图完整转写（content 字段），入库时再用 textdoc.py 生成 docx 片段。
只支持文字版 PDF；扫描版（整页是图片、没有文字层）会报错提示。
"""
import re
from dataclasses import dataclass, field

import pymupdf

from common import CONFIG
from segment import (ANSWER_RE, HEADING_RE, PART_RE, QSTART_RE, is_heading, SCORE_EACH_RE, SCORE_ONE_RE, SUB_RE, qtype_of,
                     section_type_of)

MIN_FIG = 20  # 矢量图形两边都要达到 1.5 倍这个尺寸（pt），否则视为分数线、绝对值线等公式符号


def _big_enough(r):
    """位图：长边 ≥ 40pt 且短边 ≥ 8pt（线段图可能很扁）。"""
    return max(r.width, r.height) >= 40 and min(r.width, r.height) >= 8


@dataclass
class Line:
    page: int
    rect: pymupdf.Rect
    text: str


@dataclass
class PdfQuestion:
    no: int
    section: str
    section_type: str
    qtype: str
    score: int | None
    pieces: list = field(default_factory=list)   # [(页号, Rect)]
    text: str = ""
    n_sub: int = 0
    figures: list = field(default_factory=list)  # [(页号, Rect)]


def _is_watermark(text):
    pats = CONFIG.get("pdf_watermarks", [])
    return any(re.search(p, text) for p in pats)


def read_lines(doc):
    lines = []
    for pno, page in enumerate(doc):
        for b in page.get_text("dict")["blocks"]:
            if b.get("type") != 0:
                continue
            for ln in b["lines"]:
                spans = [sp for sp in ln["spans"] if sp["text"].strip()]
                text = "".join(sp["text"] for sp in ln["spans"])
                if not spans:
                    continue
                # 有的字体给出的 bbox 高得离谱，改用基线和字号估算文字实际占的高度
                y0 = min(sp["origin"][1] - 0.85 * sp["size"] for sp in spans)
                y1 = max(sp["origin"][1] + 0.2 * sp["size"] for sp in spans)
                x0, _, x1, _ = ln["bbox"]
                lines.append(Line(pno, pymupdf.Rect(x0, y0, x1, y1), text))
    lines.sort(key=lambda l: (l.page, round(l.rect.y0, 0), l.rect.x0))
    return lines


def row_tops(lines):
    """把竖直方向互相重叠的文字行合并成视觉行（分数的分子、分母和同一行正文重叠），返回 {id(行): 视觉行顶部}。"""
    tops = {}
    by_page = {}
    for l in lines:
        by_page.setdefault(l.page, []).append(l)
    for ls in by_page.values():
        ls = sorted(ls, key=lambda l: l.rect.y0)
        rows = []  # [y0, y1, [行]]
        for l in ls:
            if rows and l.rect.y0 < rows[-1][1] - 1:
                rows[-1][1] = max(rows[-1][1], l.rect.y1)
                rows[-1][2].append(l)
            else:
                rows.append([l.rect.y0, l.rect.y1, [l]])
        for y0, _, members in rows:
            for l in members:
                tops[id(l)] = y0
    return tops


def _figure_rects(page):
    """页面上的图形：较大的位图，以及聚在一起的矢量线条。"""
    rects = [pymupdf.Rect(i["bbox"]) for i in page.get_image_info()]
    rects = [r for r in rects if _big_enough(r)]
    clusters = []
    for d in page.get_drawings():
        r = pymupdf.Rect(d["rect"])
        if r.width < 0.5 and r.height < 0.5:
            continue
        for c in clusters:
            if (c + (-4, -4, 4, 4)).intersects(r):
                c |= r
                break
        else:
            clusters.append(pymupdf.Rect(r))
    # 合并后再筛：分数线、绝对值竖线等都很细，只有两个方向都够大的才算图形
    rects += [c for c in clusters if c.width >= MIN_FIG * 1.5 and c.height >= MIN_FIG * 1.5]
    return rects


def _repeated(rect, pages_rects, min_pages=2):
    """在多页同一位置重复出现的（如水印 logo），不是题目图形。"""
    n = sum(any(abs(r.x0 - rect.x0) < 2 and abs(r.y0 - rect.y0) < 2 for r in rs) for rs in pages_rects)
    return n >= min_pages


def segment_pdf(path):
    doc = pymupdf.open(path)
    lines = [l for l in read_lines(doc) if not _is_watermark(l.text)]
    if sum(len(l.text) for l in lines) < 50 * len(doc):
        raise RuntimeError("PDF 几乎没有文字层，可能是扫描件，暂不支持")
    left = sorted(l.rect.x0 for l in lines)[len(lines) // 10]  # 正文左边界（取 10% 分位，排除个别缩进）

    # 找出所有边界：大题标题、题目起点、答案区
    marks = []  # (行, 类型, 数据)
    expect = 1
    for l in lines:
        t = l.text.strip()
        if len(t) < 40 and PART_RE.match(t):  # 分卷标记常居中，先于缩进判断；只作上一题的终点
            marks.append((l, "part", None))
            continue
        if ANSWER_RE.match(t):  # 答案区标题常居中，先于缩进判断
            marks.append((l, "end", None))
            break
        if l.rect.x0 > left + 12:
            continue
        if not QSTART_RE.match(t) and is_heading(t):
            marks.append((l, "heading", t))
            continue
        m = QSTART_RE.match(t)
        # 第一个大题标题之前的编号（如“考生注意：1. 本试卷……”）不是题目
        if m and int(m.group(1)) == expect and any(k == "heading" for _, k, _ in marks):
            marks.append((l, "q", int(m.group(1))))
            expect += 1

    pages_figs = [_figure_rects(p) for p in doc]
    figs = [[r for r in rs if not _repeated(r, pages_figs)] for rs in pages_figs]
    bounds = [_content_bounds(doc[p], lines, p) for p in range(len(doc))]
    tops = row_tops(lines)

    questions, warnings = [], []
    section, stype, score_each, score_one = "", "解答", None, {}
    for i, (l, kind, data) in enumerate(marks):
        if kind == "heading":
            section, stype = data, section_type_of(data)
            m = SCORE_EACH_RE.search(data)
            score_each = int(m.group(1)) if m else None
            score_one = {int(a): int(b) for a, b in SCORE_ONE_RE.findall(data)}
            continue
        if kind != "q":
            continue
        nxt = marks[i + 1][0] if i + 1 < len(marks) else None
        start = (l.page, tops[id(l)] - 2)
        end = (nxt.page, tops[id(nxt)] - 2) if nxt else (len(doc) - 1, bounds[-1][1] + 2)
        pieces = []
        for p in range(start[0], end[0] + 1):
            top = start[1] if p == start[0] else bounds[p][0] - 2
            bottom = end[1] if p == end[0] else bounds[p][1] + 2
            if bottom - top > 4:
                pieces.append((p, pymupdf.Rect(left - 6, top, doc[p].rect.x1 - left + 6, bottom)))
        q_lines = [x for x in lines if any(x.page == p and r.contains(pymupdf.Point(x.rect.x0 + 1, tops[id(x)] + 1))
                                           for p, r in pieces)]
        q = PdfQuestion(no=data, section=section, section_type=stype, qtype=qtype_of(stype, l.text),
                        score=score_one.get(data, score_each), pieces=pieces)
        q.text = "\n".join(x.text for x in q_lines)
        q.n_sub = len({m.group(1) for x in q_lines if (m := SUB_RE.match(x.text.strip())) and m.group(1)})
        q.figures = [(p, f) for p, r in pieces for f in figs[p] if r.contains(f.tl + (1, 1))]
        questions.append(q)
    if not questions:
        warnings.append("没有识别出任何题目")
    return doc, questions, warnings


def _content_bounds(page, lines, pno):
    ys = [l.rect for l in lines if l.page == pno]
    ys += [pymupdf.Rect(i["bbox"]) for i in page.get_image_info() if _big_enough(pymupdf.Rect(i["bbox"]))]
    if not ys:
        return page.rect.y0, page.rect.y0
    return min(r.y0 for r in ys), max(r.y1 for r in ys)


def crop_question(doc, q, out_png, zoom=2.0):
    from render import _stack
    pixes = [doc[p].get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), clip=r) for p, r in q.pieces]
    _stack(pixes, out_png)


def crop_figures(doc, q, out_prefix, zoom=3.0):
    """返回 [(png 路径, 宽 pt, 高 pt)]"""
    out = []
    for k, (p, r) in enumerate(q.figures, 1):
        path = f"{out_prefix}-图{k}.png"
        doc[p].get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), clip=r + (-1, -1, 1, 1)).save(path)
        out.append((path, round(r.width, 1), round(r.height, 1)))
    return out


if __name__ == "__main__":
    import sys
    sys.stdout.reconfigure(encoding="utf-8")
    d, qs, w = segment_pdf(sys.argv[1])
    print(f"共 {len(qs)} 题", w)
    for q in qs:
        print(f"{q.no:>2} [{q.qtype}] {q.score}分 sub={q.n_sub} 段={len(q.pieces)} 图={len(q.figures)} | "
              + q.text.replace("\n", " ")[:50])
