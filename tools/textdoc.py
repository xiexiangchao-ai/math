"""由 Claude 的转写内容（content）生成题目的 docx 片段，用于 PDF 等无法直接复制原文的来源。

content 约定（JSON 字符串，\\n 分段）：
  - 第一行以题号开头，如 "12. 已知 $|a|=3$，……"
  - 公式写在 $...$ 里（LaTeX，见 omml.py 支持的写法）
  - 选项用 \\t 分隔，如 "A. $-7$\\tB. $-1$\\tC. $-7$ 或 $-1$\\tD. 7"，会按制表位等分对齐
  - {{图1}}、{{图2}} 插入 extract 裁出的第 k 张图；单独成行时图片独占一段
  - 以 | 开头的连续行组成表格：| 档次 | 单价 |
"""
import re

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

from docxfrag import append_body, body_of, make_para
from omml import rich_content

FIG_RE = re.compile(r"\{\{图(\d+)\}\}")
CJK = "\u3000-\u303f\u4e00-\u9fff\uff00-\uffef"  # 中文标点、汉字、全角符号
# 中文与数字、字母、公式之间不留空格（中文排版习惯），转写时多打的空格在这里去掉；
# 题号、选项字母后的空格（“21. 如图”“A. 一个角”）保留
SPACE_RE = re.compile(rf"(?<=[{CJK}])[ \u00a0]+|(?<=[0-9A-Za-z])[ \u00a0]+(?=[{CJK}])")
SIZE = 10.5


def base_document():
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    sec.left_margin = sec.right_margin = Cm(1.9)
    sec.top_margin, sec.bottom_margin = Cm(1.6), Cm(2.5)
    style = doc.styles["Normal"]
    style.font.name = "Times New Roman"
    style.font.size = Pt(SIZE)
    style.element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "宋体")
    for el in list(body_of(doc).iterchildren()):
        if el.tag != qn("w:sectPr"):
            body_of(doc).remove(el)
    return doc


def _text_width_twips(doc):
    sec = doc.sections[0]
    return int((sec.page_width - sec.left_margin - sec.right_margin) / 635)  # EMU → twip


def _picture_run(doc, path, width_pt):
    inline = doc.part.new_pic_inline(path, Pt(width_pt), None)
    r = OxmlElement("w:r")
    drawing = OxmlElement("w:drawing")
    drawing.append(inline)
    r.append(drawing)
    return r


def _tab_run():
    r = OxmlElement("w:r")
    r.append(OxmlElement("w:tab"))
    return r


def _set_tabs(p, positions):
    ppr = p.find(qn("w:pPr"))
    tabs = OxmlElement("w:tabs")
    for pos in positions:
        t = OxmlElement("w:tab")
        t.set(qn("w:val"), "left")
        t.set(qn("w:pos"), str(pos))
        tabs.append(t)
    ppr.insert(0, tabs)


def _fill(doc, p, text, figures):
    """把一行文字（可含 $公式$、\\t、{{图k}}）填进段落 p。"""
    segs = text.split("\t")
    for i, seg in enumerate(segs):
        for j, piece in enumerate(FIG_RE.split(seg)):
            if j % 2 == 1:
                k = int(piece) - 1
                if not 0 <= k < len(figures):
                    raise ValueError(f"引用了不存在的图{piece}")
                path, w = figures[k]["path"], figures[k]["w"]
                p.append(_picture_run(doc, path, min(w, 16 * 28.35)))
            elif piece:
                piece = "".join(x if x.startswith("$") else SPACE_RE.sub("", x)
                                for x in re.split(r"(\$[^$]+\$)", piece))
                for el in rich_content(piece, size=SIZE):
                    p.append(el)
        if i < len(segs) - 1:
            p.append(_tab_run())
    n = len(segs) - 1
    if n:
        width = _text_width_twips(doc)
        _set_tabs(p, [width * k // (n + 1) for k in range(1, n + 1)])


def _table(doc, rows, figures):
    cells = [[c.strip() for c in r.strip().strip("|").split("|")] for r in rows]
    cells = [r for r in cells if not all(re.fullmatch(r":?-{2,}:?", c) for c in r)]  # 跳过 markdown 分隔行
    ncol = max(len(r) for r in cells)
    t = doc.add_table(rows=len(cells), cols=ncol)
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, r in enumerate(cells):
        for j, c in enumerate(r):
            p = t.cell(i, j).paragraphs[0]._p
            _fill(doc, p, c, figures)


def build_fragment(content, figures, out_path):
    """figures：[{"path": 绝对路径, "w": 宽pt, "h": 高pt}]"""
    doc = base_document()
    lines = content.replace("\r", "").split("\n")
    i = 0
    prev = None
    while i < len(lines):
        line = lines[i]
        if not line.strip():
            i += 1
            continue
        if line.lstrip().startswith("|"):
            rows = []
            while i < len(lines) and lines[i].lstrip().startswith("|"):
                rows.append(lines[i])
                i += 1
            _table(doc, rows, figures)
            prev = None
            continue
        figure_only = FIG_RE.fullmatch(line.strip()) is not None
        # 图片段用单倍行距（1.5 倍行距会把图片撑高，容易整张挤到下一页），并让前一段与它同页
        p = make_para([], line=240 if figure_only else 360)
        _fill(doc, p, line, figures)
        if figure_only and prev is not None:
            prev.find(qn("w:pPr")).insert(0, OxmlElement("w:keepNext"))
        append_body(doc, p)
        prev = p
        i += 1
    doc.save(out_path)


def check_content(content, n_figures, no):
    """返回问题列表（空表示没问题）。"""
    problems = []
    first = content.strip().split("\n")[0] if content.strip() else ""
    if not re.match(rf"^\s*{no}\s*[.．、]", first):
        problems.append(f"content 第一行应以题号 {no}. 开头")
    used = {int(k) for k in FIG_RE.findall(content)}
    if any(k < 1 or k > n_figures for k in used):
        problems.append(f"引用了不存在的图（本题只有 {n_figures} 张图）")
    missing = set(range(1, n_figures + 1)) - used
    if missing:
        problems.append(f"没有用到图 {sorted(missing)}（不需要的话写在 reason 里说明，或检查是否漏了）")
    if content.count("$") % 2:
        problems.append("$ 不成对")
    return problems
