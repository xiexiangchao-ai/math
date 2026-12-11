"""按条件从索引表筛题，生成提优卷 docx（题目保留原 MathType 公式，文末附答案与提示）。

用法：
  python compose.py --rule "方程:3+" --rule "线段与角:4" --title "方程与线段角提优卷" --dry-run
  python compose.py --rule "方程:3+" --rule "线段与角:4" --title "..." --answers answers.json
  python compose.py spec.json
  python compose.py spec.json --pages 4        题目尽量排进 4 页（缩答题空白，放不下再加页，最多 6 页）

spec.json（字段均可选）：
  {"title": "...", "subtitle": "...", "rules": ["方程:3+", {"topic": "线段与角", "stars": "4"}],
   "qids": [...额外指定的题...], "exclude": [...], "match": "any",
   "answers": "answers.json", "output": "xxx.docx", "space": {"<qid>": 行数}, "scores": {"选择": 3},
   "pages": 4, "max_pages": 6, "min_space_scale": 0.6,
   "total": 100, "points": {"<qid>": 分值}, "keep": ["<qid>", ...], "keep_order": false}
  total：按总分自动赋分（选择填空每题分值取 scores，缺省用 config.json 的 default_scores），points 可逐题指定。
  keep：整题不拆页的题（解答、计算、解方程题默认可以跨页，想整题排在一页时列在这里）。
  keep_order：为 true 时大题内按 qids 的顺序排（默认按星级从低到高），手动调题序以减少页数时用。

--dry-run 只列出选中的题并生成答案模板 <输出名>.answers.template.json，不出卷。
answers.json：{"<qid>": {"answer": "$x=3$", "hint": "一句话提示"}}，公式写在 $...$ 里。
"""
import argparse
import json
import re
import os
import sys
from collections import Counter

from docx import Document
from docx.oxml.ns import qn

from bankselect import load_bank, paper_order, parse_rule, rule_from_dict, select, stars_of
from common import CONFIG, OUTPUT_DIR, bank_abs, utf8_stdout
from docxfrag import (Copier, append_body, body_children, fix_drawing_ids, keep_leadins, keep_together,
                      make_para, make_run, new_doc_from, numbering_to_text, prune_rels, renumber,
                      tidy_question)
from omml import rich_content

CN = "一二三四五六七八九十"


def space_lines(row, spec_space, scale=1.0):
    """答题空白行数。spec 或索引表里指定的按原值；按规则算的乘以 scale（压页数时缩小），最少 3 行。"""
    qid = str(row["题目编号"])
    if qid in spec_space:
        return int(spec_space[qid])
    if row.get("留白行数") not in (None, ""):
        return int(row["留白行数"])
    rule = CONFIG["answer_space"].get(row.get("题型"))
    if not rule:
        return 0
    n_sub = max(int(row.get("小问数") or 0), 1)
    lines = rule.get("base", 0) + rule.get("per_sub", 0) * n_sub
    if stars_of(row) >= rule.get("bonus_stars", 99):
        lines += rule.get("bonus", 0)
    lines = min(lines, rule.get("max", lines))
    return max(round(lines * scale), 3) if lines else 0


def assign_points(rows, total, fixed):
    """给每题赋分，总分 total：fixed 里有的题型（如选择、填空）按每题固定分；剩下的分数按分量分给其余的题
    （解答题 3★/4★/5★ 记 8/10/12，小问超过 2 个每多一问加 1；计算、解方程按 3/4 计），用最大余数法凑整。"""
    pts, rest = {}, []
    for r in rows:
        qid, t = str(r["题目编号"]), r.get("题型")
        if fixed.get(t):
            pts[qid] = int(fixed[t])
        else:
            w = {3: 8, 4: 10, 5: 12}.get(stars_of(r), 8) + max(int(r.get("小问数") or 0) - 2, 0)
            rest.append((qid, w * (0.75 if t in ("计算", "解方程") else 1)))
    left = total - sum(pts.values())
    if rest:
        if left <= 0:
            raise SystemExit(f"选择填空已占 {total - left} 分，没有剩余分数给其余题目")
        W = sum(w for _, w in rest)
        raw = [(q, left * w / W) for q, w in rest]
        for q, x in raw:
            pts[q] = int(x)
        for q, x in sorted(raw, key=lambda t: t[1] - int(t[1]), reverse=True)[:left - sum(int(x) for _, x in raw)]:
            pts[q] += 1
    elif left:
        print(f"   ! 各题分值合计 {total - left}，与总分 {total} 不符")
    return pts


def keep_underlined_blanks(els):
    """原卷用“带下划线的空格”画填空横线；排到行尾时空格不显示，横线就没了（不断行空格 WPS 又不画下划线）。
    改成下划线字符“_”（全角空格算两个），去掉下划线格式。"""
    for el in els:
        for r in el.iter(qn("w:r")):
            u = r.find(qn("w:rPr") + "/" + qn("w:u"))
            ts = r.findall(qn("w:t"))
            if u is None or u.get(qn("w:val")) == "none" or not ts or any((t.text or "").strip() for t in ts):
                continue
            for t in ts:
                t.text = re.sub(r"\s", lambda m: "__" if m.group() == "　" else "_", t.text or "")
            u.getparent().remove(u)


def add_question(doc, src, row, no, spec_space, scale, suffix="", whole=False):
    """复制一道题并排版：
    - 去掉原卷题内的空段、压缩表格（表格整张不跨页），表格下面的文字空开一点；
    - 选择填空整题不拆页；解答、计算、解方程题题干可以跨页（老师删空行就能把题往上挪），
      但首段、图表前那段、导语和短标题、插图不单独留在页底；
    - 题后留答题空白：每行一个固定行高的空段（老师在 Word 里回车/删除就能增减），不与题目绑在同一页；
      排到页底放不下时，由 trim_spilled_space 删掉挤到下一页顶部的那几行。
      最后一题（多为压轴题）也留足空白，由 --pages 的空白缩放统一控制页数。"""
    numbering_to_text(src)  # 选项“A.”、小问“（1）”若是自动编号，拼进试卷后会丢，先转成文字
    new = tidy_question(Copier(src, doc).copy(body_children(src)), CONFIG.get("max_image_height_cm"))
    keep_underlined_blanks(new)
    if not any(renumber(el, no, suffix) for el in new[:2]):
        print(f"   ! {row['题目编号']} 没找到题号，未重新编号")
    if whole or row.get("题型") in ("选择", "填空"):
        keep_together(new)  # whole：spec 的 keep 里列出的题
    else:
        keep_leadins(new)
    n = space_lines(row, spec_space, scale)
    line = CONFIG.get("answer_line_twips", 400)  # 1.5 倍行距的一行约 400 缇
    if n:
        # 题目第一段（x00）和最后一段（x0）也做记号：最后一题的空白在题目那一页放不下时，整题挪到下一页
        if new[0].tag == qn("w:p") and new[0] is not new[-1]:
            add_bookmark(new[0], f"{SPACE_MARK}{no}x00", no * 1000 + 999)
        if new[-1].tag == qn("w:p"):
            add_bookmark(new[-1], f"{SPACE_MARK}{no}x0", no * 1000)
        for k in range(1, n + 1):  # 每行一个固定行高的空段，老师可以回车/删除增减
            p = make_para([], line=line, exact=True)
            add_bookmark(p, f"{SPACE_MARK}{no}x{k}", no * 1000 + k)
            append_body(doc, p)
    elif new[-1].tag == qn("w:tbl"):  # 以表格结尾的题（如填空题的幻方）与下一题空开一点
        append_body(doc, make_para([], line=120, exact=True))


SPACE_MARK = "ans"  # 答题空行的书签名前缀：ans<题号>x<第几行>，出卷后删掉


def add_bookmark(p, name, bid):
    """给段落加一个书签（用来在 WPS 里查它排在第几页）。"""
    from docx.oxml import OxmlElement
    start, end = OxmlElement("w:bookmarkStart"), OxmlElement("w:bookmarkEnd")
    start.set(qn("w:id"), str(bid))
    start.set(qn("w:name"), name)
    end.set(qn("w:id"), str(bid))
    p.append(start)
    p.append(end)


def _space_paras(doc):
    """{书签名: 答题空行段落}"""
    out = {}
    for b in doc.element.body.iter(qn("w:bookmarkStart")):
        name = b.get(qn("w:name")) or ""
        if re.fullmatch(SPACE_MARK + r"\d+x\d+", name):
            out[name] = b.getparent()
    return out


def trim_spilled_space(docx_path, wps, rounds=6):
    """答题空行排到页底放不下、挤到下一页顶部的那几行删掉。删掉后后面的题会上移，可能又有题的空行跨页，
    所以反复查几轮。返回删掉的行数。"""
    removed = 0
    for _ in range(rounds):
        pages = wps.bookmark_pages(docx_path, SPACE_MARK)
        first = {}  # 题号 -> 第 1 行空白所在页
        for name, pg in pages.items():
            q, k = name[len(SPACE_MARK):].split("x")
            if k == "1":
                first[q] = pg
        spill = [name for name, pg in pages.items() if pg > first.get(name[len(SPACE_MARK):].split("x")[0], pg)]
        if first:  # 最后一题排到页底、答题空白在题目那一页放不下几行：整题挪到下一页（不留空白页，也不会没有作答地方）
            last = max(first, key=int)
            end = pages.get(f"{SPACE_MARK}{last}x0")
            fit = sum(1 for name, pg in pages.items() if name.startswith(f"{SPACE_MARK}{last}x")
                      and name[len(SPACE_MARK):].split("x")[1] not in ("0", "00") and pg == end)
            if end and fit < CONFIG.get("last_question_min_space_lines", 4) and _move_to_next_page(docx_path, last):
                continue
        if not spill:
            break
        doc = Document(docx_path)
        paras = _space_paras(doc)
        for name in spill:
            p = paras.get(name)
            if p is not None and p.getparent() is not None:
                p.getparent().remove(p)
        doc.save(docx_path)
        removed += len(spill)
    return removed


def _move_to_next_page(docx_path, no):
    """给第 no 题的第一段加“段前分页”。已经加过（或找不到首段记号）返回 False。"""
    doc = Document(docx_path)
    p = _space_paras(doc).get(f"{SPACE_MARK}{no}x00")
    if p is None:
        return False
    ppr = p.find(qn("w:pPr"))
    if ppr is None:
        from docx.oxml import OxmlElement
        ppr = OxmlElement("w:pPr")
        p.insert(0, ppr)
    if ppr.find(qn("w:pageBreakBefore")) is not None:
        return False
    from docx.oxml import OxmlElement
    ppr.insert(0, OxmlElement("w:pageBreakBefore"))
    doc.save(docx_path)
    return True


def strip_space_marks(docx_path):
    """删掉答题空行上的书签，交付的试卷里不留。"""
    doc = Document(docx_path)
    ids = set()
    for p in _space_paras(doc).values():
        for b in p.findall(qn("w:bookmarkStart")):
            ids.add(b.get(qn("w:id")))
            p.remove(b)
    for e in list(doc.element.body.iter(qn("w:bookmarkEnd"))):
        if e.get(qn("w:id")) in ids:
            e.getparent().remove(e)
    doc.save(docx_path)


def unbreakable(text, size, color):
    """不会在中间折行的一小段文字。中文任意两字之间都能断行，字连接符 WPS 又不认（还显示成空隙），
    所以用正文样式（m:nor）的公式对象装这段文字：公式内部没有运算符就不断行，看起来和普通文字一样。"""
    from docx.oxml import parse_xml
    m = "http://schemas.openxmlformats.org/officeDocument/2006/math"
    w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    return parse_xml(f'<m:oMath xmlns:m="{m}" xmlns:w="{w}"><m:r><m:rPr><m:nor/></m:rPr><w:rPr>'
                     f'<w:rFonts w:ascii="宋体" w:hAnsi="宋体" w:eastAsia="宋体"/><w:color w:val="{color}"/>'
                     f'<w:sz w:val="{int(size * 2)}"/></w:rPr><m:t>{text}</m:t></m:r></m:oMath>')


def add_page_numbers(doc):
    """页脚居中写“第 X 页”（PAGE 域，Word/WPS 打开时自动更新）。"""
    from docx.oxml import OxmlElement
    for el in doc.settings.element.findall(qn("w:evenAndOddHeaders")):  # 原卷“奇偶页不同”会让偶数页没有页码
        doc.settings.element.remove(el)
    footer = doc.sections[0].footer
    footer.is_linked_to_previous = False
    p = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
    p.alignment = 1
    for el in list(p._p):
        if el.tag != qn("w:pPr"):
            p._p.remove(el)
    p._p.append(make_run("第 ", size=9))
    # 用复杂域，每个 run 都写明 9 磅：简单域（w:fldSimple）的结果 WPS 刷新后按正文字号显示，数字比两边的汉字大一圈
    for kind in ("begin", "instr", "separate", "1", "end"):
        r = make_run("", size=9)
        r.remove(r.find(qn("w:t")))
        if kind == "instr":
            el = OxmlElement("w:instrText")
            el.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            el.text = " PAGE "
        elif kind == "1":
            el = OxmlElement("w:t")
            el.text = "1"
        else:
            el = OxmlElement("w:fldChar")
            el.set(qn("w:fldCharType"), kind)
        r.append(el)
        p._p.append(r)
    p._p.append(make_run(" 页", size=9))


def source_label(row):
    """如：上外期末17题 ★★★★。学校取前两个字，特殊简称在 config.json 的 school_short 里指定。"""
    if row.get("考试类型") == "预习变式":  # 自编的预习卷变式题，没有原卷出处
        return f"变式题 {'★' * stars_of(row)}"
    school = str(row.get("学校") or row.get("来源试卷") or "")
    exam = str(row.get("考试类型") or "")
    short = CONFIG.get("school_short", {}).get(school)
    if short is None and exam and school.startswith(exam):  # 如“期中重难点检测培优卷”：用全名，不再重复考试类型
        return f"{school}第{row.get('原题号')}题 {'★' * stars_of(row)}"
    if short is None:  # 默认取前两个字，保留“1卷”“A卷”这类区分同区不同卷的后缀
        m = re.search(r"([0-9A-Za-z一二三]+卷)$", school)
        short = school[:2] + (m.group(1) if m else "")
    return f"{short}{row.get('考试类型') or ''}{row.get('原题号')}题 {'★' * stars_of(row)}"


def collect_answers(rows, apath, base_dir):
    """答案以索引表为准；answers 文件里写了的题覆盖表里的（用于补缺或订正）。"""
    answers = {str(r["题目编号"]): {"answer": r.get("答案"), "hint": r.get("提示")} for r in rows if r.get("答案")}
    file_answers = {}
    if apath:
        if not os.path.isabs(apath):
            apath = os.path.join(base_dir, apath)
        with open(apath, encoding="utf-8") as f:
            file_answers = {k: v for k, v in json.load(f).items() if v.get("answer")}
        answers.update(file_answers)
    return answers, file_answers


def save_answers_to_index(rows, file_answers):
    """把 answers 文件里新补 / 订正的答案写回索引表，下次出卷直接用。"""
    import index
    by_id = {str(r["题目编号"]): r for r in rows}
    changes = {}
    for qid, a in file_answers.items():
        r = by_id.get(qid)
        if r is not None and (r.get("答案"), r.get("提示")) != (a.get("answer"), a.get("hint") or None):
            changes[qid] = {"答案": a["answer"], "提示": a.get("hint") or None}
    if not changes:
        return
    try:
        index.update_questions(changes, CONFIG.get("min_stars", 3))
        print(f"已把 {len(changes)} 题的答案写回索引表")
    except index.IndexLocked as e:
        print(f"   ! 答案没能写回索引表：{e}")


def group_sections(rows):
    sections = []
    for row in rows:
        t = row.get("题型")
        if not sections or sections[-1][0] != t:
            sections.append((t, []))
        sections[-1][1].append(row)
    return sections


def build(rows, title, subtitle, answers, spec_space, scores, out_path, convert_math=True, space_scale=1.0,
          quiet=False, points=None, keep=()):
    """points：{题目编号: 分值}。同一大题分值都相同时写在大题标题里，否则在每题题号后标“（n分）”。
    keep：整题不拆页的题目编号（如画图后接着测量的短题）。"""
    frags = {str(r["题目编号"]): bank_abs(r["片段文件"]) for r in rows}
    missing = [q for q, p in frags.items() if not os.path.exists(p)]
    if missing:
        raise SystemExit(f"片段文件不存在：{missing}")

    doc = new_doc_from(frags[str(rows[0]["题目编号"])])
    # 有的原卷开了“文档网格（对齐到行）”，1.5 倍行距的空行会被拉成两格高，留白和版面都失控；出卷统一不用网格
    for grid in doc.element.body.iter(qn("w:docGrid")):
        grid.attrib.pop(qn("w:type"), None)
    append_body(doc, make_para([make_run(title, bold=True, size=16, font_east="黑体")], align="center", after=120))
    if subtitle:
        append_body(doc, make_para([make_run(subtitle, size=10.5)], align="center", after=120))
    append_body(doc, make_para([make_run("姓名：____________　班级：____________　得分：________", size=10.5)],
                               align="center", after=200))

    no = 0
    numbered = []  # (题号, row)
    for si, (qtype, items) in enumerate(group_sections(rows)):
        name = CONFIG["section_titles"].get(qtype, qtype)
        info = f"（共 {len(items)} 题"
        sec_pts = [points.get(str(r["题目编号"])) for r in items] if points else []
        uniform = bool(sec_pts) and None not in sec_pts and len(set(sec_pts)) == 1
        if uniform and len(items) == 1:
            info += f"，共 {sec_pts[0]} 分"
        elif uniform:
            info += f"，每题 {sec_pts[0]} 分，共 {sum(sec_pts)} 分"
        elif sec_pts and None not in sec_pts:
            info += f"，共 {sum(sec_pts)} 分"
        elif scores.get(qtype):
            info += f"，每题 {scores[qtype]} 分"
        info += "）"
        append_body(doc, make_para([make_run(f"{CN[si]}、{name}{info}", bold=True, size=12, font_east="黑体")],
                                   before=200, after=100, keep_next=True))
        for row in items:
            no += 1
            p = points.get(str(row["题目编号"])) if points and not uniform else None
            add_question(doc, Document(frags[str(row["题目编号"])]), row, no, spec_space, space_scale,
                         suffix=f"（{p}分）" if p else "",
                         whole=str(row["题目编号"]) in keep)
            numbered.append((no, row))

    # 文末答案
    append_body(doc, make_para([make_run("参考答案与提示", bold=True, size=14, font_east="黑体")],
                               align="center", page_break_before=True, after=60))
    append_body(doc, make_para([make_run("（答案由 AI 生成，请核对后使用）", size=9, color="808080")],
                               align="center", after=120))
    lacking = []
    for n, row in numbered:
        a = answers.get(str(row["题目编号"]))
        p = make_para([make_run(f"{n}．", bold=True, size=10.5),
                       make_run(f"〔{source_label(row)}〕", size=9, color="808080")], line=300, after=40)
        if a and a.get("answer"):
            for el in rich_content(a["answer"]):
                p.append(el)
            if a.get("hint"):
                p.append(make_run("　", size=10.5))
                p.append(unbreakable("【提示】", size=10.5, color="595959"))
                for el in rich_content(a["hint"]):
                    p.append(el)
        else:
            lacking.append(str(row["题目编号"]))
            p.append(make_run("（暂无答案）", size=10.5, color="C00000"))
        append_body(doc, p)

    if convert_math:
        # MathType 对象 → Word 原生公式，转换失败的保留原对象
        from mathtype import convert_document
        ok, failed = convert_document(doc)
        prune_rels(doc)
        quiet or print(f"公式转换：{ok} 个转为可编辑公式" + (f"，{len(failed)} 个保留为 MathType：{failed}" if failed else ""))
    from mathtype import upright_units  # 原卷本来就是 Word 公式的，单位 cm 等也改正体
    for om in doc.element.body.iter(qn("m:oMath")):
        upright_units(om)
    fix_drawing_ids(doc)
    if CONFIG.get("page_numbers", True):
        add_page_numbers(doc)
    os.makedirs(os.path.dirname(out_path), exist_ok=True)
    doc.save(out_path)
    return numbered, lacking


def question_pages(pdf_path):
    """题目部分占几页（“参考答案与提示”另起一页，它前面的页数）。"""
    import pymupdf
    with pymupdf.open(pdf_path) as pdf:
        for i, page in enumerate(pdf):
            if page.search_for("参考答案与提示"):
                return i
        return len(pdf)


def build_fit(make, out, pages, max_pages, min_scale):
    """调整答题空白，让题目尽量排进 pages 页：空白从规则值缩到 min_scale 倍仍放不下，就放宽一页，最多 max_pages 页。
    make(scale, quiet) 生成 docx 并返回 build 的结果。返回 (结果, 题目页数, scale)。"""
    from render import WPS
    pdf = os.path.splitext(out)[0] + ".pdf"
    with WPS() as w:
        def try_scale(s):
            res = make(s, True)
            trim_spilled_space(out, w)
            w.to_pdf(out, pdf)
            return res, question_pages(pdf)

        def best_scale(p):
            """排进 p 页时空白能放到多大（二分）。"""
            res, n = try_scale(1.0)
            if n <= p:
                return res, n, 1.0
            lo, hi = min_scale, 1.0
            while hi - lo > 0.05:
                mid = (lo + hi) / 2
                if try_scale(mid)[1] <= p:
                    lo = mid
                else:
                    hi = mid
            res, n = try_scale(lo)
            return res, n, lo

        for p in range(pages, max_pages + 1):
            res, n = try_scale(min_scale)
            if n <= p:
                return best_scale(p)
        # 缩到下限也超过 max_pages：就按缩到下限时的页数出卷，在这个页数内把空白尽量放大
        print(f"   ! 空白缩到 {min_scale:.0%} 也排不进 {max_pages} 页，排成 {n} 页")
        return best_scale(n)


def summarize(rows):
    print(f"共 {len(rows)} 题；星级：" + "，".join(f"{s}★ {n}" for s, n in sorted(Counter(stars_of(r) for r in rows).items()))
          + "；题型：" + "，".join(f"{t} {n}" for t, n in Counter(r.get("题型") for r in rows).items()))
    print("章：" + "，".join(f"{c} {n}" for c, n in Counter(r.get("章") for r in rows).items()))


def main():
    utf8_stdout()
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("spec", nargs="?")
    ap.add_argument("--rule", action="append", default=[])
    ap.add_argument("--qtype", action="append", default=[])
    ap.add_argument("--method", action="append", default=[])
    ap.add_argument("--grade", default="")
    ap.add_argument("--match", choices=["any", "primary"])
    ap.add_argument("--title")
    ap.add_argument("--subtitle")
    ap.add_argument("--out")
    ap.add_argument("--answers")
    ap.add_argument("--dry-run", action="store_true")
    ap.add_argument("--no-pdf", action="store_true")
    ap.add_argument("--keep-mathtype", action="store_true", help="保留原 MathType 对象，不转成 Word 公式")
    ap.add_argument("--pages", type=int, help="题目部分尽量排进几页（自动缩放答题空白，放不下再加页）")
    ap.add_argument("--max-pages", type=int, help="配合 --pages：最多放宽到几页，默认 6")
    ap.add_argument("--total", type=int, help="总分，如 100：选择填空按每题固定分，其余分数按星级和小问数分给解答题")
    args = ap.parse_args()

    spec = {}
    base_dir = os.getcwd()
    if args.spec:
        with open(args.spec, encoding="utf-8") as f:
            spec = json.load(f)
        base_dir = os.path.dirname(os.path.abspath(args.spec))

    rules = [parse_rule(r, args.qtype, args.method, args.grade) for r in args.rule]
    for r in spec.get("rules", []):
        rules.append(parse_rule(r) if isinstance(r, str) else rule_from_dict(r))
    match = args.match or spec.get("match", "any")
    bank = load_bank()
    rows = select(rules, match, bank, exclude=spec.get("exclude", [])) if rules else []
    have = {str(r["题目编号"]) for r in rows}
    by_id = {str(r["题目编号"]): r for r in bank}
    if any(q not in by_id for q in spec.get("qids", [])):
        # spec 里点名的题，星级不够或标了重复也可以出卷（例如按讲义整理的专题卷），只要有片段
        import index
        for r in index.read_questions():
            q = str(r["题目编号"])
            if q in spec["qids"] and q not in by_id and r.get("片段文件") and os.path.exists(bank_abs(r["片段文件"])):
                by_id[q] = r
                print(f"   · {q}：{stars_of(r)}★" + (f"、重复于 {r['重复于']}" if r.get("重复于") else "")
                      + "，按 spec 指定出卷")
    for qid in spec.get("qids", []):
        if qid not in by_id:
            print(f"   ! 题库中没有 {qid}（或没有片段文件）")
        elif qid not in have:
            rows.append(by_id[qid])
            have.add(qid)
    if not rows:
        raise SystemExit("没有符合条件的题目")
    rows = paper_order(rows)
    if spec.get("keep_order"):  # 大题内按 spec 里 qids 的顺序（paper_order 已按题型分好大题，sorted 是稳定排序）
        pos = {q: i for i, q in enumerate(spec.get("qids", []))}
        sec = {t: i for i, t in enumerate(CONFIG["section_order"])}
        rows = sorted(rows, key=lambda r: (sec.get(r.get("题型"), 99), pos.get(str(r["题目编号"]), len(pos))))

    title = args.title or spec.get("title") or "提优练习卷"
    out = args.out or spec.get("output") or os.path.join(OUTPUT_DIR, f"{title}.docx")
    if not os.path.isabs(out):
        out = os.path.join(base_dir, out)
    print("条件：" + "  ∪  ".join(str(r) for r in rules) + (f"  + 指定 {len(spec.get('qids', []))} 题" if spec.get("qids") else ""))
    summarize(rows)

    if args.dry_run:
        template = {}
        for i, r in enumerate(rows, 1):
            qid = str(r["题目编号"])
            has = "" if r.get("答案") else "  [缺答案]"
            print(f"{i:>3}. {qid:<28} {'★' * stars_of(r):<5} {r.get('题型'):<3} {bank_abs(r['预览图'])}{has}")
            if not r.get("答案"):
                template[qid] = {"no": i, "answer": "", "hint": ""}
        if template:
            tpath = os.path.splitext(out)[0] + ".answers.json"
            os.makedirs(os.path.dirname(tpath), exist_ok=True)
            with open(tpath, "w", encoding="utf-8") as f:
                json.dump(template, f, ensure_ascii=False, indent=1)
            print(f"{len(template)} 题缺答案，请补到：{tpath}（出卷时加 --answers，补的答案会写回索引表）")
        else:
            print("所有题的答案都已在索引表中")
        return

    answers, file_answers = collect_answers(rows, args.answers or spec.get("answers"), base_dir)

    # 赋分：给了总分就自动分配（spec 的 points 可逐题覆盖），否则只按 scores 在大题标题写每题分值
    total = args.total or spec.get("total")
    points = {str(k): int(v) for k, v in spec.get("points", {}).items()}
    if total:
        fixed = {**CONFIG.get("default_scores", {}), **spec.get("scores", {})}
        auto = assign_points([r for r in rows if str(r["题目编号"]) not in points], int(total) - sum(points.values()),
                             fixed)
        points = {**auto, **points}
        print("赋分：" + "，".join(f"{t} {sum(points[str(r['题目编号'])] for r in g)} 分" for t, g in group_sections(rows))
              + f"，合计 {sum(points.values())} 分")

    def make(scale=1.0, quiet=False):
        return build(rows, title, args.subtitle or spec.get("subtitle", ""), answers,
                     spec.get("space", {}), spec.get("scores", {}), out,
                     convert_math=not args.keep_mathtype and CONFIG.get("convert_mathtype", True),
                     space_scale=scale, quiet=quiet, points=points, keep=set(spec.get("keep", [])))

    pages = args.pages or spec.get("pages")
    if pages:
        max_pages = args.max_pages or spec.get("max_pages") or max(int(pages), 6)
        min_scale = spec.get("min_space_scale") or CONFIG.get("answer_space_min_scale", 0.6)
        (numbered, lacking), n, scale = build_fit(make, out, int(pages), int(max_pages), min_scale)
        make(scale)  # 最终版再生成一次，打印公式转换结果
    else:
        numbered, lacking = make()
    if args.no_pdf:
        strip_space_marks(out)
    else:
        from render import WPS
        with WPS() as w:
            removed = trim_spilled_space(out, w)
            strip_space_marks(out)
            pdf = w.to_pdf(out, os.path.splitext(out)[0] + ".pdf")
        if pages:
            print(f"题目 {question_pages(pdf)} 页（目标 {pages} 页），答题空白按规则的 {scale:.0%}")
        if removed:
            print(f"跨到下一页顶部的答题空行已删掉 {removed} 行")
    print(f"已生成：{out}")
    save_answers_to_index(rows, file_answers)
    if lacking:
        print(f"   ! {len(lacking)} 题没有答案：{lacking}")
    if not args.no_pdf:
        print(f"PDF 预览：{pdf}")


if __name__ == "__main__":
    sys.exit(main())
