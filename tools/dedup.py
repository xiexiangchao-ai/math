"""重复题检测。

指纹 = 题干文字 + MathType 公式解析出的线性文本（去掉题号、空白、下划线、标点差异），
用 difflib 计算相似度：≥ SURE 视为重复，SUSPECT~SURE 之间列为疑似，交给 Claude 看图确认。

用法：python dedup.py            扫描整个索引表，列出重复 / 疑似重复
      python dedup.py --mark     把确定重复的题写进索引表「重复于」列
"""
import difflib
import re
import sys

from docx import Document
from docx.oxml.ns import qn

SURE = 0.90
SUSPECT = 0.75
SHORT = 30          # 指纹太短时（如“解方程：……”）要求几乎完全相同
SHORT_SURE = 0.97

O = "urn:schemas-microsoft-com:office:office"
M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PUNCT = str.maketrans({"（": "(", "）": ")", "，": ",", "．": ".", "。": ".", "：": ":", "；": ";",
                       "－": "-", "−": "-", "＋": "+", "＝": "="})


def fingerprint(docx_path):
    from mathtype import equation_native, parse_mtef, to_text
    doc = Document(docx_path)
    rels = doc.part.related_parts
    parts = []
    skip = set()
    for node in doc.element.body.iter():
        if any(a in skip for a in node.iterancestors()):
            continue
        if node.tag == f"{{{M}}}oMath":
            parts.append(omml_text(node))
            skip.add(node)
        elif node.tag == qn("w:t"):
            parts.append(node.text or "")
        elif node.tag == qn("w:object"):
            ole = node.find(f"{{{O}}}OLEObject")
            try:
                parts.append(to_text(parse_mtef(equation_native(rels[ole.get(f"{{{R}}}id")].blob))))
            except Exception:
                parts.append("□")
    return normalize("".join(parts))


def omml_text(el):
    """Word 公式 → 与 mathtype.to_text 相同风格的线性文本，使两种来源的题可以互相比对。"""
    tag = el.tag.split("}")[1]
    kids = lambda name: [c for c in el if c.tag == f"{{{M}}}{name}"]
    inner = lambda name: "".join(omml_text(c) for c in kids(name)[0]) if kids(name) else ""
    if tag == "t":
        return el.text or ""
    if tag == "f":
        return f"[{inner('num')}/{inner('den')}]"
    if tag == "sSup":
        return inner("e") + f"^({inner('sup')})"
    if tag == "sSub":
        return inner("e") + f"_({inner('sub')})"
    if tag == "sSubSup":
        return inner("e") + f"_({inner('sub')})^({inner('sup')})"
    if tag == "rad":
        return f"√({inner('e')})"
    if tag == "d":
        beg = el.find(f"{{{M}}}dPr/{{{M}}}begChr")
        bar = beg is not None and beg.get(f"{{{M}}}val") in ("|", "‖")
        body = "".join(omml_text(c) for c in kids("e"))
        return f"|{body}|" if bar else f"({body})"
    if tag in ("rPr", "dPr", "fPr", "radPr", "accPr", "barPr", "boxPr", "groupChrPr", "deg"):
        return ""
    return "".join(omml_text(c) for c in el)


def normalize(text):
    text = re.sub(r"^\s*\d{1,3}\s*[.．、]", "", text)
    text = text.translate(PUNCT)
    return re.sub(r"[\s_　 、,.;:!?！？“”\"'‘’]", "", text)


def similarity(a, b):
    if not a or not b:
        return 0.0
    sm = difflib.SequenceMatcher(None, a, b, autojunk=False)
    if sm.real_quick_ratio() < SUSPECT or sm.quick_ratio() < SUSPECT:
        return 0.0
    return sm.ratio()


def is_sure(a, b, ratio):
    return ratio >= (SHORT_SURE if min(len(a), len(b)) < SHORT else SURE)


def find_duplicates(items, existing=()):
    """items / existing：[(题目编号, 指纹)]。existing 视为更早入库的题。

    返回 [(题目编号, 重复于, 相似度, 是否确定)]，每道新题只报告最相似的一道。
    """
    out = []
    pool = list(existing)
    for qid, fp in items:
        best = None
        for oid, ofp in pool:
            r = similarity(fp, ofp)
            if r >= SUSPECT and (best is None or r > best[1]):
                best = (oid, r, is_sure(fp, ofp, r))
        if best:
            out.append((qid, best[0], round(best[1], 3), best[2]))
        pool.append((qid, fp))
    return out


def main():
    import os
    import index
    from common import CONFIG, bank_abs, utf8_stdout
    utf8_stdout()
    rows = [r for r in index.read_questions() if r.get("片段文件") and os.path.exists(bank_abs(r["片段文件"]))]
    rows.sort(key=lambda r: (str(r.get("入库日期") or ""), str(r["题目编号"])))
    items = [(str(r["题目编号"]), fingerprint(bank_abs(r["片段文件"]))) for r in rows]
    marked = {str(r["题目编号"]) for r in rows if r.get("重复于")}
    found = find_duplicates(items)
    if not found:
        print(f"检查了 {len(items)} 题，没有发现重复")
        return
    for qid, dup, ratio, sure in found:
        flag = "重复" if sure else "疑似"
        print(f"  [{flag}] {qid}  ≈ {dup}  相似度 {ratio}" + ("（已标记）" if qid in marked else ""))
    if "--mark" in sys.argv:
        changes = {qid: {"重复于": dup} for qid, dup, _, sure in found if sure and qid not in marked}
        if changes:
            report, _ = index.update_questions(changes, CONFIG.get("min_stars", 3))
            print(f"已标记 {len(changes)} 题")


if __name__ == "__main__":
    main()
