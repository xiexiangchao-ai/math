"""docx 片段的抽取、复制、合并。

核心是 copy_elements：把一个文档里的若干 body 元素（段落、表格）复制到另一个文档，
同时克隆它们引用的图片 / MathType OLE 对象等部件并重写 rId，保证复制后公式仍可编辑。
"""
import copy
import re

from docx import Document
from docx.opc.packuri import PackURI
from docx.opc.part import Part
from docx.oxml.ns import qn

NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_M = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"
NS_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

# 这些关系类型的部件属于正文内容，清空正文后如果不再被引用就删掉
CONTENT_RELTYPE_SUFFIXES = ("/image", "/oleObject", "/hyperlink", "/package", "/chart", "/diagramData")


# ---------------------------------------------------------------- 基础工具

def body_of(doc):
    return doc.element.body


def body_children(doc):
    """正文里除 sectPr 以外的子元素。"""
    return [el for el in body_of(doc).iterchildren() if el.tag != qn("w:sectPr")]


def append_body(doc, el):
    """把元素追加到正文末尾（sectPr 之前）。"""
    body = body_of(doc)
    sect = body.find(qn("w:sectPr"))
    if sect is not None:
        sect.addprevious(el)
    else:
        body.append(el)
    return el


def el_text(el, eq="[公式]", img="[图]"):
    """元素的纯文本，公式和图片用占位符代替。"""
    out = []
    for node in el.iter():
        tag = node.tag
        if tag == qn("w:t"):
            out.append(node.text or "")
        elif tag == qn("w:tab"):
            out.append(" ")
        elif tag == qn("w:object") and eq:
            out.append(eq)
        elif tag == qn("w:drawing") and img:
            out.append(img)
        elif tag == qn("w:p") and node is not el and out:
            out.append("\n")
    return "".join(out)


def is_empty(el):
    """段落没有文字、公式（MathType 或 Word 原生公式）、图片。"""
    if el.tag != qn("w:p"):
        return False
    if el.find(".//" + qn("w:object")) is not None or el.find(".//" + qn("w:drawing")) is not None \
            or el.find(".//" + qn("w:pict")) is not None or el.find(".//" + _M + "oMath") is not None:
        return False
    return not el_text(el, eq="", img="").strip()


# ---------------------------------------------------------------- 新建 / 清理文档

def new_doc_from(template_path, strip_headers=True):
    """以某个 docx 为模板新建文档：保留页面设置与样式，清空正文并删掉不再引用的部件。"""
    doc = Document(template_path)
    body = body_of(doc)
    for el in list(body.iterchildren()):
        if el.tag != qn("w:sectPr"):
            body.remove(el)
    if strip_headers:
        sect = body.find(qn("w:sectPr"))
        if sect is not None:
            for ref in sect.findall(qn("w:headerReference")) + sect.findall(qn("w:footerReference")):
                sect.remove(ref)
    prune_rels(doc)
    return doc


def prune_rels(doc):
    """删掉正文里没有引用的内容类关系（图片、OLE 等），避免片段文件携带整卷的媒体。"""
    part = doc.part
    xml = part.element.xml
    for rId, rel in list(part.rels.items()):
        if rel.reltype.endswith(CONTENT_RELTYPE_SUFFIXES) and f'"{rId}"' not in xml:
            part.rels.pop(rId)


def fix_drawing_ids(doc):
    """合并后重新给 wp:docPr / pic:cNvPr 编号，避免重复 id 导致 Word 报错。"""
    n = 1
    for node in body_of(doc).iter():
        if node.tag in (qn("wp:docPr"), qn("pic:cNvPr")):
            node.set("id", str(n))
            n += 1


# ---------------------------------------------------------------- 自动编号转文字

def _num_label(fmt, n):
    if fmt in ("upperLetter", "lowerLetter"):
        t = ""
        while n > 0:
            n, r = divmod(n - 1, 26)
            t = chr(65 + r) + t
        return t if fmt == "upperLetter" else t.lower()
    if fmt in ("upperRoman", "lowerRoman"):
        vals = [(1000, "M"), (900, "CM"), (500, "D"), (400, "CD"), (100, "C"), (90, "XC"), (50, "L"), (40, "XL"),
                (10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I")]
        t = ""
        for v, sym in vals:
            while n >= v:
                t, n = t + sym, n - v
        return t if fmt == "upperRoman" else t.lower()
    if fmt in ("chineseCounting", "chineseCountingThousand", "ideographTraditional") and 0 < n <= 10:
        return "一二三四五六七八九十"[n - 1]
    if fmt == "decimalEnclosedCircle" and 0 < n <= 20:
        return chr(0x2460 + n - 1)
    if fmt in ("decimal", "decimalZero"):
        return str(n)
    return None


def numbering_to_text(doc):
    """把正文里的自动编号（如选项“A.”、小问“（1）”）换成普通文字，去掉编号属性。
    出卷时题目片段拼进新文档，自动编号的定义常常丢失或接着别的列表往下数，显示不出来或数错；
    转成文字后在哪里都一样。认不出的编号格式保持原样。返回转换的段落数。"""
    try:
        np = doc.part.numbering_part.element
    except Exception:
        return 0
    nums = {n.get(qn("w:numId")): n for n in np.findall(qn("w:num"))}
    abstracts = {a.get(qn("w:abstractNumId")): a for a in np.findall(qn("w:abstractNum"))}
    counters, done = {}, 0
    for p in body_of(doc).iter(qn("w:p")):
        ppr = p.find(qn("w:pPr"))
        numpr = ppr.find(qn("w:numPr")) if ppr is not None else None
        nid = numpr.find(qn("w:numId")) if numpr is not None else None
        if nid is None or nid.get(qn("w:val")) in ("0", None) or nid.get(qn("w:val")) not in nums:
            continue
        num = nums[nid.get(qn("w:val"))]
        il = numpr.find(qn("w:ilvl"))
        ilvl = il.get(qn("w:val")) if il is not None else "0"
        aid = num.find(qn("w:abstractNumId"))
        ab = abstracts.get(aid.get(qn("w:val")) if aid is not None else None)
        lvl = next((l for l in ab.findall(qn("w:lvl")) if l.get(qn("w:ilvl")) == ilvl), None) if ab is not None else None
        if lvl is None:
            continue
        fmt = lvl.find(qn("w:numFmt"))
        text = lvl.find(qn("w:lvlText"))
        start = lvl.find(qn("w:start"))
        key = (nid.get(qn("w:val")), ilvl)
        counters[key] = counters.get(key, int(start.get(qn("w:val")) if start is not None else 1) - 1) + 1
        label = _num_label(fmt.get(qn("w:val")) if fmt is not None else "decimal", counters[key])
        if label is None or text is None:
            continue
        label = text.get(qn("w:val")).replace("%" + str(int(ilvl) + 1), label)
        suff = lvl.find(qn("w:suff"))
        label += "" if suff is not None and suff.get(qn("w:val")) == "nothing" else " "
        first = p.find(qn("w:r"))
        r = copy.deepcopy(first) if first is not None else p.makeelement(qn("w:r"), {})
        for child in list(r):
            if child.tag != qn("w:rPr"):
                r.remove(child)
        t = r.makeelement(qn("w:t"), {"{http://www.w3.org/XML/1998/namespace}space": "preserve"})
        t.text = label
        r.append(t)
        if first is not None:
            first.addprevious(r)
        else:
            p.append(r)
        ppr.remove(numpr)
        for ind in ppr.findall(qn("w:ind")):  # 编号的悬挂缩进不再需要
            for k in ("hanging", "hangingChars"):
                ind.attrib.pop(qn("w:" + k), None)
        done += 1
    return done


# ---------------------------------------------------------------- 跨文档复制

class Copier:
    """把 src 文档的元素复制进 dst 文档，同一个源部件只克隆一次。"""

    def __init__(self, src_doc, dst_doc):
        self.src, self.dst = src_doc, dst_doc
        self.part_map = {}
        self.num_map = {}

    def copy(self, elements):
        return [append_body(self.dst, self.clone(el)) for el in elements]

    def clone(self, el):
        new = copy.deepcopy(el)
        if self.src is self.dst:
            return new
        for node in new.iter():
            for key in list(node.attrib):
                if key.startswith("{%s}" % NS_R):
                    node.set(key, self._map_rel(node.get(key)))
            if node.tag == qn("w:numId"):
                node.set(qn("w:val"), self._map_num(node.get(qn("w:val"))))
            elif node.tag == qn("w:tblStyle"):
                self._ensure_style(node.get(qn("w:val")))
        return new

    def _ensure_style(self, style_id):
        """表格样式（如“网格型”提供的边框）在目标文档里没有时，连同 basedOn 链一起从源文档复制过去。"""
        dst = self.dst.styles.element
        while style_id and not any(s.get(qn("w:styleId")) == style_id for s in dst.findall(qn("w:style"))):
            src = next((s for s in self.src.styles.element.findall(qn("w:style"))
                        if s.get(qn("w:styleId")) == style_id), None)
            if src is None:
                return
            dst.append(copy.deepcopy(src))
            based = src.find(qn("w:basedOn"))
            style_id = based.get(qn("w:val")) if based is not None else None

    def _map_rel(self, rId):
        src_part, dst_part = self.src.part, self.dst.part
        rel = src_part.rels.get(rId)
        if rel is None:
            return rId
        if rel.is_external:
            return dst_part.relate_to(rel.target_ref, rel.reltype, is_external=True)
        target = rel.target_part
        key = str(target.partname)
        if key not in self.part_map:
            tmpl = _partname_template(key)
            name = self.dst.part.package.next_partname(tmpl)
            clone = Part(PackURI(name), target.content_type, target.blob, self.dst.part.package)
            self.part_map[key] = clone
        return dst_part.relate_to(self.part_map[key], rel.reltype)

    def _map_num(self, num_id):
        """把源文档的列表编号定义复制到目标文档。"""
        if num_id in ("0", None):
            return num_id
        if num_id in self.num_map:
            return self.num_map[num_id]
        try:
            src_np = self.src.part.numbering_part.element
            dst_np = self.dst.part.numbering_part.element
        except Exception:
            return num_id
        src_num = next((n for n in src_np.findall(qn("w:num")) if n.get(qn("w:numId")) == num_id), None)
        if src_num is None:
            return num_id
        abs_id = src_num.find(qn("w:abstractNumId")).get(qn("w:val"))
        src_abs = next((a for a in src_np.findall(qn("w:abstractNum"))
                        if a.get(qn("w:abstractNumId")) == abs_id), None)
        new_abs_id = str(max([int(a.get(qn("w:abstractNumId"))) for a in dst_np.findall(qn("w:abstractNum"))] + [0]) + 1)
        new_num_id = str(max([int(n.get(qn("w:numId"))) for n in dst_np.findall(qn("w:num"))] + [0]) + 1)
        if src_abs is not None:
            a = copy.deepcopy(src_abs)
            a.set(qn("w:abstractNumId"), new_abs_id)
            first_num = dst_np.find(qn("w:num"))
            if first_num is not None:
                first_num.addprevious(a)
            else:
                dst_np.append(a)
        n = copy.deepcopy(src_num)
        n.set(qn("w:numId"), new_num_id)
        n.find(qn("w:abstractNumId")).set(qn("w:val"), new_abs_id)
        dst_np.append(n)
        self.num_map[num_id] = new_num_id
        return new_num_id


def _partname_template(partname):
    """/word/media/image45.wmf -> /word/media/image%d.wmf"""
    m = re.match(r"^(.*?)(\d*)(\.[^./]+)$", partname)
    if not m:
        return partname + "%d"
    return f"{m.group(1)}%d{m.group(3)}"


def extract_fragment(src_path, src_doc, elements, out_path):
    """把 elements（来自 src_doc）存成一个独立的 docx 片段。"""
    frag = new_doc_from(src_path)
    Copier(src_doc, frag).copy(elements)
    fix_drawing_ids(frag)
    frag.save(out_path)


# ---------------------------------------------------------------- 题号处理

NUM_RE = re.compile(r"^(\s*)(\d{1,3})(\s*[.．、])")


def _t_nodes(p):
    return [t for t in p.iter(qn("w:t"))]


def renumber(p, new_no, suffix=""):
    """把段落开头的题号改为 new_no（题号可能跨多个 run），suffix（如“（10分）”）接在“．”后面。成功返回 True。"""
    nodes = _t_nodes(p)
    text = "".join(t.text or "" for t in nodes)
    m = NUM_RE.match(text)
    if not m:
        return False
    s, e = m.span(2)
    end = m.end(3)
    pos = 0
    placed = False
    for t in nodes:
        txt = t.text or ""
        a, b = pos, pos + len(txt)
        pos = b
        new = txt
        shift = 0
        if not (b <= s or a >= e):
            lo, hi = max(s, a) - a, min(e, b) - a
            repl = "" if placed else str(new_no)
            placed = True
            new = txt[:lo] + repl + txt[hi:]
            shift = len(repl) - (hi - lo)
        if suffix and a < end <= b:
            k = end - a + shift
            new = new[:k] + suffix + new[k:]
        if new != txt:
            t.text = new
            t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        if a < end:
            # 题号部分的文字有时带“位置下移”（原卷为对齐公式而设），加上分值后会把后半截挤到下一行
            rpr = t.getparent().find(qn("w:rPr"))
            if rpr is not None:
                for shift_el in rpr.findall(qn("w:position")):
                    rpr.remove(shift_el)
    return True


# ---------------------------------------------------------------- 构造段落

def make_run(text, bold=False, size=None, font_east="宋体", font_ascii="Times New Roman", color=None):
    from docx.oxml import OxmlElement
    r = OxmlElement("w:r")
    rpr = OxmlElement("w:rPr")
    fonts = OxmlElement("w:rFonts")
    fonts.set(qn("w:ascii"), font_ascii)
    fonts.set(qn("w:hAnsi"), font_ascii)
    fonts.set(qn("w:eastAsia"), font_east)
    fonts.set(qn("w:cs"), font_ascii)
    rpr.append(fonts)
    if bold:
        rpr.append(OxmlElement("w:b"))
    if color:
        c = OxmlElement("w:color")
        c.set(qn("w:val"), color)
        rpr.append(c)
    if size:
        for tag in ("w:sz", "w:szCs"):
            s = OxmlElement(tag)
            s.set(qn("w:val"), str(int(size * 2)))
            rpr.append(s)
    r.append(rpr)
    t = OxmlElement("w:t")
    t.text = text
    t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    r.append(t)
    return r


def make_para(runs=(), align=None, line=360, before=0, after=0, page_break_before=False, keep_next=False, exact=False):
    """runs 可以是字符串或 w:r 元素。line 为行距（240=单倍）；exact 为真时 line 是固定行高（缇）。
    keep_next：与下一段同页（用于标题）。"""
    from docx.oxml import OxmlElement
    p = OxmlElement("w:p")
    ppr = OxmlElement("w:pPr")
    if keep_next:
        ppr.append(OxmlElement("w:keepNext"))
    if page_break_before:
        ppr.append(OxmlElement("w:pageBreakBefore"))
    sp = OxmlElement("w:spacing")
    sp.set(qn("w:before"), str(before))
    sp.set(qn("w:after"), str(after))
    sp.set(qn("w:line"), str(line))
    sp.set(qn("w:lineRule"), "exact" if exact else "auto")
    ppr.append(sp)
    if align:
        jc = OxmlElement("w:jc")
        jc.set(qn("w:val"), align)
        ppr.append(jc)
    p.append(ppr)
    for r in runs:
        p.append(make_run(r) if isinstance(r, str) else r)
    return p


def set_page_break_before(p):
    from docx.oxml import OxmlElement
    if p.tag != qn("w:p"):
        return False
    ppr = p.find(qn("w:pPr"))
    if ppr is None:
        ppr = OxmlElement("w:pPr")
        p.insert(0, ppr)
    if ppr.find(qn("w:pageBreakBefore")) is None:
        # schema 顺序：pStyle, keepNext, keepLines 之后才是 pageBreakBefore
        idx = 0
        for i, child in enumerate(ppr):
            if child.tag in (qn("w:pStyle"), qn("w:keepNext"), qn("w:keepLines")):
                idx = i + 1
        ppr.insert(idx, OxmlElement("w:pageBreakBefore"))
    return True


# ---------------------------------------------------------------- 出卷排版：分页控制、表格压缩

# w:pPr、w:trPr 子元素的 schema 顺序，插入新属性时按此定位
_PPR_ORDER = ["pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl", "numPr",
              "suppressLineNumbers", "pBdr", "shd", "tabs", "suppressAutoHyphens", "kinsoku", "wordWrap",
              "overflowPunct", "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd",
              "snapToGrid", "spacing", "ind", "contextualSpacing", "mirrorIndents", "suppressOverlap", "jc",
              "textDirection", "textAlignment", "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr",
              "sectPr", "pPrChange"]
_TRPR_ORDER = ["cnfStyle", "divId", "gridBefore", "gridAfter", "wBefore", "wAfter", "cantSplit", "trHeight",
               "tblHeader", "tblCellSpacing", "jc", "hidden", "ins", "del", "trPrChange"]


def _ordered_child(parent, name, order):
    """取 parent 下的 w:name；没有就按 schema 顺序插入一个新的。"""
    from docx.oxml import OxmlElement
    el = parent.find(qn("w:" + name))
    if el is not None:
        return el
    el = OxmlElement("w:" + name)
    later = {qn("w:" + n) for n in order[order.index(name) + 1:]}
    for i, child in enumerate(parent):
        if child.tag in later:
            parent.insert(i, el)
            return el
    parent.append(el)
    return el


def _ppr(p):
    from docx.oxml import OxmlElement
    ppr = p.find(qn("w:pPr"))
    if ppr is None:
        ppr = OxmlElement("w:pPr")
        p.insert(0, ppr)
    return ppr


def paragraphs_of(el):
    """段落本身，或表格里的所有段落。"""
    return [el] if el.tag == qn("w:p") else list(el.iter(qn("w:p")))


def set_keep_next(el):
    """与下段同页。原卷里常见 <w:keepNext w:val="0"/>，要改成开启。"""
    for p in paragraphs_of(el):
        _ordered_child(_ppr(p), "keepNext", _PPR_ORDER).attrib.pop(qn("w:val"), None)


def keep_together(elements):
    """一组元素尽量排在同一页：除最后一个外都与下段同页，段落本身也不在段中分页。"""
    for el in elements[:-1]:
        set_keep_next(el)
    for el in elements:
        if el.tag == qn("w:p"):
            _ordered_child(_ppr(el), "keepLines", _PPR_ORDER).attrib.pop(qn("w:val"), None)


def estimate_height_cm(elements, chars_per_line=40, line_cm=0.75):
    """粗估一道题排进试卷后有多高（厘米）：文字按每行约 40 字（公式记 2 字）、行高 0.75 cm，
    嵌入的插图加图高，浮动图与旁边的文字取高的那个，表格每行 0.7 cm。用来决定解答题要不要整题不拆页。"""
    h = 0.0
    for el in elements:
        if el.tag == qn("w:tbl"):
            h += 0.7 * len(list(el.iter(qn("w:tr"))))
            continue
        n = len(el_text(el, eq="xx", img="").strip())
        text_h = -(-n // chars_per_line) * line_cm
        inline = sum(int(e.get("cy", 0)) for b in el.iter(_WP + "inline") for e in b.findall(_WP + "extent")) / 360000
        anchor = sum(int(e.get("cy", 0)) for b in el.iter(_WP + "anchor") for e in b.findall(_WP + "extent")) / 360000
        h += max(text_h, anchor) + (inline + 0.2 if inline else 0)
    return h


def _is_figure(el):
    """插图段落：有图片（不算公式对象），文字最多是“图1 图2”这类图注。"""
    if el.tag != qn("w:p"):
        return False
    if el.find(".//" + qn("w:drawing")) is None and el.find(".//" + qn("w:pict")) is None:
        return False
    return len(el_text(el, eq="x", img="").strip()) <= 12


def _is_heading(el):
    """不成句的短标题，如“表2”“（2）费用项目2：游船票，总人数 41人”：一行以内且不以句末标点结尾。"""
    text = el_text(el, eq="x", img="").strip()
    return el.tag == qn("w:p") and 0 < len(text) <= 25 and not text.endswith(tuple("．。.？?；;！!"))


def keep_leadins(elements):
    """解答题不整题绑定（题干可以跨页），只避免孤零零的一两行留在页底：
    题目首段、紧挨图表的那一段（如“如图，已知∠AOB.”）、冒号结尾的导语、不成句的短标题与下段同页；
    插图与下段（图注或第一个小问）同页。
    只绑相邻两段，不把一串短段落连成一整块（否则长题会整题挪到下一页，留下大片空白）。"""
    for i, el in enumerate(elements[:-1]):
        nxt = elements[i + 1]
        if i == 0 or nxt.tag == qn("w:tbl") or _is_figure(nxt) or _is_figure(el) or _is_heading(el) \
                or el_text(el, eq="x", img="").rstrip().endswith(("：", ":")):
            set_keep_next(el)
            # 两行以内的题目首段段中也不分页，否则仍会一行留在页底、一行到下页（后面紧跟表格的除外：WPS 会把它连同整张表挪到下一页）
            if i == 0 and nxt.tag != qn("w:tbl") and el.tag == qn("w:p") and len(el_text(el, eq="xx", img="").strip()) <= 90:
                _ordered_child(_ppr(el), "keepLines", _PPR_ORDER).attrib.pop(qn("w:val"), None)
    # 题目最后一段是一行以内的短段（如“【说明：……】”）时与前一段同页，不单独甩到下一页顶部
    if len(elements) >= 2 and elements[-1].tag == qn("w:p") and len(el_text(elements[-1], eq="xx", img="").strip()) <= 60:
        set_keep_next(elements[-2])


def tidy_table(tbl):
    """压缩表格：去掉固定行高、单元格段落单倍行距无段前段后；行不拆开，整张表不跨页。"""
    rows = list(tbl.iter(qn("w:tr")))
    for tr in rows:
        trpr = tr.find(qn("w:trPr"))
        if trpr is None:
            from docx.oxml import OxmlElement
            trpr = OxmlElement("w:trPr")
            tr.insert(1 if len(tr) and tr[0].tag == qn("w:tblPrEx") else 0, trpr)
        for h in trpr.findall(qn("w:trHeight")):
            trpr.remove(h)
        _ordered_child(trpr, "cantSplit", _TRPR_ORDER).attrib.pop(qn("w:val"), None)
    for p in tbl.iter(qn("w:p")):
        sp = _ordered_child(_ppr(p), "spacing", _PPR_ORDER)
        sp.attrib.clear()
        for k, v in (("before", "0"), ("after", "0"), ("line", "240"), ("lineRule", "auto")):
            sp.set(qn("w:" + k), v)
    for tr in rows[:-1]:
        set_keep_next(tr)


_WP = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}"
_A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"


def limit_image_height(el, max_cm):
    """插图高于 max_cm 厘米时等比缩小（嵌入式和浮动图片都处理）。"""
    max_emu = int(max_cm * 360000)
    for box in list(el.iter(_WP + "inline")) + list(el.iter(_WP + "anchor")):
        ext = box.find(_WP + "extent")
        if ext is None or int(ext.get("cy", 0)) <= max_emu:
            continue
        k = max_emu / int(ext.get("cy"))
        for e in [ext] + list(box.iter(_A + "ext")):
            if e.get("cx") and e.get("cy"):
                e.set("cx", str(int(int(e.get("cx")) * k)))
                e.set("cy", str(int(int(e.get("cy")) * k)))


def tidy_question(elements, max_image_cm=None):
    """出卷时整理一道题：去掉题内空段（原卷留的答题空白，出卷时统一重新留），压缩表格，过大的插图缩小，
    表格和插图下面的文字空开一点。
    返回保留的元素。"""
    keep = []
    for i, el in enumerate(elements):
        if i > 0 and is_empty(el):
            el.getparent().remove(el)
            continue
        if el.tag == qn("w:tbl"):
            tidy_table(el)
        if max_image_cm:
            limit_image_height(el, max_image_cm)
        keep.append(el)
    for prev, p in zip(keep, keep[1:]):  # 表格下面紧接的文字空开 5 磅、插图下面空开 8 磅，不贴着表格底线或图
        gap = 100 if prev.tag == qn("w:tbl") else 160 if _is_figure(prev) else 0
        if gap and p.tag == qn("w:p") and not _is_figure(p):
            sp = _ordered_child(_ppr(p), "spacing", _PPR_ORDER)
            if int(sp.get(qn("w:before")) or 0) < gap:
                sp.set(qn("w:before"), str(gap))
                sp.attrib.pop(qn("w:beforeLines"), None)
                sp.attrib.pop(qn("w:beforeAutospacing"), None)
    return keep
