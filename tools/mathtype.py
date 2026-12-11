"""MathType 公式对象 → Word 原生公式（OMML），转换后在 Word / WPS 里可以直接编辑。

流程：OLE 二进制 → "Equation Native" 流 → MTEF v5 记录 → 语法树 → m:oMath。
参考：MathType SDK 的 MTEF v5 规范。只实现初中试卷用得到的模板，遇到不认识的模板就按顺序输出其中各槽的内容。
"""
import copy
import re
import struct

from lxml import etree

from cfb import CFB
from docx.oxml.ns import qn

M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
O = "urn:schemas-microsoft-com:office:office"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

# 记录类型
END, LINE, CHAR, TMPL, PILE, MATRIX, EMBELL, RULER, FONT_STYLE_DEF, SIZE, FULL, SUB, SUB2, SYM, SUBSYM, \
    COLOR, COLOR_DEF, FONT_DEF, EQN_PREFS, ENCODING_DEF = range(20)
OPT_NUDGE = 0x08
OPT_LINE_NULL, OPT_LP_RULER, OPT_LINE_LSPACE = 0x01, 0x02, 0x04
OPT_CHAR_EMBELL, OPT_CHAR_ENC_CHAR_8, OPT_CHAR_ENC_CHAR_16, OPT_CHAR_ENC_NO_MTCODE = 0x01, 0x04, 0x10, 0x20
OPT_COLOR_CMYK, OPT_COLOR_NAME = 0x01, 0x04

# 字体样式（typeface）：变量和小写希腊字母用斜体，其余正体
ITALIC_FACES = {3, 4}
TEXT_FACES = {1, 12}

# MathType 专用空格（私用区）
MT_SPACES = {0xEF00: "", 0xEF01: "", 0xEF02: " ", 0xEF03: " ", 0xEF04: " ",
             0xEF05: "  ", 0xEF06: " ", 0xEF07: "", 0xEF08: " "}
EMBELL_TEXT = {5: "′", 6: "″", 7: "‵", 18: "‴"}
EMBELL_ACC = {2: "˙", 3: "¨", 4: "⃛", 8: "~", 9: "^", 11: "→", 12: "←", 13: "↔", 14: "⇀", 15: "↼",
              16: "¯", 17: "¯", 19: "⌢", 20: "⌣"}

FENCES = {0: ("⟨", "⟩"), 1: ("(", ")"), 2: ("{", "}"), 3: ("[", "]"), 4: ("|", "|"), 5: ("‖", "‖"),
          6: ("⌊", "⌋"), 7: ("⌈", "⌉"), 8: ("⟦", "⟧"), 9: ("(", ")")}
ACCENTS = {31: "→", 32: "~", 33: "^", 34: "⌒"}


# 正负号前面是这些字符（或位于行首）时视为一元符号，用 m:box 包起来，避免 WPS 按二元运算符加间距
UNARY_AFTER = set("=<>≤≥≠≈+−-×÷·(（,，、:：;；[{")
SIGNS = set("−-+±")
FRAC_SCALE = 1.45  # 行内分数会被缩小排版，顶层分数的分子分母放大到接近 MathType 的显示效果


class MTEFError(Exception):
    pass


# ---------------------------------------------------------------- 解析 MTEF

class Reader:
    def __init__(self, data):
        self.d, self.i = data, 0

    def byte(self):
        if self.i >= len(self.d):
            raise MTEFError("数据提前结束")
        b = self.d[self.i]
        self.i += 1
        return b

    def u16(self):
        v, = struct.unpack_from("<H", self.d, self.i)
        self.i += 2
        return v

    def uint(self):
        b = self.byte()
        return self.u16() if b == 0xFF else b

    def cstr(self):
        j = self.d.index(b"\0", self.i)
        s = self.d[self.i:j]
        self.i = j + 1
        return s

    def nudge(self):
        dx, dy = self.byte(), self.byte()
        if dx == 128 and dy == 128:
            self.u16()
            self.u16()

    def dims(self):
        """跳过 nibble 编码的尺寸数组。"""
        count = self.byte()
        nib, hi = [], True
        cur = 0
        done = 0
        while done < count:
            if hi:
                cur = self.byte()
                n = cur >> 4
            else:
                n = cur & 0x0F
            hi = not hi
            nib.append(n)
            if n == 0x0F:
                done += 1


def parse_mtef(data):
    r = Reader(data)
    if r.byte() != 5:
        raise MTEFError("只支持 MTEF v5")
    r.byte(), r.byte(), r.byte(), r.byte()
    r.cstr()
    r.byte()
    body = []
    while r.i < len(r.d):
        tag = r.d[r.i]
        if tag == END:
            break
        node = read_record(r)
        if node is not None and node[0] in ("line", "pile"):
            body.append(node)
    lines = [n for n in body if n[0] == "line"]
    return lines[0] if len(lines) == 1 else ("line", [n for n in body])


def read_record(r):
    tag = r.byte()
    if tag >= 100:  # FUTURE：[长度 uint][数据]，例如 MathType 记录的 TeX 输入串
        n = r.uint()
        r.i += n
        return None
    if tag == LINE:
        opt = r.byte()
        if opt & OPT_NUDGE:
            r.nudge()
        if opt & OPT_LINE_LSPACE:
            r.u16()
        if opt & OPT_LP_RULER:
            read_ruler(r)
        if opt & OPT_LINE_NULL:
            return ("line", None)
        return ("line", read_list(r))
    if tag == CHAR:
        opt = r.byte()
        if opt & OPT_NUDGE:
            r.nudge()
        face = r.byte() - 128
        code = None
        if not opt & OPT_CHAR_ENC_NO_MTCODE:
            code = r.u16()
        if opt & OPT_CHAR_ENC_CHAR_8:
            pos = r.byte()
            code = code if code is not None else pos
        if opt & OPT_CHAR_ENC_CHAR_16:
            pos = r.u16()
            code = code if code is not None else pos
        embells = []
        if opt & OPT_CHAR_EMBELL:
            embells = [e[1] for e in read_list(r) if e and e[0] == "embell"]
        return ("char", face, code, embells)
    if tag == TMPL:
        opt = r.byte()
        if opt & OPT_NUDGE:
            r.nudge()
        sel = r.byte()
        var = r.byte()
        if var & 0x80:
            var = (var & 0x7F) | (r.byte() << 7)
        r.byte()  # 模板自身选项
        items = read_list(r)
        slots = [n for n in items if n[0] == "line"]
        chars = [n for n in items if n[0] == "char"]
        return ("tmpl", sel, var, slots, chars)
    if tag == PILE:
        opt = r.byte()
        if opt & OPT_NUDGE:
            r.nudge()
        r.byte(), r.byte()
        if opt & OPT_LP_RULER:
            read_ruler(r)
        return ("pile", [n for n in read_list(r) if n[0] == "line"])
    if tag == MATRIX:
        opt = r.byte()
        if opt & OPT_NUDGE:
            r.nudge()
        r.byte(), r.byte(), r.byte()
        rows, cols = r.byte(), r.byte()
        r.i += (2 * (rows + 1) + 7) // 8 + (2 * (cols + 1) + 7) // 8
        return ("matrix", rows, cols, [n for n in read_list(r) if n[0] == "line"])
    if tag == EMBELL:
        opt = r.byte()
        if opt & OPT_NUDGE:
            r.nudge()
        return ("embell", r.byte())
    if tag == RULER:
        read_ruler(r)
        return None
    if tag == FONT_STYLE_DEF:
        r.uint()
        r.byte()
        return None
    if tag == SIZE:
        b = r.byte()
        if b == 101:
            r.u16()
        elif b == 100:
            r.byte()
            r.u16()
        else:
            r.byte()
        return None
    if tag in (FULL, SUB, SUB2, SYM, SUBSYM):
        return None
    if tag == COLOR:
        r.uint()
        return None
    if tag == COLOR_DEF:
        opt = r.byte()
        r.i += 2 * (4 if opt & OPT_COLOR_CMYK else 3)
        if opt & OPT_COLOR_NAME:
            r.cstr()
        return None
    if tag == FONT_DEF:
        r.uint()
        r.cstr()
        return None
    if tag == EQN_PREFS:
        r.byte()
        r.dims()
        r.dims()
        n = r.byte()
        for _ in range(n):
            if r.byte():
                r.byte()
        return None
    if tag == ENCODING_DEF:
        r.cstr()
        return None
    raise MTEFError(f"未知记录类型 {tag}")


def read_ruler(r):
    """LINE / PILE 里内嵌的 ruler 没有记录标签：[制表位个数][每个：类型 1 字节 + 位置 2 字节]"""
    n = r.byte()
    r.i += 3 * n


def read_list(r):
    out = []
    while True:
        if r.d[r.i] == END:
            r.i += 1
            return out
        node = read_record(r)
        if node is not None:
            out.append(node)


# ---------------------------------------------------------------- 生成 OMML

def _m(tag, *children, **attrs):
    el = etree.Element(f"{{{M}}}{tag}")
    for k, v in attrs.items():
        el.set(f"{{{M}}}{k}", v)
    for c in children:
        if c is not None:
            el.append(c)
    return el


def _single_char(node):
    """slot 里只有一个字符时返回它的编码，否则 None。"""
    objs = node[1] if node and node[0] == "line" else None
    return objs[0][2] if objs and len(objs) == 1 and objs[0][0] == "char" else None


def _ctrl(tag, *children):
    """带 w:rPr 的属性元素（如 m:dPr），让括号等也使用 Cambria Math。"""
    return _m(tag, *children)


class Emitter:
    def __init__(self, size_half_pts=None):
        self.size = size_half_pts
        self.unknown = set()

    def run(self, text, plain):
        r = _m("r")
        if plain:
            rpr = _m("rPr")
            rpr.append(_m("sty", val="p"))
            r.append(rpr)
        wrpr = etree.SubElement(r, f"{{{W}}}rPr")
        fonts = etree.SubElement(wrpr, f"{{{W}}}rFonts")
        fonts.set(f"{{{W}}}ascii", "Cambria Math")
        fonts.set(f"{{{W}}}hAnsi", "Cambria Math")
        fonts.set(f"{{{W}}}eastAsia", "宋体")
        if self.size:
            for t in ("sz", "szCs"):
                etree.SubElement(wrpr, f"{{{W}}}{t}").set(f"{{{W}}}val", str(self.size))
        t = etree.SubElement(r, f"{{{M}}}t")
        t.text = text
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        return r

    def char_text(self, code):
        if code is None:
            return ""
        if code in MT_SPACES:
            return MT_SPACES[code]
        if 0xE000 <= code <= 0xF8FF or code == 0xFFFD:  # 私用区字符 / MathType 里就已无法识别的字符
            self.unknown.add(code)
        return chr(code)

    def line(self, node):
        """LINE → OMML 元素列表。"""
        if node is None or node[1] is None:
            return []
        out = []
        buf, buf_plain = "", None

        def flush():
            nonlocal buf
            if buf:
                out.append(("run", buf, buf_plain))
                buf = ""

        for obj in node[1]:
            kind = obj[0]
            if kind == "char":
                _, face, code, embells = obj
                text = self.char_text(code)
                plain = face not in ITALIC_FACES
                acc = [EMBELL_ACC[e] for e in embells if e in EMBELL_ACC]
                primes = "".join(EMBELL_TEXT.get(e, "") for e in embells)
                if acc or primes:
                    flush()
                    base = self.run(text, plain)
                    if acc:
                        base = _m("acc", _m("accPr", _m("chr", val=acc[0])), _m("e", base))
                    # 撇号按上标输出（同 Word 输入 A' 的效果）；直接跟在字母后面时 WPS 会把它画到后一个字上
                    out.append(_m("sSup", _m("e", base), _m("sup", self.run(primes, True))) if primes else base)
                    continue
                if buf and plain != buf_plain:
                    flush()
                buf += text
                buf_plain = plain
            elif kind == "tmpl":
                flush()
                self.template(obj, out)
            elif kind == "pile":
                flush()
                out.append(_m("eqArr", *[_m("e", *self.build(l)) for l in obj[1]]))
            elif kind == "matrix":
                flush()
                _, rows, cols, cells = obj
                mrows = []
                for i in range(rows):
                    mrows.append(_m("mr", *[_m("e", *self.build(c)) for c in cells[i * cols:(i + 1) * cols]]))
                out.append(_m("m", *mrows))
            elif kind == "line":
                flush()
                out.extend(self.line(obj))
        flush()
        return out

    def build(self, node):
        return finalize(self.line(node), self.run)

    def template(self, obj, out):
        _, sel, var, slots, chars = obj
        slot = lambda i: self.build(slots[i]) if i < len(slots) else []
        if sel in FENCES:
            left, right = FENCES[sel]
            has_l, has_r = bool(var & 1), bool(var & 2)
            if sel != 9 and not (has_l or has_r):
                has_l = has_r = True
            # 可伸缩括号是私用区字符（如 0xEC07），直接用模板默认的括号
            cs = [chr(c[2]) for c in chars if c[2] and not 0xE000 <= c[2] <= 0xF8FF]
            if sel == 9 and len(cs) >= 2:
                left, right = cs[0], cs[1]
            elif len(cs) == 2:
                left, right = cs
            elif len(cs) == 1:
                left, right = (cs[0], right) if has_l else (left, cs[0])
            pr = _m("dPr", _m("begChr", val=left if has_l else ""), _m("endChr", val=right if has_r else ""))
            out.append(_m("d", pr, _m("e", *slot(0))))
        elif sel == 10:  # 根号
            deg = slot(1)
            pr = _m("radPr", _m("degHide", val="1")) if not deg else None
            out.append(_m("rad", pr, _m("deg", *deg), _m("e", *slot(0))))
        elif sel == 11:  # 分数
            pr = _m("fPr", _m("type", val="lin")) if var & 0x2 else None
            out.append(_m("f", pr, _m("num", *slot(0)), _m("den", *slot(1))))
        elif sel in (27, 28, 29):  # 下标 / 上标 / 上下标，底数是前一个对象
            base = self._pop_base(out)
            sub = slot(0)
            sup = slot(1)
            if sel == 27 or (sel == 29 and not sup):
                out.append(_m("sSub", _m("e", *base), _m("sub", *sub)))
            elif sel == 28 or not sub:
                out.append(_m("sSup", _m("e", *base), _m("sup", *sup)))
            else:
                out.append(_m("sSubSup", _m("e", *base), _m("sub", *sub), _m("sup", *sup)))
        elif sel == 23:  # 极限模板：底数 + 下方 + 上方。有的卷子用它在字母上方放一个符号表示弧
            up = _single_char(slots[2]) if len(slots) > 2 else None
            if not slot(1) and up is not None and (up == 0xFFFD or 0xE000 <= up <= 0xF8FF or chr(up) in "⌒︵◠⁀"):
                out.append(_m("acc", _m("accPr", _m("chr", val="⌒")), _m("e", *slot(0))))
            else:
                body = slot(0)
                if slot(1):
                    body = [_m("limLow", _m("e", *body), _m("lim", *slot(1)))]
                if slot(2):
                    body = [_m("limUpp", _m("e", *body), _m("lim", *slot(2)))]
                out.extend(body)
        elif sel in (12, 13):  # 下划线 / 上划线
            out.append(_m("bar", _m("barPr", _m("pos", val="bot" if sel == 12 else "top")), _m("e", *slot(0))))
        elif sel in ACCENTS:
            out.append(_m("acc", _m("accPr", _m("chr", val=ACCENTS[sel])), _m("e", *slot(0))))
        elif sel in (24, 25):  # 水平大括号 / 中括号
            ch = "⏟" if var & 1 else "⏞"
            out.append(_m("groupChr", _m("groupChrPr", _m("chr", val=ch)), _m("e", *slot(0))))
        elif sel == 37:  # 方框
            out.append(_m("borderBox", _m("e", *slot(0))))
        else:
            for i in range(len(slots)):
                out.extend(slot(i))

    def _pop_base(self, out):
        if not out:
            return []
        last = out.pop()
        if isinstance(last, tuple):
            _, text, plain = last
            if len(text) > 1:
                out.append(("run", text[:-1], plain))
                text = text[-1]
            return [self.run(text, plain)]
        return [last]


def finalize(items, make_run):
    """[('run', 文本, 正体?) 或 OMML 元素] → OMML 元素列表，并把一元正负号放进 m:box。"""
    out = []
    prev = ""  # 前一个字符；行首为空串
    for idx, it in enumerate(items):
        if not isinstance(it, tuple):
            out.append(it)
            prev = "x"
            continue
        _, text, plain = it
        i, start = 0, 0
        while i < len(text):
            ch = text[i]
            before = text[i - 1] if i > 0 else prev
            if ch in SIGNS and (before == "" or before in UNARY_AFTER):
                j = i + 1
                while j < len(text) and (text[j].isalnum() or text[j] == "."):
                    j += 1
                if i > start:
                    out.append(make_run(text[start:i], plain))
                out.append(_m("box", _m("e", make_run(text[i:j], plain))))
                start = i = j
                continue
            i += 1
        if start < len(text):
            out.append(make_run(text[start:], plain))
        prev = text[-1] if text else prev
    return out


def enlarge_fractions(omath, base_half_pts, scale=FRAC_SCALE):
    """把顶层分数的分子分母字号放大。在指数、下标、根指数、另一个分数的分子分母里的不放大；
    在上标结构的底数（如 (3/5)² 的括号内）里的照常放大。"""
    nested = {f"{{{M}}}{t}" for t in ("num", "den", "sup", "sub", "deg")}
    size = str(round(base_half_pts * scale))
    for f in omath.iter(f"{{{M}}}f"):
        if any(a.tag in nested for a in f.iterancestors()):
            continue
        for wrpr in f.iter(f"{{{W}}}rPr"):
            for t in ("sz", "szCs"):
                el = wrpr.find(f"{{{W}}}{t}")
                if el is None:
                    el = etree.SubElement(wrpr, f"{{{W}}}{t}")
                el.set(f"{{{W}}}val", size)
    return omath


# 数字（或右括号）后面、或公式开头的长度单位 cm、dm、mm、km（后面不接字母）。单独的 m 太容易是字母（“n=7m”“3m=2n”），
# 只有整条公式就是“数字+m”（可带 ²³）时才当单位
UNIT_RE = re.compile(r"(?:(?<=[\d)）])\s?|^)((?:cm|dm|mm|km)(?![A-Za-z]))")
METER_RE = re.compile(r"[\d.]+\s?(m)[23²³]?")


def upright_units(omath, meter=False):
    """计量单位按规范用正体（MathType 里常被当成变量排成斜体）。"""
    runs = [r for r in omath.iter(f"{{{M}}}r")]
    texts = ["".join(t.text or "" for t in r.findall(f"{{{M}}}t")) for r in runs]
    flat = "".join(texts)
    marks = set()
    for mo in UNIT_RE.finditer(flat):
        marks.update(range(mo.start(1), mo.end(1)))
    mo = METER_RE.fullmatch(flat) if meter else None
    if mo:
        marks.update(range(mo.start(1), mo.end(1)))
    if not marks:
        return omath
    pos = 0
    for r, text in zip(runs, texts):
        flags = [pos + i in marks for i in range(len(text))]
        pos += len(text)
        if not any(flags) or len(r.findall(f"{{{M}}}t")) != 1:
            continue
        segs, i = [], 0
        while i < len(text):
            j = i
            while j < len(text) and flags[j] == flags[i]:
                j += 1
            segs.append((text[i:j], flags[i]))
            i = j
        parent, idx = r.getparent(), r.getparent().index(r)
        parent.remove(r)
        for k, (seg, up) in enumerate(segs):
            nr = copy.deepcopy(r)
            nr.find(f"{{{M}}}t").text = seg
            if up:
                rpr = nr.find(f"{{{M}}}rPr")
                if rpr is None:
                    rpr = _m("rPr")
                    nr.insert(0, rpr)
                for el in rpr.findall(f"{{{M}}}sty") + rpr.findall(f"{{{M}}}scr"):
                    rpr.remove(el)
                rpr.append(_m("sty", val="p"))
            parent.insert(idx + k, nr)
    return omath


def to_omath(mtef_tree, size=None):
    em = Emitter(size)
    omath = _m("oMath", *em.build(mtef_tree))
    enlarge_fractions(omath, size or 21)
    upright_units(omath, meter=True)
    return omath, em.unknown


def to_text(node):
    """调试用：线性文本。"""
    if node is None:
        return ""
    k = node[0]
    if k == "line":
        return "".join(to_text(x) for x in (node[1] or []))
    if k == "char":
        return chr(node[2]) if node[2] and node[2] not in MT_SPACES else " "
    if k == "pile":
        return "{" + " ; ".join(to_text(x) for x in node[1]) + "}"
    if k == "matrix":
        return "[" + " , ".join(to_text(x) for x in node[3]) + "]"
    if k == "tmpl":
        _, sel, var, slots, chars = node
        s = [to_text(x) for x in slots]
        if sel in FENCES:
            return "(" + s[0] + ")" if sel != 4 else "|" + s[0] + "|"
        if sel == 11:
            return f"[{s[0]}/{s[1]}]"
        if sel == 10:
            return f"√({s[0]})"
        if sel == 28:
            return "^(" + s[1] + ")"
        if sel == 27:
            return "_(" + s[0] + ")"
        if sel == 29:
            return f"_({s[0]})^({s[1]})"
        return f"T{sel}<" + "|".join(s) + ">"
    return ""


# ---------------------------------------------------------------- 文档级转换

def equation_native(ole_blob):
    data = CFB(ole_blob).stream("Equation Native")
    hdr, = struct.unpack_from("<H", data, 0)
    return data[hdr:]


def _run_size(run):
    rpr = run.find(qn("w:rPr")) if run is not None else None
    if rpr is not None:
        sz = rpr.find(qn("w:sz"))
        if sz is not None:
            return int(sz.get(qn("w:val")))
    return None


def convert_document(doc, default_size=21):
    """把文档正文里的 MathType 对象全部换成 OMML。返回 (成功数, 失败列表)。"""
    ok, failed = 0, []
    part = doc.part
    for obj in list(doc.element.body.iter(qn("w:object"))):
        ole = obj.find(f"{{{O}}}OLEObject")
        if ole is None or not (ole.get("ProgID") or "").startswith("Equation.DSMT"):
            continue
        rid = ole.get(f"{{{R}}}id")
        try:
            tree = parse_mtef(equation_native(part.related_parts[rid].blob))
            run = obj.getparent()
            omath, unknown = to_omath(tree, _run_size(run) or default_size)
            if unknown:
                failed.append(f"{rid}: 含未识别字符 {[hex(c) for c in unknown]}")
        except Exception as e:  # 转换失败就保留原 MathType 对象
            failed.append(f"{rid}: {e}")
            continue
        if run.tag == qn("w:r") and len([c for c in run if c.tag != qn("w:rPr")]) == 1:
            run.addprevious(omath)
            run.getparent().remove(run)
        else:
            obj.addprevious(omath)
            obj.getparent().remove(obj)
        ok += 1
    keep_inline_alignment(doc.element.body)
    return ok, failed


_JC = {"center": "center", "right": "right", "end": "right"}


def keep_inline_alignment(body):
    """段落里只有一个公式时，Word/WPS 会把它当显示公式居中；原卷的 MathType 对象是按段落对齐排的。
    把这种公式包进 m:oMathPara，对齐方式取段落自己的（默认左对齐）。"""
    for p in body.iter(qn("w:p")):
        kids = [c for c in p if c.tag not in (qn("w:pPr"), qn("w:bookmarkStart"), qn("w:bookmarkEnd"))
                and not (c.tag == qn("w:r") and not "".join(c.itertext()).strip()
                         and c.find(qn("w:drawing")) is None and c.find(qn("w:object")) is None)]
        if len(kids) != 1 or kids[0].tag != f"{{{M}}}oMath":
            continue
        jc = p.find(f"{qn('w:pPr')}/{qn('w:jc')}")
        val = _JC.get(jc.get(qn("w:val")) if jc is not None else "", "left")
        om = kids[0]
        para = _m("oMathPara", _m("oMathParaPr", _m("jc", val=val)))
        om.addprevious(para)
        para.append(om)
