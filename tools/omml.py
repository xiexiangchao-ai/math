"""把含 $...$ 的答案文字转成 Word 段落内容：普通文字 → w:r，公式 → m:oMath（Word/WPS 原生可编辑公式）。

只支持初中答案里常用的 LaTeX 子集：
  \\frac \\dfrac \\tfrac  ^ _  \\sqrt[n]{}  \\text{}  \\left \\right  \\begin{cases}  \\overset{\\frown}{AB}
  以及常见符号（\\angle \\circ \\times \\le \\mid \\sim ...）。
"""
import re

from lxml import etree

from docxfrag import make_run
from mathtype import enlarge_fractions, finalize, upright_units

M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

SYMBOLS = {
    "angle": "∠", "circ": "°", "degree": "°", "times": "×", "div": "÷", "pm": "±", "mp": "∓", "cdot": "·",
    "le": "≤", "leq": "≤", "ge": "≥", "geq": "≥", "ne": "≠", "neq": "≠", "approx": "≈", "equiv": "≡",
    "lt": "<", "gt": ">", "pi": "π", "alpha": "α", "beta": "β", "gamma": "γ", "theta": "θ", "triangle": "△",
    "because": "∵", "therefore": "∴", "perp": "⊥", "parallel": "∥", "infty": "∞", "prime": "′",
    "cdots": "⋯", "ldots": "…", "dots": "…", "in": "∈", "notin": "∉", "cup": "∪", "cap": "∩",
    "Rightarrow": "⇒", "rightarrow": "→", "to": "→", "Leftrightarrow": "⇔", "neg": "¬", "%": "%",
    "{": "{", "}": "}", "|": "‖", "quad": " ", "qquad": "  ", ",": " ", ";": " ",
    " ": " ", "!": "", "displaystyle": "", "left": "", "right": "", "big": "", "Big": "",
    "lbrace": "{", "rbrace": "}", "langle": "⟨", "rangle": "⟩", "odot": "⊙", "square": "□",
    "mid": "∣", "nmid": "∤", "sim": "～", "leqslant": "≤", "geqslant": "≥", "vert": "|", "colon": ":",
    "subset": "⊂", "frown": "⌒", "&": "", "emptyset": "∅", "varnothing": "∅", "Leftarrow": "⇐", "leftarrow": "←",
}
FRACS = {"frac", "dfrac", "tfrac"}
TEXTS = {"text", "mathrm", "textrm", "mbox", "operatorname"}


def _m(tag, *children, **attrs):
    el = etree.Element(f"{{{M}}}{tag}")
    for k, v in attrs.items():
        el.set(f"{{{M}}}{k}", v)
    for c in children:
        if c is not None:
            el.append(c)
    return el


def _mrun(text, plain=False):
    r = _m("r")
    if plain or re.search(r"[一-鿿]", text):
        rpr = _m("rPr")
        rpr.append(_m("sty", val="p"))
        r.append(rpr)
    wrpr = etree.SubElement(r, f"{{{W}}}rPr")
    fonts = etree.SubElement(wrpr, f"{{{W}}}rFonts")
    for a in ("ascii", "hAnsi"):
        fonts.set(f"{{{W}}}{a}", "Cambria Math")
    fonts.set(f"{{{W}}}eastAsia", "宋体")
    t = etree.SubElement(r, f"{{{M}}}t")
    t.text = text
    t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    return r


# ---------------------------------------------------------------- 解析

TOKEN_RE = re.compile(r"\\[A-Za-z]+|\\.|''|[{}^_\[\]]|\s+|.", re.S)


class Parser:
    def __init__(self, src):
        self.toks = [t for t in TOKEN_RE.findall(src)]
        self.i = 0

    def peek(self):
        return self.toks[self.i] if self.i < len(self.toks) else None

    def next(self):
        t = self.peek()
        self.i += 1
        return t

    def parse_seq(self, stop=None):
        """返回节点列表；节点为 ('t', 文本, plain) 或 lxml 元素。"""
        out = []
        while self.peek() is not None and self.peek() != stop:
            t = self.next()
            if t == "{":
                out.extend(self.parse_seq("}"))
                self.next()
            elif t in ("^", "_"):
                self._script(out, t)
            elif t.isspace():
                continue
            elif t.startswith("\\") and len(t) > 1:
                self._command(t[1:], out)
            elif t in ("'", "''"):
                self._prime(out, "′" if t == "'" else "″")
            else:
                out.append(("t", "−" if t == "-" else t, False))
        return out

    def group(self):
        """读一个参数：{...} 或单个记号。"""
        while self.peek() is not None and self.peek().isspace():
            self.next()
        t = self.peek()
        if t == "{":
            self.next()
            seq = self.parse_seq("}")
            self.next()
            return seq
        if t is None:
            return []
        self.next()
        if t.startswith("\\") and len(t) > 1:
            tmp = []
            self._command(t[1:], tmp)
            return tmp
        return [("t", t, False)]

    def _env_rows(self):
        """读到配对的 \\end{...} 为止，按顶层的 \\\\ 切成多行，每行单独解析。"""
        rows, cur, depth = [], [], 0
        while self.peek() is not None:
            t = self.next()
            if t == "\\begin":
                depth += 1
            elif t == "\\end":
                if depth == 0:
                    self.group()
                    break
                depth -= 1
            if t == "\\\\" and depth == 0:
                rows.append(cur)
                cur = []
            else:
                cur.append(t)
        rows.append(cur)
        out = []
        for toks in rows:
            sub = Parser("")
            sub.toks = toks
            seq = sub.parse_seq()
            if seq:
                out.append(seq)
        return out

    def _delim(self):
        t = self.next() or ""
        if t == ".":
            return ""
        if t.startswith("\\") and len(t) > 1:
            return SYMBOLS.get(t[1:], t[1:])
        return t

    def _command(self, name, out):
        if name == "left":  # \left( ... \right) 生成可伸缩括号
            beg = self._delim()
            seq = self.parse_seq("\\right")
            self.next()
            end = self._delim()
            pr = _m("dPr", _m("begChr", val=beg), _m("endChr", val=end))
            out.append(_m("d", pr, _m("e", *build(seq))))
        elif name in FRACS:
            num, den = self.group(), self.group()
            out.append(_m("f", _m("num", *build(num)), _m("den", *build(den))))
        elif name == "sqrt":
            deg = []
            if self.peek() == "[":
                self.next()
                deg = self.parse_seq("]")
                self.next()
            body = self.group()
            rad = _m("rad")
            if not deg:
                pr = _m("radPr")
                pr.append(_m("degHide", val="1"))
                rad.append(pr)
            rad.append(_m("deg", *build(deg)))
            rad.append(_m("e", *build(body)))
            out.append(rad)
        elif name == "begin":  # 只支持 cases（方程组）：左大括号 + 多行对齐
            env = "".join(n[1] for n in self.group() if isinstance(n, tuple))
            arr = _m("eqArr", *[_m("e", *build(r)) for r in self._env_rows()])
            beg, end = ("{", "") if env == "cases" else ("", "")
            out.append(_m("d", _m("dPr", _m("begChr", val=beg), _m("endChr", val=end)), _m("e", arr)))
        elif name in ("overset", "stackrel"):  # \overset{\frown}{AB}：上方加符号
            top, base = self.group(), self.group()
            if [n[1] for n in top if isinstance(n, tuple)] == ["⌒"]:  # 圆弧：可伸缩的上括弧盖住整个弧名
                pr = _m("groupChrPr", _m("chr", val="⏜"), _m("pos", val="top"), _m("vertJc", val="bot"))
                out.append(_m("groupChr", pr, _m("e", *build(base))))
            else:
                out.append(_m("limUpp", _m("e", *build(base)), _m("lim", *build(top))))
        elif name in TEXTS:
            seq = self.group()
            out.append(("t", "".join(n[1] for n in seq if isinstance(n, tuple)), True))
        elif name in ("overline", "bar", "underline"):
            pos = "bot" if name == "underline" else "top"
            out.append(_m("bar", _m("barPr", _m("pos", val=pos)), _m("e", *build(self.group()))))
        elif name in ("mathbf", "boldsymbol", "mathit"):
            out.extend(self.group())
        elif name in SYMBOLS:
            if SYMBOLS[name]:
                out.append(("t", SYMBOLS[name], True))
        else:
            out.append(("t", name, False))

    @staticmethod
    def _pop_base(out):
        """取出上下标的底：前一个文字节点的最后一个字符，或前一个公式元素。"""
        if not out:
            return []
        last = out.pop()
        if isinstance(last, tuple) and len(last[1]) > 1:
            out.append(("t", last[1][:-1], last[2]))
            last = ("t", last[1][-1], last[2])
        return [last]

    def _prime(self, out, sym):
        """撇号写成上标（同 Word 输入 A' 的效果）；直接跟在字母后面时 WPS 会把它画到后一个字上。"""
        base = self._pop_base(out)
        out.append(_m("sSup", _m("e", *build(base)), _m("sup", *build([("t", sym, True)]))))

    def _script(self, out, kind):
        arg = self.group()
        # ^\circ 直接写成符号；^{\prime} 同 A'
        if kind == "^" and len(arg) == 1 and isinstance(arg[0], tuple) and arg[0][1] in ("°", "′", "″"):
            if arg[0][1] == "°":
                out.append(arg[0])
            else:
                self._prime(out, arg[0][1])
            return
        base = self._pop_base(out)
        if kind == "_" and self.peek() == "^":
            self.next()
            sup = self.group()
            out.append(_m("sSubSup", _m("e", *build(base)), _m("sub", *build(arg)), _m("sup", *build(sup))))
        elif kind == "^" and isinstance(base[0] if base else None, etree._Element) and base[0].tag == f"{{{M}}}sSub":
            el = base[0]
            out.append(_m("sSubSup", el.find(f"{{{M}}}e"), el.find(f"{{{M}}}sub"), _m("sup", *build(arg))))
        else:
            tag, sub = ("sSup", "sup") if kind == "^" else ("sSub", "sub")
            out.append(_m(tag, _m("e", *build(base)), _m(sub, *build(arg))))


def build(nodes):
    """节点列表 → OMML 元素列表（相邻文字合并为一个 m:r，一元正负号放进 m:box）。"""
    items, buf, plain = [], "", None
    for n in nodes:
        if isinstance(n, tuple):
            if buf and n[2] != plain:
                items.append(("run", buf, plain))
                buf = ""
            buf += n[1]
            plain = n[2]
        else:
            if buf:
                items.append(("run", buf, plain))
                buf = ""
            items.append(n)
    if buf:
        items.append(("run", buf, plain))
    return finalize(items, _mrun)


def latex_to_omath(src, size=21):
    omath = _m("oMath", *build(Parser(src).parse_seq()))
    # 每个 run 都写明字号：WPS 会参考公式里各 run 的字号定基准，缺字号时放大后的分数反而显得小
    for wrpr in omath.iter(f"{{{W}}}rPr"):
        if wrpr.find(f"{{{W}}}sz") is None:
            for t in ("sz", "szCs"):
                etree.SubElement(wrpr, f"{{{W}}}{t}").set(f"{{{W}}}val", str(size))
    return upright_units(enlarge_fractions(omath, size))


def rich_content(text, size=10.5, bold=False):
    """'答案 $x=3$ 提示' → [w:r, m:oMath, w:r, ...]"""
    parts = re.split(r"(\$[^$]+\$)", text or "")
    out = []
    for p in parts:
        if not p:
            continue
        if p.startswith("$") and p.endswith("$") and len(p) > 2:
            out.append(latex_to_omath(p[1:-1]))
        else:
            out.append(make_run(p, size=size, bold=bold))
    return out
