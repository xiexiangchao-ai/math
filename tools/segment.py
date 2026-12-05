"""把一份试卷拆成大题和小题。"""
import os
import re
from dataclasses import dataclass, field

from docx.oxml.ns import qn

from docxfrag import body_children, el_text, is_empty

CN_NUM = "一二三四五六七八九十"
HEADING_RE = re.compile(rf"^\s*[{CN_NUM}]+\s*[、.．]")
QSTART_RE = re.compile(r"^\s*(\d{1,2})\s*[.．、](?!\d)")
# 学科网文档有时把题号后的“．”换成一张小图片（防复制），图片在文本里记作 \x00
QSTART_IMG_RE = re.compile(r"^[\s\x00]*(\d{1,2})\s*(?:[.．、](?!\d)|\x00)")
SECTION_WORD_RE = re.compile(r"^\s*(?:单项)?(?:选择|填空|计算|简答|解答|解方程|解下列|综合|作图|简便计算|探究|应用)")
# “【第二卷，共4道题，满分20分】”这类分卷标记：只结束上一题，不改变当前大题
PART_RE = re.compile(r"^\s*[【\[（(]?\s*第\s*[一二三四ⅠⅡⅢ1-4]\s*(?:卷|部分)")
ANSWER_RE = re.compile(r"^\s*[【\[]?\s*(参考答案与解析|参考答案|答案与解析|答案解析|试题解析|答案)\s*[】\]]?\s*$")
TOPIC_RE = re.compile(r"^\s*题型\s*[0-9一二三四五六七八九十]+\s")  # 专题讲义的“题型1 绝对值的意义与化简（共7小题）”
SUB_RE = re.compile(r"^\s*(?:[（(]\s*(\d{1,2})\s*[）)]|([①②③④⑤⑥⑦⑧]))")
SCORE_EACH_RE = re.compile(r"每\s*(?:小\s*)?[题空]\s*(\d+)\s*分")
SCORE_ONE_RE = re.compile(r"第\s*(\d+)\s*题\s*(\d+)\s*分")


def is_heading(txt):
    """大题标题：“一、选择题……”，或用 Word 自动编号、正文里没有“一、”的“选择题（本大题共6题……）”，
    或专题讲义的“题型1 ……”。"""
    if len(txt) >= 80:
        return False
    if HEADING_RE.match(txt) or TOPIC_RE.match(txt):
        return True
    return bool(SECTION_WORD_RE.match(txt)) and ("分" in txt or "题" in txt[:8])


def _fix_number_image(p):
    """题号后紧跟的防复制小图片换成“．”，这样题号能被识别，出卷时也能重新编号。"""
    from docx.oxml import OxmlElement
    seen_digit = False
    for r in p.iter(qn("w:r")):
        t = "".join(x.text or "" for x in r.iter(qn("w:t")))
        if r.find(".//" + qn("w:drawing")) is not None or r.find(".//" + qn("w:pict")) is not None:
            if not seen_digit:
                continue  # 题号前面的图片（如插图）不动
            for c in list(r):
                if c.tag != qn("w:rPr"):
                    r.remove(c)
            tt = OxmlElement("w:t")
            tt.text = "．"
            r.append(tt)
            return True
        if t.strip():
            if not re.fullmatch(r"\s*\d+\s*", t):
                return False
            seen_digit = True
    return False


def split_multi_question_paragraphs(doc):
    """把“7. 计算……    8. 计算……    9. 计算……”这种一段里写了好几道题的段落拆开。"""
    import copy
    body = doc.element.body
    for p in list(body.iterchildren(qn("w:p"))):
        runs = [r for r in p if r.tag == qn("w:r")]
        texts = ["".join((x.text or "") if x.tag == qn("w:t") else " " for x in r
                         if x.tag in (qn("w:t"), qn("w:tab"))) for r in runs]
        full = "".join(texts)
        m = QSTART_RE.match(full)
        if not m:
            continue
        n, cuts = int(m.group(1)), []
        for mm in re.finditer(r"(?<=[\s　])(\d{1,2})\s*[.．](?!\d)", full):
            if int(mm.group(1)) == n + 1:
                cuts.append(mm.start(1))
                n += 1
        if not cuts:
            continue
        # 找到每个切点所在的 run，必要时把 run 一分为二
        offsets, pos = [], 0
        for t in texts:
            offsets.append(pos)
            pos += len(t)
        groups, cur = [], []
        cut_iter = iter(cuts + [None])
        nxt = next(cut_iter)
        for r, t, off in zip(runs, texts, offsets):
            while nxt is not None and off <= nxt < off + max(len(t), 1) and t:
                k = nxt - off
                if k > 0 and len(r.findall(qn("w:t"))) == 1 and r.find(qn("w:tab")) is None:
                    head = copy.deepcopy(r)
                    head.find(qn("w:t")).text = t[:k]
                    r.find(qn("w:t")).text = t[k:]
                    r.find(qn("w:t")).set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                    cur.append(head)
                    off, t = nxt, t[k:]
                groups.append(cur)
                cur = []
                nxt = next(cut_iter)
            cur.append(r)
        groups.append(cur)
        anchor = p
        for g in groups[1:]:
            newp = copy.deepcopy(p)
            for r in [c for c in newp if c.tag == qn("w:r")]:
                newp.remove(r)
            for r in g:
                newp.append(r)
            anchor.addnext(newp)
            anchor = newp
        for c in [c for c in p if c.tag == qn("w:r")]:
            p.remove(c)
        for r in groups[0]:
            p.append(r)


@dataclass
class Question:
    no: int
    section: str           # 原大题标题
    section_type: str      # 由大题标题推断的题型
    qtype: str             # 本题题型
    score: int | None
    elements: list = field(default_factory=list)
    n_sub: int = 0

    @property
    def text(self):
        return "\n".join(el_text(e) for e in self.elements).strip()


@dataclass
class PaperInfo:
    path: str
    school: str
    year: str              # 如 2526
    grade: str             # 如 六年级
    term: str              # 上 / 下
    exam: str              # 期末 / 期中 / ...

    @property
    def grade_term(self):
        return f"{self.grade}{self.term}"

    @property
    def short(self):
        return f"{self.grade[0]}{self.term}"

    @property
    def paper_id(self):
        return f"{self.short}-{self.year}{self.exam}-{self.school}"


def parse_filename(path, grade=None, term=None, school=None, exam=None):
    """从文件名解析学校、学年、年级、学期、考试类型。支持两类命名：
    “数学1卷｜宝山区多校联考25-26学年第一学期六年级期末考”
    “精品解析：上海市虹口区2025-2026学年上学期六年级期末数学试卷（原卷版）”
    """
    name = os.path.splitext(os.path.basename(path))[0]
    parts = re.split(r"[｜|]", name)
    stem = parts[-1]
    variant = ""
    if len(parts) > 1:
        m_var = re.search(r"([0-9A-Za-z一二三]+)卷", parts[0])
        variant = m_var.group(1) + "卷" if m_var else ""
    stem = re.sub(r"^精品解析[:：]", "", stem)
    m_year = re.search(r"(?:20)?(\d{2})\s*[-－~—]+\s*(?:20)?(\d{2})(?=\s*(?:学年|[六七八九]年级|$|\D))", stem)
    m_grade = re.search(r"([六七八九])年级", stem)
    m_term = re.search(r"第([一二])学期|([上下])学期", stem)
    m_exam = re.search(r"(期末|期中|月考|单元|阶段|开学|模拟)", stem)
    m_month = re.search(r"\d{1,2}\s*月\s*(?:练|考|测)", stem)  # “3月练”这类月考卷
    if school is None:
        cut = min([m.start() for m in (m_year, m_grade) if m] or [len(stem)])
        school = stem[:cut]
        # 去掉“上海市”前缀（后面是区县、或重复写了“上海”时），保留“上海外国语大学……”这类校名本身的“上海”
        school = re.sub(r"^上海(?=上海)", "", school)
        school = re.sub(r"^上海市(?=上海|\S{1,3}[区县])", "", school)
        school = re.sub(r"[（(][^）)]*[）)]", "", school).strip(" -_") or stem
        school += variant
    if m_term:
        t = m_term.group(1) or m_term.group(2)
        t = {"一": "上", "二": "下"}.get(t, t)
    return PaperInfo(
        path=path,
        school=school,
        year=(m_year.group(1) + m_year.group(2)) if m_year else "",
        grade=grade or (m_grade.group(1) + "年级" if m_grade else "未知年级"),
        term=term or (t if m_term else ""),
        exam=exam or (m_exam.group(1) if m_exam else "月考" if m_month else "试卷"),
    )


def section_type_of(title):
    if "选择" in title:
        return "选择"
    if "填空" in title:
        return "填空"
    if "方程" in title and ("解" in title):
        return "解方程"
    if "计算" in title or "化简" in title:
        return "计算"
    return "解答"


def qtype_of(section_type, stem):
    stem = re.sub(r"^\s*\d{1,2}\s*[.．、]\s*", "", stem)
    if section_type in ("选择", "填空"):
        return section_type
    if re.match(r"^\s*(解方程|解下列方程|解关于)", stem):
        return "解方程"
    if re.match(r"^\s*(计算|化简|简便计算|用简便方法)", stem):
        return "计算"
    return section_type


def segment(doc):
    """返回 (questions, warnings)。"""
    questions, warnings = [], []
    section, stype, score_each, score_one = "", "解答", None, {}
    cur = None
    expect = 1

    def close():
        nonlocal cur
        if cur is None:
            return
        while cur.elements and is_empty(cur.elements[-1]):
            cur.elements.pop()
        paren, circled = set(), set()
        for el in cur.elements:
            if el.tag == qn("w:p"):
                m = SUB_RE.match(el_text(el, eq="", img=""))
                if m and m.group(1):
                    paren.add(m.group(1))
                elif m:
                    circled.add(m.group(2))
        # 有 (1)(2) 时只数这一级，① ② 视为其下的小小问
        cur.n_sub = len(paren) or (len(circled) if cur.qtype not in ("选择", "填空") else 0)
        questions.append(cur)
        cur = None

    split_multi_question_paragraphs(doc)
    for el in body_children(doc):
        txt = el_text(el, eq="", img="") if el.tag == qn("w:p") else ""
        if el.tag == qn("w:p") and ANSWER_RE.match(txt):
            break
        if el.tag == qn("w:p") and not QSTART_RE.match(txt) and is_heading(txt):
            close()
            section = txt.strip()
            stype = section_type_of(section)
            m = SCORE_EACH_RE.search(section)
            score_each = int(m.group(1)) if m else None
            score_one = {int(a): int(b) for a, b in SCORE_ONE_RE.findall(section)}
            continue
        if el.tag == qn("w:p") and len(txt) < 40 and PART_RE.match(txt):
            close()
            continue
        m = QSTART_RE.match(txt) if el.tag == qn("w:p") else None
        if el.tag == qn("w:p") and not (m and int(m.group(1)) == expect):
            mi = QSTART_IMG_RE.match(el_text(el, eq="", img="\x00"))
            if mi and section and int(mi.group(1)) == expect and _fix_number_image(el):
                txt = el_text(el, eq="", img="")
                m = QSTART_RE.match(txt)
        if m and section and int(m.group(1)) == expect:
            close()
            no = int(m.group(1))
            cur = Question(no=no, section=section, section_type=stype,
                           qtype=qtype_of(stype, txt), score=score_one.get(no, score_each))
            cur.elements.append(el)
            expect = no + 1
            continue
        if m and section and int(m.group(1)) != expect:
            warnings.append(f"第 {m.group(1)} 题题号不连续（期望 {expect}），已并入上一题")
        if cur is not None:
            cur.elements.append(el)
    close()
    if not questions:
        warnings.append("没有识别出任何题目")
    return questions, warnings


if __name__ == "__main__":
    import sys
    from docx import Document
    sys.stdout.reconfigure(encoding="utf-8")
    for path in sys.argv[1:]:
        info = parse_filename(path)
        qs, warns = segment(Document(path))
        print(f"== {info.paper_id}  ({info.grade_term})  共 {len(qs)} 题")
        for w in warns:
            print("  ! " + w)
        for q in qs:
            print(f"  {q.no:>2} [{q.qtype}] {q.score}分 sub={q.n_sub} els={len(q.elements)} | "
                  + q.text.replace("\n", " / ")[:60])
