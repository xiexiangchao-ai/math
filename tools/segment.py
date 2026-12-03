"""把一份试卷拆成大题和小题。"""
import os
import re
from dataclasses import dataclass, field

from docx.oxml.ns import qn

from docxfrag import body_children, el_text, is_empty

CN_NUM = "一二三四五六七八九十"
HEADING_RE = re.compile(rf"^\s*[{CN_NUM}]+\s*[、.．]")
QSTART_RE = re.compile(r"^\s*(\d{1,2})\s*[.．、](?!\d)")
ANSWER_RE = re.compile(r"^\s*[【\[]?\s*(参考答案|答案与解析|答案解析|试题解析|答案)\s*[】\]]?\s*$")
SUB_RE = re.compile(r"^\s*(?:[（(]\s*(\d{1,2})\s*[）)]|([①②③④⑤⑥⑦⑧]))")
SCORE_EACH_RE = re.compile(r"每\s*(?:小\s*)?[题空]\s*(\d+)\s*分")
SCORE_ONE_RE = re.compile(r"第\s*(\d+)\s*题\s*(\d+)\s*分")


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
    name = os.path.splitext(os.path.basename(path))[0]
    stem = re.split(r"[｜|]", name)[-1]
    m_year = re.search(r"(\d{2})\s*[-－~]\s*(\d{2})\s*学年", stem)
    m_grade = re.search(r"([六七八九])年级", stem)
    m_term = re.search(r"第([一二])学期", stem)
    m_exam = re.search(r"(期末|期中|月考|单元|阶段|开学|模拟)", stem)
    if school is None:
        cut = m_year.start() if m_year else (m_grade.start() if m_grade else len(stem))
        school = stem[:cut].strip(" -_") or stem
    return PaperInfo(
        path=path,
        school=school,
        year=(m_year.group(1) + m_year.group(2)) if m_year else "",
        grade=grade or (m_grade.group(1) + "年级" if m_grade else "未知年级"),
        term=term or ({"一": "上", "二": "下"}[m_term.group(1)] if m_term else ""),
        exam=exam or (m_exam.group(1) if m_exam else "试卷"),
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

    for el in body_children(doc):
        txt = el_text(el, eq="", img="") if el.tag == qn("w:p") else ""
        if el.tag == qn("w:p") and ANSWER_RE.match(txt):
            break
        if el.tag == qn("w:p") and HEADING_RE.match(txt) and len(txt) < 80:
            close()
            section = txt.strip()
            stype = section_type_of(section)
            m = SCORE_EACH_RE.search(section)
            score_each = int(m.group(1)) if m else None
            score_one = {int(a): int(b) for a, b in SCORE_ONE_RE.findall(section)}
            continue
        m = QSTART_RE.match(txt) if el.tag == qn("w:p") else None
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
