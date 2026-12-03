"""筛选条件的解析与匹配。数据来自索引表「全部题目」工作表。

一条条件写成 "知识点范围:星级范围"：
  方程:3+            知识点含“方程”的 ≥3 星题
  线段与角:4         线段与角的 4 星题
  *:3+               所有知识点 ≥3 星
  方程,线段:3-4      多个知识点用逗号分隔，星级 3~4
多条条件取并集，按题目编号去重。
"""
import re
from dataclasses import dataclass, field

import index
from common import CONFIG


@dataclass
class Rule:
    topics: list = field(default_factory=list)   # 空表示全部知识点
    lo: int = 1
    hi: int = 5
    qtypes: list = field(default_factory=list)
    methods: list = field(default_factory=list)
    grade_term: str = ""

    def __str__(self):
        t = ",".join(self.topics) or "*"
        s = f"{self.lo}" if self.lo == self.hi else (f"{self.lo}+" if self.hi == 5 else f"{self.lo}-{self.hi}")
        extra = "".join(f" [{x}]" for x in self.qtypes + self.methods + ([self.grade_term] if self.grade_term else []))
        return f"{t}:{s}{extra}"


def parse_stars(spec):
    spec = (spec or "").strip().replace("星", "").replace("★", "")
    if not spec:
        return CONFIG.get("min_stars", 3), 5
    m = re.fullmatch(r"(\d)\s*\+", spec)
    if m:
        return int(m.group(1)), 5
    m = re.fullmatch(r"(\d)\s*[-~～]\s*(\d)", spec)
    if m:
        lo, hi = sorted((int(m.group(1)), int(m.group(2))))
        return lo, hi
    if re.fullmatch(r"\d", spec):
        return int(spec), int(spec)
    raise ValueError(f"无法识别的星级范围：{spec}（示例：3+、4、3-4）")


def parse_rule(text, qtypes=(), methods=(), grade_term=""):
    text = text.replace("：", ":")
    topic_part, _, star_part = text.rpartition(":") if ":" in text else (text, "", "")
    topics = [t.strip() for t in re.split(r"[,，、]", topic_part) if t.strip() and t.strip() != "*"]
    lo, hi = parse_stars(star_part)
    return Rule(topics, lo, hi, list(qtypes), list(methods), grade_term)


def rule_from_dict(d):
    topics = d.get("topic") or d.get("topics") or []
    if isinstance(topics, str):
        topics = [topics]
    lo, hi = parse_stars(str(d.get("stars", "")))
    return Rule([t for t in topics if t != "*"], lo, hi, _as_list(d.get("qtype")), _as_list(d.get("method")),
                d.get("grade", ""))


def _as_list(v):
    if not v:
        return []
    return [v] if isinstance(v, str) else list(v)


def knowledge_of(row):
    """[章/知识点, ...]，第一项为主知识点。"""
    main = f"{row.get('章') or ''}/{row.get('主知识点') or ''}"
    others = [k.strip() for k in re.split(r"[；;]", str(row.get("其他知识点") or "")) if k.strip()]
    return [main] + others


def stars_of(row):
    try:
        return int(row.get("星级"))
    except (TypeError, ValueError):
        return 0


def matches(row, rule, mode="any"):
    if not rule.lo <= stars_of(row) <= rule.hi:
        return False
    if rule.grade_term and rule.grade_term not in f"{row.get('年级', '')}{row.get('学期', '')}":
        return False
    if rule.qtypes and row.get("题型") not in rule.qtypes:
        return False
    if rule.methods and not any(m in str(row.get("思想方法") or "") for m in rule.methods):
        return False
    if not rule.topics:
        return True
    kps = knowledge_of(row)
    if mode == "primary":
        kps = kps[:1]
    return any(t in k for t in rule.topics for k in kps)


def load_bank(warn=True):
    """可出卷的题：星级 ≥ 入库阈值、没有标记“重复于”、片段文件存在。

    按星级判断而不是按所在工作表，所以用户在 Excel 里直接改的星级立即生效。
    """
    import os
    from common import bank_abs
    min_stars = CONFIG.get("min_stars", 3)
    out, no_frag = [], []
    for r in index.read_questions():
        if stars_of(r) < min_stars or r.get("重复于"):
            continue
        if not (r.get("片段文件") and os.path.exists(bank_abs(r["片段文件"]))):
            no_frag.append(str(r["题目编号"]))
            continue
        out.append(r)
    if warn and no_frag:
        print(f"   ! 这些题星级够了但缺片段文件，暂时不能出卷：{no_frag}\n"
              f"     PDF 来源的低星题入库时没有转写：看图写好转写后用 rerate.py 的 content 字段补上；"
              f"docx 来源的：重新 extract 该试卷后 ingest --backfill")
    return out


def select(rules, mode="any", rows=None, exclude=()):
    rows = load_bank() if rows is None else rows
    seen, out = set(exclude), []
    for row in rows:
        qid = str(row["题目编号"])
        if qid in seen:
            continue
        if any(matches(row, r, mode) for r in rules):
            seen.add(qid)
            out.append(row)
    return out


def paper_order(rows):
    """出卷顺序：按题型分大题（config.section_order），大题内按星级从低到高。"""
    order = {t: i for i, t in enumerate(CONFIG["section_order"])}
    return sorted(rows, key=lambda r: (order.get(r.get("题型"), 99), stars_of(r), str(r["题目编号"])))
