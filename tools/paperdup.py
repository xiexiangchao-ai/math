"""整卷查重：判断两份试卷是不是同一份（不同来源、不同文件名、docx/PDF 不同格式都能识别）。

每道题取“只保留汉字”的指纹（公式、数字、标点的写法差异都被忽略），
两份卷子里能对上的题占较少那份题数的比例 ≥ PAPER_DUP，就认为是同一份试卷。

用法：python paperdup.py <docx/pdf或目录...>     只报告，不改动任何东西
extract.py 会调用 find_paper_duplicates() 自动跳过重复试卷。
"""
import difflib
import json
import os
import re

from common import BANK_DIR

Q_MATCH = 0.85     # 两道题汉字指纹相似度达到这个值算同一题
MIN_CJK = 8        # 汉字太少的题（如“解方程：”）不参与比较
PAPER_DUP = 0.7    # 能对上的题占比达到这个值算同一份卷子
FP_PATH = os.path.join(BANK_DIR, "paper_fingerprints.json")


def cjk(text):
    return "".join(re.findall(r"[一-鿿]", text or ""))


def paper_fingerprint(path):
    """返回 [每道题的汉字指纹]（只保留足够长的）。"""
    if path.lower().endswith(".pdf"):
        from pdfsrc import segment_pdf
        _, qs, _ = segment_pdf(path)
    else:
        from docx import Document
        from segment import segment
        qs, _ = segment(Document(path))
    fps = [cjk(re.sub(r"^\s*\d{1,2}\s*[.．、]", "", q.text)) for q in qs]
    return [f for f in fps if len(f) >= MIN_CJK]


def _q_similar(a, b):
    sm = difflib.SequenceMatcher(None, a, b, autojunk=False)
    return sm.quick_ratio() >= Q_MATCH and sm.ratio() >= Q_MATCH


def overlap(fa, fb):
    """能对上的题数 / 较少那份的题数。"""
    if not fa or not fb:
        return 0.0
    small, big = (fa, fb) if len(fa) <= len(fb) else (fb, fa)
    hit = sum(any(_q_similar(x, y) for y in big) for x in small)
    return hit / len(small)


def load_known():
    """已经处理过（入库或判定重复）的试卷指纹：{试卷编号: {"file":…, "fps":[…], "duplicate_of":…}}"""
    if os.path.exists(FP_PATH):
        with open(FP_PATH, encoding="utf-8") as f:
            return json.load(f)
    return {}


def save_known(known):
    os.makedirs(os.path.dirname(FP_PATH), exist_ok=True)
    with open(FP_PATH, "w", encoding="utf-8") as f:
        json.dump(known, f, ensure_ascii=False, indent=1)


def preference(path, n_questions):
    """同一份卷子有多个文件时优先保留：docx（公式可直接复用）> PDF，题数多的优先，再按文件名。"""
    return (0 if path.lower().endswith(".docx") else 1, -n_questions, os.path.basename(path))


def find_paper_duplicates(items, known):
    """items：[(试卷编号, 路径, 指纹)]；known：已处理试卷的指纹。

    返回 {试卷编号: (重复于的试卷编号, 重合比例)}，只包含应当跳过的试卷。
    已处理过的试卷优先保留；本批次内部按 preference 决定保留哪一份。
    """
    skip = {}
    kept = [(pid, k["fps"]) for pid, k in known.items() if not k.get("duplicate_of")]
    for pid, path, fps in sorted(items, key=lambda x: preference(x[1], len(x[2]))):
        best = max(((oid, overlap(fps, ofps)) for oid, ofps in kept), key=lambda x: x[1], default=(None, 0))
        if best[1] >= PAPER_DUP:
            skip[pid] = (best[0], round(best[1], 2))
        else:
            kept.append((pid, fps))
    return skip


if __name__ == "__main__":
    import sys
    from common import utf8_stdout
    from extract import collect
    from segment import parse_filename
    utf8_stdout()
    items = []
    for f in collect(sys.argv[1:]):
        items.append((parse_filename(f).paper_id, f, paper_fingerprint(f)))
    dups = find_paper_duplicates(items, load_known())
    for pid, (of, r) in sorted(dups.items(), key=lambda x: x[1][0]):
        print(f"  重复：{pid}  ≈ {of}（{int(r * 100)}% 的题相同）")
    print(f"共 {len(items)} 份，其中 {len(dups)} 份与其他试卷重复")
