"""导出给其他 AI 审核用的题目清单（只读，不改动题库）。

用法：python review_packet.py        输出 题库/review/packet.json

每道题包含：题目编号、所在工作表、当前星级与评分依据、知识点、预览图绝对路径、
答案与提示（≥3★ 的题才有）、PDF 来源题的转写内容。审核说明见 REVIEW_GUIDE.md。
"""
import json
import os
import re

import index
from common import BANK_DIR, CONFIG, bank_abs, utf8_stdout


def main():
    utf8_stdout()
    rows = index.read_questions()
    rows.sort(key=lambda r: str(r["题目编号"]))
    items = []
    for r in rows:
        kps = [f"{r.get('章')}/{r.get('主知识点')}"] + [k for k in re.split(r"[；;]", str(r.get("其他知识点") or ""))
                                                       if k.strip()]
        item = {
            "qid": str(r["题目编号"]),
            "sheet": r["_sheet"],
            "source": f"{r.get('来源试卷')} 第{r.get('原题号')}题",
            "qtype": r.get("题型"),
            "stars": int(r["星级"]),
            "difficulty": r.get("难度"),
            "knowledge": kps,
            "methods": r.get("思想方法") or "",
            "rating_reason": r.get("评分理由") or "",
            "image": bank_abs(r["预览图"]),
        }
        if r.get("答案"):
            item["answer"] = r["答案"]
            item["hint"] = r.get("提示") or ""
        if r.get("转写"):
            item["transcription"] = r["转写"]
        if r.get("重复于"):
            item["duplicate_of"] = r["重复于"]
        items.append(item)
    out_dir = os.path.join(BANK_DIR, "review")
    os.makedirs(out_dir, exist_ok=True)
    path = os.path.join(out_dir, "packet.json")
    with open(path, "w", encoding="utf-8") as f:
        json.dump({"min_stars": CONFIG.get("min_stars", 3), "count": len(items), "questions": items},
                  f, ensure_ascii=False, indent=1)
    n_ans = sum("answer" in i for i in items)
    print(f"已导出 {len(items)} 题（其中 {n_ans} 题有答案）：{path}")


if __name__ == "__main__":
    main()
