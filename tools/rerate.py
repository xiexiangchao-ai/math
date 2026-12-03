"""修改已有题目的评分（调整星级标准后重评时使用）。也可以直接在索引表里改。

用法：python rerate.py changes.json

changes.json：{"<题目编号>": {"stars": 2, "reason": "...", "difficulty": "中档"}}
字段可选：stars、reason、difficulty、qtype、methods（列表）、knowledge（列表，同评分时的写法）、space（留白行数）、
          answer、hint、dup（重复于哪道题的编号，写空字符串表示取消标记）、
          content（PDF 题的转写，写了会按它重新生成题目片段；低星 PDF 题升星时必须补上）。
只改对应单元格，不移动行；是否可出卷由星级和重复于决定。
降级的题保留片段文件，以后标准放宽时可以直接重新入库。
"""
import json
import os
import sys

import index
from common import CONFIG, bank_abs, utf8_stdout

FIELD_MAP = {"stars": "星级", "reason": "评分理由", "difficulty": "难度", "qtype": "题型", "space": "留白行数",
             "answer": "答案", "hint": "提示", "dup": "重复于", "content": "转写"}


def to_columns(change):
    cols = {}
    for k, v in change.items():
        if k == "methods":
            cols["思想方法"] = "；".join(v)
        elif k == "knowledge":  # ["章/知识点", ...]，第一项为主知识点
            cols["章"], cols["主知识点"] = v[0].split("/", 1)
            cols["其他知识点"] = "；".join(v[1:]) or None
        elif k in FIELD_MAP:
            cols[FIELD_MAP[k]] = v if v != "" else None
        else:
            raise SystemExit(f"不支持的字段：{k}")
    if "星级" in cols and not (isinstance(cols["星级"], int) and 1 <= cols["星级"] <= 5):
        raise SystemExit(f"星级应为 1~5 的整数：{change}")
    return cols


def main():
    utf8_stdout()
    if len(sys.argv) != 2:
        print(__doc__)
        return 1
    with open(sys.argv[1], encoding="utf-8") as f:
        changes = {qid: to_columns(c) for qid, c in json.load(f).items()}
    try:
        # 先写转写并生成片段，这样同一次升星的 PDF 题马上就能出卷
        content = {q: {"转写": c["转写"]} for q, c in changes.items() if c.get("转写")}
        if content:
            from ingest import rebuild
            index.update_questions(content, CONFIG.get("min_stars", 3))
            rebuild(set(content))
        report, missing = index.update_questions(changes, CONFIG.get("min_stars", 3),
                                                 exists=lambda rel: os.path.exists(bank_abs(rel)))
    except index.IndexLocked as e:
        print(e)
        return 2
    for line in report:
        print("  " + line)
    if missing:
        print(f"  ! 索引表中没有：{missing}")
    print(f"共修改 {len(report)} 题")
    return 0


if __name__ == "__main__":
    sys.exit(main())
