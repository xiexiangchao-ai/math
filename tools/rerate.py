"""修改已入库 / 已落选题目的评分（调整星级标准后重评时使用）。

用法：python rerate.py changes.json

changes.json：{"<题目编号>": {"stars": 2, "reason": "...", "difficulty": "中档"}}
字段可选：stars、reason、difficulty、qtype、methods（列表）、space（留白行数）、
          answer、hint、dup（重复于哪道题的编号，写空字符串表示取消标记）。
星级跨过入库阈值时，题目在「题库」和「落选题目」两张表之间移动。
降级的题保留片段文件，以后标准放宽时可以直接重新入库。
"""
import json
import os
import sys

import index
from common import CONFIG, bank_abs, utf8_stdout

FIELD_MAP = {"stars": "星级", "reason": "评分理由", "difficulty": "难度", "qtype": "题型", "space": "留白行数",
             "answer": "答案", "hint": "提示", "dup": "重复于"}


def to_columns(change):
    cols = {}
    for k, v in change.items():
        if k == "methods":
            cols["思想方法"] = "；".join(v)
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
