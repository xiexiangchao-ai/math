"""按条件筛选 / 统计题库（读取索引表「题库」工作表）。

用法：
  python query.py --rule "方程:3+" --rule "线段与角:4"
  python query.py --rule "*:3+" --format stats
  python query.py --rule "*:4+" --qtype 填空 --method 分类讨论 --match primary
"""
import argparse
from collections import Counter

from bankselect import knowledge_of, paper_order, parse_rule, select, stars_of
from common import utf8_stdout


def main():
    utf8_stdout()
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--rule", action="append", default=[], help='如 "方程:3+"，可多次指定（取并集）')
    ap.add_argument("--qtype", action="append", default=[])
    ap.add_argument("--method", action="append", default=[])
    ap.add_argument("--grade", default="", help="如 六年级上")
    ap.add_argument("--match", choices=["any", "primary"], default="any")
    ap.add_argument("--format", choices=["table", "stats"], default="table")
    args = ap.parse_args()

    rules = [parse_rule(r, args.qtype, args.method, args.grade) for r in (args.rule or ["*:3+"])]
    rows = paper_order(select(rules, args.match))
    print("条件：" + "  ∪  ".join(str(r) for r in rules) + f"   （匹配方式：{args.match}）")
    print(f"共 {len(rows)} 题")
    if args.format == "stats":
        chapters = sorted({str(r.get("章")) for r in rows})
        cnt = Counter((str(r.get("章")), stars_of(r)) for r in rows)
        print(f"{'章':<12}" + "".join(f"{s}★".rjust(6) for s in range(1, 6)) + "合计".rjust(6))
        for ch in chapters:
            line = [cnt[(ch, s)] for s in range(1, 6)]
            print(f"{ch:<12}" + "".join(str(n).rjust(6) for n in line) + str(sum(line)).rjust(7))
        print("题型：" + "，".join(f"{k} {v}" for k, v in Counter(r.get("题型") for r in rows).items()))
        return
    for r in rows:
        kp = "；".join(knowledge_of(r))
        text = str(r.get("题干摘要") or "").replace("\n", " ")
        print(f"{r['题目编号']:<28} {'★' * stars_of(r):<5} {r.get('题型'):<3} {kp}\n    {text[:90]}")


if __name__ == "__main__":
    main()
