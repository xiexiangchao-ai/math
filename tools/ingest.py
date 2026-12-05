"""评分结果 → 题库 + 索引表。

用法：python ingest.py <暂存目录...>      （如 ../六年级第一学期/题库/staging/六上-2526期末-上外附中；学期目录由路径自动确定）
      python ingest.py --all               （处理暂存区里所有已有 ratings.json 的试卷）

      python ingest.py --backfill <暂存目录>  （给索引表里已有、但缺片段文件的题补上片段和预览图）
      python ingest.py --rebuild [题目编号...]  （按「转写」重新生成 PDF 来源题的片段）
      python ingest.py --remove <试卷编号>       （撤销一份试卷的入库，之后可重新导入）

暂存目录里需要有 extract 生成的 pending.json 和 Claude 写好的 ratings.json。
所有题的片段和预览图都存进 题库/questions/（落选题的片段作为备用，星级改到阈值以上就能直接出卷）；
所有题按题号顺序写入「全部题目」表；≥ 阈值（config.json 的 min_stars）的题必须带答案。
入库前与已有题目比对，确定重复的在「重复于」列标出原题，疑似重复的列出来交给 Claude 看图确认。
最后登记「已处理试卷」并删除暂存目录。
"""
import argparse
import glob
import json
import os
import shutil
import sys

import index
from common import CONFIG, QUESTIONS_DIR, STAGING_DIR, bank_abs, bank_rel, load_knowledge, utf8_stdout

QTYPES = {"选择", "填空", "计算", "解方程", "解答"}
DIFFICULTIES = {"基础", "中档", "较难", "压轴"}


def validate(pending, ratings, knowledge):
    errors = []
    allowed = None
    if knowledge:
        allowed = {f"{ch}/{kp}" for ch, kps in knowledge["chapters"].items() for kp in kps}
    for q in pending["questions"]:
        qid = q["qid"]
        r = ratings.get(qid)
        if r is None:
            errors.append(f"{qid}: 缺少评分")
            continue
        if not isinstance(r.get("stars"), int) or not 1 <= r["stars"] <= 5:
            errors.append(f"{qid}: stars 应为 1~5 的整数")
        if r.get("qtype") not in QTYPES:
            errors.append(f"{qid}: qtype 应为 {sorted(QTYPES)} 之一")
        if r.get("difficulty") not in DIFFICULTIES:
            errors.append(f"{qid}: difficulty 应为 {sorted(DIFFICULTIES)} 之一")
        kps = r.get("knowledge") or []
        if not kps:
            errors.append(f"{qid}: knowledge 不能为空")
        for k in kps:
            if "/" not in k:
                errors.append(f"{qid}: 知识点 {k} 应写成 章/知识点")
            elif allowed is not None and k not in allowed:
                errors.append(f"{qid}: 知识点 {k} 不在 knowledge/{pending['paper']['grade']}{pending['paper']['term']}.json 中")
        if q.get("source") == "pdf":
            from textdoc import check_content
            high = isinstance(r.get("stars"), int) and r["stars"] >= CONFIG.get("min_stars", 3)
            if not r.get("content"):
                if high and not r.get("dup"):  # 已确认重复的题出卷用原题，不必转写
                    errors.append(f"{qid}: PDF 来源、{r['stars']}★ 的题必须在 content 里完整转写题目")
            else:
                errors += [f"{qid}: {p}" for p in check_content(r["content"], len(q.get("figures", [])), q["no"])]
        if isinstance(r.get("stars"), int) and r["stars"] >= CONFIG.get("min_stars", 3) and not r.get("answer")                 and not r.get("dup"):
            errors.append(f"{qid}: {r['stars']}★ 的题必须写 answer（hint 建议也写）")
    extra = set(ratings) - {q["qid"] for q in pending["questions"]}
    errors += [f"{qid}: pending.json 里没有这道题" for qid in sorted(extra)]
    return errors


def make_row(paper, q, r, dup_of=None):
    kps = r["knowledge"]
    chapter, point = kps[0].split("/", 1)
    year = paper["year"]
    return {
        "题目编号": q["qid"], "年级": paper["grade"], "学期": paper["term"], "来源试卷": paper["file"],
        "学校": paper["school"], "学年": f"{year[:2]}-{year[2:]}" if len(year) == 4 else year,
        "考试类型": paper["exam"], "原大题": q["section"], "原题号": q["no"], "原分值": q["score"],
        "题型": r["qtype"], "小问数": r.get("n_sub", q["n_sub"]), "留白行数": r.get("space"),
        "星级": r["stars"], "难度": r["difficulty"], "章": chapter, "主知识点": point,
        "其他知识点": "；".join(kps[1:]), "思想方法": "；".join(r.get("methods") or []),
        "评分理由": r.get("reason", ""), "题干摘要": r.get("text", ""),
        "答案": r.get("answer") or None, "提示": r.get("hint") or None, "重复于": r.get("dup") or dup_of,
        "片段文件": bank_rel(os.path.join(QUESTIONS_DIR, q["qid"] + ".docx")),
        "预览图": bank_rel(os.path.join(QUESTIONS_DIR, q["qid"] + ".png")),
        "入库日期": index.today(),
        "转写": r.get("content") or None,
        "图形": json.dumps([{"path": bank_rel(os.path.join(QUESTIONS_DIR, os.path.basename(f["path"]))),
                             "w": f["w"], "h": f["h"]} for f in q.get("figures", [])], ensure_ascii=False)
                if q.get("figures") else None,
    }


def copy_files(q):
    if os.path.exists(bank_abs(q["fragment"])):
        shutil.copy2(bank_abs(q["fragment"]), os.path.join(QUESTIONS_DIR, q["qid"] + ".docx"))
    shutil.copy2(bank_abs(q["image"]), os.path.join(QUESTIONS_DIR, q["qid"] + ".png"))
    for f in q.get("figures", []):  # PDF 题裁出的图形，重建片段时要用
        shutil.copy2(bank_abs(f["path"]), os.path.join(QUESTIONS_DIR, os.path.basename(f["path"])))


def rebuild(qids=None):
    """按索引表里的「转写」「图形」重新生成 PDF 来源题的 docx 片段（转换器改进后使用）。"""
    from textdoc import build_fragment
    n = 0
    for r in index.read_questions():
        qid = str(r["题目编号"])
        if not r.get("转写") or (qids and qid not in qids):
            continue
        figs = [{**f, "path": bank_abs(f["path"])} for f in json.loads(r.get("图形") or "[]")]
        build_fragment(r["转写"], figs, bank_abs(r["片段文件"]))
        n += 1
    print(f"重新生成了 {n} 个片段")


def remove(paper_id):
    """撤销一份试卷的入库（删除索引行和题目文件），之后可以重新 extract + ingest。"""
    removed = index.remove_paper(paper_id)
    for f in glob.glob(os.path.join(QUESTIONS_DIR, glob.escape(paper_id) + "-*")):
        os.remove(f)
    print(f"已撤销 {paper_id}：删除 {len(removed)} 题")


def build_pdf_fragments(pending, ratings):
    """PDF 来源的题：按 Claude 的转写生成可编辑的 docx 片段（图形插入裁好的图片）。"""
    from textdoc import build_fragment
    for q in pending["questions"]:
        if q.get("source") != "pdf":
            continue
        if not ratings[q["qid"]].get("content"):
            continue  # 低星 PDF 题不转写，没有片段；以后升星时再补转写
        figs = [{"path": bank_abs(f["path"]), "w": f["w"], "h": f["h"]} for f in q.get("figures", [])]
        build_fragment(ratings[q["qid"]]["content"], figs, bank_abs(q["fragment"]))


def check_duplicates(pending):
    """与索引表里已有的题（以及本卷前面的题）比对，返回 {题目编号: 重复于}（只含确定重复的）。"""
    from dedup import find_duplicates, fingerprint
    existing = [(str(r["题目编号"]), fingerprint(bank_abs(r["片段文件"])))
                for r in index.read_questions()
                if r.get("片段文件") and os.path.exists(bank_abs(r["片段文件"]))]
    items = [(q["qid"], fingerprint(bank_abs(q["fragment"]))) for q in pending["questions"]
             if os.path.exists(bank_abs(q["fragment"]))]
    sure = {}
    for qid, dup, ratio, ok in find_duplicates(items, existing):
        print(f"   {'重复' if ok else '疑似重复（请看图确认，确认后在 ratings.json 写 "dup"）'}："
              f"{qid} ≈ {dup}（相似度 {ratio}）")
        if ok:
            sure[qid] = dup
    return sure


def backfill(stage):
    """给索引表里已有、但缺片段文件的题补上片段和预览图。"""
    with open(os.path.join(stage, "pending.json"), encoding="utf-8") as f:
        pending = json.load(f)
    rows = {str(r["题目编号"]): r for r in index.read_questions()}
    changes = {}
    os.makedirs(QUESTIONS_DIR, exist_ok=True)
    for q in pending["questions"]:
        r = rows.get(q["qid"])
        if r is None or (r.get("片段文件") and os.path.exists(bank_abs(r["片段文件"]))):
            continue
        copy_files(q)
        changes[q["qid"]] = {"片段文件": bank_rel(os.path.join(QUESTIONS_DIR, q["qid"] + ".docx")),
                             "预览图": bank_rel(os.path.join(QUESTIONS_DIR, q["qid"] + ".png"))}
    if changes:
        index.update_questions(changes, CONFIG.get("min_stars", 3))
    print(f"== {pending['paper']['paper_id']}：补齐 {len(changes)} 题的片段文件")
    shutil.rmtree(stage)
    return True


def check(stage):
    """只校验，不写任何东西。PDF 转写会试生成到临时文件，以发现公式写法错误。"""
    import tempfile
    from textdoc import build_fragment
    with open(os.path.join(stage, "pending.json"), encoding="utf-8") as f:
        pending = json.load(f)
    rpath = os.path.join(stage, "ratings.json")
    if not os.path.exists(rpath):
        print(f"缺少 ratings.json：{stage}")
        return False
    with open(rpath, encoding="utf-8") as f:
        ratings = json.load(f)
    paper = pending["paper"]
    errors = validate(pending, ratings, load_knowledge(paper["grade"] + paper["term"]))
    for q in pending["questions"]:
        r = ratings.get(q["qid"]) or {}
        if q.get("source") == "pdf" and r.get("content"):
            figs = [{"path": bank_abs(f["path"]), "w": f["w"], "h": f["h"]} for f in q.get("figures", [])]
            try:
                with tempfile.TemporaryDirectory() as d:
                    build_fragment(r["content"], figs, os.path.join(d, "t.docx"))
            except Exception as e:
                errors.append(f"{q['qid']}: 转写无法生成 docx：{e}")
    n3 = sum(1 for r in ratings.values() if isinstance(r.get("stars"), int) and r["stars"] >= CONFIG.get("min_stars", 3))
    if errors:
        print(f"✗ {paper['paper_id']}：{len(errors)} 个问题")
        for e in errors:
            print("   ! " + e)
        return False
    print(f"✓ {paper['paper_id']}：{len(ratings)} 题校验通过，其中 ≥3★ {n3} 题")
    return True


def ingest(stage, keep_staging=False):
    with open(os.path.join(stage, "pending.json"), encoding="utf-8") as f:
        pending = json.load(f)
    rpath = os.path.join(stage, "ratings.json")
    if not os.path.exists(rpath):
        print(f"跳过（还没有 ratings.json）：{stage}")
        return False
    with open(rpath, encoding="utf-8") as f:
        ratings = json.load(f)
    paper = pending["paper"]
    errors = validate(pending, ratings, load_knowledge(paper["grade"] + paper["term"]))
    if errors:
        print(f"评分校验失败：{stage}")
        for e in errors:
            print("   ! " + e)
        return False

    index.check_writable()
    dup = index.existing_qids() & {q["qid"] for q in pending["questions"]}
    if dup:
        print(f"题目编号已存在于索引表，未入库：{sorted(dup)}")
        return False

    build_pdf_fragments(pending, ratings)
    dups = check_duplicates(pending)
    min_stars = CONFIG.get("min_stars", 3)
    rows = []
    os.makedirs(QUESTIONS_DIR, exist_ok=True)
    for q in pending["questions"]:
        r = ratings[q["qid"]]
        rows.append(make_row(paper, q, r, dups.get(q["qid"])))
        copy_files(q)
    n_in = sum(index.status_of(x) == "入库" for x in rows)
    index.append_questions(rows, paper={"文件名": paper["file"], "SHA1": paper["sha1"], "试卷编号": paper["paper_id"],
                             "年级": paper["grade"], "学期": paper["term"], "题数": len(pending["questions"]),
                             "入库数": n_in, "处理日期": index.today()})
    print(f"== {paper['paper_id']}：共 {len(pending['questions'])} 题，入库 {n_in} 题，落选或重复 {len(rows) - n_in} 题")
    if not keep_staging:
        shutil.rmtree(stage)
    return True


def main():
    utf8_stdout()
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("stages", nargs="*")
    ap.add_argument("--all", action="store_true")
    ap.add_argument("--keep-staging", action="store_true")
    ap.add_argument("--backfill", action="store_true", help="只给已有题补片段文件，不评分")
    ap.add_argument("--check", action="store_true", help="只校验 ratings.json（含 PDF 转写试生成），不入库")
    ap.add_argument("--rebuild", nargs="*", metavar="题目编号", help="按「转写」重新生成 PDF 题的片段（不写编号表示全部）")
    ap.add_argument("--remove", metavar="试卷编号", help="撤销一份试卷的入库")
    args = ap.parse_args()
    if args.check:
        ok = all(check(s) for s in (args.stages or sorted(glob.glob(os.path.join(STAGING_DIR, "*")))))
        sys.exit(0 if ok else 1)
    if args.rebuild is not None or args.remove:
        try:
            rebuild(set(args.rebuild)) if args.rebuild is not None else remove(args.remove)
        except index.IndexLocked as e:
            print(e)
            sys.exit(2)
        return
    stages = args.stages or (sorted(glob.glob(os.path.join(STAGING_DIR, "*"))) if args.all else [])
    if not stages:
        ap.print_help()
        return
    try:
        if args.backfill:
            ok = [backfill(s) for s in stages if os.path.isdir(s)]
        else:
            ok = [ingest(s, args.keep_staging) for s in stages if os.path.isdir(s)]
    except index.IndexLocked as e:
        print(e)
        sys.exit(2)
    if not all(ok):
        sys.exit(1)


if __name__ == "__main__":
    main()
