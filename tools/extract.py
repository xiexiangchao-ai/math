"""试卷 → 暂存区：每题一个 docx 片段 + PNG 预览图 + pending.json，等待 Claude 评分。

支持 docx 和文字版 PDF。PDF 来源的题没有 docx 片段，只有 PNG 和单独裁出的图形，
评分时 Claude 需要在 ratings.json 的 content 字段里完整转写题目，入库时据此生成可编辑的 docx 片段。

用法：python extract.py <docx/pdf或目录...> [--grade 七年级 --term 上 --school X --exam 期中] [--force]
"""
import argparse
import glob
import hashlib
import json
import os
import shutil

from docx import Document

import index
from common import CONFIG, STAGING_DIR, bank_rel, utf8_stdout
from docxfrag import Copier, extract_fragment, fix_drawing_ids, make_para, make_run, new_doc_from
from render import WPS, crop_by_markers, marker
from segment import parse_filename, segment


def sha1_of(path):
    h = hashlib.sha1()
    with open(path, "rb") as f:
        h.update(f.read())
    return h.hexdigest()


def collect(paths):
    files = []
    for p in paths:
        if os.path.isdir(p):
            files += sorted(glob.glob(os.path.join(p, "**", "*.docx"), recursive=True))
            files += sorted(glob.glob(os.path.join(p, "**", "*.pdf"), recursive=True))
        else:
            files.append(p)
    return [f for f in files if not os.path.basename(f).startswith("~$")]


def build_render_doc(path, doc, questions, out_path):
    """每题前加分页和标记，合成一个文档，只需调用一次 WPS。"""
    rdoc = new_doc_from(path)
    copier = Copier(doc, rdoc)
    from docxfrag import append_body
    for i, q in enumerate(questions):
        append_body(rdoc, make_para([make_run(marker(i), size=5, color="FFFFFF")], line=240,
                                    page_break_before=i > 0))
        copier.copy(q.elements)
    fix_drawing_ids(rdoc)
    rdoc.save(out_path)


def extract_docx(path, info, stage, wps):
    doc = Document(path)
    questions, warnings = segment(doc)
    print(f"== {info.paper_id}（{info.grade_term}）共 {len(questions)} 题")
    for w in warnings:
        print("   ! " + w)

    records = []
    for q in questions:
        qid = f"{info.paper_id}-{q.no:02d}"
        frag = os.path.join(stage, qid + ".docx")
        extract_fragment(path, doc, q.elements, frag)
        records.append({
            "qid": qid, "no": q.no, "section": q.section, "section_type": q.section_type,
            "qtype": q.qtype, "score": q.score, "n_sub": q.n_sub, "source": "docx",
            "fragment": bank_rel(frag), "image": bank_rel(os.path.join(stage, qid + ".png")),
            "text": q.text,
        })

    render_docx = os.path.join(stage, "_render.docx")
    render_pdf = os.path.join(stage, "_render.pdf")
    build_render_doc(path, doc, questions, render_docx)
    wps.to_pdf(render_docx, render_pdf)
    crop_by_markers(render_pdf, [marker(i) for i in range(len(questions))],
                    [os.path.join(stage, r["qid"] + ".png") for r in records],
                    zoom=CONFIG.get("render_zoom", 2.0))
    return records


def extract_pdf(path, info, stage):
    from pdfsrc import crop_figures, crop_question, segment_pdf
    doc, questions, warnings = segment_pdf(path)
    print(f"== {info.paper_id}（{info.grade_term}，PDF）共 {len(questions)} 题")
    for w in warnings:
        print("   ! " + w)
    records = []
    for q in questions:
        qid = f"{info.paper_id}-{q.no:02d}"
        png = os.path.join(stage, qid + ".png")
        crop_question(doc, q, png, zoom=CONFIG.get("render_zoom", 2.0))
        figs = crop_figures(doc, q, os.path.join(stage, qid))
        records.append({
            "qid": qid, "no": q.no, "section": q.section, "section_type": q.section_type,
            "qtype": q.qtype, "score": q.score, "n_sub": q.n_sub, "source": "pdf",
            "fragment": bank_rel(os.path.join(stage, qid + ".docx")), "image": bank_rel(png),
            "figures": [{"path": bank_rel(p), "w": w, "h": h} for p, w, h in figs],
            "text": q.text,
        })
    return records


def extract_one(path, wps, args, processed):
    sha1 = sha1_of(path)
    if sha1 in processed and not args.force:
        print(f"跳过（已入库）：{os.path.basename(path)}")
        return None
    info = parse_filename(path, grade=args.grade, term=args.term, school=args.school, exam=args.exam)
    stage = os.path.join(STAGING_DIR, info.paper_id)
    if os.path.exists(os.path.join(stage, "pending.json")) and not args.force:
        print(f"跳过（已在暂存区，待评分）：{stage}")
        return stage
    if os.path.exists(stage):
        shutil.rmtree(stage)
    os.makedirs(stage)

    if path.lower().endswith(".pdf"):
        records = extract_pdf(path, info, stage)
    else:
        records = extract_docx(path, info, stage, wps)

    pending = {
        "paper": {"file": os.path.basename(path), "sha1": sha1, "paper_id": info.paper_id,
                  "school": info.school, "year": info.year, "grade": info.grade, "term": info.term,
                  "exam": info.exam},
        "questions": records,
    }
    with open(os.path.join(stage, "pending.json"), "w", encoding="utf-8") as f:
        json.dump(pending, f, ensure_ascii=False, indent=1)
    template = {r["qid"]: {"stars": None, "difficulty": "", "qtype": r["qtype"], "knowledge": [],
                           "methods": [], "reason": "", "text": "",
                           "answer": "", "hint": "",
                           **({"content": ""} if r["source"] == "pdf" else {})} for r in records}
    with open(os.path.join(stage, "ratings.template.json"), "w", encoding="utf-8") as f:
        json.dump(template, f, ensure_ascii=False, indent=1)
    print(f"   → {stage}")
    return stage


def main():
    utf8_stdout()
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("paths", nargs="+")
    ap.add_argument("--grade")
    ap.add_argument("--term")
    ap.add_argument("--school")
    ap.add_argument("--exam")
    ap.add_argument("--force", action="store_true", help="重新处理已入库 / 已在暂存区的试卷")
    args = ap.parse_args()

    files = collect(args.paths)
    if not files:
        print("没有找到 docx / pdf 文件")
        return
    processed = index.processed_papers()
    files = [f for f in files if args.force or sha1_of(f) not in processed]
    files = skip_duplicate_papers(files, args)
    with WPS() as wps:
        for path in files:
            extract_one(path, wps, args, processed)


def skip_duplicate_papers(files, args):
    """整卷查重：和已处理的试卷、以及本批次的其他文件比较，同一份卷子只保留一个文件。"""
    from paperdup import find_paper_duplicates, load_known, paper_fingerprint, save_known
    known = load_known()
    items = []
    for f in files:
        pid = parse_filename(f, grade=args.grade, term=args.term, school=args.school, exam=args.exam).paper_id
        if pid in known and not args.force:
            if known[pid].get("duplicate_of"):
                continue  # 之前已判定为重复
        items.append((pid, f, paper_fingerprint(f)))
    dups = find_paper_duplicates(items, {k: v for k, v in known.items() if k not in {i[0] for i in items}})
    keep = []
    for pid, f, fps in items:
        if pid in dups:
            of, r = dups[pid]
            print(f"跳过（与 {of} 是同一份试卷，{int(r * 100)}% 的题相同）：{os.path.basename(f)}")
            known[pid] = {"file": os.path.basename(f), "fps": fps, "duplicate_of": of}
        else:
            known[pid] = {"file": os.path.basename(f), "fps": fps}
            keep.append(f)
    save_known(known)
    return keep


if __name__ == "__main__":
    main()
