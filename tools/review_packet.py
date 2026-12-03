"""导出给其他 AI 审核用的题目清单（只读，不改动题库）。

用法：python review_packet.py        输出 题库/review/packet.json

每道题包含：题目编号、所在工作表、当前星级与评分依据、知识点、预览图绝对路径、
答案与提示、PDF 来源题的转写内容；另附参照题（tools/anchors/，不依赖题库）用于校准尺度。
索引表每次被工具写入后会自动调用 export_packet()，审核前再手动运行一次可同步 Excel 里的手工修改。
审核说明见 REVIEW_GUIDE.md。
"""
import json
import os
import re

import index
from common import BANK_DIR, CONFIG, bank_abs, utf8_stdout

PACKET_PATH = os.path.join(BANK_DIR, "review", "packet.json")


def _item(r):
    kps = [f"{r.get('章')}/{r.get('主知识点')}"] + [k for k in re.split(r"[；;]", str(r.get("其他知识点") or ""))
                                                   if k.strip()]
    item = {
        "qid": str(r["题目编号"]),
        "status": r["_status"],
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
    return item


def export_packet(quiet=False):
    """返回警告列表（参照题图片缺失）。"""
    rows = sorted(index.read_questions(), key=lambda r: str(r["题目编号"]))
    items = [_item(r) for r in rows]
    from anchors_doc import ANCHOR_DIR, load_anchors
    anchors, warnings = [], []
    for a in load_anchors():
        img = os.path.join(ANCHOR_DIR, a["image"])
        if not os.path.exists(img):
            warnings.append(f"参照题图片不存在：{img}")
        anchors.append({**a, "image": img})
    os.makedirs(os.path.dirname(PACKET_PATH), exist_ok=True)
    with open(PACKET_PATH, "w", encoding="utf-8") as f:
        json.dump({"min_stars": CONFIG.get("min_stars", 3), "count": len(items),
                   "criteria": "见 tools/README.md 的“评分标准（提优价值）”一节",
                   "anchors": anchors, "questions": items}, f, ensure_ascii=False, indent=1)
    if not quiet:
        print(f"已导出 {len(items)} 题（其中 {sum('answer' in i for i in items)} 题有答案）：{PACKET_PATH}")
    for w in warnings:
        print("   ! " + w)
    return warnings


if __name__ == "__main__":
    utf8_stdout()
    export_packet()
