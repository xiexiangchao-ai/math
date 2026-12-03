"""由 anchors/anchors.json 重新生成 anchors/README.md（参照题一览，带题图）。

用法：python anchors_doc.py
新增参照题：把题图放进 tools/anchors/，在 anchors.json 的 anchors 里加一条
{"image": 文件名, "stars": 星级, "kind": 类型, "why": 为什么是这个星级, "answer": 答案, "source": 出处}，再运行本脚本。
"""
import json
import os

from common import TOOLS_DIR, utf8_stdout

ANCHOR_DIR = os.path.join(TOOLS_DIR, "anchors")


def load_anchors():
    with open(os.path.join(ANCHOR_DIR, "anchors.json"), encoding="utf-8") as f:
        return json.load(f)["anchors"]


def main():
    utf8_stdout()
    anchors = load_anchors()
    md = ["# 星级参照题", "",
          "评分前先看这些题的图，用来校准尺度。图片是原卷截图，存放在本目录，不依赖题库，题库删掉重建也能用。"
          "完整标准见 `tools/README.md` 的“评分标准（提优价值）”一节。", "",
          "新增参照题（例如其他年级）：把题图放进本目录，在 `anchors.json` 里加一条，再运行 `python anchors_doc.py` 重新生成本文件。", ""]
    for s in range(1, 6):
        md += [f"## {s}★", ""]
        for a in anchors:
            if a["stars"] == s:
                md += [f"**{a['kind']}**：{a['why']}（{a['source']}）  ", f"答案：{a['answer']}", "",
                       f"![]({a['image']})", ""]
    missing = [a["image"] for a in anchors if not os.path.exists(os.path.join(ANCHOR_DIR, a["image"]))]
    with open(os.path.join(ANCHOR_DIR, "README.md"), "w", encoding="utf-8") as f:
        f.write("\n".join(md))
    print(f"已生成 anchors/README.md，共 {len(anchors)} 道参照题")
    if missing:
        print(f"   ! 缺少图片：{missing}")


if __name__ == "__main__":
    main()
