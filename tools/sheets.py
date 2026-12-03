"""把暂存区每道题的 PNG 竖向拼成几张长图，方便 Claude 评分时少读几次图。

用法：python sheets.py <暂存目录...>      输出到 <暂存目录>/_sheets/sheetN.png
"""
import json
import os
import sys

import pymupdf

from common import bank_abs, utf8_stdout

MAX_H = 2600
GAP = 12


def make_sheets(stage):
    with open(os.path.join(stage, "pending.json"), encoding="utf-8") as f:
        pending = json.load(f)
    out = os.path.join(stage, "_sheets")
    os.makedirs(out, exist_ok=True)
    groups, cur, h = [], [], 0
    for q in pending["questions"]:
        pix = pymupdf.Pixmap(bank_abs(q["image"]))
        if pix.alpha:
            pix = pymupdf.Pixmap(pix, 0)
        if pix.n != 3:
            pix = pymupdf.Pixmap(pymupdf.csRGB, pix)
        if cur and h + pix.height > MAX_H:
            groups.append(cur)
            cur, h = [], 0
        cur.append(pix)
        h += pix.height + GAP
    if cur:
        groups.append(cur)
    paths = []
    for i, g in enumerate(groups, 1):
        w = max(p.width for p in g)
        canvas = pymupdf.Pixmap(pymupdf.csRGB, pymupdf.IRect(0, 0, w, sum(p.height + GAP for p in g)), False)
        canvas.clear_with(255)
        y = 0
        for p in g:
            p.set_origin(0, y)
            canvas.copy(p, p.irect)
            y += p.height
            canvas.set_rect(pymupdf.IRect(0, y + 5, w, y + 7), (200, 0, 0))  # 题与题之间的红线
            y += GAP
        path = os.path.join(out, f"sheet{i}.png")
        canvas.save(path)
        paths.append(path)
    return paths


if __name__ == "__main__":
    utf8_stdout()
    for stage in sys.argv[1:]:
        for p in make_sheets(stage):
            print(p)
