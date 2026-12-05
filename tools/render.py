"""用 WPS 把 docx 转成 PDF，再用 PyMuPDF 按标记把每道题裁成 PNG。"""
import os
import re

import pymupdf

from common import CONFIG


class WPS:
    """复用同一个 WPS 进程：with WPS() as w: w.to_pdf(docx, pdf)"""

    def __enter__(self):
        import pythoncom
        import win32com.client
        pythoncom.CoInitialize()
        self.app = win32com.client.DispatchEx(CONFIG.get("wps_progid", "KWPS.Application"))
        try:
            self.app.Visible = False
            self.app.DisplayAlerts = False
        except Exception:
            pass
        return self

    def to_pdf(self, docx_path, pdf_path):
        docx_path, pdf_path = os.path.abspath(docx_path), os.path.abspath(pdf_path)
        if os.path.exists(pdf_path):
            os.remove(pdf_path)
        doc = self.app.Documents.Open(docx_path, False, True)  # ConfirmConversions=False, ReadOnly=True
        try:
            doc.ExportAsFixedFormat(pdf_path, 17)
        finally:
            doc.Close(False)
        if not os.path.exists(pdf_path):
            raise RuntimeError(f"WPS 没有生成 PDF：{pdf_path}")
        return pdf_path

    def bookmark_pages(self, docx_path, prefix=""):
        """排版后每个书签（名字以 prefix 开头）所在的页码：{书签名: 页码}。"""
        doc = self.app.Documents.Open(os.path.abspath(docx_path), False, True)
        try:
            doc.Repaginate()
            marks = doc.Bookmarks
            out = {}
            for i in range(1, marks.Count + 1):
                bm = marks.Item(i)
                if bm.Name.startswith(prefix):
                    out[bm.Name] = bm.Range.Information(3)  # wdActiveEndPageNumber
            return out
        finally:
            doc.Close(False)

    def __exit__(self, *exc):
        try:
            self.app.Quit()
        except Exception:
            pass


def to_pdf(docx_path, pdf_path):
    with WPS() as w:
        return w.to_pdf(docx_path, pdf_path)


def pdf_pages_to_png(pdf_path, out_dir, zoom=1.5, prefix="page"):
    os.makedirs(out_dir, exist_ok=True)
    paths = []
    with pymupdf.open(pdf_path) as pdf:
        for i, page in enumerate(pdf):
            p = os.path.join(out_dir, f"{prefix}{i + 1:02d}.png")
            page.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom)).save(p)
            paths.append(p)
    return paths


def _content_bottom(page, top):
    """页面上 top 以下所有内容（文字、矢量、图片）的最低位置。"""
    bottom = None
    for item in page.get_bboxlog():
        r = pymupdf.Rect(item[1])
        if r.is_empty or r.y1 <= top + 0.5 or r.height > page.rect.height * 0.95:
            continue
        bottom = r.y1 if bottom is None else max(bottom, r.y1)
    return bottom


def crop_by_markers(pdf_path, markers, out_paths, zoom=2.0, pad=6):
    """markers[i] 是第 i 题前的标记文字；把标记之后到下一个标记之前的内容裁成 out_paths[i]。

    每题都从新的一页开始，跨页时把各页的内容竖向拼接。
    """
    with pymupdf.open(pdf_path) as pdf:
        pos = []
        for m in markers:
            hit = None
            for pno, page in enumerate(pdf):
                rects = page.search_for(m)
                if rects:
                    hit = (pno, rects[0])
                    break
            if hit is None:
                raise RuntimeError(f"PDF 中找不到标记 {m}")
            pos.append(hit)
        for i, (pno, rect) in enumerate(pos):
            end_page = pos[i + 1][0] - 1 if i + 1 < len(pos) else len(pdf) - 1
            pieces = []
            for p in range(pno, max(end_page, pno) + 1):
                page = pdf[p]
                top = rect.y1 if p == pno else page.rect.y0 + 20
                bottom = _content_bottom(page, top)
                if bottom is None:
                    continue
                clip = pymupdf.Rect(page.rect.x0 + 20, top + 1, page.rect.x1 - 20, min(bottom + pad, page.rect.y1))
                pieces.append(page.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), clip=clip))
            _stack(pieces, out_paths[i])


def _stack(pixmaps, out_path):
    if not pixmaps:
        raise RuntimeError(f"没有可裁剪的内容：{out_path}")
    if len(pixmaps) == 1:
        pixmaps[0].save(out_path)
        return
    w = max(p.width for p in pixmaps)
    h = sum(p.height for p in pixmaps)
    canvas = pymupdf.Pixmap(pymupdf.csRGB, pymupdf.IRect(0, 0, w, h), False)
    canvas.clear_with(255)
    y = 0
    for p in pixmaps:
        if p.alpha:
            p = pymupdf.Pixmap(p, 0)
        p.set_origin(0, y)
        canvas.copy(p, p.irect)
        y += p.height
    canvas.save(out_path)


def marker(i):
    return f"QMARK{i:03d}X"


def is_marker_text(s):
    return re.fullmatch(r"QMARK\d{3}X", s or "") is not None
