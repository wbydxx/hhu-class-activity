# -*- coding: utf-8 -*-
"""PDF -> PNG（供目检），并打印每页文字摘要用于校验分页。"""
import os
import sys

import pymupdf


def render(pdf_path, outdir=None, zoom=2.0, max_pages=20):
    outdir = outdir or os.path.join(os.path.dirname(pdf_path), "pages")
    os.makedirs(outdir, exist_ok=True)
    doc = pymupdf.open(pdf_path)
    out = []
    mat = pymupdf.Matrix(zoom, zoom)
    for i, page in enumerate(doc):
        if i >= max_pages:
            break
        pix = page.get_pixmap(matrix=mat)
        fp = os.path.join(outdir, f"p{i + 1}.png")
        pix.save(fp)
        out.append(fp)
        txt = page.get_text().strip().replace("\n", " | ")
        print(f"[p{i + 1}] {txt[:120]}")
    print(f"pages={doc.page_count}")
    return out


if __name__ == "__main__":
    import argparse
    ap = argparse.ArgumentParser(description="PDF 逐页转 PNG，便于目检")
    ap.add_argument("pdf")
    ap.add_argument("-o", "--outdir", default=None)
    ap.add_argument("-z", "--zoom", type=float, default=2.0)
    a = ap.parse_args()
    render(a.pdf, a.outdir, zoom=a.zoom)
