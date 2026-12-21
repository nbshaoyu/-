# -*- coding: utf-8 -*-
import pymupdf

doc = pymupdf.open(r"C:\Users\ZhangGuangTao\Desktop\学习\电路分析基础\build\preview.pdf")
for i, page in enumerate(doc):
    print(f"===== PAGE {i + 1}  size={page.rect} =====")
    d = page.get_text("dict")
    for b in d["blocks"]:
        if b["type"] != 0:
            continue
        for l in b["lines"]:
            txt = "".join(s["text"] for s in l["spans"])
            if not txt.strip():
                continue
            fonts = sorted({(s["font"], round(s["size"], 1)) for s in l["spans"]})
            print(f"y={l['bbox'][1]:6.1f} x0={l['bbox'][0]:5.1f} x1={l['bbox'][2]:5.1f} | {fonts} | {txt[:70]}")
