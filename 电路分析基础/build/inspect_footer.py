# -*- coding: utf-8 -*-
import pymupdf

doc = pymupdf.open(r"C:\Users\ZhangGuangTao\Desktop\学习\电路分析基础\build\preview.pdf")
page = doc[1]
for b in page.get_text("dict")["blocks"]:
    if b["type"] != 0:
        continue
    for l in b["lines"]:
        if l["bbox"][1] > 760:
            for s in l["spans"]:
                print(repr(s["text"]), s["font"], s["size"], s["bbox"])
            print("line bbox", l["bbox"])
