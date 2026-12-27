# -*- coding: utf-8 -*-
from docx import Document
import os, re, sys

sys.stdout.reconfigure(encoding="utf-8")
path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "反向传播算法总结.docx")
doc = Document(path)

print("exists:", os.path.exists(path))
print("bytes:", os.path.getsize(path))
print("paragraphs:", len(doc.paragraphs))
print("tables:", len(doc.tables))

headings = []
all_text = []
for p in doc.paragraphs:
    if p.style.name.startswith("Heading"):
        headings.append(f"{p.style.name}: {p.text}")
    all_text.append(p.text)
for t in doc.tables:
    for row in t.rows:
        for cell in row.cells:
            for p in cell.paragraphs:
                all_text.append(p.text)

print("\nHeadings:")
for h in headings:
    print(" ", h)

joined = "\n".join(all_text)
print("\nchars:", len(joined))
print("leftover markdown markers:", joined.count("**"), joined.count("`"))
print("mentions placeholder:", bool(re.search(r"TARGET|PLACEHOLDER|TODO|待补", joined)))
print("tail:", joined[-240:].replace("\n", " | "))
