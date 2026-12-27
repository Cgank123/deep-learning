# -*- coding: utf-8 -*-
from pathlib import Path

path = Path(__file__).with_name("反向传播算法总结.md")
text = path.read_text(encoding="utf-8")

# 块级公式：\[ ... \] -> $$ ... $$
text = text.replace("\\[", "$$").replace("\\]", "$$")
# 行内公式：\( ... \) -> $ ... $
text = text.replace("\\(", "$").replace("\\)", "$")

path.write_text(text, encoding="utf-8", newline="\n")
print("updated:", path)
print("display delimiters:", text.count("$$"))
