"""Extract text from DOCX to see paragraph structure."""
from docx import Document
from pathlib import Path

src = './C1_v2.docx'
doc = Document(src)

print(f"Total paragraphs: {len(doc.paragraphs)}\n")

for pi, p in enumerate(doc.paragraphs):
    text = p.text.strip()
    if text:
        print(f"[{pi}] {text[:100]}")
