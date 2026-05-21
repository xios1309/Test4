"""Extract paragraphs from DOCX and create translation templates."""
from docx import Document
from docx.oxml.ns import qn
from lxml import etree
from pathlib import Path

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

def run_has_drawing(r):
    return r.find('.//' + qn('w:drawing')) is not None or r.find('.//' + qn('w:pict')) is not None

def run_text_total(r):
    parts = []
    for t in r.findall(qn('w:t')):
        parts.append(t.text or '')
    return ''.join(parts)

# Load document
doc = Document('./C1_v2.docx')

# Extract all text segments
translations = {}

for pi, p in enumerate(doc.paragraphs):
    # Build segments like the main script does
    segments = []
    current = []
    for child in p._element:
        tag = etree.QName(child.tag).localname
        ns = etree.QName(child.tag).namespace
        if tag == 'r' and ns == W and not run_has_drawing(child):
            current.append(child)
        else:
            text_so_far = ''.join(run_text_total(r) for r in current)
            if text_so_far.strip():
                segments.append(current)
            current = []
    text_so_far = ''.join(run_text_total(r) for r in current)
    if text_so_far.strip():
        segments.append(current)
    
    # Get text for each segment
    for si, runs in enumerate(segments):
        text = ''.join(run_text_total(r) for r in runs)
        if text.strip():
            key = (pi, si)
            translations[key] = text

# Create translation directory
trans_dir = Path('./translation_c1v2')
trans_dir.mkdir(exist_ok=True)

# Write translations to file
trans_file = trans_dir / 'translations_001.py'
with open(trans_file, 'w', encoding='utf-8') as f:
    f.write("# Extracted paragraph segments from C1_v2.docx\n")
    f.write("# Edit the values to add your Darija/Arabic translations\n\n")
    f.write("T = {\n")
    for (pi, si), text in sorted(translations.items()):
        # Escape quotes in text
        escaped = text.replace('"', '\\"').replace('\n', '\\n')[:80]
        f.write(f'    ({pi}, {si}): "{escaped}",  # Original: {text[:50]}\n')
    f.write("}\n")

print(f"Created {trans_file}")
print(f"Extracted {len(translations)} text segments")
print("\nTo use: Edit the file and replace the values with translations in Darija/Arabic")
