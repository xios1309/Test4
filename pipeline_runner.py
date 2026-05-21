"""
Complete pipeline to build Arabic DOCX from English DOCX + Translated Segments

USAGE:
  1. Place C1.docx and C1_tr_segments_P0-P921.txt in this folder
  2. Run: python pipeline_runner.py
  3. Get: C1-ar.docx (final Arabic document)

WHAT IT DOES:
  - Splits translated segments into manageable chunks
  - Builds translation dictionaries from chunks
  - Rebuilds DOCX with Arabic text and RTL formatting
"""

import re
import sys
import importlib.util
from pathlib import Path
from docx import Document
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from lxml import etree

# ==============================================================================
# LaTeX Removal
# ==============================================================================
def remove_latex_equations(text):
    """Remove LaTeX equations from text, keeping only plain text."""
    import re
    
    if not text:
        return text
    
    # Remove LaTeX equations - various patterns
    text = re.sub(r'\$[^$]*\$', '', text)                          # $...$
    text = re.sub(r'\\left[^\}]*\\right[^\}]*\}', '', text)        # \left...\right
    text = re.sub(r'\\[a-zA-Z]+\{[^}]*(?:\{[^}]*\}[^}]*)*\}', '', text)  # \command{...}
    text = re.sub(r'\\_\{[^}]*\}', '', text)                       # _{...}
    text = re.sub(r'\\\^\{[^}]*\}', '', text)                      # ^{...}
    text = re.sub(r'\\\w+', '', text)                              # \command
    
    # Clean up extra spaces
    text = re.sub(r'\s+', ' ', text).strip()
    
    return text

print("\n" + "=" * 70)
print("ARABIC DOCX PIPELINE")
print("=" * 70)

# ==============================================================================
# STEP 1: SPLIT TRANSLATED SEGMENTS
# ==============================================================================
print("\n[STEP 1/3] Splitting translated segments into chunks...")
print("-" * 70)

input_file = Path('C1_tr_segments_P0-P921.txt')
chunk_size = 50

if not input_file.exists():
    print(f"ERROR: {input_file} not found in current folder!")
    print("Make sure to place C1_tr_segments_P0-P921.txt here before running.")
    sys.exit(1)

with open(input_file, 'r', encoding='utf-8') as f:
    content = f.read()

segment_pattern = r'=== (P\d+\.S\d+) ===\n(.*?)(?=\n=== P\d+\.S\d+ ===|\Z)'
segments = re.findall(segment_pattern, content, re.DOTALL)

print(f"✓ Found {len(segments)} total segments")

chunks = []
for i in range(0, len(segments), chunk_size):
    chunk = segments[i:i+chunk_size]
    chunks.append(chunk)

print(f"✓ Creating {len(chunks)} chunk files (~{chunk_size} segments each)")

translated_dir = Path('translated')
translated_dir.mkdir(exist_ok=True)

for chunk_num, chunk in enumerate(chunks):
    if not chunk:
        continue
    
    first_seg_id = chunk[0][0]
    last_seg_id = chunk[-1][0]
    
    first_match = re.search(r'P(\d+)', first_seg_id)
    last_match = re.search(r'P(\d+)', last_seg_id)
    
    if first_match and last_match:
        first_p = int(first_match.group(1))
        last_p = int(last_match.group(1))
        output_filename = f"C1_tr_segments_P{first_p}-P{last_p}.txt"
    else:
        output_filename = f"C1_tr_segments_chunk_{chunk_num}.txt"
    
    output_path = translated_dir / output_filename
    
    with open(output_path, 'w', encoding='utf-8') as f:
        for seg_id, text in chunk:
            f.write(f"=== {seg_id} ===\n")
            f.write(f"{text.strip()}\n")
            f.write("\n")

print(f"✓ Created {len(chunks)} segment files in ./translated/ folder\n")

# ==============================================================================
# STEP 2: BUILD TRANSLATION DICTIONARIES
# ==============================================================================
print("[STEP 2/3] Building translation dictionaries...")
print("-" * 70)

def wrap_text(text, width=80):
    """Wrap text to specified width."""
    words = text.split()
    lines = []
    current = ""
    for word in words:
        if len(current) + len(word) + 1 <= width:
            current = f"{current} {word}".strip()
        else:
            lines.append(current)
            current = word
    if current:
        lines.append(current)
    return lines

segment_files = sorted(translated_dir.glob("C1_tr_segments_P*.txt"))

tr_dir = Path('tr')
tr_dir.mkdir(exist_ok=True)

total_segments = 0

for i, inp_file in enumerate(segment_files, 1):
    out_file = tr_dir / f"translations_{i}.py"
    
    with open(inp_file, "r", encoding="utf-8") as f:
        txt = f.read()

    parts = re.findall(
        r"=== P(\d+)\.S(\d+) ===\n(.*?)(?=\n=== P\d+\.S\d+|\Z)",
        txt,
        flags=re.DOTALL
    )

    if not parts:
        continue

    with open(out_file, "w", encoding="utf-8") as out_f:
        out_f.write("T = {}\n\n")
        for p, s, content in parts:
            content = content.strip()
            if len(content) < 100:
                content = content.replace("\\", "\\\\").replace('"', '\\"')
                out_f.write(f'T[({p}, {s})] = "{content}"\n\n')
            else:
                out_f.write(f"T[({p}, {s})] = (\n")
                for line in wrap_text(content):
                    line = line.replace("\\", "\\\\").replace('"', '\\"')
                    out_f.write(f'    "{line} "\n')
                out_f.write(")\n\n")

    total_segments += len(parts)

print(f"✓ Created {len(segment_files)} translation files ({total_segments} segments)\n")

# ==============================================================================
# STEP 3: BUILD ARABIC DOCX
# ==============================================================================
print("[STEP 3/3] Building Arabic DOCX...")
print("-" * 70)

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

TRANS = {}
for f in sorted(tr_dir.glob('translations_*.py')):
    spec = importlib.util.spec_from_file_location(f.stem, str(f))
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    TRANS.update(mod.T)

print(f"✓ Loaded {len(TRANS)} translations")

src = Path('C1.docx')
dst = Path('C1-ar.docx')

if not src.exists():
    print(f"ERROR: {src} not found in current folder!")
    print("Make sure to place C1.docx here before running.")
    sys.exit(1)

doc = Document(str(src))

def run_has_drawing(r):
    return r.find('.//' + qn('w:drawing')) is not None or r.find('.//' + qn('w:pict')) is not None

def run_text_total(r):
    parts = []
    for t in r.findall(qn('w:t')):
        parts.append(t.text or '')
    return ''.join(parts)

def set_run_text(r, new_text):
    """Replace text content as simple plain text."""
    # Remove existing text elements
    for t in list(r.findall(qn('w:t'))):
        r.remove(t)
    
    # Create new text element - simple and safe
    new_t = OxmlElement('w:t')
    new_t.set(qn('xml:space'), 'preserve')
    new_t.text = new_text
    
    # Insert after rPr if it exists, otherwise append
    rpr = r.find(qn('w:rPr'))
    if rpr is not None:
        rpr.addnext(new_t)
    else:
        r.append(new_t)

def clear_run_text(r):
    for t in list(r.findall(qn('w:t'))):
        r.remove(t)

def set_run_rtl(r):
    rpr = r.find(qn('w:rPr'))
    if rpr is None:
        rpr = OxmlElement('w:rPr')
        r.insert(0, rpr)
    for tag in ['w:rtl', 'w:lang']:
        for el in list(rpr.findall(qn(tag))):
            rpr.remove(el)
    rtl = OxmlElement('w:rtl')
    rtl.set(qn('w:val'), '1')
    rpr.append(rtl)
    lang = OxmlElement('w:lang')
    lang.set(qn('w:val'), 'ar-MA')
    lang.set(qn('w:bidi'), 'ar-MA')
    rpr.append(lang)

def set_paragraph_rtl(p_element):
    ppr = p_element.find(qn('w:pPr'))
    if ppr is None:
        ppr = OxmlElement('w:pPr')
        p_element.insert(0, ppr)
    bidi = ppr.find(qn('w:bidi'))
    if bidi is None:
        bidi = OxmlElement('w:bidi')
        bidi.set(qn('w:val'), '1')
        ppr.insert(0, bidi)

def process_paragraph(p_element, pi):
    segments = []
    current = []
    for child in p_element:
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

    if not segments:
        return False

    rtl_applied = False
    for si, runs in enumerate(segments):
        key = (pi, si)
        if key not in TRANS:
            continue
        new_text = TRANS[key]
        first = runs[0]
        set_run_text(first, new_text)
        set_run_rtl(first)
        rpr = first.find(qn('w:rPr'))
        if rpr is not None:
            rfonts = rpr.find(qn('w:rFonts'))
            if rfonts is None:
                rfonts = OxmlElement('w:rFonts')
                rpr.insert(0, rfonts)
            rfonts.set(qn('w:cs'), 'Arial')
        for r in runs[1:]:
            clear_run_text(r)
        rtl_applied = True

    if rtl_applied:
        set_paragraph_rtl(p_element)

    return rtl_applied

processed = 0
for pi, p in enumerate(doc.paragraphs):
    if process_paragraph(p._element, pi):
        processed += 1

print(f"✓ Processed {processed} paragraphs")

doc.save(str(dst))
print(f"✓ Saved to {dst}\n")

# ==============================================================================
# SUCCESS
# ==============================================================================
print("=" * 70)
print("✓ PIPELINE COMPLETE!")
print("=" * 70)
print(f"\nInput files used:")
print(f"  - C1.docx")
print(f"  - C1_tr_segments_P0-P921.txt")
print(f"\nOutput file created:")
print(f"  - C1-ar.docx ✓")
print(f"\nTemporary folders (can be deleted):")
print(f"  - ./translated/ ({len(segment_files)} segment chunks)")
print(f"  - ./tr/ ({len(segment_files)} translation dicts)")
print()
