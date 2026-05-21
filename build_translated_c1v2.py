"""Build the translated DOCX file C1-ar.docx with Darija content while
preserving original formatting, structure, images, math, and tables."""
import sys, importlib.util, copy
from pathlib import Path
from docx import Document
from docx.oxml.ns import qn, nsmap
from docx.oxml import OxmlElement
from lxml import etree
 
W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
M = 'http://schemas.openxmlformats.org/officeDocument/2006/math'
 
TRANSLATION_DIR = Path('./translation_c1v2')

# Load translations
TRANS = {}
for f in sorted(TRANSLATION_DIR.glob('translations_*.py')):
    spec = importlib.util.spec_from_file_location(f.stem, str(f))
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    TRANS.update(mod.T)

print(f"Loaded {len(TRANS)} translations")

src = './C1_v2.docx'
dst = './C1-ar.docx'
doc = Document(src)
 
 
def run_has_drawing(r):
    return r.find('.//' + qn('w:drawing')) is not None or r.find('.//' + qn('w:pict')) is not None
 
 
def run_text_total(r):
    parts = []
    for t in r.findall(qn('w:t')):
        parts.append(t.text or '')
    return ''.join(parts)
 
 
def set_run_text(r, new_text):
    """Replace the text content of run r with new_text. Removes all <w:t> nodes
    and adds one <w:t> with xml:space=preserve."""
    # remove existing w:t and w:tab/w:br elements that hold text
    for t in list(r.findall(qn('w:t'))):
        r.remove(t)
    # We keep other elements like rPr, drawing, etc.
    # Add a new w:t element preserving spaces
    new_t = OxmlElement('w:t')
    new_t.set(qn('xml:space'), 'preserve')
    new_t.text = new_text
    # Insert after rPr if present, otherwise at end
    rpr = r.find(qn('w:rPr'))
    if rpr is not None:
        rpr.addnext(new_t)
    else:
        r.append(new_t)
 
 
def clear_run_text(r):
    for t in list(r.findall(qn('w:t'))):
        r.remove(t)
 
 
def set_run_rtl(r):
    """Ensure run has RTL set in rPr."""
    rpr = r.find(qn('w:rPr'))
    if rpr is None:
        rpr = OxmlElement('w:rPr')
        r.insert(0, rpr)
    # remove existing rtl/lang to set fresh
    for tag in ['w:rtl', 'w:lang']:
        for el in list(rpr.findall(qn(tag))):
            rpr.remove(el)
    rtl = OxmlElement('w:rtl')
    rtl.set(qn('w:val'), '1')
    rpr.append(rtl)
    # set language to ar-MA
    lang = OxmlElement('w:lang')
    lang.set(qn('w:val'), 'ar-MA')
    lang.set(qn('w:bidi'), 'ar-MA')
    rpr.append(lang)
 
 
def set_paragraph_rtl(p_element):
    """Ensure the paragraph has bidi (RTL) and right alignment."""
    ppr = p_element.find(qn('w:pPr'))
    if ppr is None:
        ppr = OxmlElement('w:pPr')
        p_element.insert(0, ppr)
    # Set bidi
    bidi = ppr.find(qn('w:bidi'))
    if bidi is None:
        bidi = OxmlElement('w:bidi')
        bidi.set(qn('w:val'), '1')
        # bidi should be early in pPr
        ppr.insert(0, bidi)
 
 
def process_paragraph(p_element, pi):
    """Walk through paragraph children, identify text segments (consecutive
    <w:r> without drawings) and replace their text with translation."""
    # Build list of segments: each segment is a list of run elements.
    segments = []  # list of list[run]
    current = []
    for child in p_element:
        tag = etree.QName(child.tag).localname
        ns = etree.QName(child.tag).namespace
        if tag == 'r' and ns == W and not run_has_drawing(child):
            current.append(child)
        else:
            # any non-text-run breaks segment
            # but include current accumulated if has any text content
            text_so_far = ''.join(run_text_total(r) for r in current)
            if text_so_far.strip():
                segments.append(current)
            else:
                # Even if not strip-worthy, treat as ended segment.
                pass
            current = []
    # last
    text_so_far = ''.join(run_text_total(r) for r in current)
    if text_so_far.strip():
        segments.append(current)
 
    if not segments:
        return False  # no translatable text
 
    rtl_applied = False
    for si, runs in enumerate(segments):
        key = (pi, si)
        if key not in TRANS:
            print(f"WARN: missing translation for {key}")
            continue
        new_text = TRANS[key]
        # Replace text on the first run, clear others
        first = runs[0]
        set_run_text(first, new_text)
        set_run_rtl(first)
        # Make sure first run uses an Arabic-friendly font for complex script
        rpr = first.find(qn('w:rPr'))
        if rpr is not None:
            # set rFonts cs to a font that handles Arabic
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
 
 
# Process all paragraphs (including those inside tables/headers/footers)
def all_paragraph_elements(doc):
    """Yield all <w:p> elements in document, including inside headers/footers."""
    body = doc.element.body
    # main paragraphs
    for p in body.iter(qn('w:p')):
        yield p
    # headers/footers
    for section in doc.sections:
        for hdr in [section.header, section.first_page_header, section.even_page_header]:
            try:
                for p in hdr._element.iter(qn('w:p')):
                    yield p
            except Exception:
                pass
        for ftr in [section.footer, section.first_page_footer, section.even_page_footer]:
            try:
                for p in ftr._element.iter(qn('w:p')):
                    yield p
            except Exception:
                pass
 
 
# We need to map each main-doc paragraph index to a docx paragraph, because
# our translation keys use the index from doc.paragraphs.
processed = 0
for pi, p in enumerate(doc.paragraphs):
    if process_paragraph(p._element, pi):
        processed += 1
 
print(f"Processed {processed} paragraphs")
 
# Also set document-level RTL direction in settings (optional but helpful)
settings = doc.settings.element
# add w:rtlGutter
# (Optional: not strictly needed)
 
doc.save(dst)
print(f"Saved to {dst}")