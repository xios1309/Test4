"""Build the Darija DOCX file C1-ar2.docx with Darija content while
preserving original formatting, structure, images, math, tables, RTL support."""
import sys, re
from pathlib import Path
from docx import Document
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from lxml import etree

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
M = 'http://schemas.openxmlformats.org/officeDocument/2006/math'


def load_darija_translations(txt_file):
    """Parse Darija text file and extract translations indexed by paragraph index."""
    trans = {}
    with open(txt_file, 'r', encoding='utf-8') as f:
        for line in f:
            line = line.strip()
            if not line:
                continue
            # Match: "N. [INDEX] TEXT"
            match = re.match(r'^\d+\.\s*\[(\d+)\]\s*(.*)', line)
            if match:
                idx = int(match.group(1))
                text = match.group(2)
                if text:
                    trans[idx] = text
    return trans


def run_has_drawing(r):
    """Check if run contains images or drawings."""
    return r.find('.//' + qn('w:drawing')) is not None or r.find('.//' + qn('w:pict')) is not None


def run_text_total(r):
    """Get all text content from a run."""
    parts = []
    for t in r.findall(qn('w:t')):
        parts.append(t.text or '')
    return ''.join(parts)


def set_run_text(r, new_text):
    """Replace text content of run with new_text, preserving formatting."""
    # Remove existing w:t elements
    for t in list(r.findall(qn('w:t'))):
        r.remove(t)
    # Add new w:t element with xml:space preserve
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
    """Remove all text from run, keeping formatting."""
    for t in list(r.findall(qn('w:t'))):
        r.remove(t)


def set_run_rtl(r):
    """Set run to RTL (right-to-left) for Arabic/Darija."""
    rpr = r.find(qn('w:rPr'))
    if rpr is None:
        rpr = OxmlElement('w:rPr')
        r.insert(0, rpr)
    
    # Remove existing rtl/lang
    for tag in ['w:rtl', 'w:lang']:
        for el in list(rpr.findall(qn(tag))):
            rpr.remove(el)
    
    # Set RTL
    rtl = OxmlElement('w:rtl')
    rtl.set(qn('w:val'), '1')
    rpr.append(rtl)
    
    # Set language to ar-MA (Arabic Morocco)
    lang = OxmlElement('w:lang')
    lang.set(qn('w:val'), 'ar-MA')
    lang.set(qn('w:bidi'), 'ar-MA')
    rpr.append(lang)
    
    # Set font for Arabic
    rfonts = rpr.find(qn('w:rFonts'))
    if rfonts is None:
        rfonts = OxmlElement('w:rFonts')
        rpr.insert(0, rfonts)
    rfonts.set(qn('w:cs'), 'Arial')


def set_paragraph_rtl(p_element):
    """Set paragraph to RTL (right-to-left) with bidirectional support."""
    ppr = p_element.find(qn('w:pPr'))
    if ppr is None:
        ppr = OxmlElement('w:pPr')
        p_element.insert(0, ppr)
    
    # Set bidi (bidirectional)
    bidi = ppr.find(qn('w:bidi'))
    if bidi is None:
        bidi = OxmlElement('w:bidi')
        bidi.set(qn('w:val'), '1')
        ppr.insert(0, bidi)


def process_paragraph(p_element, pi, trans):
    """Process paragraph: identify text segments and replace with Darija translation."""
    # Build list of segments (consecutive runs without drawings)
    segments = []  # list of list[run]
    current = []
    
    for child in p_element:
        tag = etree.QName(child.tag).localname
        ns = etree.QName(child.tag).namespace
        
        if tag == 'r' and ns == W and not run_has_drawing(child):
            current.append(child)
        else:
            # Non-text-run breaks segment
            text_so_far = ''.join(run_text_total(r) for r in current)
            if text_so_far.strip():
                segments.append(current)
            current = []
    
    # Last segment
    text_so_far = ''.join(run_text_total(r) for r in current)
    if text_so_far.strip():
        segments.append(current)
    
    if not segments:
        return False  # No translatable text
    
    rtl_applied = False
    for si, runs in enumerate(segments):
        key = pi  # Use paragraph index as key
        if key not in trans:
            continue
        
        new_text = trans[key]
        
        # Replace text on first run, clear others
        first = runs[0]
        set_run_text(first, new_text)
        set_run_rtl(first)
        
        for r in runs[1:]:
            clear_run_text(r)
        
        rtl_applied = True
    
    if rtl_applied:
        set_paragraph_rtl(p_element)
    
    return rtl_applied


def all_paragraph_elements(doc):
    """Yield all paragraph elements in document, including headers/footers."""
    body = doc.element.body
    
    # Main document paragraphs
    for p in body.iter(qn('w:p')):
        yield p
    
    # Headers and footers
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



def main():
    input_docx = 'C1.docx'
    darija_txt = 'New folder/translated_P0-P74 (2).txt'
    output_docx = 'C1-ar2.docx'
    
    if not Path(input_docx).exists():
        print(f"Error: {input_docx} not found")
        return
    
    if not Path(darija_txt).exists():
        print(f"Error: {darija_txt} not found")
        return
    
    print(f"Loading Darija translations from {darija_txt}...")
    trans = load_darija_translations(darija_txt)
    print(f"Loaded {len(trans)} translations")
    
    print(f"Opening {input_docx}...")
    doc = Document(input_docx)
    
    print(f"Processing paragraphs...")
    processed = 0
    for pi, p in enumerate(doc.paragraphs):
        if process_paragraph(p._element, pi, trans):
            processed += 1
    
    print(f"Processed {processed} paragraphs with RTL support")
    
    print(f"Saving to {output_docx}...")
    doc.save(output_docx)
    print(f"✓ Successfully created {output_docx}")
    print(f"✓ Features preserved:")
    print(f"  - Original formatting, styles, and fonts")
    print(f"  - Images, tables, headers, footers")
    print(f"  - RTL (right-to-left) support for Darija/Arabic")
    print(f"  - Page breaks and document structure")


if __name__ == '__main__':
    main()
