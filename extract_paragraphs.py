"""
Extract text from C1.docx and save paragraphs to a text file.
Each paragraph is prefixed with [index] on a separate line.
Includes support for equations (OMML to LaTeX conversion).
Output: C1_paragraphs_1-X.txt where X is the total number of paragraphs.
"""

from docx import Document
from pathlib import Path

M_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/math'


def walk_omml(element):
    """Recursively convert OMML elements to LaTeX."""
    tag = element.tag.split('}')[-1] if '}' in element.tag else element.tag
    
    if tag == 'oMath':
        return ''.join(walk_omml(child) for child in element)
    
    elif tag == 'r':
        return ''.join(walk_omml(child) for child in element)
    
    elif tag == 't':
        return element.text if element.text else ''
    
    elif tag == 'f':
        num = element.find(f'{{{M_NS}}}num')
        den = element.find(f'{{{M_NS}}}den')
        num_str = walk_omml(num) if num is not None else ''
        den_str = walk_omml(den) if den is not None else ''
        return f"\\frac{{{num_str}}}{{{den_str}}}"
    
    elif tag in ['num', 'den', 'sub', 'sup', 'e', 'lim', 'deg']:
        return ''.join(walk_omml(child) for child in element)
    
    elif tag == 'sSub':
        base = element.find(f'{{{M_NS}}}e')
        sub = element.find(f'{{{M_NS}}}sub')
        base_str = walk_omml(base) if base is not None else ''
        sub_str = walk_omml(sub) if sub is not None else ''
        return f"{base_str}_{{{sub_str}}}"
    
    elif tag == 'sSup':
        base = element.find(f'{{{M_NS}}}e')
        sup = element.find(f'{{{M_NS}}}sup')
        base_str = walk_omml(base) if base is not None else ''
        sup_str = walk_omml(sup) if sup is not None else ''
        return f"{base_str}^{{{sup_str}}}"
    
    elif tag == 'sSubSup':
        base = element.find(f'{{{M_NS}}}e')
        sub = element.find(f'{{{M_NS}}}sub')
        sup = element.find(f'{{{M_NS}}}sup')
        base_str = walk_omml(base) if base is not None else ''
        sub_str = walk_omml(sub) if sub is not None else ''
        sup_str = walk_omml(sup) if sup is not None else ''
        return f"{base_str}_{{{sub_str}}}^{{{sup_str}}}"
    
    elif tag == 'd':
        beg = '('
        end = ')'
        dPr = element.find(f'{{{M_NS}}}dPr')
        if dPr is not None:
            beg_node = dPr.find(f'{{{M_NS}}}begChr')
            if beg_node is not None:
                beg = beg_node.get(f'{{{M_NS}}}val') or '('
            end_node = dPr.find(f'{{{M_NS}}}endChr')
            if end_node is not None:
                end = end_node.get(f'{{{M_NS}}}val') or ')'
        
        if beg == '{': beg = '\\{'
        if end == '}': end = '\\}'
        
        e = element.find(f'{{{M_NS}}}e')
        e_str = walk_omml(e) if e is not None else ''
        return f"\\left{beg}{e_str}\\right{end}"
    
    elif tag == 'acc':
        acc_char = '^'
        accPr = element.find(f'{{{M_NS}}}accPr')
        if accPr is not None:
            chr_node = accPr.find(f'{{{M_NS}}}chr')
            if chr_node is not None:
                acc_char = chr_node.get(f'{{{M_NS}}}val') or '^'
        
        if acc_char in ['^', '̂', '\u0302', '\u02c6']:
            cmd = 'widehat'
        elif acc_char in ['¯', '\u0304', '\u0305', '-']:
            cmd = 'bar'
        elif acc_char in ['~', '\u0303', '\u02dc']:
            cmd = 'tilde'
        elif acc_char in ['.', '\u0307']:
            cmd = 'dot'
        elif acc_char in ['..', '\u0308']:
            cmd = 'ddot'
        elif acc_char in ['→', '⃗', '\u2192', '\u0301']:
            cmd = 'vec'
        else:
            cmd = 'widehat'
            
        e = element.find(f'{{{M_NS}}}e')
        e_str = walk_omml(e) if e is not None else ''
        return f"\\{cmd}{{{e_str}}}"
        
    elif tag == 'nary':
        op_char = '∑'
        naryPr = element.find(f'{{{M_NS}}}naryPr')
        if naryPr is not None:
            chr_node = naryPr.find(f'{{{M_NS}}}chr')
            if chr_node is not None:
                op_char = chr_node.get(f'{{{M_NS}}}val') or '∑'
        
        if op_char == '∑':
            op_latex = r'\sum'
        elif op_char == '∫':
            op_latex = r'\int'
        elif op_char == '∏':
            op_latex = r'\prod'
        else:
            op_latex = op_char
            
        sub = element.find(f'{{{M_NS}}}sub')
        sup = element.find(f'{{{M_NS}}}sup')
        e = element.find(f'{{{M_NS}}}e')
        
        res = op_latex
        if sub is not None:
            res += f'_{{{walk_omml(sub)}}}'
        if sup is not None:
            res += f'^{{{walk_omml(sup)}}}'
        if e is not None:
            res += f' {{{walk_omml(e)}}}'
        return res
        
    elif tag == 'm':
        rows = []
        for mr in element.findall(f'{{{M_NS}}}mr'):
            row_cells = []
            for cell in mr.findall(f'{{{M_NS}}}e'):
                row_cells.append(walk_omml(cell))
            rows.append(' & '.join(row_cells))
        return '\\begin{matrix} ' + ' \\\\ '.join(rows) + ' \\end{matrix}'
        
    elif tag == 'limLow':
        e = element.find(f'{{{M_NS}}}e')
        lim = element.find(f'{{{M_NS}}}lim')
        e_str = walk_omml(e) if e is not None else ''
        lim_str = walk_omml(lim) if lim is not None else ''
        return f"\\lim_{{{lim_str}}} {{{e_str}}}"
        
    elif tag == 'limUpp':
        e = element.find(f'{{{M_NS}}}e')
        lim = element.find(f'{{{M_NS}}}lim')
        e_str = walk_omml(e) if e is not None else ''
        lim_str = walk_omml(lim) if lim is not None else ''
        return f"\\bar_{{{lim_str}}} {{{e_str}}}"
        
    elif tag == 'rad':
        deg = element.find(f'{{{M_NS}}}deg')
        e = element.find(f'{{{M_NS}}}e')
        e_str = walk_omml(e) if e is not None else ''
        if deg is not None and len(deg) > 0:
            deg_str = walk_omml(deg)
            return f"\\sqrt[{deg_str}]{{{e_str}}}"
        else:
            return f"\\sqrt{{{e_str}}}"
            
    else:
        return ''.join(walk_omml(child) for child in element)


def get_full_paragraph_text(paragraph):
    """Extract text including math (OMML) elements, converting to LaTeX."""
    parts = []
    
    def traverse(node):
        tag = node.tag.split('}')[-1] if '}' in node.tag else node.tag
        if tag == 'oMath':
            parts.append(walk_omml(node))
        elif tag == 't':
            if node.text:
                parts.append(node.text)
        else:
            for child in node:
                traverse(child)
                
    traverse(paragraph._element)
    return ''.join(parts).strip()


def extract_paragraphs(docx_file):
    """Extract non-empty paragraphs from a DOCX file, including equations."""
    doc = Document(docx_file)
    paragraphs = []
    
    for para in doc.paragraphs:
        text = get_full_paragraph_text(para)
        if text:
            paragraphs.append(text)
    
    return paragraphs


def save_paragraphs_to_file(paragraphs, output_file):
    """Save paragraphs to a text file with [index] prefix."""
    with open(output_file, 'w', encoding='utf-8') as f:
        for idx, para in enumerate(paragraphs):
            f.write(f"{idx + 1}. [{idx}] {para}\n")
    
    return len(paragraphs)


def main():
    # Input file
    input_file = 'C1.docx'
    
    if not Path(input_file).exists():
        print(f"Error: {input_file} not found in current directory.")
        return
    
    print(f"Reading {input_file}...")
    paragraphs = extract_paragraphs(input_file)
    
    # Generate output filename
    total = len(paragraphs)
    output_file = f"C1_paragraphs_1-{total}.txt"
    
    print(f"Saving {total} paragraphs to {output_file}...")
    save_paragraphs_to_file(paragraphs, output_file)
    
    print(f"✓ Successfully extracted {total} paragraphs to {output_file}")


if __name__ == '__main__':
    main()
