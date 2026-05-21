import sys
from pathlib import Path
from docx import Document

M_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/math'

def walk_omml(element):
    """Recursively convert OMML elements to LaTeX."""
    tag = element.tag.split('}')[-1] if '}' in element.tag else element.tag
    
    if tag == 'oMath':
        return ''.join(walk_omml(child) for child in element)
    
    elif tag == 'r':
        # math run
        return ''.join(walk_omml(child) for child in element)
    
    elif tag == 't':
        # math text
        return element.text if element.text else ''
    
    elif tag == 'f':
        # fraction
        num = element.find(f'{{{M_NS}}}num')
        den = element.find(f'{{{M_NS}}}den')
        num_str = walk_omml(num) if num is not None else ''
        den_str = walk_omml(den) if den is not None else ''
        return f"\\frac{{{num_str}}}{{{den_str}}}"
    
    elif tag in ['num', 'den', 'sub', 'sup', 'e', 'lim', 'deg']:
        # subexpression wrappers
        return ''.join(walk_omml(child) for child in element)
    
    elif tag == 'sSub':
        # subscript
        base = element.find(f'{{{M_NS}}}e')
        sub = element.find(f'{{{M_NS}}}sub')
        base_str = walk_omml(base) if base is not None else ''
        sub_str = walk_omml(sub) if sub is not None else ''
        return f"{base_str}_{{{sub_str}}}"
    
    elif tag == 'sSup':
        # superscript
        base = element.find(f'{{{M_NS}}}e')
        sup = element.find(f'{{{M_NS}}}sup')
        base_str = walk_omml(base) if base is not None else ''
        sup_str = walk_omml(sup) if sup is not None else ''
        return f"{base_str}^{{{sup_str}}}"
    
    elif tag == 'sSubSup':
        # subscript and superscript
        base = element.find(f'{{{M_NS}}}e')
        sub = element.find(f'{{{M_NS}}}sub')
        sup = element.find(f'{{{M_NS}}}sup')
        base_str = walk_omml(base) if base is not None else ''
        sub_str = walk_omml(sub) if sub is not None else ''
        sup_str = walk_omml(sup) if sup is not None else ''
        return f"{base_str}_{{{sub_str}}}^{{{sup_str}}}"
    
    elif tag == 'd':
        # delimiter (parentheses, brackets, braces)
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
        
        # Escape curly braces for LaTeX
        if beg == '{': beg = '\\{'
        if end == '}': end = '\\}'
        
        e = element.find(f'{{{M_NS}}}e')
        e_str = walk_omml(e) if e is not None else ''
        return f"\\left{beg}{e_str}\\right{end}"
    
    elif tag == 'acc':
        # accent
        acc_char = '^'
        accPr = element.find(f'{{{M_NS}}}accPr')
        if accPr is not None:
            chr_node = accPr.find(f'{{{M_NS}}}chr')
            if chr_node is not None:
                acc_char = chr_node.get(f'{{{M_NS}}}val') or '^'
        
        # Map accent character to LaTeX command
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
        # n-ary operator (like sum, integral)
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
        # matrix
        rows = []
        for mr in element.findall(f'{{{M_NS}}}mr'):
            row_cells = []
            for cell in mr.findall(f'{{{M_NS}}}e'):
                row_cells.append(walk_omml(cell))
            rows.append(' & '.join(row_cells))
        return '\\begin{matrix} ' + ' \\\\ '.join(rows) + ' \\end{matrix}'
        
    elif tag == 'limLow':
        # limit low
        e = element.find(f'{{{M_NS}}}e')
        lim = element.find(f'{{{M_NS}}}lim')
        e_str = walk_omml(e) if e is not None else ''
        lim_str = walk_omml(lim) if lim is not None else ''
        return f"\\lim_{{{lim_str}}} {{{e_str}}}"
        
    elif tag == 'limUpp':
        # limit high
        e = element.find(f'{{{M_NS}}}e')
        lim = element.find(f'{{{M_NS}}}lim')
        e_str = walk_omml(e) if e is not None else ''
        lim_str = walk_omml(lim) if lim is not None else ''
        return f"\\bar_{{{lim_str}}} {{{e_str}}}"
        
    elif tag == 'rad':
        # radical
        deg = element.find(f'{{{M_NS}}}deg')
        e = element.find(f'{{{M_NS}}}e')
        e_str = walk_omml(e) if e is not None else ''
        if deg is not None and len(deg) > 0:
            deg_str = walk_omml(deg)
            return f"\\sqrt[{deg_str}]{{{e_str}}}"
        else:
            return f"\\sqrt{{{e_str}}}"
            
    else:
        # Fallback recursive processing
        return ''.join(walk_omml(child) for child in element)


def get_full_paragraph_text(paragraph):
    """
    Extract text from a paragraph, including text inside math (OMML) elements.
    Converts OMML equations into clean LaTeX.
    """
    parts = []
    
    def traverse(node):
        tag = node.tag.split('}')[-1] if '}' in node.tag else node.tag
        if tag == 'oMath':
            # Convert math element to LaTeX
            parts.append(walk_omml(node))
        elif tag == 't':
            if node.text:
                parts.append(node.text)
        else:
            for child in node:
                traverse(child)
                
    traverse(paragraph._element)
    return ''.join(parts).strip()


# Determine input file: use first command-line argument, or default to 'ss.docx'
if len(sys.argv) > 1:
    src = sys.argv[1]
else:
    src = 'ss.docx'
    # Fallback to C1.docx if ss.docx doesn't exist
    if not Path(src).exists() and Path('C1.docx').exists():
        src = 'C1.docx'

# Read the DOCX file
try:
    doc = Document(src)
except Exception as e:
    print(f"Error: Could not open '{src}'. {e}")
    sys.exit(1)

# Extract all non-empty paragraphs with LaTeX equation support
text_paragraphs = []
for pi, p in enumerate(doc.paragraphs):
    text = get_full_paragraph_text(p)
    if text:
        text_paragraphs.append((pi, text))

# Calculate range for the filename
total = len(text_paragraphs)
start_range = 1
end_range = total

# Use the name of the input file to name the output file
input_name = Path(src).stem
output_filename = f"{input_name}_paragraphs_{start_range}-{end_range}.txt"

# Write paragraphs with [index] prefix to the output file (one per line, no blank lines)
with open(output_filename, 'w', encoding='utf-8') as f:
    for pi, para in text_paragraphs:
        f.write(f"[{pi}] {para}\n")

print(f"Successfully extracted {total} paragraphs to {output_filename}")
