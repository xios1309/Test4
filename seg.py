from docx import Document
from docx.oxml.ns import qn
from lxml import etree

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


doc = Document("C1.docx")

segments = []

for pi, p in enumerate(doc.paragraphs):

    seg_idx = 0
    current_text = []

    for child in p._element:

        tag = etree.QName(child.tag).localname

        if tag == "r":
            texts = []

            for t in child.findall(qn("w:t")):
                if t.text:
                    texts.append(t.text)

            if texts:
                current_text.append("".join(texts))

        else:
            # math, drawing, etc. - extract math content
            if tag == "oMath":
                # Extract math equation and convert to LaTeX
                math_text = walk_omml(child)
                if math_text:
                    current_text.append(math_text)
            else:
                # Other elements (drawings, etc.) break segment
                if current_text:
                    text = "".join(current_text).strip()

                    if text:
                        segments.append({
                            "pi": pi,
                            "si": seg_idx,
                            "text": text
                        })

                    seg_idx += 1
                    current_text = []

    if current_text:
        text = "".join(current_text).strip()

        if text:
            segments.append({
                "pi": pi,
                "si": seg_idx,
                "text": text
            })


with open("C1_segments.txt", "w", encoding="utf-8") as f:
    for s in segments:
        f.write(
            f'P{s["pi"]}.S{s["si"]}: {s["text"]}\n'
        )

# Also create a formatted file like C1_segments_P0-P74.txt
if segments:
    first_p = segments[0]["pi"]
    last_p = segments[-1]["pi"]
    formatted_filename = f"C1_segments_P{first_p}-P{last_p}.txt"
    
    with open(formatted_filename, "w", encoding="utf-8") as f:
        for s in segments:
            pi = s["pi"]
            si = s["si"]
            text = s["text"]
            
            # Write with header format like all_segments.txt
            f.write(f"=== P{pi}.S{si} ===\n")
            f.write(f"{text}\n")
            f.write("\n")
    
    print(f"Segments: {len(segments)}")
    print(f"Created: {formatted_filename}")
else:
    print("Segments:", len(segments))