# -*- coding: utf-8 -*-
"""VDP template helpers: safe text replacement that preserves Sinhala run formatting."""
import copy
from docx.oxml.ns import qn
from docx.shared import Pt

W = qn  # shorthand


def _mk_rpr_highlight(run, color='yellow'):
    rPr = run._element.get_or_add_rPr()
    for old in rPr.findall(qn('w:highlight')):
        rPr.remove(old)
    hl = rPr.makeelement(qn('w:highlight'), {qn('w:val'): color})
    rPr.append(hl)


def cell_set(cell, text, bold=None, highlight=False, color='yellow'):
    """Replace the whole visible content of a table cell with `text`,
    keeping the formatting of the first existing run."""
    ps = cell.paragraphs
    for extra in ps[1:]:
        extra._p.getparent().remove(extra._p)
    p = cell.paragraphs[0]
    runs = p.runs
    if runs:
        first = runs[0]
        for r in runs[1:]:
            r._r.getparent().remove(r._r)
        first.text = text
        if bold is not None:
            first.bold = bold
        if highlight:
            _mk_rpr_highlight(first, color)
        return first
    r = p.add_run(text)
    if bold is not None:
        r.bold = bold
    if highlight:
        _mk_rpr_highlight(r, color)
    return r


def cell_add_line(cell, text, highlight=False):
    """Append a new paragraph line to a cell (for multi-line cells)."""
    p = cell.add_paragraph()
    r = p.add_run(text)
    if highlight:
        _mk_rpr_highlight(r)
    return p


def para_set(p, text, highlight=False):
    runs = p.runs
    if runs:
        first = runs[0]
        for r in runs[1:]:
            r._r.getparent().remove(r._r)
        first.text = text
        if highlight:
            _mk_rpr_highlight(first)
        return first
    r = p.add_run(text)
    if highlight:
        _mk_rpr_highlight(r)
    return r


def clone_paragraph_after(ref_p, text, highlight=False):
    """Deep-copy a paragraph (keeps style/formatting) and put it right after,
    then replace its text."""
    new_p = copy.deepcopy(ref_p._p)
    ref_p._p.addnext(new_p)
    from docx.text.paragraph import Paragraph
    p = Paragraph(new_p, ref_p._parent)
    para_set(p, text, highlight=highlight)
    return p


def set_cell_vertical(cell, val='center'):
    tcPr = cell._tc.get_or_add_tcPr()
    for old in tcPr.findall(qn('w:vAlign')):
        tcPr.remove(old)
    tcPr.append(tcPr.makeelement(qn('w:vAlign'), {qn('w:val'): val}))


def shade(cell, color='FFF2CC'):
    tcPr = cell._tc.get_or_add_tcPr()
    for old in tcPr.findall(qn('w:shd')):
        tcPr.remove(old)
    tcPr.append(tcPr.makeelement(qn('w:shd'), {qn('w:val'): 'clear',
                                              qn('w:color'): 'auto',
                                              qn('w:fill'): color}))


def row_cells_text(row):
    return [c.text.strip() for c in row.cells]


def find_table(doc, first_row_contains, index=0):
    """Find the n-th table whose first row contains all given strings."""
    found = 0
    for t in doc.tables:
        if not t.rows:
            continue
        head = ' | '.join(row_cells_text(t.rows[0]))
        if all(s in head for s in first_row_contains):
            if found == index:
                return t
            found += 1
    return None


def find_row(table, label, col=0):
    for r in table.rows:
        if label in r.cells[col].text:
            return r
    return None


def show_cell_format(doc, table_idx, row, col):
    c = doc.tables[table_idx].rows[row].cells[col]
    for p in c.paragraphs:
        print('  para align', p.alignment, 'runs:', [(r.text, r.font.name, r.font.size, r.bold) for r in p.runs])


# ---------------- paragraph-level helpers (paragraphs sit directly in body) -------
from docx.text.paragraph import Paragraph


def body_paragraph_after(p):
    """Return a Paragraph wrapper for the next sibling if it is a <w:p>, else None."""
    nxt = p._p.getnext()
    if nxt is None or not nxt.tag.endswith('}p'):
        return None
    return Paragraph(nxt, p._parent)


def insert_paragraph_after(p, text='', style_from=None, highlight=False, size=None,
                          bold=None, color=None, align=None, space_before=None):
    """Insert a new body paragraph after `p` (deep-copies p for formatting by default)."""
    src = style_from if style_from is not None else p
    new = copy.deepcopy(src._p)
    p._p.addnext(new)
    para = Paragraph(new, p._parent)
    para_set(para, text, highlight=highlight)
    for r in para.runs:
        if size is not None:
            r.font.size = Pt(size)
        if bold is not None:
            r.bold = bold
        if color is not None:
            r.font.color.rgb = color
    if align is not None:
        para.alignment = align
    if space_before is not None:
        para.paragraph_format.space_before = Pt(space_before)
    return para
