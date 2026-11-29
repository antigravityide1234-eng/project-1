# -*- coding: utf-8 -*-
"""Renumber 14.x proposal rows, trim empty rows, complete section 15 table."""
import copy, sys
from docx import Document
from docx.table import Table
from docx.oxml.ns import qn
sys.path.insert(0, 'scripts')
from vdp_lib import cell_set

OUT = 'VDP Format SINHALA - GINIKARAWA 771 - පුරවන ලද.docx'
doc = Document(OUT)

def el_text(el):
    return ''.join(t.text or '' for t in el.iter(qn('w:t')))

def body_tables():
    return [(i, el) for i, el in enumerate(list(doc.element.body)) if el.tag.endswith('}tbl')]

# ---- renumber + trim 14.x tables (4 columns)
for i, el in body_tables():
    t = Table(el, doc)
    if len(t.columns) != 4 or 'යෝජනාව' not in el_text(el):
        continue
    # remove rows where proposal cell is empty (keep header)
    for tr in list(t._tbl.tr_lst)[1:]:
        row = [tr]  # placeholder
        cells = tr.findall(qn('w:tc'))
        txt = ''.join(x.text or '' for x in cells[1].iter(qn('w:t'))).strip() if len(cells) > 1 else ''
        if not txt:
            t._tbl.remove(tr)
    for n, row in enumerate(t.rows[1:], start=1):
        cell_set(row.cells[0], f'{n:02d}', bold=False)

# ---- section 15 table: add the 4th suggestion row
t15 = None
for i, el in body_tables():
    t = Table(el, doc)
    if len(t.columns) == 6 and 'අපේක්ෂිත' in el_text(el) and len(t.rows) == 4:
        t15 = t; break
if t15 is not None:
    t15._tbl.append(copy.deepcopy(t15._tbl.tr_lst[-1]))
    for j, v in enumerate(['04', 'රැකවරණය', 'වැඩිහිටියන්ට සතිපතා ආහාර සහාය හා සෞඛ්‍ය පරීක්ෂාව',
                           'වැඩිහිටි සුබසාධනය හා සෞඛ්‍යය', 'සමෘද්ධි සමිතිය', 'අඛණ්ඩ']):
        cell_set(t15.rows[3].cells[j], v, bold=False, highlight=(j >= 2))

doc.save(OUT)
print('part4 done')
