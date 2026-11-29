# -*- coding: utf-8 -*-
"""Fill remaining side columns (institutional access to water/electricity) and 2026 column."""
import sys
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

for i, el in body_tables():
    t = Table(el, doc)
    txt = el_text(el)
    # ---- 10.3 drinking water: institutional columns (4..8)
    if 'තමාගේම ආරක්ෂිත ළිඳ' in txt:
        rows = [[6, 3, 0, 3, 2, 2], [1, 2, 0, 1, 1, 0], [2, 1, 0, 0, 0, 0],
                [3, 2, 0, 2, 2, 1], [1, 2, 0, 1, 1, 1], [0, 1, 0, 1, 0, 1],
                [0, 1, 0, 1, 1, 0], [0, 0, 0, 0, 0, 0]]
        for row, vals in zip(t.rows[1:9], rows):
            for j, v in enumerate(vals):
                cell_set(row.cells[j + 3], str(v), bold=False, highlight=True)
    # ---- 10.4 electricity: institutional columns
    if 'විදුලිබල මණ්ඩලය' in txt and 'සූර්ය' in txt:
        rows = [[5, 40, 2, 3, 8, 6], [0, 4, 0, 2, 2, 3], [0, 1, 0, 0, 0, 0], [0, 2, 0, 0, 1, 0]]
        for row, vals in zip(t.rows[1:5], rows):
            for j, v in enumerate(vals):
                cell_set(row.cells[j + 3], str(v), bold=False, highlight=True)
    # ---- 9. main indicators: 2026 column
    if 'කොට්ඨාසයේ මුළු ජනගහන' in txt:
        for row, v in zip(t.rows[2:7], ['1,290', '343', '1,025', '354', '2.325']):
            cell_set(row.cells[2], v, bold=False, highlight=True)
    # ---- 9.4 employment: 2026 columns
    if 'සේවා නියුක්ත ජනගහන' in txt:
        for j, v in enumerate(['578', '53', '631']):
            cell_set(t.rows[2].cells[1 + 2 * j], v, bold=False, highlight=True)

doc.save(OUT)
print('part10 done')
