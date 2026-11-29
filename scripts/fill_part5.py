# -*- coding: utf-8 -*-
"""Fix section 15 row order and 10.10 ticks."""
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

# ---- section 15 table
for el in list(doc.element.body):
    if not el.tag.endswith('}tbl'):
        continue
    t = Table(el, doc)
    if len(t.columns) == 6 and 'අපේක්ෂිත' in el_text(el) and 'ඩෙංගු' in el_text(el):
        for tr in list(t._tbl.tr_lst)[1:]:
            t._tbl.remove(tr)
        rows = [
            ['සමාජ පරිසරය', 'ඩෙංගු මර්දන ශ්‍රමදාන වැඩසටහන මාසිකව ක්‍රියාත්මක කිරීම', 'ඩෙංගු රෝගීන් අවම වීම', 'ප්‍රජා සංවර්ධන සභාව', '2026 අප්‍රේල්–දෙසැම්බර්'],
            ['සැපයුම් ජාලය', 'ගම් මාර්ග දෙපස හා පොදු ස්ථාන පිරිසිදු කිරීම', 'ආරක්ෂිත හා පිරිසිදු පරිසරය', 'තරුණ සමාජය', 'කාර්තුමය'],
            ['ආහාර සුරක්ෂිතතාව', 'ගෙවතු වගා තරඟයක් හා ප්‍රදර්ශනයක්', 'පවුල් 100ක ගෙවතු වගාව', 'කාන්තා සංවර්ධන සමිතිය', '2026 මැයි–ඔක්තෝබර්'],
            ['රැකවරණය', 'වැඩිහිටියන්ට සතිපතා ආහාර සහාය හා සෞඛ්‍ය පරීක්ෂාව', 'වැඩිහිටි සුබසාධනය හා සෞඛ්‍යය', 'සමෘද්ධි සමිතිය', 'අඛණ්ඩ'],
        ]
        for n, vals in enumerate(rows, start=1):
            t._tbl.append(copy.deepcopy(t._tbl.tr_lst[-1]))
            row = t.rows[n]
            cell_set(row.cells[0], f'{n:02d}', bold=False)
            for j, v in enumerate(vals):
                cell_set(row.cells[j + 1], v, bold=False, highlight=True)
        break

# ---- 10.10 ticks
for el in list(doc.element.body):
    if el.tag.endswith('}tbl'):
        t = Table(el, doc)
        if 'ප්‍රවාහන මාධ්‍යය' in el_text(el):
            for j, v in enumerate(['', '—', '']):
                cell_set(t.rows[2].cells[j + 1], v, bold=False)
            for j, v in enumerate(['', '√', '']):
                cell_set(t.rows[3].cells[j + 1], v, bold=False)
            break

doc.save(OUT)
print('part5 done')
