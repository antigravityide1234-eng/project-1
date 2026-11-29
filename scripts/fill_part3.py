# -*- coding: utf-8 -*-
"""Fill residual rows: 14.x items 4-5, 15/16, 17, 10.10 correction."""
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

def add_rows(t, n):
    for _ in range(n):
        t._tbl.append(copy.deepcopy(t._tbl.tr_lst[-1]))

# ---------------- 14.x extra items (rows 4 and 5)
extra = [
    [['04', 'තරුණයන් සඳහා ඩිජිටල් හා ව්‍යාපාරික පුහුණු වැඩසටහන', '450,000', '40'],
     ['05', 'කුඩා ව්‍යාපාර සඳහා බැංකු ණය සම්බන්ධීකරණ සහාය මධ්‍යස්ථානය', '100,000', '30']],
    [['04', 'පශු සම්පත් සංවර්ධනය හා පශු සෞඛ්‍ය සේවාව', '400,000', '70'],
     ['05', 'කුඩා ජලාශ හා ඇල වේලි ප්‍රතිසංස්කරණය', '800,000', '95']],
    [['04', 'ඩිජිටල් සැපයුම් ජාලය: අලෙවි තොරතුරු හා මිල ගණන් යාවත්කාලීන කිරීම', '150,000', '150'],
     ['05', 'ප්‍රවාහන සේවා සඳහා ගම් මාර්ග ලකුණු කිරීම හා බස් නැවතුම්', '200,000', '341']],
    [['05', 'ප්‍රජා අපද්‍රව්‍ය කොම්පෝස්ට් මධ්‍යස්ථානය', '500,000', '341'],
     ['06', 'ප්‍රජා ශාලාව සඳහා සූර්ය විදුලි පද්ධතිය', '350,000', '341']],
    [['05', 'ක්‍රීඩා දක්ෂතා ප්‍රවර්ධනය හා පුහුණු කඳවුරු', '250,000', '80']],
    [['05', 'ගැබිණි මව්වරුන් හා ළදරුවන්ගේ පෝෂණ සහාය වැඩසටහන', '150,000', '40']],
]
prop = [(i, Table(el, doc)) for i, el in body_tables()
        if len(Table(el, doc).columns) == 4 and 'යෝජනාව' in el_text(el) and len(Table(el, doc).rows) == 6]
for (i, t), rows in zip(prop, extra):
    r = 4
    for item in rows:
        for j, v in enumerate(item):
            cell_set(t.rows[r].cells[j], v, bold=False, highlight=(j >= 1))
        r += 1
    for rr in range(r, 6):
        for j in range(4):
            cell_set(t.rows[rr].cells[j], '', bold=False)

# ---------------- 15/16 second table (16)
tables6 = [(i, Table(el, doc)) for i, el in body_tables()
           if len(Table(el, doc).columns) == 6 and 'අපේක්ෂිත' in el_text(el)]
if len(tables6) >= 2:
    t16 = tables6[1][1]
    add_rows(t16, 1)
    rows16 = [
        ['01', 'මානව සම්පත් සංවර්ධනය', 'ගෘහස්ථ ඵලදායීතාව පිළිබඳව ප්‍රජාව දැනුවත් කිරීම', 'ඵලදායීතාවයෙන් ඉහළ ගෘහ ඒකක', 'ඵලදායිතා ප්‍රවර්ධන නිලධාරි', '2026'],
        ['02', 'සමාජ පරිසරය', 'පවුල් සෞඛ්‍ය නිලධාරි සායන හා පෝෂණ වැඩසටහන්', 'මව් හා ළදරු සෞඛ්‍යය ඉහළ නැංවීම', 'සෞඛ්‍ය වෛද්‍ය නිලධාරි (MOH)', 'කාර්තුමය'],
        ['03', 'ආහාර සුරක්ෂිතතාව', 'කෘෂි ව්‍යාප්ති උපදේශන හා බීජ/පැළ සැපයුම', 'අස්වැන්න වැඩිවීම', 'කෘෂි ව්‍යාප්ති නිලධාරි', 'වාරික'],
        ['04', 'නිෂ්පාදන ආර්ථිකය', 'සමෘද්ධි හා කාන්තා කාර්යාංශයේ සුළු ණය හා පුහුණු වැඩසටහන්', 'කුඩා ව්‍යාපාර ආරම්භය', 'සමෘද්ධි කළමනාකරු', 'අඛණ්ඩ'],
    ]
    for row, vals in zip(t16.rows[1:5], rows16):
        for j, v in enumerate(vals):
            cell_set(row.cells[j], v, bold=False, highlight=(j >= 2))

# ---------------- 17 rows 4-5
t17 = None
for i, el in body_tables():
    if i > 250 and len(Table(el, doc).columns) == 7:
        t17 = Table(el, doc); break
if t17 is not None:
    add_rows(t17, 2)
    extra17 = [
        ['04', 'මානව සම්පත් සංවර්ධනය', 'පරිගණක පුහුණු මධ්‍යස්ථානය', '1,500,000', '120', 'පළාත් අධ්‍යාපන කාර්යාලය / ICTA', 'තරුණ සේවා වියුක්තිය හා ඩිජිටල් පරතරය අවම කරයි'],
        ['05', 'රැකවරණය', 'වැඩිහිටි දිවා සුරැකුම් මධ්‍යස්ථානය', '900,000', '141', 'සමාජ සේවා දෙපාර්තමේන්තුව', 'ජනගහනයෙන් 22%ක් වැඩිහිටියන් වීම'],
    ]
    for row, vals in zip(t17.rows[4:6], extra17):
        for j, v in enumerate(vals):
            cell_set(row.cells[j], v, bold=False, highlight=(j >= 2))

# ---------------- 10.10 transport fix
for i, el in body_tables():
    if 'ප්‍රවාහන මාධ්‍යය' in el_text(el):
        t = Table(el, doc)
        for rr, vals in zip(t.rows[1:4], [['√', '—', '√'], ['', '—', '√'], ['', '√', '']]):
            for j, v in enumerate(vals):
                cell_set(t.rows[t.rows.index(rr) if False else t.rows[rr] is None].cells[j] if False else rr.cells[j + 1], v, bold=False)
        break

doc.save(OUT)
print('part3 done')
