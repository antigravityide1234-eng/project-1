# -*- coding: utf-8 -*-
"""Turn the 14.x category lines + 1.3 headings into proper bullet lists."""
from docx import Document
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph
import docx.opc.constants as C

OUT = 'VDP Format SINHALA - GINIKARAWA 771 - පුරවන ලද.docx'
doc = Document(OUT)

def el_text(el):
    return ''.join(t.text or '' for t in el.iter(qn('w:t')))

# ---- load numbering part (optional but allows a real bullet definition)
try:
    numbering_el = doc.part.numbering_part.element
except Exception:
    numbering_el = None

BULLET_NUMID = None
if numbering_el is not None:
    abs_ids = [int(a.get(qn('w:abstractNumId'))) for a in numbering_el.findall(qn('w:abstractNum'))]
    new_abs = max(abs_ids) + 1 if abs_ids else 0
    abs_xml = f'''<w:abstractNum xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" w:abstractNumId="{new_abs}">
      <w:multiLevelType w:val="hybridMultilevel"/>
      <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/>
        <w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr>
        <w:rPr><w:rFonts w:ascii="Iskoola Pota" w:hAnsi="Iskoola Pota" w:cs="Iskoola Pota"/></w:rPr></w:lvl>
    </w:abstractNum>'''
    from lxml import etree
    numbering_el.append(etree.fromstring(abs_xml))
    num_ids = [int(n.get(qn('w:numId'))) for n in numbering_el.findall(qn('w:num'))]
    new_num = max(num_ids) + 1 if num_ids else 1
    num_xml = f'''<w:num xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" w:numId="{new_num}">
      <w:abstractNumId w:val="{new_abs}"/></w:num>'''
    numbering_el.append(etree.fromstring(num_xml))
    BULLET_NUMID = new_num

CATEGORY = {
    'ජීවනෝපාය සංවර්ධන යෝජනා', 'ව්‍යවසාය සංවර්ධන යෝජනා', 'නිපුණතා හා ධාරිතා සංවර්ධන යෝජනා',
    'විකල්ප ආදායම් උත්පාදන යෝජනා', 'අගය එකතු කිරීමේ ව්‍යාපෘති යෝජනා', 'නවෝත්පාදන ව්‍යාපෘති යෝජනා',
    'කෘෂිකාර්මික, සත්ත්ව නිෂ්පාදන, ධීවර හා වැවිලි බෝග වගාව ආශ්‍රිත යෝජනා',
    'පසු අස්වනු හානි අවම කිරීමට අදාළ යෝජනා', 'වගා හානි අවම කිරීමට අදාළ යෝජනා',
    'ප්‍රාථමික සේවා සඳහා ප්‍රවේශයට අදාළ යෝජනා', 'මාර්ග පද්ධති සංවර්ධනයට අදාළ යෝජනා',
    'ගබඩා සහ එකතු කිරීමේ මධ්‍යස්ථාන සංවර්ධනය', 'ප්‍රවාහන සේවා සඳහා ප්‍රවේශයට අදාළ යෝජනා',
    'අලෙවිකරණය සහ වෙළඳ කටයුතුවලට අදාළ යෝජනා',
    'ඩිජිටල් සැපයුම් ජාල, මූල්‍ය හා ආයතනික ජාල සංවර්ධනය සඳහා යෝජනා',
    'විදුලි පහසුකම්වලට අදාළ යෝජනා', 'ජල පහසුකම්වලට අදාළ යෝජනා',
    'ක්‍රීඩා හා විනෝදාස්වාදයට අදාළ යෝජනා', 'සංස්කෘතික හා ආගමික පහසුකම් සම්බන්ධ යෝජනා',
    'සෞඛ්‍ය හා සනීපාරක්ෂක පහසුකම් සම්බන්ධ යෝජනා', 'පළාත් පාලන සේවා සම්බන්ධ යෝජනා',
    'නේවාසික ඉඩම්වලට අදාළ යෝජනා', 'නිවාස පහසුකම් සම්බන්ධ යෝජනා',
    'සන්නිවේදන පහසුකම්වලට අදාළ යෝජනා', 'අධ්‍යාපනයට ඇති ප්‍රවේශය වැඩිදියුණු කිරීම සඳහා යෝජනා',
    'පාසල් පහසුකම් සංවර්ධන යෝජනා', 'මිනිස් වන සත්ව ගැටුම් අවම කිරීම සඳහා යෝජනා',
    'නිෂ්පාදන ආර්ථිකය', 'ආහාර සුරක්ෂිතතාව', 'සැපයුම් ජාල සංවර්ධනය හා ප්‍රවේශය',
    'සමාජ පරිසරය', 'මානව සම්පත් සංවර්ධනය', 'රැකවරණය',
}

def make_bullet(p):
    pPr = p._p.get_or_add_pPr()
    for old in pPr.findall(qn('w:numPr')):
        pPr.remove(old)
    numPr = pPr.makeelement(qn('w:numPr'), {})
    ilvl = pPr.makeelement(qn('w:ilvl'), {qn('w:val'): '0'})
    numId = pPr.makeelement(qn('w:numId'), {qn('w:val'): str(BULLET_NUMID)})
    numPr.append(ilvl); numPr.append(numId)
    pPr.insert(0, numPr)
    p.paragraph_format.left_indent = None
    p.paragraph_format.first_line_indent = None

count = 0
for el in list(doc.element.body):
    if el.tag.endswith('}p'):
        t = el_text(el).strip()
        base = t.split('(')[0].strip()
        if BULLET_NUMID and (t in CATEGORY or base in CATEGORY
                             or (len(t) > 60 and t.startswith(('තොරතුරු තාක්ෂණ', 'අධ්‍යාපනයේ ගුණාත්මක',
                                                               'උසස් අධ්‍යාපනයට', 'වෘත්තීය අධ්‍යාපන',
                                                               'කුසලතා පූර්ණ', 'සමාජ අන්තර්කරණය',
                                                               'සමාජ සුරක්ෂිතතාවය', 'ප්‍රජා යටිතල',
                                                               'මහජන ආරක්ෂාවට', 'කෘෂිකාර්මික, සත්ත්ව')))):
            make_bullet(Paragraph(el, doc))
            count += 1

doc.save(OUT)
print('bulleted', count, 'numId', BULLET_NUMID)
