# -*- coding: utf-8 -*-
"""Remove template instruction paragraphs left in the body."""
from docx import Document
from docx.oxml.ns import qn

OUT = 'VDP Format SINHALA - GINIKARAWA 771 - පුරවන ලද.docx'
doc = Document(OUT)

def el_text(el):
    return ''.join(t.text or '' for t in el.iter(qn('w:t')))

removed = 0
for el in list(doc.element.body):
    if el.tag.endswith('}p'):
        t = el_text(el).strip()
        if t.startswith('(ග්‍රාමීය ප්‍රජාවද ඇතුළත්ව'):
            el.getparent().remove(el); removed += 1
        elif t == '(√ ලකුණ යොදන්න)':
            el.getparent().remove(el); removed += 1

doc.save(OUT)
print('removed', removed)
