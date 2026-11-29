from docx import Document
from docx.oxml.ns import qn

OUT = 'VDP Format SINHALA - GINIKARAWA 771 - පුරවන ලද.docx'
doc = Document(OUT)
numbering = doc.part.numbering_part.element
abstracts = numbering.findall(qn('w:abstractNum'))
nums = numbering.findall(qn('w:num'))
cleanup = numbering.findall(qn('w:numIdMacAtCleanup'))
# reorder: all abstractNum, then all num, then cleanup
for el in abstracts + nums + cleanup:
    numbering.remove(el)
for el in abstracts:
    numbering.append(el)
for el in nums:
    numbering.append(el)
for el in cleanup:
    numbering.append(el)
doc.save(OUT)
print('reordered', len(abstracts), len(nums))
