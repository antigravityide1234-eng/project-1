#!/usr/bin/env python3
"""Rebuild the filled VDP document from the original template.

Usage:  python3 scripts/build_vdp.py
Output: VDP Format SINHALA - GINIKARAWA 771 - පුරවන ලද.docx
"""
import subprocess, sys, os

HERE = os.path.dirname(os.path.abspath(__file__))
steps = ['fill_vdp.py', 'fill_part2.py', 'fill_part3.py', 'fill_part4.py',
         'fill_part5.py', 'fill_part6.py', 'fill_part7.py', 'fill_part8.py',
         'fix_numbering_order.py', 'fill_part9.py', 'fill_part10.py']
for s in steps:
    print('---', s)
    subprocess.check_call([sys.executable, os.path.join(HERE, s)], cwd=os.path.dirname(HERE))
print('done')
