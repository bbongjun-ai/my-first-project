# -*- coding: utf-8 -*-
"""app.src.html 에 SheetJS(xlsx.core.min.js)를 인라인으로 넣어 단일 HTML 생성
사용법: python3 src/build.py <xlsx.core.min.js 경로>"""
import os, sys
here = os.path.dirname(os.path.abspath(__file__))
lib = open(sys.argv[1], encoding='utf-8').read()
assert '</script' not in lib.lower()
src = open(os.path.join(here, 'app.src.html'), encoding='utf-8').read()
out = src.replace('/*@@XLSX_LIBRARY@@*/', lib)
dst = os.path.join(here, '..', '스케줄중복조정_v2.html')
open(dst, 'w', encoding='utf-8').write(out)
print('built', os.path.abspath(dst), len(out.encode('utf-8')), 'bytes')
