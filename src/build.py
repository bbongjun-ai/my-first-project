# -*- coding: utf-8 -*-
"""app.src.html 에 SheetJS를 인라인으로 넣어 단일 HTML 생성
사용법: python3 src/build.py src/vendor/xlsx.core.min.js 스케줄중복조정_v3.html"""
import os, sys
here = os.path.dirname(os.path.abspath(__file__))
lib = open(sys.argv[1], encoding='utf-8').read()
assert '</script' not in lib.lower()
src = open(os.path.join(here, 'app.src.html'), encoding='utf-8').read()
dst = os.path.join(here, '..', sys.argv[2])
open(dst, 'w', encoding='utf-8').write(src.replace('/*@@XLSX_LIBRARY@@*/', lib))
print('built', os.path.abspath(dst))
