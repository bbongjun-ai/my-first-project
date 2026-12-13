#!/usr/bin/env python3
"""사용법: python3 build.py <버전번호>  (예: python3 build.py 3 → 수익성관리_v3.html)
src/app.html 에 vendor/xlsx.full.min.js 를 인라인하여 단일 HTML(profitability.html)을 생성한다.
인터넷이 차단된 사내 PC에서도 파일 하나만 복사해 더블클릭으로 실행할 수 있도록 하기 위함."""
import sys
from pathlib import Path
ver = int(sys.argv[1])
here = Path(__file__).resolve().parent
app = (here / 'src' / 'app.html').read_text(encoding='utf-8')
lib = (here / 'vendor' / 'xlsx.full.min.js').read_text(encoding='utf-8')
assert '</script' not in lib.lower()
marker = '/* XLSX_LIB_PLACEHOLDER */'
assert app.count(marker) == 1
app = app.replace('@@VERSION@@', f'v{ver}')
out = app.split(marker)
(here / f'수익성관리_v{ver}.html').write_text(out[0] + lib + out[1], encoding='utf-8')
print('built', here / f'수익성관리_v{ver}.html')
