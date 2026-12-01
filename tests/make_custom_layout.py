# -*- coding: utf-8 -*-
"""테스트용: 기본양식을 '비표준 머리글 + 열 순서 변경' 양식으로 변환 (원본 파일은 읽기만 함)
사용법: python3 make_custom_layout.py <기본양식.xlsx> <출력.xlsx> [shift]"""
import sys
from openpyxl import Workbook, load_workbook
src, dst = sys.argv[1], sys.argv[2]
shift = len(sys.argv) > 3 and sys.argv[3] == 'shift'
ws0 = load_workbook(src).active
HR = 3
rename = {'WBS 코드': 'Charge', '고객사': 'Account', '업무명': 'Desc', '부서': 'Org', '직급': 'Lvl', '성명': 'Resource', 'Engagement': 'EngNo'}
order = ['성명', '부서', '직급', 'WBS 코드', '고객사', '업무명', 'Engagement']
heads = [ws0.cell(HR, c).value for c in range(1, 8)]
off = 1 if shift else 0
colmap = {heads.index(h) + 1: order.index(h) + 1 + off for h in order}
for c in range(8, ws0.max_column + 1):
    colmap[c] = c + off
wb = Workbook(); ws = wb.active; ws.title = 'Sheet1'
if shift:
    ws.cell(HR, 1, 'Memo')
for r in range(1, ws0.max_row + 1):
    for c, nc in colmap.items():
        v = ws0.cell(r, c).value
        if r == HR and isinstance(v, str):
            v = rename.get(v, v)
        if v is not None:
            x = ws.cell(r, nc, v)
            if r == HR and c >= 8 and c < ws0.max_column:
                x.number_format = 'm/d'
            if r > HR and isinstance(v, str) and ws0.cell(r, c).data_type == 's':
                x.data_type = 's'
for m in ws0.merged_cells.ranges:
    if m.min_col == m.max_col and m.min_col in colmap and m.min_col <= 7:
        nc = colmap[m.min_col]
        ws.merge_cells(start_row=m.min_row, start_column=nc, end_row=m.max_row, end_column=nc)
wb.save(dst)
