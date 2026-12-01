# -*- coding: utf-8 -*-
"""
가상 테스트용 엑셀 파일 생성기 (실제 회사 데이터 사용 안 함)

생성 파일
  1) 테스트_WBS투입시간_기본양식.xlsx   : 1행 헤더 + 날짜 셀(실제 날짜값), WBS/고객사/업무명 세로 병합
  2) 테스트_WBS투입시간_하위열양식.xlsx : 3행 헤더(연월 병합 / 일자 병합 / 정규·연장 하위열), 주계 열 포함
  + expected_*.json : 생성 시점에 계산한 정답 합계 (자동 테스트에서 프로그램 결과와 비교)

사용법: python3 generate_test_excel.py [출력폴더]
"""
import json
import os
import random
import sys
from datetime import date, timedelta

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

OUT = sys.argv[1] if len(sys.argv) > 1 else os.path.dirname(os.path.abspath(__file__))
random.seed(20261201)

EMP = {  # 가상 직원
    "김하늘": ("감사1본부", "매니저"),
    "이서준": ("감사1본부", "시니어"),
    "박지민": ("감사2본부", "시니어"),
    "최유나": ("감사2본부", "스태프"),
    "정도윤": ("세무본부", "이사"),
    "강민서": ("세무본부", "스태프"),
    "조현우": ("컨설팅본부", "매니저"),
    "윤채원": ("컨설팅본부", "스태프"),
    "장태오": ("감사1본부", "스태프"),
    "임소율": ("감사2본부", "매니저"),
}
WBS = [  # (코드, 고객사, 업무명, Engagement, 투입직원)
    ("WBS-24001", "가상전자(주)", "2026 회계감사", "ENG-1001", ["김하늘", "이서준", "박지민", "장태오"]),
    ("WBS-24002", "한빛물산(가상)", "내부통제 검토", "ENG-1002", ["김하늘", "최유나", "임소율"]),
    ("WBS-24003", "미래바이오(가상)", "세무조정", "ENG-2001", ["정도윤", "강민서", "박지민"]),
    ("WBS-24004", "가나다유통(가상)", "M&A 실사", "ENG-3001", ["조현우", "윤채원", "이서준", "임소율"]),
    ("WBS-24005", "(내부)", "사내교육/관리", "INT-0001", ["최유나", "장태오", "윤채원", "강민서"]),
]
LINES = [(w, e) for w in WBS for e in w[4]]  # (wbs tuple, 직원)


def gen_hours(dates):
    """직원별 하루 총량을 정하고 WBS 라인에 배분 -> {line_idx: {date: value}}  value: float 또는 ('text', '3.5') 또는 0"""
    h = {i: {} for i in range(len(LINES))}
    by_emp = {}
    for i, (w, e) in enumerate(LINES):
        by_emp.setdefault(e, []).append(i)
    for e, idxs in by_emp.items():
        for d in dates:
            if d.weekday() >= 5:
                continue
            r = random.random()
            total = 8 if r < 0.55 else (7.5 if r < 0.7 else (6 if r < 0.8 else (4 if r < 0.88 else 0)))
            if total == 0:
                continue
            k = random.choice(idxs)
            if len(idxs) > 1 and random.random() < 0.35:
                k2 = random.choice([x for x in idxs if x != k])
                part = random.choice([0.5, 1, 1.5, 2, 2.5, 3])
                h[k][d] = total - part
                h[k2][d] = part
            else:
                h[k][d] = total
    return h


def line_of(wcode, emp):
    for i, (w, e) in enumerate(LINES):
        if w[0] == wcode and e == emp:
            return i
    raise KeyError((wcode, emp))


def apply_special(h, dates, first):
    """요구 테스트 사례 주입"""
    D = lambda n: first + timedelta(days=n)
    a, b = line_of("WBS-24001", "김하늘"), line_of("WBS-24002", "김하늘")
    h[a][D(0)] = 8; h[b][D(0)] = 3  # 복수 WBS, 하루 11h (8h 초과)
    a, b = line_of("WBS-24001", "이서준"), line_of("WBS-24004", "이서준")
    h[a][D(1)] = 8; h[b][D(1)] = 5.5  # 하루 13.5h (12h 초과)
    a, b = line_of("WBS-24001", "박지민"), line_of("WBS-24003", "박지민")
    for n in range(6, 11):  # 월~금 9 + 2.5 = 57.5h, 토 4h -> 주 61.5h (52h 초과)
        h[a][D(n)] = 9; h[b][D(n)] = 2.5
    h[a][D(11)] = 4
    c = line_of("WBS-24002", "최유나")
    h[c][D(2)] = 2.25; h[c][D(3)] = 1.75; h[c][D(4)] = 0.5  # 소수점
    c = line_of("WBS-24003", "정도윤")
    h[c][D(2)] = ("text", "3.5"); h[c][D(3)] = ("text", "4"); h[c][D(4)] = ("text", " 6 ")  # 숫자형 문자열
    c = line_of("WBS-24004", "조현우")
    h[c][D(2)] = 0; h[c][D(3)] = 0  # 명시적 0
    h[c].pop(D(4), None)  # 빈 셀
    c = line_of("WBS-24005", "장태오")
    h[c][D(5)] = 3  # 주말(토) 투입


def num(v):
    if isinstance(v, tuple):
        return float(v[1].strip())
    return float(v)


def expected(h, dates):
    tot = 0.0
    emp, wbs, day, cells = {}, {}, {}, 0
    for i, (w, e) in enumerate(LINES):
        for d, v in h[i].items():
            x = num(v)
            tot += x
            emp[e] = emp.get(e, 0) + x
            wbs[w[0]] = wbs.get(w[0], 0) + x
            k = d.isoformat()
            day[k] = day.get(k, 0) + x
            cells += 1
    r = lambda m: {k: round(v, 4) for k, v in m.items()}
    return {"total": round(tot, 4), "byEmp": r(emp), "byWbs": r(wbs), "byDate": r(day),
            "employees": len(set(e for _, e in LINES)), "wbs": len(WBS), "valueCells": cells}


thin = Side(style="thin", color="999999")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
HEAD_FILL = PatternFill("solid", fgColor="DDE7F3")
WEEKEND_FILL = PatternFill("solid", fgColor="F2F2F2")
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
WD = "월화수목금토일"


def write_cell(ws, r, c, v):
    cell = ws.cell(r, c)
    if isinstance(v, tuple):
        cell.value = v[1]
        cell.data_type = "s"
    else:
        cell.value = v
    return cell


def merge_blocks(ws, col, start_row):
    r = start_row
    for w in WBS:
        n = len(w[4])
        if n > 1:
            ws.merge_cells(start_row=r, start_column=col, end_row=r + n - 1, end_column=col)
        ws.cell(r, col).alignment = CENTER
        r += n


# ---------------------------------------------------------------- 파일 1: 기본 양식
def build_basic():
    first = date(2026, 12, 1)
    dates = [first + timedelta(days=i) for i in range(31)]
    h = gen_hours(dates)
    apply_special(h, dates, first)
    wb = Workbook()
    ws = wb.active
    ws.title = "투입현황"
    ws["A1"] = "2026년 12월 WBS별 직원 투입시간 (가상 테스트 데이터)"
    ws["A1"].font = Font(bold=True, size=14)
    ws["A2"] = "※ 실제 회사 데이터 아님 / 단위: 시간"
    HR = 3
    heads = ["WBS 코드", "고객사", "업무명", "부서", "직급", "성명", "Engagement"]
    for j, t in enumerate(heads, 1):
        c = ws.cell(HR, j, t); c.fill = HEAD_FILL; c.font = Font(bold=True); c.alignment = CENTER; c.border = BORDER
    D0 = len(heads) + 1
    for k, d in enumerate(dates):
        c = ws.cell(HR, D0 + k, d)
        c.number_format = "m/d"
        c.fill = WEEKEND_FILL if d.weekday() >= 5 else HEAD_FILL
        c.alignment = CENTER; c.border = BORDER; c.font = Font(bold=True)
        ws.column_dimensions[get_column_letter(D0 + k)].width = 6
    TC = D0 + len(dates)
    c = ws.cell(HR, TC, "합계"); c.fill = HEAD_FILL; c.font = Font(bold=True); c.border = BORDER
    r = HR + 1
    for i, (w, e) in enumerate(LINES):
        vals = [w[0], w[1], w[2], EMP[e][0], EMP[e][1], e, w[3]]
        for j, v in enumerate(vals, 1):
            ws.cell(r, j, v).border = BORDER
        rowsum = 0
        for k, d in enumerate(dates):
            cell = ws.cell(r, D0 + k)
            if d in h[i]:
                write_cell(ws, r, D0 + k, h[i][d])
                rowsum += num(h[i][d])
            cell.border = BORDER
            if d.weekday() >= 5:
                cell.fill = WEEKEND_FILL
        ws.cell(r, TC, rowsum).border = BORDER
        r += 1
    # 병합: WBS 코드/고객사/업무명/Engagement 세로 병합 (상위 셀에만 값이 남음)
    for col in (1, 2, 3, 7):
        merge_blocks(ws, col, HR + 1)
    # 합계 행
    ws.cell(r, 1, "합계").font = Font(bold=True)
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=7)
    grand = 0
    for k, d in enumerate(dates):
        s = sum(num(h[i][d]) for i in range(len(LINES)) if d in h[i])
        if s:
            ws.cell(r, D0 + k, s).font = Font(bold=True)
        grand += s
    ws.cell(r, TC, grand).font = Font(bold=True)
    ws.freeze_panes = ws.cell(HR + 1, D0)
    for j, wdt in enumerate([12, 16, 16, 12, 8, 8, 11], 1):
        ws.column_dimensions[get_column_letter(j)].width = wdt
    path = os.path.join(OUT, "테스트_WBS투입시간_기본양식.xlsx")
    wb.save(path)
    exp = expected(h, dates)
    exp["dates"] = len(dates)
    exp["failures"] = 0
    return path, exp


# ---------------------------------------------------------------- 파일 2: 하위 열(정규/연장) 양식
def build_subcols():
    first = date(2026, 11, 30)  # 월요일, 2주
    dates = [first + timedelta(days=i) for i in range(14)]
    h = gen_hours(dates)
    apply_special(h, dates, first)
    bad_line = line_of("WBS-24004", "윤채원")
    bad_day = dates[8]
    wb = Workbook()
    ws = wb.active
    ws.title = "Timesheet"
    ws["A1"] = "WBS 투입시간 (정규/연장 구분) - 가상 테스트 데이터"
    ws["A1"].font = Font(bold=True, size=14)
    R1, R2, R3 = 3, 4, 5  # 연월 / 일자 / 하위열
    heads = ["WBS 코드", "고객사", "업무명", "부서", "직급", "성명", "Engagement"]
    for j, t in enumerate(heads, 1):
        c = ws.cell(R1, j, t); c.fill = HEAD_FILL; c.font = Font(bold=True); c.alignment = CENTER
        ws.merge_cells(start_row=R1, start_column=j, end_row=R3, end_column=j)
    col = len(heads) + 1
    layout = []  # (col, kind, date)
    month_start = {}
    for d in dates:
        ym = (d.year, d.month)
        month_start.setdefault(ym, col)
        ws.cell(R2, col, f"{d.day}({WD[d.weekday()]})")
        ws.merge_cells(start_row=R2, start_column=col, end_row=R2, end_column=col + 1)
        ws.cell(R3, col, "정규"); ws.cell(R3, col + 1, "연장")
        for cc in (col, col + 1):
            for rr in (R2, R3):
                x = ws.cell(rr, cc); x.alignment = CENTER; x.fill = WEEKEND_FILL if d.weekday() >= 5 else HEAD_FILL
            ws.column_dimensions[get_column_letter(cc)].width = 5.5
        layout.append((col, "n", d)); layout.append((col + 1, "o", d))
        col += 2
        if d.weekday() == 6:  # 주계 열 (날짜 아님 -> 제외되어야 함)
            ws.cell(R2, col, "주계"); ws.merge_cells(start_row=R2, start_column=col, end_row=R3, end_column=col)
            layout.append((col, "w", d)); col += 1
        ym_last = ym
    # 연월 행 병합
    yms = sorted(month_start)
    for n, ym in enumerate(yms):
        s = month_start[ym]
        e = (month_start[yms[n + 1]] - 1) if n + 1 < len(yms) else col - 1
        ws.cell(R1, s, f"{ym[0]}년 {ym[1]}월").alignment = CENTER
        ws.cell(R1, s).fill = HEAD_FILL
        if e > s:
            ws.merge_cells(start_row=R1, start_column=s, end_row=R1, end_column=e)
    r = R3 + 1
    first_data = r
    for i, (w, e) in enumerate(LINES):
        for j, v in enumerate([w[0], w[1], w[2], EMP[e][0], EMP[e][1], e, w[3]], 1):
            ws.cell(r, j, v)
        wk = 0
        for c2, kind, d in layout:
            if kind == "w":
                if wk:
                    ws.cell(r, c2, wk)
                wk = 0
                continue
            if d not in h[i]:
                continue
            v = h[i][d]
            x = num(v)
            if kind == "n":
                if isinstance(v, tuple):
                    write_cell(ws, r, c2, v)
                else:
                    ws.cell(r, c2, min(x, 8))
                wk += min(x, 8) if not isinstance(v, tuple) else x
            else:
                if not isinstance(v, tuple) and x > 8:
                    ws.cell(r, c2, round(x - 8, 4))
                    wk += x - 8
        r += 1
    # 의도적 인식 실패 셀 1개 + 하이픈 셀 1개
    for c2, kind, d in layout:
        if d == bad_day and kind == "o":
            ws.cell(first_data + bad_line, c2, "확인필요")
        if d == dates[9] and kind == "o":
            ws.cell(first_data + line_of("WBS-24005", "강민서"), c2, "-")
    for c in (1, 2, 3, 7):
        merge_blocks(ws, c, first_data)
    ws.freeze_panes = ws.cell(first_data, len(heads) + 1)
    # 정규/연장 하위 열로 나뉘어 숫자 셀 수가 (직원,WBS,날짜) 쌍 수보다 많음 -> 실제 숫자 셀 수를 셈
    n_cells = 0
    for rr in range(first_data, first_data + len(LINES)):
        for c2, kind, d in layout:
            v = ws.cell(rr, c2).value
            if kind != "w" and v is not None and v not in ("확인필요", "-"):
                n_cells += 1
    path = os.path.join(OUT, "테스트_WBS투입시간_하위열양식.xlsx")
    wb.save(path)
    exp = expected(h, dates)
    exp["dates"] = len(dates)
    exp["valueCells"] = n_cells
    exp["failures"] = 1
    exp["failureCell"] = {"line": bad_line, "date": bad_day.isoformat(), "text": "확인필요"}
    return path, exp


if __name__ == "__main__":
    os.makedirs(OUT, exist_ok=True)
    for fn, name in ((build_basic, "basic"), (build_subcols, "subcols")):
        p, exp = fn()
        with open(os.path.join(OUT, f"expected_{name}.json"), "w", encoding="utf-8") as f:
            json.dump(exp, f, ensure_ascii=False, indent=1)
        print(p, "total=", exp["total"], "cells=", exp["valueCells"])
