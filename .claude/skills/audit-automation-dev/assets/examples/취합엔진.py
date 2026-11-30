# -*- coding: utf-8 -*-
"""
기준 양식 구조(스키마) 기반 회신 취합 - v4
흐름:
  1) 기준파일에서 '양식 구조'를 먼저 추출한다.
     - 서식형: 라벨(항목) 옆(오른쪽)의 빈 칸이 각자의 입력칸.
     - 표형:   헤더행의 각 항목이 컬럼, 그 아래가 입력행.
  2) 각 회신파일에서 그 입력칸 값만 읽어, 기준 양식의 컬럼을 '그대로 유지'하며 취합.
     -> 아무도 안 채운 항목도 빈 열로 남는다(양식과 1:1).
결과 xlsx 3시트: [취합표] 구조기반 취합 · [변경상세] 바뀐 셀 전체 · [요약] 파일별 상태
파일명에 기준/원본/템플릿 있는 것이 기준파일. 나머지 .xlsx/.xlsm은 회신.
"""
import os, sys, glob, re
from collections import Counter
from datetime import datetime, date, time

BASE_KEYS = ["기준", "원본", "서식", "양식", "템플릿"]
OUTPUT_NAME = "취합결과.xlsx"
NOTE_RE = re.compile(r"^\s*[※*]|주의|참고사항")


def _num(s):
    t = str(s).replace(",", "").strip()
    if re.match(r"^0\d", t):
        return None
    try:
        f = float(t)
        return int(f) if f.is_integer() else f
    except Exception:
        return None


def norm(v):
    if v is None:
        return ""
    if isinstance(v, str):
        s = v.strip()
        if s == "":
            return ""
        n = _num(s)
        return n if n is not None else s
    if isinstance(v, float) and v.is_integer():
        return int(v)
    if isinstance(v, (datetime, date, time)):
        return str(v)
    return v


def disp(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        return int(v)
    return v


def load_cells(path):
    """({sheet:{(r,c):value}}, [순서]) — 회신파일용(read_only). 값 우선, 없으면 수식원문."""
    from openpyxl import load_workbook
    wbv = load_workbook(path, data_only=True, read_only=True)
    wbf = load_workbook(path, data_only=False, read_only=True)
    fsheets = {ws.title: ws for ws in wbf.worksheets}
    out, order = {}, []
    for ws in wbv.worksheets:
        order.append(ws.title)
        cells = {}
        for ri, row in enumerate(ws.iter_rows(), 1):
            for ci, cell in enumerate(row, 1):
                v = cell.value
                if v is not None and not (isinstance(v, str) and v.strip() == ""):
                    cells[(ri, ci)] = v
        fws = fsheets.get(ws.title)
        if fws is not None:
            for ri, row in enumerate(fws.iter_rows(), 1):
                for ci, cell in enumerate(row, 1):
                    v = cell.value
                    if isinstance(v, str) and v.startswith("=") and (ri, ci) not in cells:
                        cells[(ri, ci)] = v
        out[ws.title] = cells
    wbv.close(); wbf.close()
    return out, order


def load_base(path):
    """기준파일: ({sheet:{(r,c):val}}, [순서], {sheet:set(가로병합앵커(r,c))})."""
    from openpyxl import load_workbook
    wb = load_workbook(path, data_only=True)
    cells, order, wide = {}, [], {}
    for ws in wb.worksheets:
        order.append(ws.title)
        d = {}
        for row in ws.iter_rows():
            for cell in row:
                v = cell.value
                if v is not None and not (isinstance(v, str) and v.strip() == ""):
                    d[(cell.row, cell.column)] = v
        cells[ws.title] = d
        w = set()
        for mr in ws.merged_cells.ranges:
            if mr.max_col > mr.min_col:   # 가로로 병합(제목/구획머리 가능성)
                w.add((mr.min_row, mr.min_col))
        wide[ws.title] = w
    wb.close()
    return cells, order, wide


def _labels(cells):
    return {(r, c): v for (r, c), v in cells.items() if isinstance(v, str) and v.strip()}


def _clean(v):
    return v.strip().rstrip(":： ")


def nearest_label(bcells, r, c):
    """입력셀(r,c)의 라벨을 기준에서 찾는다. 왼쪽 vs 위쪽 중 더 가까운 것 채택(서식형/표형 자동)."""
    from openpyxl.utils import get_column_letter
    left = up = None
    for cc in range(c - 1, 0, -1):
        v = bcells.get((r, cc))
        if isinstance(v, str) and v.strip():
            left = (c - cc, _clean(v), (r, cc)); break
    for rr in range(r - 1, 0, -1):
        v = bcells.get((rr, c))
        if isinstance(v, str) and v.strip():
            up = (r - rr, _clean(v), (rr, c)); break
    if left and (not up or left[0] <= up[0]):
        return left[1], "left", left[2]
    if up:
        return up[1], "up", up[2]
    return "%s%d" % (get_column_letter(c), r), "none", (r, c)


def _sig(cells):
    return {(r, c, v) for (r, c), v in cells.items() if isinstance(v, str) and v.strip()}


def pair_sheets(base, base_order, ret, ret_order):
    pairing, used = {}, set()
    retsig = {s: _sig(ret[s]) for s in ret_order}
    for s in base_order:
        if s in ret:
            pairing[s] = ret[s]; used.add(s)
    for s in base_order:
        if s in pairing:
            continue
        bs = _sig(base[s]); best, bestn = None, 0
        for rs in ret_order:
            if rs in used:
                continue
            n = len(bs & retsig[rs])
            if n > bestn:
                bestn, best = n, rs
        pairing[s] = ret[best] if (best and bestn > 0) else {}
        if best and bestn > 0:
            used.add(best)
    return pairing


def diff_file(base, base_order, ret, ret_order):
    """감사추적/경고용 전체 셀 diff: (sheet,r,c,base_v,new_v,kind)."""
    changes = []
    pairing = pair_sheets(base, base_order, ret, ret_order)
    for sheet in base_order:
        bcells = base[sheet]; rcells = pairing.get(sheet, {})
        for (r, c) in (set(bcells) | set(rcells)):
            bv, rv = bcells.get((r, c)), rcells.get((r, c))
            if norm(bv) == norm(rv):
                continue
            kind = "신규입력" if norm(bv) == "" else ("삭제" if norm(rv) == "" else "수정")
            changes.append((sheet, r, c, bv, rv, kind))
    return changes, pairing


def _put(d, label, val):
    k, n = label, 2
    while k in d:
        k = "%s#%d" % (label, n); n += 1
    d[k] = val
    return k


def collect(base, changes):
    """변경셀들을 기준 라벨 기준으로 취합. 반환 (records, coord{label:(sheet,r,c)})."""
    form, tabrows, coord = {}, {}, {}
    for (sheet, r, c, bv, rv, kind) in changes:
        if norm(rv) == "":
            continue
        label, dr, lc = nearest_label(base[sheet], r, c)
        if dr == "up":
            k = _put(tabrows.setdefault((sheet, r), {}), label, disp(rv))
        else:
            k = _put(form, label, disp(rv))
        coord.setdefault(k, (sheet,) + tuple(lc))
    recs = []
    if form:
        recs.append(form)
    for key in sorted(tabrows):
        recs.append(tabrows[key])
    return recs, coord


def main():
    args = [a.strip('"') for a in sys.argv[1:]]
    folders = [a for a in args if os.path.isdir(a)]
    folder = folders[0] if folders else (os.path.dirname(args[0]) if args else os.getcwd())

    print("=" * 52); print("  기준 양식 회신 취합 (v5)"); print("=" * 52)
    print("대상 폴더:", folder)

    cand_glob = glob.glob(os.path.join(folder, "*.xlsx")) + glob.glob(os.path.join(folder, "*.xlsm"))
    all_xlsx = [p for p in sorted(cand_glob)
                if os.path.isfile(p) and not os.path.basename(p).startswith("~$")
                and os.path.basename(p) != OUTPUT_NAME]
    xls_old = [p for p in glob.glob(os.path.join(folder, "*.xls")) if os.path.isfile(p)]
    if xls_old:
        print("\n[주의] 구형 .xls는 처리 못 함(누락). .xlsx로 저장 후 다시:", 
              ", ".join(os.path.basename(p) for p in xls_old))
    candidates = [p for p in all_xlsx if any(k in os.path.basename(p) for k in BASE_KEYS)]
    if not candidates:
        print("\n[오류] 기준파일 못 찾음. 파일명에 '기준' 또는 '서식'을 넣으세요.")
        print("  예: 기준_출장비신청.xlsx"); input("\n엔터..."); return
    strong = [p for p in candidates if any(k in os.path.basename(p) for k in ["기준", "원본", "템플릿"])]
    base_path = (strong or candidates)[0]
    returns = [p for p in all_xlsx if p != base_path]
    print("\n기준파일:", os.path.basename(base_path))
    others = [p for p in candidates if p != base_path]
    if others:
        print("   (이 파일들도 회신으로 처리:", ", ".join(os.path.basename(p) for p in others) + ")")
    if not returns:
        print("\n[안내] 회신파일이 없습니다."); input("\n엔터..."); return
    print("회신파일: %d개\n" % len(returns))

    try:
        from openpyxl import Workbook, load_workbook  # noqa
    except ImportError:
        print("[오류] openpyxl 필요 -> '설치.bat' 먼저"); input("엔터..."); return
    try:
        base, base_order, wide = load_base(base_path)
    except Exception as e:
        print("\n[오류] 기준파일을 열 수 없습니다(열려있거나 손상): %s" % e); input("\n엔터..."); return

    output_rows, summary, detail = [], [], []
    label_order, seen, label_coord = [], set(), {}
    from openpyxl.utils import get_column_letter
    for rp in returns:
        fname = os.path.splitext(os.path.basename(rp))[0]
        try:
            ret, ret_order = load_cells(rp)
        except Exception as e:
            summary.append((fname, 0, "열기오류")); output_rows.append((fname, {}))
            detail.append((fname, "", "", "", str(e), "오류")); print("  - %s: 열기오류" % fname); continue
        ch, pairing = diff_file(base, base_order, ret, ret_order)
        for (sheet, r, c, bv, rv, kind) in ch:
            detail.append((fname, sheet, "%s%d" % (get_column_letter(c), r), disp(bv), disp(rv), kind))
        recs, coord = collect(base, ch)
        for k, cc in coord.items():
            if k not in seen:
                seen.add(k); label_order.append(k); label_coord[k] = cc
        if not recs:
            recs = [{}]
        for rec in recs:
            output_rows.append((fname, rec))
        textchg = sum(1 for x in ch if x[5] in ("수정", "삭제")
                      and isinstance(norm(x[3]), str) and norm(x[3]) != "")
        status = "구조 어긋남 의심" if textchg >= 2 else "정상"
        print("  - %s: 취합 %d행%s" % (fname, len(recs), "  <구조 어긋남 의심>" if status != "정상" else ""))
        summary.append((fname, len(ch), status))

    # 컬럼 순서 = 기준파일 라벨 위치(시트,행,열) 순 → 양식 순서 그대로
    label_order.sort(key=lambda k: label_coord.get(k, ("", 9999, 9999)))
    schema_order = label_order
    print("\n취합 항목(컬럼) %d개: %s" % (len(schema_order),
          ", ".join(schema_order[:15]) + (" ..." if len(schema_order) > 15 else "")))

    # ── 결과 엑셀 ──
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    GREEN = "2BAE86"; WARN = "C0392B"
    thin = Side(style="thin", color="D5DBDF"); box = Border(left=thin, right=thin, top=thin, bottom=thin)
    hf = Font(name="맑은 고딕", size=10.5, bold=True, color="FFFFFF")
    nf = Font(name="맑은 고딕", size=10)
    ctr = Alignment(horizontal="center", vertical="center", wrap_text=True)
    lft = Alignment(horizontal="left", vertical="center", wrap_text=True)

    def header(ws, cols):
        for i, h in enumerate(cols, 1):
            cl = ws.cell(row=1, column=i, value=h)
            cl.font = hf; cl.fill = PatternFill("solid", fgColor=GREEN); cl.alignment = ctr; cl.border = box
        ws.row_dimensions[1].height = 26

    wb = Workbook()
    ws = wb.active; ws.title = "취합표"
    cols = ["담당자(회신파일)"] + schema_order   # 옵션A: 기준 항목 전부, 빈 열도 유지
    header(ws, cols)
    for ri, (fname, rec) in enumerate(output_rows, start=2):
        ws.cell(row=ri, column=1, value=fname).font = nf
        ws.cell(row=ri, column=1).border = box; ws.cell(row=ri, column=1).alignment = lft
        for ci, label in enumerate(schema_order, start=2):
            cl = ws.cell(row=ri, column=ci, value=rec.get(label, ""))
            cl.font = nf; cl.border = box; cl.alignment = lft
    ws.column_dimensions["A"].width = 24
    for ci in range(2, len(cols) + 1):
        ws.column_dimensions[get_column_letter(ci)].width = 16
    ws.freeze_panes = "B2"

    ws2 = wb.create_sheet("변경상세")
    header(ws2, ["회신파일", "시트", "셀", "기준값", "변경값", "구분"])
    for ri, row in enumerate(detail, start=2):
        for ci, v in enumerate(row, 1):
            cl = ws2.cell(row=ri, column=ci, value=v); cl.font = nf; cl.border = box; cl.alignment = lft
    for col, wd in zip("ABCDEF", [22, 12, 8, 16, 18, 12]):
        ws2.column_dimensions[col].width = wd
    ws2.freeze_panes = "A2"

    ws3 = wb.create_sheet("요약")
    header(ws3, ["회신파일", "변경건수", "상태"])
    for ri, (fn, cnt, st) in enumerate(summary, start=2):
        for ci, v in enumerate((fn, cnt, st), 1):
            cl = ws3.cell(row=ri, column=ci, value=v); cl.border = box
            cl.alignment = lft if ci == 1 else ctr
            cl.font = Font(name="맑은 고딕", size=10, bold=(ci == 3 and st != "정상"),
                           color=(WARN if st != "정상" else "222222"))
    for col, wd in zip("ABC", [24, 12, 18]):
        ws3.column_dimensions[col].width = wd
    ws3.freeze_panes = "A2"

    out_path = os.path.join(folder, OUTPUT_NAME)
    try:
        wb.save(out_path)
    except PermissionError:
        print("\n[오류] '%s'가 열려 있어요. 닫고 다시 실행하세요." % OUTPUT_NAME); input("엔터..."); return
    print("\n완료! -> %s" % out_path)
    print("  · [취합표] 기준 양식 항목을 컬럼으로 고정(빈 항목도 열 유지)")
    print("  · [변경상세] 바뀐 셀 전체  · [요약] 파일별 상태")
    warns = [s[0] for s in summary if s[2] != "정상"]
    if warns:
        print("  ※ 확인 필요:", ", ".join(warns))
    input("\n엔터를 누르면 닫힙니다...")


def _safe_main():
    import traceback
    try:
        main()
    except SystemExit:
        raise
    except BaseException:
        tb = traceback.format_exc()
        print("\n[치명적 오류] 처리 중 예외가 발생했어요:\n")
        print(tb)
        try:
            here = os.path.dirname(os.path.abspath(__file__))
            with open(os.path.join(here, "_오류로그.txt"), "w", encoding="utf-8") as f:
                f.write(tb)
            print("오류 내용을 '_오류로그.txt'로 저장했어요. 이 파일을 보내주세요.")
        except Exception:
            pass
        try:
            input("\n엔터를 누르면 닫힙니다...")
        except Exception:
            pass


if __name__ == "__main__":
    _safe_main()
