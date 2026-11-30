# -*- coding: utf-8 -*-
"""
계약서 보수 지급표(구분/지급기한/금액) 추출 - v7 (ABBYY 연계 + 자동감시)
- 드래그 모드:  py 추출엔진.py "폴더 또는 PDF들"
- 자동감시 모드: py 추출엔진.py --watch "감시폴더"
    감시폴더(ABBYY 핫폴더 출력=검색가능PDF)를 계속 지켜보다가, 새 PDF가 들어오면
    자동으로 지급표를 뽑아 '계약서_지급표_정리.xlsx'에 추가하고, 처리한 파일은
    '_처리완료' 폴더로 옮긴다.
전제: PDF는 ABBYY로 '검색가능 PDF'가 되어 있어야 한다(텍스트 레이어 포함).
"""
import os, sys, glob, re, time, shutil

OUTPUT_NAME = "계약서_지급표_정리.xlsx"
DONE_DIR = "_처리완료"
HDR_DEADLINE = ["지급기한", "청구기한", "기한"]
HDR_AMOUNT = ["금액", "공급가", "대금"]
RE_DATE = re.compile(r"\d{4}\s*[년.\-/]\s*\d{1,2}\s*[월.\-/]\s*\d{1,2}\s*일?")
RE_AMOUNT = re.compile(r"(?:₩|\bW\b)?\s*\d[\d,]{2,}\s*원?")
RE_STOP = re.compile(r"^\s*[②-⑳]|^\s*제\s*\d+\s*조|^\s*\(\s*\d+\s*\)|^\s*\d+\s*\.")


def lines_from_words(words, ytol=3.0):
    lines, cur, cur_top = [], [], None
    for w in sorted(words, key=lambda w: w["top"]):
        if cur_top is None or abs(w["top"] - cur_top) <= ytol:
            cur.append(w); cur_top = w["top"] if cur_top is None else cur_top
        else:
            lines.append((cur_top, sorted(cur, key=lambda x: x["x0"]))); cur = [w]; cur_top = w["top"]
    if cur:
        lines.append((cur_top, sorted(cur, key=lambda x: x["x0"])))
    return lines


def extract_from_page(words):
    lines = lines_from_words(words)
    for hi, (_, line) in enumerate(lines):
        joined = "".join(w["text"] for w in line).replace(" ", "")
        if any(k in joined for k in HDR_DEADLINE) and any(k in joined for k in HDR_AMOUNT):
            dl_x = am_x = None
            for w in line:
                t = w["text"].replace(" ", "")
                if dl_x is None and any(k in t for k in HDR_DEADLINE): dl_x = w["x0"]
                if am_x is None and any(k in t for k in HDR_AMOUNT): am_x = w["x0"]
            if dl_x is None or am_x is None or am_x <= dl_x:
                continue
            span = am_x - dl_x
            rows, blanks = [], 0
            for _, line2 in lines[hi + 1:]:
                s = " ".join(w["text"] for w in line2).strip()
                if RE_STOP.match(s):
                    break
                gub, gih, amt = [], [], []
                for w in line2:
                    x = w["x0"]
                    if x < dl_x - span * 0.15: gub.append(w["text"])
                    elif x < am_x - span * 0.20: gih.append(w["text"])
                    else: amt.append(w["text"])
                g = " ".join(gub).strip(); d = " ".join(gih).strip(); a = " ".join(amt).strip()
                has = bool(RE_DATE.search(d)) or bool(RE_AMOUNT.search(a)) or "₩" in a
                if not (g or d or a):
                    blanks += 1
                    if blanks >= 2: break
                    continue
                if has or (g and not d and not a):
                    rows.append((g, d, a)); blanks = 0
                else:
                    blanks += 1
                    if blanks >= 2: break
            if sum(1 for (_, d, a) in rows if RE_DATE.search(d) or RE_AMOUNT.search(a) or "₩" in a) >= 2:
                return rows
    return []


def extract_pdf(path):
    """(상태, 페이지, rows) 반환."""
    import pdfplumber
    textlen = 0
    with pdfplumber.open(path) as pdf:
        for i, page in enumerate(pdf.pages):
            words = page.extract_words(use_text_flow=False, keep_blank_chars=False)
            textlen += len(words)
            got = extract_from_page(words)
            if got:
                return ("정상", i + 1, got)
    if textlen < 5:
        return ("OCR안됨(ABBYY변환필요)", 0, [])
    return ("지급표못찾음", 0, [])


def write_master(out_path, blocks, summary):
    import pandas as pd
    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        start = 0
        for fname, pg, rows in blocks:
            import pandas as pd2
            pd.DataFrame({"◆ %s  (p.%d 지급표)" % (fname, pg): [""]}).to_excel(
                writer, sheet_name="지급표_정리", startrow=start, index=False)
            start += 1
            pd.DataFrame(rows, columns=["구분", "지급기한", "금액"]).to_excel(
                writer, sheet_name="지급표_정리", startrow=start, index=False)
            start += len(rows) + 3
        pd.DataFrame(summary, columns=["계약서", "상태"]).to_excel(
            writer, sheet_name="요약", index=False)


def run_once(pdfs, out_dir):
    out_path = os.path.join(out_dir, OUTPUT_NAME)
    blocks, summary = [], []
    for path in pdfs:
        fname = os.path.basename(path)
        try:
            st, pg, rows = extract_pdf(path)
        except Exception as e:
            summary.append((fname, "오류: %s" % e)); print("  - %s: 오류 %s" % (fname, e)); continue
        if st == "정상":
            blocks.append((fname, pg, rows)); summary.append((fname, "정상 (p.%d, %d행)" % (pg, len(rows))))
            print("  - %s: 지급표 %d행 (p.%d)" % (fname, len(rows), pg))
        else:
            summary.append((fname, st)); print("  - %s: %s" % (fname, st))
    write_master(out_path, blocks, summary)
    print("\n완료! -> %s  (성공 %d건)" % (out_path, len(blocks)))


def watch(folder):
    import pandas as pd  # 사전 로드
    out_path = os.path.join(folder, OUTPUT_NAME)
    done_dir = os.path.join(folder, DONE_DIR)
    os.makedirs(done_dir, exist_ok=True)
    blocks, summary = [], []
    print("자동 감시 시작: %s" % folder)
    print("(ABBYY가 여기에 검색가능 PDF를 넣으면 자동으로 처리합니다. 창을 켜두세요. 종료: Ctrl+C)")
    seen = set()
    while True:
        for path in sorted(glob.glob(os.path.join(folder, "*.pdf"))):
            if path in seen:
                continue
            seen.add(path)
            fname = os.path.basename(path)
            time.sleep(1)  # 파일 쓰기 완료 대기
            try:
                st, pg, rows = extract_pdf(path)
            except Exception as e:
                print("  - %s: 오류 %s (잠시 후 재시도 안 함)" % (fname, e)); continue
            if st == "정상":
                blocks.append((fname, pg, rows)); summary.append((fname, "정상 (p.%d, %d행)" % (pg, len(rows))))
                print("  [+] %s: 지급표 %d행 (p.%d)" % (fname, len(rows), pg))
            else:
                summary.append((fname, st)); print("  [!] %s: %s" % (fname, st))
            try:
                write_master(out_path, blocks, summary)
            except PermissionError:
                print("      (엑셀이 열려 있어 저장 대기 - 닫으면 반영됩니다)")
            try:
                shutil.move(path, os.path.join(done_dir, fname))
            except Exception:
                pass
        time.sleep(4)


def main():
    args = sys.argv[1:]
    if args and args[0] == "--watch":
        folder = args[1].strip('"') if len(args) > 1 else "."
        try:
            import pdfplumber, pandas  # noqa
        except ImportError as e:
            print("[오류] 설치 필요: %s -> '설치.bat' 먼저" % e); input("엔터..."); return
        try:
            watch(folder)
        except KeyboardInterrupt:
            print("\n감시 종료.")
        return

    print("=" * 52); print("  계약서 보수 지급표 추출 (ABBYY 검색가능 PDF용)"); print("=" * 52)
    pdfs, out_dir = [], os.getcwd()
    for a in args:
        a = a.strip('"')
        if os.path.isdir(a):
            pdfs += sorted(glob.glob(os.path.join(a, "*.pdf"))); out_dir = a
        elif a.lower().endswith(".pdf"):
            pdfs.append(a); out_dir = os.path.dirname(a) or out_dir
    pdfs = sorted(dict.fromkeys(pdfs))
    if not pdfs:
        print("\n[안내] 계약서 PDF/폴더를 드래그하세요."); input("\n엔터..."); return
    print("\n대상 PDF: %d개" % len(pdfs))
    try:
        import pdfplumber, pandas  # noqa
    except ImportError as e:
        print("\n[오류] 설치 필요: %s -> '설치.bat' 먼저" % e); input("\n엔터..."); return
    run_once(pdfs, out_dir)
    print("  ※ 금액·기한은 반드시 원본과 대조하세요.")
    input("\n엔터를 누르면 닫힙니다...")


if __name__ == "__main__":
    main()
