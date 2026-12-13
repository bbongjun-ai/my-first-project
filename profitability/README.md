# 업무별 수익성 관리

사내 PC 브라우저에서 단독 실행되는 HTML 도구입니다. 9개 시트 원본 Excel을 읽어 Engagement(Lv2, XXXXXXX-XX-XX)별 현황을 보여줍니다.

## 메뉴
- **전체 업무 현황**
  1. 수익: 계약보수 · OPE 청구(수기 입력) · 합계
  2. 비용: Net Revenue(Net Revenue G열) · Billing Gross Amount(Billing L열 또는 P열 선택) · 기타 · 합계
     - 2-1. 기타 비용(수기 입력): IT · TAX · 계리 · 파생 · 공정가치 · 기타 · 합계 → 위 ‘기타’로 연결
  3. 청구: Fee Current(G) + Expense Current(H) = Billing 합계 · Cash Receipts Current Amount(I, VAT 포함 체크 시 ÷1.1) · 현황 = Billing 합계 − Cash Receipts
- **업무별 세부 분석**: 후속 정의

## 집계 규칙
- 각 시트의 Engagement 값에서 앞 3마디(XXXXXXX-XX-XX)를 Lv2 키로 사용하고, 시트별로 먼저 합산한 뒤 결합합니다(상세행 직접 조인 없음).
- Engagement가 비어 있거나 형식이 다른 행(맨 아랫줄 전체 합계 행 등)은 제외하고, 제외 행 수를 화면에 표시합니다.
- 업무에 KRW 외 통화나 복수 통화가 섞이면 ‘통화’ 표시가 붙습니다(환산하지 않음).

## 수기 입력
- 셀 클릭 후 입력, Tab/Shift+Tab 좌우 이동(행 끝에서 다음 행), Enter/↑↓ 상하 이동, Esc 취소.
- 엑셀에서 여러 셀을 복사해 붙여넣으면 선택한 셀부터 화면에 보이는 순서대로 채워집니다.
- 입력값은 이 PC 브라우저(localStorage)에 Engagement 코드 기준으로 자동 저장됩니다.
- [현황 엑셀 내려받기]로 4개 표를 새 xlsx로 저장합니다(원본 불변).

## 보안·원본 보호
- Content-Security-Policy로 모든 외부 통신(fetch, 이미지, 폰트, 폼 전송)을 차단합니다. 파일 내용은 브라우저 탭 밖으로 나가지 않습니다.
- 원본은 브라우저 File API로 읽기만 하며 수정할 수 없습니다. 결과는 항상 새 파일로 다운로드됩니다.

## 처리 규칙 (요약)
- 1행 헤더, 2행부터 데이터. **Excel 열 위치 기준**으로 읽고, 헤더 텍스트는 검증에만 사용합니다.
- 시트명·헤더는 공백/괄호/마침표/대소문자까지 정확히 일치해야 합니다. 공백·대소문자 차이만 있는 경우를 경고로 낮추는 옵션이 있습니다.
- ID 열은 문자열로 읽습니다(앞뒤 공백 제거). 숫자 셀로 저장된 ID는 별도 표시합니다(원본에서 선행 0이 이미 사라졌을 수 있음).
- 날짜: 날짜 서식 serial → YYYY-MM-DD, 문자열은 `YYYY-MM-DD`, `YYYY.MM.DD`, `YYYYMMDD`, `DD.MM.YYYY`, `MM/DD/YYYY` 지원. 실패 셀은 목록화합니다.
- 금액: 숫자 셀 그대로, 문자열은 `1,000-`(SAP 후행 마이너스), `(1,000)` 음수 표기를 지원합니다. 통화열이 있는 시트는 **통화별로만** 합계를 냅니다.
- 시트 간 상세행 조인은 하지 않고, 키 집합 비교로 Lv2/Lv4 수준과 Lv4→Lv2 매핑을 검증합니다.

## 구조
- `src/app.html` — 앱 소스 (스키마 정의 `SCHEMA`가 맨 앞에 있음)
- `vendor/xlsx.full.min.js` — SheetJS Community Edition 0.18.5 (Apache-2.0, `vendor/SHEETJS-LICENSE`)
- `build.py` — 위 둘을 합쳐 단일 파일 `profitability.html` 생성: `python3 build.py`

검증이 통과되면 정규화된 데이터가 `window.PROFIT_DB`에 보관되며, 후속 분석 화면은 이 데이터를 사용합니다.

## 버전 관리
업데이트마다 `수익성관리_vN.html`을 새로 만들고 이전 버전 파일은 그대로 둡니다 (`python3 build.py N`).
- v1: Excel 적재·구조/정합성 검증 화면
- v2: 사이드바 메뉴(전체 업무 현황 / 업무별 세부 분석), 수익·비용(기타 비용)·청구 표, 수기 입력·붙여넣기, VAT 체크
- v3: 단일 통합 표(계약보수·OPE보수 입력 / Net Revenue·OPE·전문가비용·WIP / Billing Fee·Exp·Cash Receipts(행별 VAT)·청구 잔액), 전문가비용 상세 표, 열 필터·정렬, 상위 Lv 묶어보기 1·2·3안, 화면 배율 70% 기본, 표 색상
