# 업무별 수익성 관리 — Excel 적재·검증 도구 (1단계)

사내 PC의 브라우저에서 단독 실행되는 HTML 도구입니다. 9개 시트로 된 원본 Excel을 읽어 구조를 검증하고,
행 수·합계·중복 키·시트 간 키 수준·기준정보 정합성을 점검합니다. 분석 화면은 후속 요구사항으로 추가합니다.

## 사용법
1. `profitability.html` 파일 하나를 사내 PC에 복사한 뒤 Chrome/Edge로 엽니다 (설치·인터넷 불필요).
2. Excel 파일을 끌어다 놓거나 클릭해서 선택합니다.
3. 결과 확인 후 필요하면 **검증 결과 Excel 저장**(`ValidationReport_*.xlsx`) / **정규화 데이터 Excel 저장**(`NormalizedData_*.xlsx`)을 누릅니다.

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
