// 자동 테스트: node tests/run_tests.js
// - 테스트 엑셀 업로드 → 인식 결과를 생성기 정답(expected_*.json)과 비교
// - 중복/초과 판정, 수정·이동·Undo/Redo, 다운로드 후 재업로드 왕복, 열 매핑 저장/자동적용, 외부 통신 여부 확인
const {chromium} = require('playwright');
const path = require('path');
const fs = require('fs');
const {execFileSync} = require('child_process');

const ROOT = path.resolve(__dirname, '..');
const HTML = 'file://' + path.join(ROOT, '스케줄중복조정_v2.html');
const TD = path.join(ROOT, 'test_data');
const OUT = process.env.TEST_OUT || path.join(ROOT, 'tests', 'out');
fs.mkdirSync(OUT, {recursive: true});

let pass = 0, fail = 0;
const ok = (cond, msg) => { if (cond) { pass++; console.log('  ✔ ' + msg); } else { fail++; console.log('  ✖ ' + msg); } };
const near = (a, b) => Math.abs(a - b) < 1e-6;

let upN = 0;
async function upload(page, file) {
  // 이 테스트 환경의 Playwright가 한글 경로의 파일 첨부를 전달하지 못해 ASCII 이름으로 복사 후 업로드
  const tmp = path.join(OUT, `upload_${++upN}.xlsx`);
  fs.copyFileSync(file, tmp);
  await page.setInputFiles('#fileInput', tmp);
  await page.waitForFunction(n => window.App.S.A && window.App.S.fileName === n, path.basename(tmp), {timeout: 15000});
  await page.waitForTimeout(150);
}
const snapshot = page => page.evaluate(() => {
  const S = App.S, A = S.A;
  if (A.fatal) return {fatal: true, errors: A.errors};
  const byEmp = {}, byWbs = {}, byDate = {}; let total = 0;
  for (const l of S.lines) for (const d in (S.h0[l.id] || {})) {
    const v = S.h0[l.id][d]; total += v;
    byEmp[l.name] = (byEmp[l.name] || 0) + v; byWbs[l.wbs] = (byWbs[l.wbs] || 0) + v; byDate[d] = (byDate[d] || 0) + v;
  }
  return {stats: A.stats, checks: A.checks.map(c => ({name: c.name, ok: c.ok, lv: c.lv})), failures: A.failures.map(f => ({a: f.a, raw: f.raw, name: f.name, date: f.date})),
    errors: A.errors, warns: A.warns, infos: A.infos, byEmp, byWbs, byDate, total};
});

function compareExpected(s, exp, label) {
  ok(!s.fatal, `${label}: 분석 성공`);
  ok(near(s.stats.totalQ / 10000, exp.total), `${label}: 전체 합계 ${s.stats.totalQ / 10000} = 정답 ${exp.total}`);
  ok(near(s.stats.rawQ / 10000, exp.total), `${label}: 원본 셀 직접 합계 = 정답`);
  ok(s.stats.employees === exp.employees, `${label}: 직원 수 ${s.stats.employees} = ${exp.employees}`);
  ok(s.stats.wbs === exp.wbs, `${label}: WBS 수 ${s.stats.wbs} = ${exp.wbs}`);
  ok(s.stats.dates === exp.dates, `${label}: 날짜 수 ${s.stats.dates} = ${exp.dates}`);
  ok(s.stats.valueCells === exp.valueCells, `${label}: 투입시간 셀 수 ${s.stats.valueCells} = ${exp.valueCells}`);
  ok(s.stats.failures === exp.failures, `${label}: 인식 실패 ${s.stats.failures} = ${exp.failures}`);
  const cmp = (a, b) => Object.keys(b).every(k => near(a[k] || 0, b[k])) && Object.keys(a).every(k => near(a[k], b[k] || 0));
  ok(cmp(s.byEmp, exp.byEmp), `${label}: 직원별 합계 전부 일치 (${Object.keys(exp.byEmp).length}명)`);
  ok(cmp(s.byWbs, exp.byWbs), `${label}: WBS별 합계 전부 일치`);
  ok(cmp(s.byDate, exp.byDate), `${label}: 날짜별 합계 전부 일치 (${Object.keys(exp.byDate).length}일)`);
  const errChecks = s.checks.filter(c => c.lv === 'err' && c.name !== '숫자 인식 실패');
  ok(errChecks.every(c => c.ok), `${label}: 합계 대조 검증(원본=직원=WBS=날짜=행, 셀 단위 누락/중복) 모두 통과`);
}

(async () => {
  const browser = await chromium.launch();
  const ctx = await browser.newContext({acceptDownloads: true, viewport: {width: 1500, height: 900}});
  const page = await ctx.newPage();
  const errors = [], external = [];
  page.on('pageerror', e => errors.push(e.message));
  page.on('console', m => { if (m.type() === 'error') errors.push(m.text()); });
  page.on('request', r => { const u = r.url(); if (!/^(file|data|blob):/.test(u)) external.push(u); });
  await page.goto(HTML);
  await page.screenshot({path: path.join(OUT, '00_welcome.png')});

  // ---------------- 1. 기본 양식 ----------------
  console.log('\n[1] 기본 양식 (세로 병합 WBS, 날짜값 머리글, 합계 열/행)');
  const exp1 = JSON.parse(fs.readFileSync(path.join(TD, 'expected_basic.json'), 'utf8'));
  await upload(page, path.join(TD, '테스트_WBS투입시간_기본양식.xlsx'));
  let s = await snapshot(page);
  compareExpected(s, exp1, '기본');
  ok(s.checks.some(c => /엑셀 합계 행/.test(c.name) && c.ok), '기본: 엑셀 합계 행 = 날짜별 합계');
  ok(s.checks.some(c => /행 합계 열/.test(c.name) && c.ok), '기본: 엑셀 행 합계 열 = 행별 합계');
  ok(s.infos.some(t => /세로 병합 셀 값을 하위 행에 연결/.test(t)), '기본: 병합 WBS 코드 하위 행 연결 안내');
  ok(s.infos.some(t => /문자 형식 숫자 셀 3개/.test(t)), '기본: 숫자 형태 문자열 3셀 변환');
  const zeros = await page.evaluate(() => { const l = App.S.lines.find(x => x.name === '조현우' && x.wbs === 'WBS-24004'); return [App.S.h0[l.id]['2026-12-03'], App.S.h0[l.id]['2026-12-04'], '2026-12-05' in App.S.h0[l.id]]; });
  ok(zeros[0] === 0 && zeros[1] === 0 && zeros[2] === false, '기본: 명시적 0은 0으로, 빈 셀은 값 없음으로 구분');
  const dec = await page.evaluate(() => { const l = App.S.lines.find(x => x.name === '최유나' && x.wbs === 'WBS-24002'); return [App.S.h0[l.id]['2026-12-03'], App.S.h0[l.id]['2026-12-04'], App.S.h0[l.id]['2026-12-05']]; });
  ok(dec[0] === 2.25 && dec[1] === 1.75 && dec[2] === 0.5, `기본: 소수점 2.25/1.75/0.5 정확히 인식 (${dec})`);
  // 중복 판정
  const ov = await page.evaluate(() => { App.compute(); const V = App.view(); const O = App.overlapData(V); return {
    d: O.days.filter(x => x.lv).map(x => ({n: x.e.name, d: x.d, v: x.v / 1e4, lv: x.lv})), w: O.weeks.map(x => ({n: x.e.name, w: x.w, v: x.v / 1e4}))}; });
  const f = (n, d) => ov.d.find(x => x.n === n && x.d === d);
  ok(f('김하늘', '2026-12-01') && f('김하늘', '2026-12-01').v === 11 && f('김하늘', '2026-12-01').lv === 'o8', '중복: 김하늘 12/1 복수 WBS 8+3=11h → 8h 초과');
  ok(f('이서준', '2026-12-02') && f('이서준', '2026-12-02').v === 13.5 && f('이서준', '2026-12-02').lv === 'o12', '중복: 이서준 12/2 8+5.5=13.5h → 12h 초과 강조');
  const wk = ov.w.find(x => x.n === '박지민' && x.w === '2026-12-07');
  ok(wk && wk.v === 61.5, `중복: 박지민 12/7 주간 ${wk && wk.v}h → 52h 초과`);
  for (const t of ['validate', 'dash', 'sched', 'overlap']) { await page.evaluate(t => App.switchTab(t), t); await page.waitForTimeout(150); await page.screenshot({path: path.join(OUT, `1_${t}.png`), fullPage: t !== 'sched'}); }

  // ---------------- 2. 스케줄 조정 ----------------
  console.log('\n[2] 스케줄 조정 (수정 / 이동 / WBS 간 조정 / Undo / Redo / 자동 조정안)');
  const r2 = await page.evaluate(() => {
    const S = App.S, out = {};
    const tot = () => { App.compute(); let t = 0; for (const v of S.idx.lineTot.values()) t += v; return t / 1e4; };
    const t0 = tot();
    const a = S.lines.find(x => x.name === '김하늘' && x.wbs === 'WBS-24002'), b = S.lines.find(x => x.name === '김하늘' && x.wbs === 'WBS-24001');
    // 날짜 이동: 12/1 WBS-24002 3h -> 12/2
    const before2 = (S.h[a.id]['2026-12-02'] || 0);
    App.moveHours(a.emp, a.id, '2026-12-01', a.id, '2026-12-02', 3, '테스트 이동');
    out.moved = [S.h[a.id]['2026-12-01'], S.h[a.id]['2026-12-02'] - before2, tot() === t0];
    App.compute(); out.day1 = S.idx.empDay.get(a.emp)['2026-12-01'] / 1e4;
    // WBS 간 이동: 12/1 WBS-24001 2h -> WBS-24002 같은 날
    App.moveHours(b.emp, b.id, '2026-12-01', String(a.id), '2026-12-01', 2, '');
    out.wbsMove = [S.h[b.id]['2026-12-01'], S.h[a.id]['2026-12-01'], tot() === t0];
    // 직접 수정
    App.applyOp({type: '직접 수정', changes: [{lineId: b.id, date: '2026-12-01', after: 4.5}]});
    out.edit = S.h[b.id]['2026-12-01'];
    out.logLen = S.log.length; out.changed = App.changedCells().length;
    App.undo(); out.undo1 = S.h[b.id]['2026-12-01'];
    App.undo(); App.undo(); out.undoAll = [S.h[a.id]['2026-12-01'], S.h[b.id]['2026-12-01'], App.changedCells().length, tot() === t0];
    App.redo(); out.redo = S.h[a.id]['2026-12-01'];
    App.undo();
    // 자동 조정안
    App.compute(); const sug = App.buildSuggestions(); S.sug = sug;
    out.sugN = sug.filter(x => !x.none).length;
    App.applySuggestions(); App.compute();
    let over = 0; for (const ed of S.idx.empDay.values()) for (const d in ed) if (ed[d] > 8e4) over++;
    out.afterSugOver = over; out.afterSugTotalSame = tot() === t0; out.sugNone = sug.filter(x => x.none).length;
    return out;
  });
  ok(r2.moved[0] === undefined, `이동: 출발 셀 3h 전부 이동 → 빈칸 (${r2.moved[0]})`);
  ok(r2.moved[1] === 3 && r2.moved[2], '이동: 도착 셀 +3h, 총량 보존');
  ok(r2.day1 === 8, `이동 후 김하늘 12/1 일 합계 8h (${r2.day1})`);
  ok(r2.wbsMove[0] === 6 && r2.wbsMove[1] === 2 && r2.wbsMove[2], `WBS 간 조정: 24001 8→6, 24002 0→2, 총량 보존 (${r2.wbsMove})`);
  ok(r2.edit === 4.5 && r2.logLen === 3, '직접 수정 반영 + 변경 기록 3건');
  ok(r2.undo1 === 6, 'Undo 1회: 직접 수정 취소');
  ok(r2.undoAll[0] === 3 && r2.undoAll[1] === 8 && r2.undoAll[2] === 0 && r2.undoAll[3], 'Undo 전체: 원본과 완전히 동일 (변경 셀 0)');
  ok(r2.redo === undefined, 'Redo: 이동 재적용');
  ok(r2.sugN > 0 && r2.afterSugTotalSame, `자동 조정안 ${r2.sugN}건 적용, 총량 보존 (분산 불가 ${r2.sugNone}건)`);
  ok(r2.afterSugOver === r2.sugNone, `자동 조정 후 남은 8h 초과 = 분산 불가 건수 (${r2.afterSugOver})`);
  for (const t of ['adjust', 'history']) { await page.evaluate(t => App.switchTab(t), t); await page.waitForTimeout(150); await page.screenshot({path: path.join(OUT, `2_${t}.png`), fullPage: true}); }
  // UI 편집 (셀 클릭 → 입력 → Enter)
  await page.evaluate(() => { App.S.ui.mode = 'detail'; App.switchTab('sched'); });
  const cell = page.locator('td.ed').nth(5);
  await cell.click(); await page.keyboard.type('7.5'); await page.keyboard.press('Enter');
  ok(await page.evaluate(() => App.S.log[App.S.log.length - 1].type === '직접 수정'), 'UI: 스케줄 표에서 셀 클릭 수정 → 변경 기록');
  await page.keyboard.press('Control+z');
  ok(await page.evaluate(() => App.S.log[App.S.log.length - 1].type === '자동 조정'), 'UI: Ctrl+Z 실행취소');
  // 일자 편집 창
  await page.evaluate(() => { App.S.ui.mode = 'emp'; App.switchTab('sched'); });
  await page.locator('td.clk').first().click();
  ok(await page.locator('.modal').count() === 1, 'UI: 직원별 일 합계 셀 클릭 → 일자 편집 창');
  await page.screenshot({path: path.join(OUT, '2_dayeditor.png')});
  await page.keyboard.press('Escape');

  // ---------------- 3. 다운로드 & 재업로드 왕복 ----------------
  console.log('\n[3] 엑셀 다운로드 (수정 스케줄 / 조정 내역 / 집계) + 재업로드 왕복 검증');
  const dl = async kind => { await page.click('#btnDl'); const [d] = await Promise.all([page.waitForEvent('download'), page.click(`#dlMenu [data-dl=${kind}]`)]); const sn = d.suggestedFilename(); const p = path.join(OUT, sn === 'download' ? `dl_${kind}.xlsx` : sn); /* 컨테이너 로캘 때문에 한글 파일명이 'download'로 바뀌는 경우 대비 */ await d.saveAs(p); return p; };
  const curTot = await page.evaluate(() => { App.compute(); let t = 0; for (const v of App.S.idx.lineTot.values()) t += v; return t / 1e4; });
  const curByEmp = await page.evaluate(() => { const o = {}; for (const [k, v] of App.S.idx.empTot) o[k.slice(2)] = v / 1e4; return o; });
  const p1 = await dl('schedule'), p2 = await dl('log'), p3 = await dl('summary');
  ok(fs.existsSync(p1) && fs.existsSync(p2) && fs.existsSync(p3), `다운로드 3종 생성: ${[p1, p2, p3].map(x => path.basename(x)).join(', ')}`);
  const sheets = JSON.parse(execFileSync('python3', ['-c', `import openpyxl,json,sys
r={}
for p in sys.argv[1:]:
  wb=openpyxl.load_workbook(p,read_only=True); r[p]={n:wb[n].max_row for n in wb.sheetnames}
print(json.dumps(r,ensure_ascii=False))`, p1, p2, p3]).toString());
  console.log('    시트:', JSON.stringify(Object.fromEntries(Object.entries(sheets).map(([k, v]) => [path.basename(k), v]))));
  ok(Object.keys(sheets[p3]).includes('직원별') && Object.keys(sheets[p3]).includes('WBS별') && Object.keys(sheets[p3]).includes('검증 결과'), '집계 파일: 직원별/WBS별/검증 결과 시트 포함');
  ok(sheets[p2]['조정 내역'] > 1, '조정 내역 파일: 변경 행 포함');
  page.once('dialog', d => d.accept());
  await upload(page, p1);
  const rt = await snapshot(page);
  ok(near(rt.total, curTot), `왕복: 수정 스케줄 재업로드 합계 ${rt.total} = 조정 후 합계 ${curTot}`);
  ok(Object.keys(curByEmp).every(k => near(rt.byEmp[k] || 0, curByEmp[k])), '왕복: 직원별 합계 일치');
  ok(rt.checks.filter(c => c.lv === 'err').every(c => c.ok), '왕복: 재업로드 파일 검증 모두 통과');

  // ---------------- 4. 하위 열 양식 ----------------
  console.log('\n[4] 하위 열 양식 (연월/일자/정규·연장 3단 머리글, 주계 열, 인식 실패 셀)');
  const exp2 = JSON.parse(fs.readFileSync(path.join(TD, 'expected_subcols.json'), 'utf8'));
  await upload(page, path.join(TD, '테스트_WBS투입시간_하위열양식.xlsx'));
  s = await snapshot(page);
  compareExpected(s, exp2, '하위열');
  ok(s.failures.length === 1 && s.failures[0].raw === '확인필요' && s.failures[0].name === '윤채원' && s.failures[0].date === exp2.failureCell.date, `하위열: 인식 실패 셀 경고 ${JSON.stringify(s.failures[0])}`);
  ok(s.errors.some(e => /숫자 인식 실패 1건/.test(e)), '하위열: 사용자 경고 표시');
  ok(s.infos.some(t => /'-' 입력 셀 1개/.test(t)), "하위열: '-' 셀은 0으로 처리 안내");
  ok(s.infos.some(t => /주계/.test(t)), '하위열: 주계 열 제외 안내');
  ok(await page.locator('#banner .alert.err').count() === 1, '하위열: 상단 오류 배너 표시');
  await page.evaluate(() => App.switchTab('validate')); await page.screenshot({path: path.join(OUT, '4_validate_subcols.png'), fullPage: true});
  await page.evaluate(() => App.switchTab('mapping')); await page.screenshot({path: path.join(OUT, '4_mapping_subcols.png'), fullPage: true});
  // 하위 열 '연장' 제외 → 합계 감소
  await page.locator('input[data-sub="연장"]').uncheck();
  await page.click('[data-act=applyMap]');
  const noOT = await page.evaluate(() => App.S.A.stats.totalQ / 1e4);
  ok(noOT < exp2.total, `매핑: 하위 열 '연장' 제외 시 합계 ${noOT} < ${exp2.total}`);
  await page.evaluate(() => App.switchTab('mapping'));
  await page.locator('input[data-sub="연장"]').check();
  await page.click('[data-act=applyMap]');
  ok(near(await page.evaluate(() => App.S.A.stats.totalQ / 1e4), exp2.total), '매핑: 다시 포함 시 원래 합계');

  // ---------------- 5. 열 매핑 설정: 인식 불가 양식 → 수동 지정 → 저장 → 자동 적용 ----------------
  console.log('\n[5] 엑셀 열 매핑 설정 (영문/비표준 머리글 + 열 순서 변경)');
  const custom = path.join(OUT, '테스트_비표준양식.xlsx');
  execFileSync('python3', [path.join(__dirname, 'make_custom_layout.py'), path.join(TD, '테스트_WBS투입시간_기본양식.xlsx'), custom]);
  await upload(page, custom);
  let c1 = await page.evaluate(() => ({fatal: App.S.A.fatal, tab: App.S.ui.tab, errs: App.S.A.errors}));
  ok(c1.fatal && c1.tab === 'mapping', `비표준 양식: 자동 인식 실패 시 매핑 화면으로 안내 (${c1.errs.join(' / ')})`);
  await page.screenshot({path: path.join(OUT, '5_mapping_needed.png'), fullPage: true});
  const colOf = async hdr => page.evaluate(h => { const G = App.S.G; for (let c = 0; c <= G.rng.e.c; c++) { const x = G.raw(App.S.M.headerStart, c); if (x && x.v === h) return c; } return -1; }, hdr);
  await page.selectOption('select[data-field=name]', String(await colOf('Resource')));
  await page.selectOption('select[data-field=wbs]', String(await colOf('Charge')));
  await page.selectOption('select[data-field=dept]', String(await colOf('Org')));
  await page.click('[data-act=applyMap]');
  s = await snapshot(page);
  ok(!s.fatal && near(s.total, exp1.total), `비표준 양식: 수동 매핑 후 합계 ${s.total} = 정답 ${exp1.total}`);
  await page.evaluate(() => App.switchTab('mapping'));
  await page.fill('#profName', '비표준 테스트 양식');
  await page.click('[data-act=saveProf]');
  const saved = await page.evaluate(() => JSON.parse(localStorage.getItem('scheduleOverlapV2.mappingProfiles')));
  ok(saved && saved['비표준 테스트 양식'] && saved['비표준 테스트 양식'].fields.name.header === 'Resource', '매핑 저장: 브라우저 저장소에 설정 저장 (데이터 미포함)');
  ok(!JSON.stringify(saved).includes('김하늘'), '매핑 저장: 직원 데이터는 저장하지 않음');
  // 새로고침 후 같은 양식 업로드 → 자동 적용
  await page.reload();
  await upload(page, custom);
  s = await snapshot(page);
  const applied = await page.evaluate(() => App.S.profileApplied);
  ok(applied === '비표준 테스트 양식' && !s.fatal && near(s.total, exp1.total), `저장된 매핑 자동 적용 후 정상 분석 (${applied}, 합계 ${s.total})`);
  // 열 위치가 바뀐 파일에서도 머리글로 다시 찾기
  const custom2 = path.join(OUT, '테스트_비표준양식_열이동.xlsx');
  execFileSync('python3', [path.join(__dirname, 'make_custom_layout.py'), path.join(TD, '테스트_WBS투입시간_기본양식.xlsx'), custom2, 'shift']);
  await upload(page, custom2);
  s = await snapshot(page);
  const notes = await page.evaluate(() => App.S.mapNotes.map(n => n.t));
  ok(!s.fatal && near(s.total, exp1.total) && notes.some(t => /머리글 'Resource'로 찾았습니다/.test(t)), '열 위치 변경 파일: 저장된 머리글로 열을 다시 찾아 정상 분석');

  // ---------------- 6. 샘플 데이터 / 보안 ----------------
  console.log('\n[6] 샘플 데이터 · 보안');
  await page.click('#btnSample');
  await page.waitForFunction(() => App.S.fileName === '샘플_가상데이터.xlsx');
  s = await snapshot(page);
  ok(!s.fatal && s.checks.filter(c => c.lv === 'err').every(c => c.ok) && s.stats.employees === 6, `샘플 데이터 정상 분석 (직원 ${s.stats.employees}, 합계 ${s.total})`);
  ok(external.length === 0, `외부 네트워크 요청 0건 ${external.slice(0, 3).join(', ')}`);
  const csp = await page.evaluate(() => document.querySelector('meta[http-equiv="Content-Security-Policy"]').content);
  ok(/connect-src 'none'/.test(csp), 'CSP로 네트워크 통신 차단 (connect-src none)');
  const fetchBlocked = await page.evaluate(async () => { try { await fetch('https://example.com'); return false; } catch (e) { return true; } });
  ok(fetchBlocked, '페이지에서 fetch 시도 시 차단됨');
  ok(errors.filter(e => !/example\.com|Content Security Policy|Failed to fetch|connect-src/.test(e)).length === 0, `자바스크립트 오류 없음 ${errors.join(' | ').slice(0, 300)}`);

  await browser.close();
  console.log(`\n결과: ${pass} 통과 / ${fail} 실패`);
  fs.writeFileSync(path.join(OUT, 'result.txt'), `${pass} pass / ${fail} fail\n`);
  process.exit(fail ? 1 : 0);
})().catch(e => { console.error(e); process.exit(2); });
