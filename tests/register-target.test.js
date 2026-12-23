// 접수번호를 지정한 등록(요청함)은 다른 신청서가 섞인 파일이면 아무것도 쓰기 전에 멈춘다. 메뉴의 다건 등록은 그대로 된다.
const fs = require('fs');
const path = require('path');
const vm = require('vm');
const root = path.resolve(__dirname, '..');
const eq = (a, b, label) => { if (a !== b) throw new Error(`${label}: expected ${JSON.stringify(b)}, got ${JSON.stringify(a)}`); };

function run(기본번호, 기능번호, 대상, opt = {}) {
  const 등록 = [];
  const tab = (name, rows) => ({ getName: () => name, getDataRange: () => ({ getDisplayValues: () => rows }) });
  const tabs = [
    tab('기본정보', [['신청번호', '상호명', '제품·서비스 모델명']].concat(기본번호.map(n => [n, '가나', 'P']))),
    tab('핵심 인공지능 기능 명세', [[opt.헤더 || '신청번호', '기능번호', '기능명']].concat(기능번호.map(n => [n, '1', 'F']))),
  ];
  const ctx = {
    LockService: { getDocumentLock: () => ({ tryLock: () => !opt.잠김, releaseLock() { 등록.풀림 = true; } }) },
    console, Logger: { log() {} }, SHEET: { 로그: '파싱로그' },
    SpreadsheetApp: { getActiveSpreadsheet: () => ({ getSheetByName: () => ({ appendRow() {} }) }), openById: () => ({ getSheets: () => tabs }) },
    DriveApp: { getFileById: () => ({ setTrashed() {} }) }, Utilities: { formatDate: () => '' },
    _일정관리등록컨텍스트생성: () => ({}), _일정관리공휴일연도만확보_() {}, _보관폴더준비() {},
    _Sheets에등록: 건 => { 등록.push(건.접수번호); return { 접수번호: 건.접수번호, 신규: true, 순번: 1 }; },
  };
  vm.createContext(ctx);
  vm.runInContext(['FieldDefinition.js', 'ExcelParser.js'].map(f => fs.readFileSync(path.join(root, f), 'utf8')).join('\n') + `
    _엑셀을Sheets로변환 = () => 'tmp'; _기능탭파싱등록 = () => {}; _세로형감지 = () => false;
    _파싱_가로형 = d => d.slice(1).map(r => ({ 접수번호: r[0], 기업명: r[1], 제품명: r[2] }));
    globalThis.__run = 대상 => _엑셀파싱처리({}, 'a.xlsx', false, null, '등록', 대상);`, ctx);
  try { return { msg: ctx.__run(대상), 등록 }; } catch (e) { return { err: e.message, 등록 }; }
}

eq(run(['A1'], ['A1'], 'A1').등록.join(), 'A1', '지정한 1건 등록');
for (const [기본, 기능, 이름, opt] of [[['A1'], ['A1', 'A2'], '별칭 헤더의 다른 건', { 헤더: '신청번호(필수)' }], [['A1', ''], ['A1'], '번호가 빈 행'], [['A2'], ['A2'], '다른 신청서'], [['A1', 'A2'], ['A1'], '여러 건'], [['A1'], ['A1', 'A2'], '기능 탭에 다른 건']]) {
  const r = run(기본, 기능, 'A1', opt);
  if (!/1건만 포함된 파일/.test(r.err || '')) throw new Error(`${이름}: 멈추지 않음 ${r.err}`);
  eq(r.등록.length, 0, `${이름}: 쓰기 전 중단`); eq(r.등록.풀림, true, `${이름}: 잠금 해제`);
}
eq(run(['A1', 'A2'], ['A1', 'A2'], '').등록.join(), 'A1,A2', '메뉴 다건 등록 유지');
{
  const r = run(['A1'], ['A1'], 'A1', { 잠김: true });
  if (!/다른 작업이 실행 중/.test(r.err || '')) throw new Error('잠겼는데 등록함: ' + r.err);
  eq(r.등록.length, 0, '잠긴 동안 쓰지 않음');
}
console.log('Register target test passed.');
