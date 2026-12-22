// 완료 보고 메일: 받는사람은 스크립트 속성에서 읽고, 설정이 없으면 초안을 만들지 않고 멈춘다.
const fs = require('fs'), path = require('path'), vm = require('vm'), assert = require('assert');
const 소스 = fs.readFileSync(path.join(__dirname, '..', 'MailDraftComplete.js'), 'utf8');
let 속성 = {}, 초안 = [], 알림 = [], 화면 = [];
const 행 = { getValues: () => [['접수번호']], getValue: () => 'A-1' };
const 시트 = { getName: () => '일정관리', getLastColumn: () => 1, getRange: () => 행 };
const ctx = {
  console, SHEET: { 접수대장: '접수대장', 일정관리: '일정관리' },
  PropertiesService: { getScriptProperties: () => ({ getProperty: k => 속성[k] || null }) },
  GmailApp: { createDraft: (...a) => 초안.push(a) },
  SpreadsheetApp: {
    getUi: () => ({ alert: m => 알림.push(m), showModalDialog: () => {} }),
    getActiveSpreadsheet: () => ({ getActiveSheet: () => 시트, getActiveRange: () => ({ getRow: () => 2 }) }),
  },
  HtmlService: { createTemplateFromFile: () => { const t = { evaluate: () => { 화면.push(t); const h = { setWidth: () => h, setHeight: () => h }; return h; } }; return t; } },
};
vm.createContext(ctx);
vm.runInContext(소스 + `
_완료보고메일자료_캐시조회_ = () => ({ 접수번호: 'A-1', 제목: '제목', 담당심사원: '홍길동' });
_완료보고본문_ = () => ({ 본문: '본문', 본문HTML: '본문' });
_활성심사원목록_ = () => [];`, ctx);

ctx.기술심사완료보고메일초안();
assert.ok(알림.length === 1 && 알림[0].includes('COMPLETE_REPORT_TO') && 화면.length === 0, '설정이 없으면 안내하고 멈춘다');
assert.throws(() => ctx._기술심사완료보고메일초안_생성('A-1', '링크', [], true), /COMPLETE_REPORT_TO/);
assert.strictEqual(초안.length, 0);

속성 = { COMPLETE_REPORT_TO: ' 홍길동 팀장 <manager@example.com> ' };
ctx.기술심사완료보고메일초안();
assert.strictEqual(화면[0].받는사람, '홍길동 팀장 <manager@example.com>');
ctx._기술심사완료보고메일초안_생성('A-1', '링크', [], true);
assert.strictEqual(초안[0][0], '홍길동 팀장 <manager@example.com>');
assert.ok(!/@tta\.or\.kr/.test(소스), '코드에 실제 메일 주소를 적지 않는다');
console.log('complete-report-mail: OK');
