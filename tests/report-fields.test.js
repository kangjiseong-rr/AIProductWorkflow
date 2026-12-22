// 기술심사보고서: 담당심사원·심사완료일은 일정관리 값이 접수대장보다 우선하고, 심사일은 비워 둔다.
const fs = require('fs'), path = require('path'), vm = require('vm'), assert = require('assert');
const 소스 = ['Main', 'ReportGenerator'].map(f => fs.readFileSync(path.join(__dirname, '..', f + '.js'), 'utf8')).join('\n');
const ctx = { console, Utilities: { formatDate: d => d.toISOString().slice(0, 10) } };
vm.createContext(ctx);
vm.runInContext(소스, ctx);
const ss = rows => ({ getSheetByName: n => (n === '일정관리' && rows
  ? { getLastRow: () => rows.length, getDataRange: () => ({ getValues: () => rows }) } : null) });
const 값 = (rows, no) => Object.assign({}, ctx._일정관리입력값_(ss(rows), no, ['심사완료일', '담당심사원']));

const 표 = [['접수번호', '심사완료일', '담당심사원'],
  ['A-1', new Date('2026-12-18T00:00:00Z'), ' 홍길동 '], ['A-2', '', ''], ['A-3', '2026-12-01', '']];
assert.deepStrictEqual(값(표, 'A-1'), { 심사완료일: '2026-12-18', 담당심사원: '홍길동' });
assert.deepStrictEqual(값(표, 'A-2'), {}, '빈 값은 접수대장 값을 덮지 않는다');
assert.deepStrictEqual(값(표, 'A-3'), { 심사완료일: '2026-12-01' });
assert.deepStrictEqual(값(표, 'A-9'), {}, '없는 접수번호');
assert.deepStrictEqual(값([['접수번호', '심사완료일'], ['A-1', '2026-12-01']], 'A-1'), { 심사완료일: '2026-12-01' }, '열이 없을 때');
assert.deepStrictEqual(값(null, 'A-1'), {}, '일정관리 탭이 없을 때');
assert.ok(/\['심사일', ''\]/.test(소스), '심사일은 비운다');
assert.ok(/_일정관리입력값_\(ss, 접수번호, \['심사완료일', '담당심사원'\]\)/.test(소스), '보고서가 일정관리 값을 쓴다');
console.log('report-fields: OK');
