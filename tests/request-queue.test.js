// 요청함: 근무시간 제외, 보호 확인, 등록·갱신→보고서 순서, 실패 시 이름 복구, 중단된 건 재처리 금지
const fs = require('fs');
const path = require('path');
const vm = require('vm');
const root = path.resolve(__dirname, '..');
const read = f => fs.readFileSync(path.join(root, f), 'utf8');
const eq = (a, b, label) => { if (a !== b) throw new Error(`${label}: expected ${JSON.stringify(b)}, got ${JSON.stringify(a)}`); };
const has = (s, part, label) => { if (!String(s).includes(part)) throw new Error(`${label}: "${part}" 없음 → ${s}`); };

const HEAD = ['요청일시', '접수번호', '할 일', '엑셀 파일(선택)', '상태', '처리일시', '결과', '보고서 링크'];
const user = e => ({ getEmail: () => e });
const iter = a => { let i = 0; return { hasNext: () => i < a.length, next: () => a[i++] }; };
const file = (name, t) => ({ name, getName() { return this.name; }, setName(n) { this.name = n; }, getBlob: () => 'blob:' + name, getLastUpdated: () => new Date(t) });

function env(rows, opt = {}) {
  const calls = [], 등록됨 = new Set(opt.registered || []);
  const data = [HEAD.slice()].concat(rows.map(r => HEAD.map((_, i) => r[i] ?? '')));
  const protection = Object.assign({
    isWarningOnly: () => false, canDomainEdit: () => false, getUnprotectedRanges: () => [], getEditors: () => [user('admin@x.kr')],
  }, opt.protection);
  const sheet = {
    getLastRow: () => data.length,
    getProtections: () => (opt.unprotected ? [] : [protection]),
    getRange: (r, c, nr, nc) => ({
      getValues: () => data.slice(r - 1, r - 1 + nr).map(x => x.slice(c - 1, c - 1 + nc)),
      setValues: v => v.forEach((x, i) => x.forEach((y, j) => { data[r - 1 + i][c - 1 + j] = y; })),
    }),
  };
  const ss = { getSheetByName: n => (n === '요청함' ? sheet : null), getOwner: () => null };
  const excels = opt.excels || [file('old.xlsx', 1000), file('new.xlsx', 9000), file('memo.pdf', 99999)];
  const reports = opt.reports || [];
  const reportFolder = {
    getFilesByName: n => iter(reports.filter(f => f.name === n)),
    getParents: () => iter([{ getFoldersByName: () => iter([{ getFiles: () => iter(excels) }]) }]),
  };
  const ctx = {
    console, CONFIG: { 관리자이메일: ['Admin@x.kr'] },
    SpreadsheetApp: { getActiveSpreadsheet: () => { calls.push('open'); return ss; }, flush() {}, ProtectionType: { SHEET: 'SHEET' } },
    Session: { getEffectiveUser: () => user(opt.effective || 'admin@x.kr') },
    LockService: { getScriptLock: () => ({ tryLock: () => !opt.locked, releaseLock() {} }) },
    Utilities: { formatDate: (d, tz, f) => {
      const k = new Date(d.getTime() + 9 * 3600e3);
      return f === 'u' ? String(k.getUTCDay() || 7) : f === 'H' ? String(k.getUTCHours()) : k.toISOString();
    } },
    _관리자이메일여부_: e => e === 'admin@x.kr',
    DriveApp: { getFileById: id => (opt.byId || {})[id] },
    _건조회: (s, no) => (no.startsWith('AI') || 등록됨.has(no) ? { 순번: 1, 접수번호: no, 기업명: '가나', 제품명: 'P' } : null),
    _폴더명값정리_: v => v,
    _보고서폴더조회_: () => reportFolder,
    _엑셀파싱처리: (blob, name, alert, job, mode, no) => { calls.push(`${mode}:${no}:${name}:${alert}:${mode}`); if (mode === '등록') { (opt.newNos || []).forEach(n => 등록됨.add(n)); return `엑셀 파싱 완료\n\n신규 등록: ${(opt.newNos || []).length}건`; } return opt.refreshMessage || '엑셀 파싱 완료\n\n신규 등록: 0건\n갱신: 1건 — 유지'; },
    _증적명세서Docs생성: (s, 건) => {
      calls.push('보고서:' + 건.접수번호);
      if (reportFolder.getFilesByName(`(${건.접수번호}) 기술심사보고서_가나`).hasNext()) throw new Error('이미 같은 이름');
      if (opt.reportError) throw new Error('생성 오류');
      return { getUrl: () => 'https://doc/' + 건.접수번호 };
    },
  };
  vm.createContext(ctx);
  vm.runInContext(read('RequestQueue.js') + '\nglobalThis.__q = { 요청함야간실행, _요청함처리_, _요청함근무시간_ };', ctx);
  return { q: ctx.__q, data, calls, reports, ctx };
}

// 1) 근무시간 판정 (KST): 평일 08~19시만 쉰다
{
  const { q } = env([]);
  const kst = s => new Date(s + '+09:00');
  eq(q._요청함근무시간_(kst('2026-12-17T10:00:00')), true, '목 10시');
  eq(q._요청함근무시간_(kst('2026-12-17T07:59:00')), false, '목 07:59');
  eq(q._요청함근무시간_(kst('2026-12-17T18:59:00')), true, '목 18:59');
  eq(q._요청함근무시간_(kst('2026-12-17T19:00:00')), false, '목 19시');
  eq(q._요청함근무시간_(kst('2026-12-19T10:00:00')), false, '토 10시');
}

// 2) 근무시간에는 시트도 열지 않고, 관리자가 아닌 계정의 트리거는 거부한다
{
  const e = env([['', 'AI1', '갱신']]);
  vm.runInContext('_요청함근무시간_ = () => true', e.ctx);
  e.q.요청함야간실행();
  eq(e.calls.length, 0, '근무시간 호출');
  const x = env([['', 'AI1', '갱신']], { effective: 'other@x.kr' });
  vm.runInContext('_요청함근무시간_ = () => false', x.ctx);
  let err = ''; try { x.q.요청함야간실행(); } catch (e2) { err = e2.message; }
  has(err, '관리자 계정', '비관리자 트리거');
  eq(x.calls.length, 0, '비관리자 호출');
}

// 3) 갱신 → 보고서 순서, 최신 xlsx 선택, 기존 보고서만 이름 변경
{
  const old = file('(AI1) 기술심사보고서_가나', 1), review = file('(AI1) 기술심사보고서_가나_검토본', 1);
  const e = env([['', 'AI1', '갱신 + 보고서'], ['', 'AI2', '보고서', '', '완료'], ['', '', '갱신']], { reports: [old, review] });
  const r = e.q._요청함처리_();
  eq(r.완료, 1, '완료 수');
  eq(e.calls.slice(1).join('|'), '갱신:AI1:new.xlsx:false:갱신|보고서:AI1', '호출 순서');
  eq(e.data[1][4], '완료', '상태'); eq(e.data[1][7], 'https://doc/AI1', '링크'); has(e.data[1][6], 'new.xlsx', '사용한 엑셀 기록');
  has(old.name, '(이전 ', '기존 보고서 이름'); eq(review.name, '(AI1) 기술심사보고서_가나_검토본', '검토본 이름 유지');
}

// 4) 갱신이 '건너뜀'으로 돌아오면 실패로 적고 보고서를 만들지 않는다
{
  const e = env([['', 'AI1', '갱신+보고서']], { refreshMessage: '신규 등록: 0건\n건너뜀: 1건' });
  eq(e.q._요청함처리_().실패, 1, '갱신 실패 수'); eq(e.data[1][4], '실패', '갱신 실패 상태');
  eq(e.calls.some(c => c.startsWith('보고서')), false, '실패 후 보고서 생성 안 함');
}

// 5) 보고서 생성 실패 → 기존 이름 복구, 갱신 완료 사실은 결과에 남긴다. 다음 건은 계속한다
{
  const old = file('(AI1) 기술심사보고서_가나', 1);
  const e = env([['', 'AI1', '갱신+보고서'], ['', 'AI2', '갱신']], { reports: [old], reportError: true });
  const r = e.q._요청함처리_();
  eq(old.name, '(AI1) 기술심사보고서_가나', '이름 복구'); has(e.data[1][6], '갱신 완료', '부분 완료 기록'); has(e.data[1][6], '생성 오류', '오류 기록');
  eq(r.완료, 1, '다음 건 처리');
}

// 6) 끊긴 건은 다시 처리하지 않는다, 잘못된 요청은 실패로 적는다
{
  const e = env([['', 'AI1', '갱신', '', '처리중'], ['', 'AI2', '삭제'], ['', 'ZZ', '갱신']]);
  e.q._요청함처리_();
  eq(e.data[1][4], '확인 필요', '중단 건'); eq(e.data[2][4], '실패', '모르는 할 일'); has(e.data[3][6], '접수대장에 없는', '없는 번호');
  eq(e.calls.length, 1, '업무 함수 호출 없음');
}

// 7) 보호가 풀렸거나 관리자 아닌 편집자가 있으면 아무것도 처리하지 않는다
for (const opt of [{ unprotected: true }, { protection: { canDomainEdit: () => true } }, { protection: { getEditors: () => [user('admin@x.kr'), user('other@x.kr')] } }]) {
  const e = env([['', 'AI1', '갱신']], opt);
  let err = ''; try { e.q._요청함처리_(); } catch (x) { err = x.message; }
  has(err, '처리하지 않습니다', '보호 확인'); eq(e.data[1][4], '', '보호 실패 시 상태 유지'); eq(e.calls.length, 1, '보호 실패 시 호출');
}

// 8) 시간 한도를 넘기면 새 건을 시작하지 않고 대기로 남긴다
{
  const e = env([['', 'AI1', '갱신'], ['', 'AI2', '갱신']]);
  let now = 0;
  e.ctx.__now = () => now;
  vm.runInContext('Date.now = () => __now()', e.ctx);
  const 원래 = e.ctx._엑셀파싱처리; e.ctx._엑셀파싱처리 = (...a) => { now += 200000; return 원래(...a); };
  const r = e.q._요청함처리_();
  eq(r.완료 + '/' + r.남음, '1/1', '시간 한도'); eq(e.data[2][4], '', '남은 건 상태');
}

// 9) 등록: 지정한 엑셀로 메뉴와 같은 '등록' 모드를 부르고, 이어서 보고서를 만든다
const ID = 'a'.repeat(30);
{
  const e = env([['', 'NEW1', '등록+보고서', `https://drive.google.com/file/d/${ID}/view`]], { byId: { [ID]: file('신청.xlsx', 1) }, newNos: ['NEW1'] });
  eq(e.q._요청함처리_().완료, 1, '등록 완료 수');
  eq(e.calls.slice(1).join('|'), '등록:NEW1:신청.xlsx:false:등록|보고서:NEW1', '등록 호출 순서'); has(e.data[1][6], '등록 완료 (신청.xlsx)', '등록 결과');
}
// 10) 이미 있는 번호, 엑셀 미지정은 등록하지 않는다. 등록되지 않고 '건너뜀'으로 돌아오면 실패로 적는다
{
  const e = env([['', 'AI1', '등록', ID], ['', 'NEW1', '등록']], { byId: { [ID]: file('신청.xlsx', 1) } });
  e.q._요청함처리_();
  has(e.data[1][6], '이미 접수대장에', '중복 등록 거부'); has(e.data[2][6], '엑셀 파일 ID', '엑셀 미지정'); eq(e.calls.length, 1, '등록 함수 호출 없음');
  const x = env([['', 'NEW1', '등록+보고서', ID]], { byId: { [ID]: file('빈건.xlsx', 1) } });
  x.q._요청함처리_();
  eq(x.data[1][4], '실패', '등록 안 됨'); eq(x.calls.some(c => c.startsWith('보고서')), false, '등록 실패 후 보고서 없음');
}

// 11) 끊긴 등록은 다시 처리하지 않고, 지운 뒤 다시 등록하라고 알린다
{
  const e = env([['', 'NEW1', '등록+보고서', ID, '처리중'], ['', 'AI1', '등록', ID], ['', 'AI2', '갱신', '', '처리중']], { byId: { [ID]: file('신청.xlsx', 1) } });
  e.q._요청함처리_();
  eq(e.data[1][4], '확인 필요', '끊긴 등록'); has(e.data[1][6], '접수번호 1건 삭제', '끊긴 등록 안내'); has(e.data[2][6], '접수번호 1건 삭제', '이미 있는 번호 안내');
  if (e.data[3][6].includes('1건 삭제')) throw new Error('끊긴 갱신에 삭제를 안내함');
  eq(e.calls.length, 1, '끊긴 건 재처리 없음');
  has(read('Main.js'), '접수번호 1건 삭제', '안내한 메뉴가 있음');
}

// 12) 배포 대상·의존 함수·권한 범위
has(read('.claspignore'), '!RequestQueue.js', 'claspignore');
const all = fs.readdirSync(root).filter(f => f.endsWith('.js')).map(read).join('\n');
for (const fn of ['_엑셀파싱처리', '_건조회', '_보고서폴더조회_', '_폴더명값정리_', '_증적명세서Docs생성', '_관리자이메일여부_', '_관리자여부']) has(all, `function ${fn}(`, '의존 함수');
if (/ScriptApp\s*\.\s*(newTrigger|getProjectTriggers|deleteTrigger)\(/.test(all)) throw new Error('트리거 권한이 추가되면 모든 사용자가 다시 승인해야 합니다.');
if (!/msg \+= `\\n갱신: \$\{갱신건수\}건/.test(read('ExcelParser.js'))) throw new Error('갱신 성공 문구가 바뀌어 요청함이 성공을 판정할 수 없습니다.');
if (!read('ExcelParser.js').includes('신규 등록: ${등록건수}건')) throw new Error('등록 결과 문구가 바뀌어 요청함이 건수를 적을 수 없습니다.');
console.log('Request queue test passed.');
