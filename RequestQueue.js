/**
 * ============================================================
 *  요청함 — 신청서 등록·갱신·보고서 생성을 근무시간 밖에 메뉴와 같은 코드로 처리
 * ============================================================
 *
 *  '요청함' 탭에 접수번호와 할 일을 적어 두면 예약 실행이 한 건씩 처리하고 결과를 적는다.
 *  등록·갱신은 '신청서 등록'·'신청서 갱신' 메뉴와 같은 _엑셀파싱처리, 보고서는 '기술심사보고서 생성' 메뉴와 같은
 *  _증적명세서Docs생성을 부른다. 이 파일에서 서식이나 시트 값을 따로 만들지 않는다.
 *
 *  예약 실행은 Apps Script 편집기의 [트리거] 화면에서 '요청함야간실행'을 1시간 간격으로 한 번 등록한다.
 *  코드에서 ScriptApp.newTrigger를 쓰면 권한 범위가 늘어 모든 사용자가 다시 승인해야 하므로 쓰지 않는다.
 *  평일 08~19시에는 시트를 읽지 않고 바로 끝난다.
 *
 *  시트가 조직 전체에 편집 가능으로 공유돼 있으므로, 탭이 관리자만 편집하도록 보호돼 있을 때만 처리한다.
 * ============================================================
 */
const 요청함_시트명 = '요청함';
const 요청함_헤더 = ['요청일시', '접수번호', '할 일', '엑셀 파일(선택)', '상태', '처리일시', '결과', '보고서 링크'];
// [엑셀 처리 모드(없으면 엑셀을 읽지 않음), 보고서 생성 여부]
const 요청함_할일 = {
  '등록': ['등록', false], '등록+보고서': ['등록', true],
  '갱신': ['갱신', false], '갱신+보고서': ['갱신', true],
  '보고서': ['', true],
};
// 등록은 여러 탭에 차례로 쓰므로 끊기면 일부 탭만 채워진다. 이어 쓰지 않고 지운 뒤 처음부터 다시 등록한다.
const 요청함_등록복구안내 = '네 탭(접수대장·일정관리·기능상세·제품모델)이 모두 채워졌으면 할 일을 "보고서"로 바꾸고, 빠진 탭이 있으면 메뉴 "접수번호 1건 삭제"로 지운 뒤 상태를 "대기"로 바꾸세요.';
// 실행 한도가 6분이라 이 시간이 지나면 새 건을 시작하지 않고 다음 예약 실행에 넘긴다.
const 요청함_새건시작한도ms = 150 * 1000;

/** 메뉴: 요청함 탭을 만들고 관리자만 편집하도록 보호한다. 다시 실행해도 기존 요청은 지우지 않는다. */
function 요청함준비() {
  const ui = SpreadsheetApp.getUi();
  if (!_관리자여부()) { ui.alert('관리자만 실행할 수 있습니다.'); return; }
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let 시트 = ss.getSheetByName(요청함_시트명);
  if (!시트) {
    시트 = ss.insertSheet(요청함_시트명, ss.getNumSheets());
    시트.getRange(1, 1, 1, 요청함_헤더.length).setValues([요청함_헤더]).setFontWeight('bold');
    시트.getRange(1, 3).setNote('등록 / 등록+보고서 / 갱신 / 갱신+보고서 / 보고서 중 하나');
    시트.getRange(1, 4).setNote('.xlsx 파일 ID나 링크. 비우면 건 폴더 01.신청서에서 가장 최근에 수정된 .xlsx를 씁니다. 등록은 건 폴더가 아직 없으므로 꼭 적어야 합니다.');
    시트.setFrozenRows(1);
  }
  const 보호 = 시트.getProtections(SpreadsheetApp.ProtectionType.SHEET)[0] || 시트.protect();
  보호.setDescription('요청함 — 관리자만 편집').setWarningOnly(false);
  보호.addEditor(Session.getEffectiveUser());
  const 허용 = _요청함허용계정_(ss);
  보호.removeEditors(보호.getEditors().filter(u => 허용.indexOf(u.getEmail().toLowerCase()) < 0));
  if (보호.canDomainEdit()) 보호.setDomainEdit(false);
  _요청함보호확인_(ss, 시트);
  ui.alert('요청함을 준비했습니다.\n\nApps Script 편집기의 [트리거]에서 "요청함야간실행"을 시간 기반·1시간 간격으로 등록하면 평일 08~19시를 뺀 시간에 처리합니다.');
}

/** 예약 실행 진입점 */
function 요청함야간실행() {
  if (_요청함근무시간_(new Date())) return;
  // 예약 실행에서는 접속자가 없으므로 트리거를 등록한 계정으로 확인한다.
  if (!_관리자이메일여부_(Session.getEffectiveUser().getEmail())) throw new Error('관리자 계정으로 등록한 트리거만 요청함을 처리할 수 있습니다.');
  _요청함처리_();
}

/** 메뉴: 시각과 관계없이 지금 처리 */
function 요청함지금처리() {
  const ui = SpreadsheetApp.getUi();
  if (!_관리자여부()) { ui.alert('관리자만 실행할 수 있습니다.'); return; }
  const 결과 = _요청함처리_();
  ui.alert(`요청함 처리: 완료 ${결과.완료}건, 실패 ${결과.실패}건, 남음 ${결과.남음}건`);
}

function _요청함근무시간_(시각) {
  const 요일 = Number(Utilities.formatDate(시각, 'Asia/Seoul', 'u')); // 1=월 … 7=일
  const 시 = Number(Utilities.formatDate(시각, 'Asia/Seoul', 'H'));
  return 요일 <= 5 && 시 >= 8 && 시 < 19;
}

function _요청함처리_() {
  const 시작 = Date.now();
  const 합계 = { 완료: 0, 실패: 0, 남음: 0 };
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const 시트 = ss.getSheetByName(요청함_시트명);
  if (!시트 || 시트.getLastRow() < 2) return 합계;

  const 잠금 = LockService.getScriptLock();
  if (!잠금.tryLock(1000)) throw new Error('요청함을 이미 처리하고 있습니다.');
  try {
    _요청함보호확인_(ss, 시트);
    const 헤더 = 시트.getRange(1, 1, 1, 요청함_헤더.length).getValues()[0].map(v => String(v).trim());
    if (헤더.join('|') !== 요청함_헤더.join('|')) throw new Error('요청함의 열 구성이 다릅니다. 첫 행을 되돌린 뒤 다시 실행하세요.');

    const 행들 = 시트.getRange(2, 1, 시트.getLastRow() - 1, 요청함_헤더.length).getValues();
    행들.forEach((행, i) => {
      const 행번호 = i + 2;
      const 접수번호 = String(행[1]).trim();
      const 상태 = String(행[4]).trim();
      if (!접수번호) return;
      // 잠금을 얻었는데 '처리중'이면 앞선 실행이 도중에 끊긴 것이다. 두 번 처리하지 않고 사람이 보게 한다.
      if (상태 === '처리중') {
        _요청함기록_(시트, 행번호, '확인 필요', /^등록/.test(String(행[2]).trim()) ? '등록 도중 실행이 끊겼습니다. ' + 요청함_등록복구안내
          : '처리 도중 실행이 끊겼습니다. 시트와 02.보고서 폴더를 확인한 뒤 상태를 "대기"로 바꾸면 다시 처리합니다.', '');
        합계.실패++;
        return;
      }
      if (상태 && 상태 !== '대기') return;
      if (Date.now() - 시작 > 요청함_새건시작한도ms) { 합계.남음++; return; }

      _요청함기록_(시트, 행번호, '처리중', '', '');
      const 진행 = [];
      try {
        const 링크 = _요청함한건처리_(ss, 접수번호, String(행[2]).trim(), String(행[3]).trim(), 진행);
        _요청함기록_(시트, 행번호, '완료', 진행.join('\n'), 링크);
        합계.완료++;
      } catch (e) {
        _요청함기록_(시트, 행번호, '실패', 진행.concat('오류: ' + e.message).join('\n'), '');
        합계.실패++;
      }
    });
    return 합계;
  } finally {
    잠금.releaseLock();
  }
}

function _요청함기록_(시트, 행번호, 상태, 결과, 링크) {
  const 일시 = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss');
  시트.getRange(행번호, 5, 1, 4).setValues([[상태, 일시, 결과, 링크]]);
  SpreadsheetApp.flush(); // 실행이 끊겨도 어느 건까지 했는지 남아야 한다.
}

function _요청함한건처리_(ss, 접수번호, 할일, 엑셀, 진행) {
  const 작업 = 요청함_할일[할일.replace(/\s/g, '')];
  if (!작업) throw new Error(`할 일은 ${Object.keys(요청함_할일).map(k => `"${k}"`).join(', ')} 중 하나여야 합니다.`);
  const 건 = _건조회(ss, 접수번호);
  if (작업[0] === '등록') {
    if (건) throw new Error('이미 접수대장에 있는 접수번호입니다. 내용이 바뀌었으면 "갱신"으로 요청하세요. ' + 요청함_등록복구안내);
    if (!엑셀) throw new Error('등록할 엑셀 파일 ID나 링크를 적어야 합니다.');
    const 파일 = _요청함엑셀찾기_(접수번호, null, 엑셀);
    const 메시지 = _엑셀파싱처리(파일.getBlob(), 파일.getName(), false, null, '등록', 접수번호);
    SpreadsheetApp.flush();
    // 행 단위 오류는 예외가 아니라 '건너뜀' 문구로 돌아오므로 실제로 등록됐는지 확인한다.
    if (!/신규 등록: 1건/.test(메시지) || !_건조회(ss, 접수번호)) throw new Error('요청한 접수번호가 등록되지 않았습니다. ' + 메시지.replace(/\s+/g, ' '));
    진행.push(`등록 완료 (${파일.getName()})`);
    return 작업[1] ? _요청함보고서생성_(ss, 접수번호, 진행) : '';
  }
  if (!건) throw new Error('접수대장에 없는 접수번호입니다.');
  if (작업[0] === '갱신') {
    const 파일 = _요청함엑셀찾기_(접수번호, 건, 엑셀);
    const 메시지 = _엑셀파싱처리(파일.getBlob(), 파일.getName(), false, null, '갱신', 접수번호);
    // 행 단위 오류는 예외가 아니라 '건너뜀' 문구로 돌아오므로 실제로 갱신됐는지 확인한다.
    if (!/갱신: 1건/.test(메시지)) throw new Error('갱신되지 않았습니다. ' + 메시지.replace(/\s+/g, ' '));
    SpreadsheetApp.flush();
    진행.push(`갱신 완료 (${파일.getName()}, ${Utilities.formatDate(파일.getLastUpdated(), 'Asia/Seoul', 'MM-dd HH:mm')} 수정본)`);
  }
  return 작업[1] ? _요청함보고서생성_(ss, 접수번호, 진행) : '';
}

/** 엑셀을 지정하지 않으면 건 폴더 01.신청서에서 가장 최근에 수정된 .xlsx를 쓴다. */
function _요청함엑셀찾기_(접수번호, 건, 지정) {
  if (지정) {
    const id = (지정.match(/[-\w]{25,}/) || [])[0];
    if (!id) throw new Error('엑셀 파일 ID나 링크를 읽지 못했습니다.');
    const 파일 = DriveApp.getFileById(id);
    if (!/\.xlsx$/i.test(파일.getName())) throw new Error('.xlsx 파일이 아닙니다: ' + 파일.getName());
    return 파일;
  }
  const 건폴더 = _요청함보고서폴더_(접수번호, 건).getParents().next();
  const 폴더들 = 건폴더.getFoldersByName('01.신청서');
  let 최신 = null;
  while (폴더들.hasNext()) {
    const 파일들 = 폴더들.next().getFiles();
    while (파일들.hasNext()) {
      const 파일 = 파일들.next();
      if (/\.xlsx$/i.test(파일.getName()) && (!최신 || 파일.getLastUpdated() > 최신.getLastUpdated())) 최신 = 파일;
    }
  }
  if (!최신) throw new Error('건 폴더 01.신청서에 .xlsx 파일이 없습니다.');
  return 최신;
}

/**
 * 기존 시스템 보고서(이름이 정확히 같은 파일)에 '(이전 …)'을 붙이고 새로 만든다.
 * 검토본·v1.0처럼 이름이 다른 문서는 건드리지 않는다. 새 보고서를 못 만들면 이름을 되돌린다.
 */
function _요청함보고서생성_(ss, 접수번호, 진행) {
  const 건 = _건조회(ss, 접수번호); // 갱신으로 바뀐 값을 다시 읽는다.
  const 제목 = `(${접수번호}) 기술심사보고서_${_폴더명값정리_(건['기업명'])}`;
  const 폴더 = _요청함보고서폴더_(접수번호, 건);
  const 기존 = [];
  const 검색 = 폴더.getFilesByName(제목);
  while (검색.hasNext()) 기존.push(검색.next());
  const 꼬리 = ` (이전 ${Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyyMMdd_HHmm')})`;
  let doc;
  try {
    기존.forEach(f => f.setName(제목 + 꼬리));
    doc = _증적명세서Docs생성(ss, 건);
  } catch (e) {
    기존.forEach(f => f.setName(제목));
    throw e;
  }
  진행.push('보고서 생성 완료' + (기존.length ? ` (기존 ${기존.length}개는 "${꼬리.trim()}"로 이름 변경)` : ''));
  return doc.getUrl();
}

function _요청함보고서폴더_(접수번호, 건) {
  return _보고서폴더조회_(접수번호, { 순번: 건['순번'], 기업명: 건['기업명'], 제품명: 건['제품명'] });
}

/** 관리자 + 시트 소유자(소유자는 보호에서 뺄 수 없음) */
function _요청함허용계정_(ss) {
  const 소유자 = ss.getOwner(); // 공유 드라이브의 시트는 소유자가 없다.
  return (CONFIG.관리자이메일 || []).concat(소유자 ? 소유자.getEmail() : [])
    .map(e => String(e).toLowerCase().trim()).filter(Boolean);
}

function _요청함보호확인_(ss, 시트) {
  const 보호 = 시트.getProtections(SpreadsheetApp.ProtectionType.SHEET)[0];
  if (!보호 || 보호.isWarningOnly() || 보호.canDomainEdit() || 보호.getUnprotectedRanges().length) {
    throw new Error('요청함 탭이 관리자만 편집하도록 보호돼 있지 않아 처리하지 않습니다. 메뉴의 "요청함 준비"를 실행하세요.');
  }
  const 허용 = _요청함허용계정_(ss);
  const 외부 = 보호.getEditors().map(u => u.getEmail().toLowerCase()).filter(e => 허용.indexOf(e) < 0);
  if (외부.length) throw new Error('관리자가 아닌 계정이 요청함을 편집할 수 있어 처리하지 않습니다: ' + 외부.join(', '));
}
