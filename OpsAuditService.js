/* Apps Script adapter. No source-sheet edits, sending, or site submissions. */
var OPS_AUDIT_ENV = {
  dev: { scriptId: '1bx5uSpQYH1EHz39W_OcyZRcP2EVKX4AzRObZyvcAyO60XjpkirllRbE3', spreadsheetId: '10s6qNxBtYUZOEyTdbPLs7_iL-z5CPwwa5w7mi1XO3Z8' },
  prod: { scriptId: '1UXFGYy3N5UkyqLkZdsd6TwVsgS583kMUmi-BtVPLvJ6zmew7ccPtRior', spreadsheetId: '1JMQu53s8W8dAZlUhTWzCuTdZedFvFjmdwKzTQvlHBso' }
};
var OPS_AUDIT_REPORT_SHEET = '업무점검_결과';
var OPS_AUDIT_EVIDENCE_SHEET = '업무점검_사이트근거';

function _opsEnvironment_() {
  var id = ScriptApp.getScriptId();
  if (id === OPS_AUDIT_ENV.dev.scriptId) return { name: 'dev', spreadsheetId: OPS_AUDIT_ENV.dev.spreadsheetId };
  if (id === OPS_AUDIT_ENV.prod.scriptId) return { name: 'prod', spreadsheetId: OPS_AUDIT_ENV.prod.spreadsheetId };
  throw new Error('등록되지 않은 Apps Script 환경입니다.');
}
function _opsUser_(background) {
  var active = String(Session.getActiveUser().getEmail() || '').trim().toLowerCase();
  var effective = String(Session.getEffectiveUser().getEmail() || '').trim().toLowerCase();
  if (background) {
    if (!effective || PropertiesService.getScriptProperties().getProperty('OPS_AUDIT_OWNER') !== effective) throw new Error('자동 점검 실행 계정이 일치하지 않습니다.');
    return effective;
  }
  if (!_관리자여부() || !active || active !== effective) throw new Error('관리자 본인 계정에서만 메일을 점검할 수 있습니다.');
  return active;
}
function _opsDate_(value) {
  return Object.prototype.toString.call(value) === '[object Date]'
    ? Utilities.formatDate(value, 'Asia/Seoul', 'yyyy-MM-dd') : OpsAuditCore.date(value);
}
function _opsRecords_(ss, user) {
  var sheet = ss.getSheetByName('일정관리');
  if (!sheet) throw new Error('일정관리 탭이 없습니다. 백업 탭으로 대체하지 않습니다.');
  var values = sheet.getDataRange().getValues();
  var headers = values.shift().map(function (v) { return String(v).trim(); });
  ['접수번호', '담당심사원', '기업명', '제품명', '상태'].forEach(function (key) {
    if (headers.indexOf(key) < 0 || headers.indexOf(key) !== headers.lastIndexOf(key)) throw new Error('필수 헤더 누락 또는 중복: ' + key);
  });
  var reviewerSheet = ss.getSheetByName('심사원관리'), currentReviewer = '';
  if (reviewerSheet) {
    var reviewers = reviewerSheet.getDataRange().getValues(), rh = reviewers.shift().map(String);
    var emailIndex = rh.indexOf('이메일'), nameIndex = rh.indexOf('심사원명');
    reviewers.forEach(function (r) { if (String(r[emailIndex] || '').toLowerCase().trim() === user) currentReviewer = String(r[nameIndex] || '').trim(); });
  }
  if (!currentReviewer) throw new Error('실행 계정에 해당하는 심사원을 심사원관리에서 찾지 못했습니다.');
  function val(r, key) { var n = headers.indexOf(key); return n < 0 || r[n] == null ? '' : r[n]; }
  var records = values.map(function (r, index) {
    return { row:index + 2, id:String(val(r,'접수번호')).trim(), company:String(val(r,'기업명')).trim(), product:String(val(r,'제품명')).trim(),
      reviewer:String(val(r,'담당심사원')).trim(), contact:String(val(r,'담당자명')).trim(), email:String(val(r,'이메일')).trim(),
      status:String(val(r,'상태')).trim(), note:String(val(r,'특이사항')).trim(), received:_opsDate_(val(r,'접수일자')),
      reviewDate:_opsDate_(val(r,'심사접수일')), deadline:_opsDate_(val(r,'마감예정일')), extension:_opsDate_(val(r,'연장마감일')),
      supplement:_opsDate_(val(r,'보완요청일')), notice:_opsDate_(val(r,'적합통보일')) };
  }).filter(function (r) {
    return /^AI\d{8}-\d{4}$/.test(r.id) && (!/완료|종료|취소|반려/.test(r.status) || (/완료.*적합/.test(r.status) && !r.notice));
  });
  records.forEach(function (r) { r.checkSchedule = r.reviewer === currentReviewer; });
  return { records:records, reviewer:currentReviewer, gid:sheet.getSheetId() };
}
function _opsQueryLiteral_(value) { return '"' + String(value || '').replace(/["\\\r\n]/g, ' ').trim() + '"'; }
function _opsSentEvidence_(record, cache, startedAt) {
  var company = String(record.company).replace(/주식회사|\(주\)|㈜/g, '').trim();
  var terms = [_opsQueryLiteral_(record.id)];
  if (/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(record.email)) terms.push('to:' + record.email);
  if (company) terms.push(_opsQueryLiteral_(company));
  var q = 'in:sent -in:trash {' + terms.join(' ') + '}';
  if (record.reviewDate || record.received) {
    // Gmail date operators use Pacific midnight. Widen two days; the core checks KST dates.
    var since = new Date((record.reviewDate || record.received) + 'T00:00:00Z');
    since.setUTCDate(since.getUTCDate() - 2);
    q += ' after:' + since.toISOString().slice(0,10).replace(/-/g, '/');
  }
  if (cache[q]) return cache[q];
  var persistentCache = typeof CacheService !== 'undefined' ? CacheService.getUserCache() : null;
  var cacheKey = '';
  if (persistentCache) {
    cacheKey = 'ops-mail:' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,q+'|'+record.product));
    var cached = persistentCache.get(cacheKey);
    if (cached) { try { return cache[q]=JSON.parse(cached); } catch (e) {} }
  }
  var result = { state:'complete', query:q, messages:[], scanned:0 }, pageToken = '', found = false;
  try {
    do {
      if (Date.now() - startedAt > 180000 || result.scanned >= 100) { result.state = 'partial'; break; }
      var args = { q:q, maxResults:Math.min(50, 100 - result.scanned) };
      if (pageToken) args.pageToken = pageToken;
      var page = Gmail.Users.Messages.list('me', args);
      var entries = page.messages || [];
      for (var index=0; index<entries.length; index++) {
        if (Date.now()-startedAt>180000) {result.state='partial';break;}
        var entry=entries[index];
        var m = GmailApp.getMessageById(entry.id);
        var candidate={ id:m.getId(), sent:true, draft:m.isDraft(), subject:m.getSubject(), body:OpsAuditCore.currentBody(m.getPlainBody()),
          date:Utilities.formatDate(m.getDate(), 'Asia/Seoul', 'yyyy-MM-dd'),
          url:'https://mail.google.com/mail/u/?authuser=' + encodeURIComponent(Session.getEffectiveUser().getEmail()) + '#all/' + m.getId() };
        result.scanned++;
        if (OpsAuditCore.scheduleMatch(record,candidate)) {result.messages.push(candidate);found=true;break;}
      }
      pageToken = page.nextPageToken || '';
      if (found) {result.state='matched';break;}
      if (pageToken && result.scanned >= 100) result.state = 'partial';
    } while (pageToken && result.state === 'complete');
  } catch (error) { result.state = 'error'; result.error = String(error.message || error); }
  if (persistentCache && ['complete','matched'].includes(result.state)) {
    var serialized=JSON.stringify(result);
    if (serialized.length<85000) persistentCache.put(cacheKey,serialized,result.state==='matched'?3600:300);
  }
  cache[q] = result; return result;
}
function _opsDriveFolders_() {
  var result = { state:'complete', folders:{} };
  try {
    var root = DriveApp.getFolderById(CONFIG.드라이브폴더ID || '0ACHUTQog4EV6Uk9PVA');
    var iterator = root.getFolders(), count = 0;
    while (iterator.hasNext()) {
      if (++count > 2000) { result.state = 'partial'; break; }
      var folder = iterator.next(), matches = folder.getName().match(/AI\d{8}-\d{4}/g) || [];
      matches.forEach(function (id) {
        if (result.folders[id]) result.folders[id].duplicate = true;
        else result.folders[id] = { id:folder.getId(), name:folder.getName(), url:folder.getUrl() };
      });
    }
  } catch (error) { result.state = 'error'; result.error = String(error.message || error); }
  return result;
}
function _opsSiteEvidence_(ss) {
  var sheet = ss.getSheetByName(OPS_AUDIT_EVIDENCE_SHEET), result = {};
  if (!sheet || sheet.getLastRow() < 2) return result;
  sheet.getRange(2,1,sheet.getLastRow()-1,3).getValues().forEach(function (r) {
    try { var entry=JSON.parse(String(r[2])); if (entry.id === r[0]) result[r[0]]=entry; } catch (e) {}
  });
  return result;
}
function _opsRun_(options, background) {
  var user = _opsUser_(background), env = _opsEnvironment_();
  options = options || {};
  var sourceName=options.source==='prod'?'prod':env.name;
  var ss=SpreadsheetApp.openById(OPS_AUDIT_ENV[sourceName].spreadsheetId);
  var source = _opsRecords_(ss,user), records = source.records;
  if (options.scope !== 'all') records = records.filter(function (r) { return r.checkSchedule; });
  var cursor = Math.max(0, Number(options.cursor) || 0), limit = Math.min(8, Math.max(1, Number(options.limit) || 4));
  var selected = Array.isArray(options.ids) ? records.filter(function(r){return options.ids.indexOf(r.id)>=0;}).slice(0,limit) : records.slice(cursor,cursor+limit);
  var fingerprint=Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,JSON.stringify(records)));
  if(options.fingerprint && options.fingerprint!==fingerprint) throw new Error('점검 도중 원본 시트가 변경됐습니다. 최신 자료로 점검을 다시 시작하세요.');
  var evidence = {}, mails = {}, startedAt = Date.now();
  var drive = options.drive === false ? {state:'not_checked',folders:{}} : _opsDriveFolders_();
  var sites = _opsSiteEvidence_(SpreadsheetApp.openById(env.spreadsheetId));
  selected.forEach(function (record) {
    var siteEntry = sites[record.id];
    var e = { mail:record.checkSchedule && options.mail !== false ? _opsSentEvidence_(record,mails,startedAt) : {state:'not_checked',messages:[]},
      drive:{state:drive.state,folderId:drive.folders[record.id] && drive.folders[record.id].id || '',filesChecked:false,error:drive.error || ''} };
    if (siteEntry) { e.site=siteEntry.site; e.approval=siteEntry.approval; e.reviewerChange=siteEntry.reviewerChange; }
    evidence[record.id]=e;
  });
  var result=OpsAuditCore.audit({today:Utilities.formatDate(new Date(),'Asia/Seoul','yyyy-MM-dd'),records:selected,evidence:evidence});
  result.environment=env.name; result.sourceEnvironment=sourceName; result.fingerprint=fingerprint; result.sourceUrl=ss.getUrl()+'#gid='+source.gid; result.reviewer=source.reviewer; result.mailbox=user;
  result.readAt=Utilities.formatDate(new Date(),'Asia/Seoul','yyyy-MM-dd HH:mm:ss'); result.total=records.length;
  result.nextCursor=cursor+selected.length<records.length ? cursor+selected.length : null;
  return result;
}
function 업무자동점검조회(options) { return _opsRun_(options,false); }
function 업무자동점검열기() { _심사일정새탭열기_('ops'); }
function _opsWriteAllowed_() {
  var env=_opsEnvironment_();
  if (env.name!=='dev') throw new Error('현재 자동화 검증 쓰기는 개발 시트에서만 허용됩니다.');
  return SpreadsheetApp.openById(env.spreadsheetId);
}
function _opsCell_(value) { var v=value==null?'':String(value); return /^[=+\-@]/.test(v) ? "'"+v : v; }
function _opsWriteReport_(ss, result) {
  var header=['점검시각','접수번호','기업명','제품명','시트 담당심사원','실제 담당심사원','기업 담당자','이메일','상태','마감일','일정메일','구분','처리할 일','근거'];
  var rows=[header];
  (result.items||[]).forEach(function (item) {
    item.issues.forEach(function (issue) { rows.push([result.readAt,item.id,item.company,item.product,item.reviewer,item.actualReviewer,item.contact,item.email,item.status,item.deadline,item.scheduleMail,issue.kind,issue.action,issue.evidence]); });
  });
  var sheet=ss.getSheetByName(OPS_AUDIT_REPORT_SHEET)||ss.insertSheet(OPS_AUDIT_REPORT_SHEET);
  var oldRows=sheet.getLastRow();
  if (oldRows>rows.length) sheet.getRange(rows.length+1,1,oldRows-rows.length,header.length).clearContent();
  sheet.getRange(1,1,rows.length,header.length).setValues(rows.map(function (r) { return r.map(_opsCell_); }));
  sheet.setFrozenRows(1); sheet.getRange(1,1,1,header.length).setFontWeight('bold');
  return {url:ss.getUrl()+'#gid='+sheet.getSheetId(),rows:rows.length-1};
}
function 업무자동점검결과저장(result) {
  _opsUser_(false); var ss=_opsWriteAllowed_();
  if (!result || result.environment!=='dev' || !Array.isArray(result.items) || result.items.length>500) throw new Error('개발 환경의 유효한 점검 결과가 필요합니다.');
  return _opsWriteReport_(ss,result);
}
function 업무점검사이트근거등록(input) {
  _opsUser_(false); var ss=_opsWriteAllowed_();
  var entries=typeof input==='string'?JSON.parse(input):input;
  if (!Array.isArray(entries)||entries.length>100) throw new Error('접수번호별 근거 배열(최대100건)이 필요합니다.');
  var existing=_opsSiteEvidence_(ss);
  entries.forEach(function (entry) {
    if (!entry || !/^AI\d{8}-\d{4}$/.test(entry.id) || !entry.site || !OpsAuditCore.date(entry.site.checkedAt)) throw new Error('접수번호·사이트 확인시각이 필요합니다.');
    if (!/^https:\/\/(admin\.)?aiverify\.kr\//.test(String(entry.site.url||''))) throw new Error('실제로 확인한 aiverify.kr 근거 URL이 필요합니다.');
    if (JSON.stringify(entry).length>20000) throw new Error('근거가 너무 큽니다. 비밀번호·원문 파일을 입력하지 마세요.');
    existing[entry.id]=entry;
  });
  var rows=[['접수번호','확인시각','근거JSON']].concat(Object.keys(existing).sort().map(function (id) {return [id,existing[id].site.checkedAt,JSON.stringify(existing[id])];}));
  var sheet=ss.getSheetByName(OPS_AUDIT_EVIDENCE_SHEET)||ss.insertSheet(OPS_AUDIT_EVIDENCE_SHEET);
  sheet.getRange(1,1,rows.length,3).setValues(rows);sheet.setFrozenRows(1);
  return {count:entries.length};
}
