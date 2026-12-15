/* Shared deterministic rules. Runs in Apps Script and Node without service access. */
var OpsAuditCore = (function () {
  'use strict';
  function text(value) { return value == null ? '' : String(value).trim(); }
  function normalize(value) { return text(value).normalize('NFKC').toLowerCase().replace(/\s+/g, ''); }
  function date(value) {
    var match = text(value).match(/^(\d{4}|\d{2})[.\-/]\s*(\d{1,2})[.\-/]\s*(\d{1,2})(?:\D|$)/);
    if (!match) return '';
    var year = Number(match[1]); if (year < 100) year += 2000;
    var month = Number(match[2]), day = Number(match[3]);
    var check = new Date(Date.UTC(year, month - 1, day));
    if (check.getUTCFullYear() !== year || check.getUTCMonth() !== month - 1 || check.getUTCDate() !== day) return '';
    return year + '-' + String(month).padStart(2, '0') + '-' + String(day).padStart(2, '0');
  }
  function currentBody(body) {
    return text(body).split(/\n(?:\s*>|[- ]*(?:Original Message|Forwarded message|전달된 메일)|\s*On .+wrote:|\s*20\d{2}년 .+님이 작성:|\s*(?:From|보낸 사람|보낸사람)\s*:)/i)[0];
  }
  function productAliases(record) {
    var values = [record.product].concat(record.productAliases || []);
    // A comma separates license descriptors in the source, not an inferred model family.
    if (text(record.product).includes(',')) values.push(text(record.product).split(',')[0]);
    return Array.from(new Set(values.map(normalize).filter(function (v) { return v.length >= 5; })));
  }
  function scheduleMatch(record, message) {
    if (!message.sent || message.draft) return false;
    var subject = text(message.subject), body = currentBody(message.body);
    var haystack = subject + '\n' + body;
    if (!/(?:기술\s*심사[\s\S]{0,30}일정|일정[\s\S]{0,30}(?:확인|가능|방문|협의))/.test(haystack)) return false;
    var ids = haystack.match(/AI\d{8}-\d{4}/g) || [];
    if (ids.length) return ids.includes(record.id);
    var sentDate = date(message.date), received = date(record.reviewDate || record.received);
    if (!sentDate || (received && sentDate < received)) return false;
    var compact = normalize(haystack);
    return productAliases(record).some(function (alias) { return compact.includes(alias); });
  }
  function latestSupplement(site) {
    var requests = (site && site.supplements || []).slice().sort(function (a, b) { return text(a.requestedAt).localeCompare(text(b.requestedAt)); });
    var latest = requests[requests.length - 1];
    if (!latest) return null;
    return { round: latest.round || requests.length, requestedAt: latest.requestedAt,
      submittedAt: latest.submittedAt || '', pending: !latest.submittedAt || text(latest.submittedAt) < text(latest.requestedAt),
      request: latest.request || '' };
  }
  function auditRecord(record, evidence, today) {
    evidence = evidence || {};
    var issues = [], site = evidence.site || null;
    var closed = /완료|종료|취소|반려/.test(text(record.status));
    var deadline = date(record.extension || record.deadline);
    function issue(code, kind, action, evidenceText) { issues.push({ code: code, kind: kind, action: action, evidence: evidenceText || '' }); }
    if (site && (!date(site.checkedAt) || date(site.checkedAt) !== date(today))) {
      issue('SITE_EVIDENCE_STALE', '확인 제한', '사이트 근거를 오늘 다시 확인', site.checkedAt || '확인시각 없음');
      site = null;
    }
    var mail = evidence.mail || { state: 'not_checked', messages: [] };
    var matches = (mail.messages || []).filter(function (m) { return scheduleMatch(record, m); });
    var checkSchedule = !closed && record.checkSchedule !== false;
    var scheduleState = !checkSchedule ? 'not_applicable' : matches.length ? 'sent' : mail.state === 'complete' ? 'not_found' : mail.state || 'not_checked';
    if (!closed) {
      if (checkSchedule && scheduleState === 'not_found') issue('SCHEDULE_MAIL_MISSING', '후속 처리', '일정 확인 메일 발송 내역 확인·안내', '접수번호·제품별 보낸메일 검색 결과 없음');
      else if (checkSchedule && !matches.length) issue('MAIL_COVERAGE_INCOMPLETE', '확인 제한', '메일 검색 재확인', mail.error || '메일 검색이 완료되지 않아 미발송으로 단정할 수 없음');
      if (deadline && date(today) && deadline < date(today)) issue('DEADLINE_PASSED', '기한 확인', '실제 연장·재보완 및 진행 상황 확인', '시트상 기한 ' + deadline);
    }
    if (matches.length && text(record.status) === '대기' && !text(record.note)) issue('SCHEDULE_NOTE_MISSING', '기록 누락', '일정 문의 발송일·현재 진행 상태 기록', matches[0].date);
    var siteDone = site && /^(DONE|확인완료|결과안내\(적합\))$/.test(site.status);
    var supplement = latestSupplement(site);
    var approved = evidence.approval && evidence.approval.approved;
    var pendingRequest = site && (/REQUEST|요청/.test(text(site.status)) || supplement && supplement.pending);
    if (!text(record.notice) && (/완료.*적합/.test(text(record.status)) || approved) && !/종료|취소|반려/.test(text(record.status))) {
      if (siteDone) issue('NOTICE_RECORD_MISSING', '기록 누락', '실제 통보·완료 처리일 기록', site.completedAt || site.status);
      else if (approved && site && !siteDone && !pendingRequest) issue('NOTICE_READY', '후속 처리', '승인 근거 확인 후 적합통보', evidence.approval.date);
      else issue('NOTICE_NEEDS_VERIFICATION', '사이트 확인', '승인 메일·사이트 처리 여부 대조', '시트 적합통보일 공란');
    }
    if (site && /SUPPLEMENT|보완/.test(text(site.status)) && !text(record.supplement)) issue('SUPPLEMENT_RECORD_MISSING', '기록 누락', '사이트 보완요청일·현재 차수 기록', site.checkedAt);
    if (supplement && supplement.pending) issue('LATEST_SUPPLEMENT_PENDING', '기업 회신 대기', '최신 차수의 보완 제출 추적', supplement.requestedAt + ' ' + supplement.request);
    if (evidence.reviewerChange && evidence.reviewerChange.reviewer !== record.reviewer) issue('REVIEWER_MISMATCH', '기록 누락', '담당 변경 근거와 시트 배정 대조', evidence.reviewerChange.date + ' ' + evidence.reviewerChange.reviewer);
    if (site && site.documentStatus === '대기' && (!site.technicalStatus || site.technicalStatus === '-')) issue('KOSA_DOCUMENT_WAIT', 'KOSA 대기', '서류심사 완료 후 TTA 접수 대상 여부 확인', 'TTA 기술심사 접수 대상 아님');
    if (!evidence.drive || evidence.drive.state !== 'complete') issue('DRIVE_NOT_CHECKED', '확인 제한', '프로젝트 폴더·신청 파일 보관 확인', evidence.drive && evidence.drive.error);
    else if (!evidence.drive.folderId) issue('DRIVE_FOLDER_MISSING', '후속 처리', '접수 등록 이력과 프로젝트 폴더 확인');
    else if (evidence.drive.filesChecked && !evidence.drive.hasExcel) issue('SOURCE_EXCEL_MISSING', '후속 처리', '원본 엑셀 보관 확인');
    if (!site) issue('SITE_NOT_CHECKED', '사이트 확인', '관리자 사이트 현재 상태·최신 차수 확인', '브라우저 확인 근거 없음');
    return { id: record.id, row: record.row, company: record.company, product: record.product,
      reviewer: record.reviewer, actualReviewer: evidence.reviewerChange && evidence.reviewerChange.reviewer || record.reviewer,
      contact: record.contact, email: record.email, status: record.status, deadline: deadline,
      scheduleMail: scheduleState, scheduleMessages: matches.map(function (m) { return { id: m.id, date: m.date, url: m.url }; }),
      siteCheckedAt: site && site.checkedAt || '', latestSupplement: supplement, issues: issues };
  }
  function audit(input) {
    input = input || {};
    var seen = new Set();
    var records = (input.records || []).filter(function (r) {
      if (!/^AI\d{8}-\d{4}$/.test(text(r.id))) return false;
      if (seen.has(r.id)) throw new Error('중복 접수번호: ' + r.id);
      seen.add(r.id); return true;
    });
    var items = records.map(function (r) { return auditRecord(r, (input.evidence || {})[r.id], input.today); });
    return { version: 1, today: date(input.today), items: items,
      summary: { cases: items.length, findings: items.reduce(function (n, r) { return n + r.issues.length; }, 0),
        scheduleMissing: items.filter(function (r) { return r.scheduleMail === 'not_found'; }).length,
        incompleteMail: items.filter(function (r) { return !['sent', 'not_found', 'not_applicable'].includes(r.scheduleMail); }).length } };
  }
  return { audit: audit, auditRecord: auditRecord, date: date, currentBody: currentBody, scheduleMatch: scheduleMatch, latestSupplement: latestSupplement };
})();
if (typeof module !== 'undefined' && module.exports) module.exports = OpsAuditCore;
