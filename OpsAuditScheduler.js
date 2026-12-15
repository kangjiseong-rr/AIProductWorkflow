/* Resumable dev-only audit. Does not send mail or submit site decisions. */
var OPS_AUDIT_STAGE_SHEET='업무점검_실행';
function _opsSchedulerProps_(){return PropertiesService.getScriptProperties();}
function 업무정기점검상태(){
  var user=_opsUser_(false),p=_opsSchedulerProps_();
  if(p.getProperty('OPS_AUDIT_OWNER') && p.getProperty('OPS_AUDIT_OWNER')!==user)throw new Error('정기 점검 소유자가 다릅니다.');
  var state=JSON.parse(p.getProperty('OPS_AUDIT_STATE')||'null');
  return {enabled:p.getProperty('OPS_AUDIT_ENABLED')==='true',owner:p.getProperty('OPS_AUDIT_OWNER')||user,
    source:p.getProperty('OPS_AUDIT_SOURCE')||'prod',state:state,
    lastCompleted:p.getProperty('OPS_AUDIT_LAST_COMPLETED')||'',error:p.getProperty('OPS_AUDIT_ERROR')||''};
}
function 업무정기점검설정(options){
  var user=_opsUser_(false);_opsWriteAllowed_();
  var p=_opsSchedulerProps_(),owner=p.getProperty('OPS_AUDIT_OWNER');
  if(owner && owner!==user)throw new Error('기존 정기 점검 소유자 계정에서 변경하세요.');
  options=options||{};
  if(typeof options.enabled!=='boolean')throw new Error('사용 여부가 필요합니다.');
  // Create first: lack of OAuth consent must not leave an enabled but unscheduled job.
  var triggers=ScriptApp.getProjectTriggers().filter(function(t){return t.getHandlerFunction()==='업무정기점검실행';});
  if(options.enabled && !triggers.length)ScriptApp.newTrigger('업무정기점검실행').timeBased().everyMinutes(5).create();
  if(!options.enabled)triggers.forEach(function(t){ScriptApp.deleteTrigger(t);});
  p.setProperties({OPS_AUDIT_OWNER:user,OPS_AUDIT_ENABLED:String(options.enabled),OPS_AUDIT_SOURCE:options.source==='dev'?'dev':'prod'});
  p.deleteProperty('OPS_AUDIT_STATE');p.deleteProperty('OPS_AUDIT_NEXT_AT');p.deleteProperty('OPS_AUDIT_ERROR');
  return 업무정기점검상태();
}
function _opsStageBatch_(ss,state,result){
  var sheet=ss.getSheetByName(OPS_AUDIT_STAGE_SHEET)||ss.insertSheet(OPS_AUDIT_STAGE_SHEET);
  var rows=sheet.getLastRow()>1?sheet.getRange(2,1,sheet.getLastRow()-1,3).getValues():[];
  var map={};rows.forEach(function(r){if(r[0]===state.runId)map[r[1]]=r[2];});
  result.items.forEach(function(item){map[item.id]=JSON.stringify(item);});
  var output=[['실행ID','접수번호','점검결과JSON']];
  state.ids.forEach(function(id){if(map[id])output.push([state.runId,id,map[id]]);});
  var previous=sheet.getLastRow();
  sheet.getRange(1,1,output.length,3).setValues(output);
  if(previous>output.length)sheet.getRange(output.length+1,1,previous-output.length,3).clearContent();
  return output.slice(1).map(function(r){return JSON.parse(r[2]);});
}
function 업무정기점검실행(){
  _opsWriteAllowed_();var user=_opsUser_(true),p=_opsSchedulerProps_();
  if(p.getProperty('OPS_AUDIT_ENABLED')!=='true')return {state:'disabled'};
  var lock=LockService.getScriptLock();if(!lock.tryLock(1000))return {state:'busy'};
  try{
    if(Number(p.getProperty('OPS_AUDIT_NEXT_AT')||0)>Date.now())return {state:'waiting'};
    var ss=_opsWriteAllowed_(),source=p.getProperty('OPS_AUDIT_SOURCE')||'prod';
    var state=JSON.parse(p.getProperty('OPS_AUDIT_STATE')||'null');
    if(!state){
      var records=_opsRecords_(SpreadsheetApp.openById(OPS_AUDIT_ENV[source].spreadsheetId),user).records;
      state={runId:Utilities.getUuid(),source:source,ids:records.map(function(r){return r.id;}),cursor:0,
        fingerprint:Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,JSON.stringify(records))),
        startedAt:Utilities.formatDate(new Date(),'Asia/Seoul','yyyy-MM-dd HH:mm:ss')};
      if(JSON.stringify(state).length>8000)throw new Error('점검 대상이 저장 한도를 초과했습니다.');
      p.setProperty('OPS_AUDIT_STATE',JSON.stringify(state));
    }
    var ids=state.ids.slice(state.cursor,state.cursor+4);
    var result=_opsRun_({source:state.source,scope:'all',ids:ids,limit:4,fingerprint:state.fingerprint},true);
    var items=_opsStageBatch_(ss,state,result);
    state.cursor+=ids.length;
    if(state.cursor>=state.ids.length){
      if(items.length!==state.ids.length)throw new Error('실행 결과 일부가 누락됐습니다. 완성된 보고서로 발행하지 않습니다.');
      result.items=items;result.startedAt=state.startedAt;
      var report=_opsWriteReport_(ss,result);
      p.setProperty('OPS_AUDIT_LAST_COMPLETED',result.readAt);
      p.setProperty('OPS_AUDIT_NEXT_AT',String(Date.now()+60*60*1000));
      p.deleteProperty('OPS_AUDIT_STATE');p.deleteProperty('OPS_AUDIT_ERROR');
      return {state:'complete',cases:items.length,report:report};
    }
    p.setProperty('OPS_AUDIT_STATE',JSON.stringify(state));p.deleteProperty('OPS_AUDIT_ERROR');
    return {state:'running',checked:state.cursor,total:state.ids.length};
  }catch(error){
    p.setProperty('OPS_AUDIT_ERROR',String(error.message||error));
    // A changed source restarts the next cycle; a failed batch retains its cursor for retry.
    if(/원본 시트가 변경/.test(String(error)))p.deleteProperty('OPS_AUDIT_STATE');
    throw error;
  }finally{lock.releaseLock();}
}
function 업무정기점검1회실행(){_opsUser_(false);return 업무정기점검실행();}
