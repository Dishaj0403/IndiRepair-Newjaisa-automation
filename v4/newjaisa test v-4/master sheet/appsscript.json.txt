/**
 * Client service automation — reusable Google Apps Script engine.
 * Copy this project per client. Edit ONLY ClientConfig.gs for a new client.
 * Matches NewJaisa's existing 32-column Sheet1 (A:AF). NO Note column Q.
 * Column mapping and row offsets verified against the supplied 11-Nov-2026 headers.
 * Existing workflow, approval parser, and send markers retained.
 * Email monitoring: ONLY post-cutover ACTIVE_(TEST/LIVE) ledger tickets with T active and AB not terminal.
 * Gmail optimization: permanent terminal thread cache + Gmail label exclusion;
 * unchanged conversations are NOT re-read during the overlapping intake window.
 * Historic/closed/failed tickets are quarantined; no Gmail/Drive work for them.
 * IMPORTANT: setupProductionAutomation() pauses all work by default. Audit, then resume.
 * TEST admissions never become LIVE admissions; use separate test tickets.
 */
// Resolve configuration when a function runs, after all script files have loaded.
// This avoids cross-file initialization-order errors in Google Apps Script.
// Business operating window: 07:00–24:00 in India Standard Time.
// A time-driven trigger can still fire overnight, but exits before any case work.
// Guard the processing functions too, so manual runs and event triggers cannot bypass it.
const WORKING_HOURS = Object.freeze({START_HOUR: 7, TIME_ZONE: 'Asia/Kolkata'});

function isWithinWorkingHours_() {
  const hour = Number(Utilities.formatDate(new Date(), WORKING_HOURS.TIME_ZONE, 'H'));
  return hour >= WORKING_HOURS.START_HOUR && hour <= 23;
}

function skipOutsideWorkingHours_(operation){
  if(!isAutomationArmed_()){
    Logger.log('SAFETY DEFERRED (paused/not armed/mode changed): '+operation);
    return true;
  }
  if(isWithinWorkingHours_())return false;
  Logger.log('DEFERRED outside 07:00–24:00 IST: '+operation);
  return true;
}

function clientConfig_() {
  if (typeof CLIENT_CONFIG === 'undefined') {
    throw new Error('Missing ClientConfig.gs: define CLIENT_CONFIG before running automation.');
  }
  return CLIENT_CONFIG;
}


/**
 * PRODUCTION SAFETY LAYER (fail-closed).
 * A safety ledger is seeded with EVERY existing ticket at setup. Only NEW cases
 * imported by this project's Gmail intake after cutover can be admitted.
 * Closed/Failed are irreversible automation tombstones, even if sheet text is edited.
 * Existing form responses are excluded by sheet-ID-specific row baselines.
 * Never remove ledger rows or reset CUTOVER_KEY in an installed project.
 */
const NJ_SAFETY = Object.freeze({
  LEDGER_TAB: '_NJ_Safety_Ledger',
  PAUSE: 'NJ_PAUSED',
  ARMED_MODE: 'NJ_SAFE_ARMED_MODE',
  HEADERS: ['Ticket Number','Safety State','Registered At','Reason']
});
function safetyKey_(suffix){return clientConfig_().PROPERTY_PREFIX+'SAFETY_'+suffix;}
function cutoverMs_(){return Number(props_().getProperty(safetyKey_('CUTOVER_MS')))||0;}
function isAutomationArmed_(){
  return cutoverMs_()>0 && props_().getProperty(NJ_SAFETY.PAUSE)==='NO' &&
    props_().getProperty(NJ_SAFETY.ARMED_MODE)===clientConfig_().MODE;
}
function assertAutomationArmed_(operation){
  if(!isAutomationArmed_())throw new Error('SAFETY BLOCK: '+operation+' requires an armed matching-mode production cutover. Run setupProductionAutomation(), productionSafetyAudit(), resumeNewjaisaAutomation().');
}
function terminalState_(operational,caseStatus){
  const u=normalizedEmailStatus_(operational),ac=normalizedEmailStatus_(caseStatus);
  if(['failed','case failed','cancelled','canceled'].includes(u)||['failed','case failed'].includes(ac))return 'FAILED';
  if(['closed','case closed','resolved','completed'].includes(u)||['closed','case closed','resolved','completed'].includes(ac))return 'CLOSED';
  return '';
}
function ledgerSheet_(ss,create){
  const book=ss||getSpreadsheet_();let sh=book.getSheetByName(NJ_SAFETY.LEDGER_TAB);
  if(!sh&&create){
    sh=book.insertSheet(NJ_SAFETY.LEDGER_TAB);
    sh.getRange(1,1,1,4).setValues([NJ_SAFETY.HEADERS]);
    sh.setFrozenRows(1);
    sh.hideSheet();
  }
  if(!sh)throw new Error('SAFETY BLOCK: safety ledger missing. Run setupProductionAutomation().');
  return sh;
}
function ledgerMap_(ss){
  const sh=ledgerSheet_(ss,false),n=sh.getLastRow(),map=Object.create(null);
  if(n>1)sh.getRange(2,1,n-1,4).getDisplayValues().forEach((r,i)=>{
    const ticket=ticket_(r[0]);if(ticket)map[ticket]={state:r[1],row:i+2};
  });
  return map;
}
function allowedLedgerState_(){return 'ACTIVE_'+clientConfig_().MODE;}
function ledgerActive_(ticket,map){
  const entry=(map||ledgerMap_())[ticket_(ticket)];
  return !!entry&&entry.state===allowedLedgerState_();
}
function formBaselineKey_(sh){return safetyKey_('FORM_ROW_'+sh.getSheetId());}
function formRowAfterCutover_(sh,row){
  const raw=props_().getProperty(formBaselineKey_(sh));
  return raw!==null && row>Number(raw) && cutoverMs_()>0;
}
function registerFreshTicket_(ticket){
  const id=ticket_(ticket),sh=ledgerSheet_(),existing=ledgerMap_();
  if(!validCaseId_(id)||existing[id])return false; // no historical-ticket resurrection
  sh.appendRow([id,allowedLedgerState_(),new Date(),'NEW email imported after safety cutover']);
  return true;
}
function markTicketTerminal_(ticket,state){
  if(!['CLOSED','FAILED'].includes(state))throw new Error('Invalid terminal state');
  const id=ticket_(ticket),entry=ledgerMap_()[id];
  if(!entry||['CLOSED','FAILED'].includes(entry.state))return false;
  const sh=ledgerSheet_();sh.getRange(entry.row,2,1,3)
    .setValues([[state,new Date(),'Terminal status recorded; automation cannot reopen this ticket']]);
  // Only the ticket-to-thread cache is touched here; never read a closed case's
  // Gmail messages. Terminal conversations are excluded from future intake.
  try{archiveTerminalThreadForTicket_(id);}catch(e){Logger.log('Thread archive warning #'+id+': '+error_(e));}
  return true;
}
function ensureSafetyBaseline_(ss){
  const sh=ss.getSheetByName(clientConfig_().MAIN);
  if(!sh)throw new Error('Main sheet missing: '+clientConfig_().MAIN);
  const ledger=ledgerSheet_(ss,true),index=ledgerMap_(ss),last=sh.getLastRow();
  const existing=Object.create(null),batch=[];
  if(last>1)sh.getRange(2,3,last-1,29).getDisplayValues().forEach((r,i)=>{
    const ticket=ticket_(r[0]);if(!ticket)return;
    if(existing[ticket])throw new Error('Duplicate ticket #'+ticket+' in main sheet rows '+existing[ticket]+' and '+(i+2)+'; fix before setup.');
    existing[ticket]=i+2;
    if(index[ticket])return;
    const terminal=terminalState_(r[17],r[28]);
    batch.push([ticket,terminal||'HISTORICAL',new Date(),
      'Existing spreadsheet ticket quarantined at safety setup; never imported/reopened']);
  });
  if(batch.length)ledger.getRange(ledger.getLastRow()+1,1,batch.length,4).setValues(batch);
  const p=props_();
  getResponseSheets_(ss).forEach(response=>{
    const k=formBaselineKey_(response);
    if(p.getProperty(k)===null)p.setProperty(k,String(response.getLastRow()));
  });
  if(!cutoverMs_())p.setProperty(safetyKey_('CUTOVER_MS'),String(Date.now()));
  Logger.log('Safety baseline: '+batch.length+' prior tickets quarantined; cutover='+new Date(cutoverMs_()).toISOString());
  return batch.length;
}
function eligibleRows_(sh){
  const last=sh.getLastRow(),map=ledgerMap_(),out=[];
  if(last<2)return out;
  // C:AE one sheet read; terminal/old cases never reach Gmail or Drive methods.
  const grid=sh.getRange(2,3,last-1,29).getDisplayValues();
  grid.forEach((r,i)=>{
    const ticket=ticket_(r[0]);
    if(!ledgerActive_(ticket,map))return;
    if(terminalState_(r[17],r[28]))return;
    if(!activeEmailStatus_(r[17]))return;
    out.push({row:i+2,ticket,values:r});
  });
  return out;
}
function assertOutboundEnabled_(operation){
  assertAutomationArmed_(operation);
  if(!isWithinWorkingHours_())throw new Error('SAFETY BLOCK: outside 07:00–24:00 IST');
  validateClientConfig_();
  if(clientConfig_().MODE==='LIVE'){
    const alias=addr_(clientConfig_().ALIAS);
    const aliases=GmailApp.getAliases().map(addr_);
    const account=addr_(Session.getEffectiveUser().getEmail());
    if(!alias||(alias!==account&&!aliases.includes(alias)))
      throw new Error('SAFETY BLOCK: configured sender alias unavailable under the trigger creator account: '+alias);
  }
}
/** READ-ONLY: performs NO Gmail searches, sends, Drive writes or sheet edits. */
function productionSafetyAudit(){
  validateClientConfig_();const ss=getSpreadsheet_(),sh=mainSheet_();validateLayout_(sh);
  const ledger=ledgerMap_(ss),eligible=eligibleRows_(sh),data=sh.getLastRow()>1?
    sh.getRange(2,3,sh.getLastRow()-1,29).getDisplayValues():[];
  const summary={mode:clientConfig_().MODE,armed:isAutomationArmed_(),paused:props_().getProperty(NJ_SAFETY.PAUSE),
    cutover:cutoverMs_()?new Date(cutoverMs_()).toISOString():'MISSING',
    totalRows:data.length,historical:0,terminal:0,unregistered:0,eligible:eligible.length,
    pendingApprovalRequests:0,pendingTechnicianAssignments:0,duplicateTickets:[],eligibleTicketExamples:eligible.slice(0,30).map(x=>x.ticket)};
  const seen=Object.create(null);
  data.forEach(r=>{
    const id=ticket_(r[0]);if(!id)return;
    if(seen[id])summary.duplicateTickets.push(id);seen[id]=true;
    const s=ledger[id];
    if(!s)summary.unregistered++;
    else if(['CLOSED','FAILED'].includes(s.state)||terminalState_(r[17],r[28]))summary.terminal++;
    else if(s.state==='HISTORICAL'||s.state!==allowedLedgerState_())summary.historical++;
  });
  eligible.forEach(item=>{
    const r=item.values;
    if(norm_(r[25])==='send')summary.pendingApprovalRequests++; // AB relative to C
    if(technicianEmail_(r[27]))summary.pendingTechnicianAssignments++; // AD relative to C
  });
  if(summary.duplicateTickets.length)throw new Error('SAFETY BLOCK duplicate IDs: '+summary.duplicateTickets.join(','));
  Logger.log(JSON.stringify(summary,null,2));return summary;
}

// NewJaisa's actual Sheet1 has NO Note column; Q=Email Subject through AF=Photo Folder.
// Fail closed if anyone inserts/removes/reorders columns after this deployment.
const NJ_HEADERS = {
  3:['Ticket Number'], 7:['Item Model/Description'],
  17:['Email Subject'], 18:['Email Message ID'], 19:['Processed At'],
  20:['Status'], 21:['Acknowledgment Sent','Acknowledgement Sent'],
  22:['Vendor Quotation'], 23:['Vendor'], 24:['Quantity'], 25:['Acknowledgment Sent At','Acknowledgement Sent At'],
  26:['Cost'], 27:['Spare Part Details','Spare part details'],
  28:['Approval Sent'], 29:['Approval Received','Approval received'],
  30:['Technicians','Technician'], 31:['Case Status'], 32:['Photo Folder']
};


/**
 * Column T is the operational status, not column AB (technician form status).
 * ONLY these values qualify for ongoing email monitoring.
 * Blank / Closed / Failed / any unrecognized value are NOT monitored.
 */
function normalizedEmailStatus_(value) {
  return norm_(value).replace(/[-_]+/g,' ').replace(/\s+/g,' ');
}
function activeEmailStatus_(value) {
  const s = normalizedEmailStatus_(value);
  return s === 'in progress' || s === 'on hold';
}
function rowAllowsEmailWork_(sh,row){
  if(row<2)return false;
  const r=sh.getRange(row,3,1,29).getDisplayValues()[0];
  if(!ledgerActive_(r[0]))return false;
  if(terminalState_(r[17],r[28]))return false;  // T or AE is terminal
  return activeEmailStatus_(r[17]);
}

function diagnoseTrackedCaseStatuses(){return productionSafetyAudit();}

function newIntakeSearch_(){
  assertAutomationArmed_('newIntakeSearch_');
  const p=props_(),key=clientConfig_().PROPERTY_PREFIX+'INTAKE_LAST_SCAN_MS';
  const started=Date.now(),cutover=cutoverMs_();
  const previous=Number(p.getProperty(key))||cutover;
  const since=Math.max(cutover,previous-30*60*1000);
  // Gmail filters terminal conversations up-front. The local thread cache is
  // a second barrier because Gmail's negative operators may still yield a
  // conversation containing other matching messages.
  const base=String(clientConfig_().QUERY||'').trim();
  const query=(base+' after:'+Math.floor(since/1000)+
    ' -label:"'+terminalGmailLabelName_()+'"').trim();
  const limit=Math.max(1,Math.min(500,Number(clientConfig_().MAX_THREADS)||50));
  const threads=searchAll_(query,limit);
  Logger.log('Intake: '+threads.length+' recent threads, from '+new Date(since).toISOString());
  return {threads,since,started,key,limit};
}

function setupProductionAutomationImpl_(){
  validateClientConfig_();
  // Fail CLOSED even if another trigger fires midway through setup.
  const p=props_();p.setProperty(NJ_SAFETY.PAUSE,'YES');p.deleteProperty(NJ_SAFETY.ARMED_MODE);
  const ss=SpreadsheetApp.getActiveSpreadsheet();
  if(!ss)throw new Error('Open this project from the client spreadsheet.');
  const sheet=ss.getSheetByName(clientConfig_().MAIN);
  if(!sheet)throw new Error('Missing main tab '+clientConfig_().MAIN);
  // Strictly read-only layout validation before touching ANY sheet cell.
  validateLayout_(sheet);
  p.setProperty(clientConfig_().PROP_ID,ss.getId());
  ensureSafetyBaseline_(ss);
  ScriptApp.getProjectTriggers().filter(t=>['approvalOnEdit','technicianCaseFormSubmit','runBackgroundAutomation','processNewjaisaEscalations','processApprovalResponsesOnly','processCostApprovalReplies'].includes(t.getHandlerFunction())).forEach(t=>ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('approvalOnEdit').forSpreadsheet(ss).onEdit().create();
  ScriptApp.newTrigger('technicianCaseFormSubmit').forSpreadsheet(ss).onFormSubmit().create();
  ScriptApp.newTrigger('runBackgroundAutomation').timeBased().everyMinutes(15).create();
  Logger.log('Triggers installed PAUSED. Review productionSafetyAudit(), then run resumeNewjaisaAutomation().');
  return productionSafetyAudit();
}

function getSpreadsheet_() {
  const id = PropertiesService.getScriptProperties().getProperty(clientConfig_().PROP_ID);
  if (!id) throw new Error('Run setupProductionAutomation() first.');
  return SpreadsheetApp.openById(id);
}
function mainSheet_() {
  const sh = getSpreadsheet_().getSheetByName(clientConfig_().MAIN);
  if (!sh) throw new Error('Missing main tab ' + clientConfig_().MAIN);
  return sh;
}
function escapeRegex_(s) {return String(s).replace(/[.*+?^${}()|[\]\\]/g,'\\$&');}
function recipientAllowed_(address){
  const email=addr_(address),cfg=clientConfig_();if(!email)return false;
  if(cfg.MODE==='TEST')return email===addr_(cfg.TEST_RECIPIENT);
  if(cfg.MODE!=='LIVE'||cfg.LIVE_APPROVED!==true)return false;
  return [...(cfg.INTAKE_SENDERS||[]),...(cfg.REPLY_RECIPIENTS||[])].map(addr_).includes(email);
}

function assertRecipientAllowed_(address,context) {
  if(!recipientAllowed_(address)) throw new Error('Blocked '+context+' recipient: '+address+' (mode '+clientConfig_().MODE+')');
}
function validateClientConfig_(){
  const cfg=clientConfig_(),errors=[];
  if(!['TEST','LIVE'].includes(cfg.MODE))errors.push('MODE must be TEST or LIVE');
  for(const k of ['CLIENT_NAME','MAIN','FROM','ALIAS','REPLY_TO','SENDER_NAME','SIGNATURE','PHOTO_PARENT','PHOTO_FOLDER_PREFIX','MARKER_NAME','PROPERTY_PREFIX','PROP_ID','PHOTO_PARENT_PROPERTY','PROCESS_LABEL','ACK_LABEL','RESPONSE_MARKER']){
    if(!String(cfg[k]||'').trim())errors.push(k+' missing');
  }
  for(const k of ['INTAKE_SENDERS','REPLY_RECIPIENTS','APPROVAL_SENDERS']){
    if(!Array.isArray(cfg[k])||!cfg[k].length||cfg[k].some(x=>!addr_(x)))errors.push(k+' must be a list of email addresses');
  }
  if(!Array.isArray(cfg.TECHNICIANS)||cfg.TECHNICIANS.some(t=>!t||!addr_(t.email)||!t.name||!Array.isArray(t.aliases)))errors.push('TECHNICIANS entries need name, email, aliases[]');
  if(!cfg.COL||typeof cfg.COL!=='object')errors.push('COL mapping missing');
  if(cfg.MODE==='TEST'&&!addr_(cfg.TEST_RECIPIENT))errors.push('TEST_RECIPIENT must be valid');
  if(cfg.MODE==='LIVE'&&cfg.LIVE_APPROVED!==true)errors.push('LIVE_APPROVED must be true');
  if(cfg.MODE==='LIVE'&&cfg.BCC)errors.push('BCC must be blank in production (prevent unintended recipients)');
  if(cfg.MODE==='LIVE'&&cfg.PHOTO_SHARING&&cfg.ALLOW_PUBLIC_PHOTO_LINKS!==true)errors.push('Public photo links require ALLOW_PUBLIC_PHOTO_LINKS=true');
  if(cfg.MAX_FORMS_PER_RUN!==undefined&&(!Number.isInteger(Number(cfg.MAX_FORMS_PER_RUN))||Number(cfg.MAX_FORMS_PER_RUN)<1))errors.push('MAX_FORMS_PER_RUN must be positive integer');
  if(errors.length)throw new Error('Invalid client configuration:\n'+errors.join('\n'));
}

function norm_(x) {return String(x == null ? '' : x).toLowerCase().trim().replace(/\s+/g,' ');}
function val_(sh,r,c) {return String(sh.getRange(r,c).getDisplayValue() || '').trim();}
function ticket_(x) {return String(x == null ? '' : x).trim().replace(/^(?:case|ticket)(?:\s*(?:id|no\.?|number))?\s*[:#-]?\s*/i,'').replace(/^#\s*/,'').replace(/\.0$/,'');}
function addr_(x) {const m=String(x||'').match(/[a-z0-9._%+-]+@[a-z0-9.-]+\.[a-z]{2,}/i);return m?m[0].toLowerCase():'';}
function error_(e) {return String(e && e.message || e).slice(0,800);}
function now_() {return Utilities.formatDate(new Date(),Session.getScriptTimeZone()||'Asia/Kolkata','yyyy-MM-dd HH:mm:ss');}
function escape_(s) {return String(s==null?'':s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;').replace(/'/g,'&#39;');}
function setHeaderIfBlank_(s,c,h) {if(!val_(s,1,c))s.getRange(1,c).setValue(h);}
function validateLayout_(sh) {
  const problems=[];
  const expected = {TICKET:3, MODEL:7, SUBJECT:17, MID:18, STATUS:20,
    ACK:21, ACK_AT:25, COST:26, SPARE:27, SENT:28, RECEIVED:29,
    TECH:30, CASE:31, PHOTO_FOLDER:32, QUANTITY:24, VENDOR:23, QUOTATION:22};
  const configured = clientConfig_().COL;
  Object.keys(expected).forEach(name => {
    if (configured[name] !== expected[name]) {
      problems.push('ClientConfig.gs COL.' + name + ' must be ' + expected[name] +
        ' for this production sheet; found ' + configured[name]);
    }
  });
  Object.keys(NJ_HEADERS).forEach(c => {
    const actual=norm_(val_(sh,1,Number(c)));
    if(!NJ_HEADERS[c].some(h=>norm_(h)===actual)) problems.push('Column '+c+' expected '+NJ_HEADERS[c][0]+'; found '+val_(sh,1,Number(c)));
  });
  if(problems.length)throw new Error('Column headers do not match:\n'+problems.join('\n'));
}
function getLock_(wait) { if (NJ_LOCK_DEPTH) return {releaseLock(){}}; const lock=LockService.getScriptLock();if(!lock.tryLock(wait||10000))return null;return lock;}
function props_() {return PropertiesService.getScriptProperties();}
function key_(kind,ticket,detail) {return clientConfig_().PROPERTY_PREFIX+kind+'_'+ticket_(ticket)+(detail?'_'+String(detail).toLowerCase():'');}
function original_(id) {if(!id)throw new Error('Missing Gmail Message ID in R');return GmailApp.getMessageById(id);}
function options_(html){
  const cfg=clientConfig_();
  if(cfg.BCC)throw new Error('SAFETY BLOCK: no BCC permitted by guarded sender');
  const o={htmlBody:html,replyTo:cfg.REPLY_TO,name:cfg.SENDER_NAME};
  const alias=addr_(cfg.ALIAS);
  if(GmailApp.getAliases().map(addr_).includes(alias))o.from=cfg.ALIAS;
  else if(cfg.MODE==='LIVE'&&alias!==addr_(Session.getEffectiveUser().getEmail()))
    throw new Error('Configured sender alias unavailable: '+alias);
  return o;
}

function isForbiddenAssignmentClientReply_(kind,body) {
  return String(kind||'').trim().toUpperCase()==='ONWAY' ||
    /technician\s+.{1,120}\s+has been assigned to Case\s*#?\d+\s+and is on the way/i.test(String(body||''));
}
function reply_(msg,body){
  assertOutboundEnabled_('client reply');
  if(isForbiddenAssignmentClientReply_('',body))throw new Error('Blocked ONWAY client message');
  const cfg=clientConfig_(),from=addr_(msg.getFrom());
  const replyTo=typeof msg.getReplyTo==='function'?addr_(msg.getReplyTo()):'';
  if(!(cfg.INTAKE_SENDERS||[]).map(addr_).includes(from))throw new Error('Unapproved client sender '+from);
  if(replyTo&&!(cfg.REPLY_RECIPIENTS||[]).map(addr_).includes(replyTo))throw new Error('Unapproved Reply-To '+replyTo);
  const target=replyTo||from;
  assertRecipientAllowed_(target,'reply');
  return msg.reply(body,options_(escape_(body).replace(/\n/g,'<br>')));
}

function htmlText_(html) {
  return String(html||'').replace(/<br\s*\/?\s*>/gi,'\n').replace(/<[^>]+>/g,' ')
    .replace(/&nbsp;|&#160;/gi,' ').replace(/&amp;/gi,'&')
    .replace(/&lt;/gi,'<').replace(/&gt;/gi,'>').replace(/&quot;/gi,'"')
    .replace(/&#39;/gi,"'").replace(/\s+/g,' ').trim();
}
// INTAKE V4: supported label aliases map into the EXISTING Sheet1 columns.
const NJ_FIELD_NAMES=['Onsite Scheduled Date','Ticket Number','Priority Type','Serial Number',
  'Asset Type','Item Model/Description','Suspected Issue','First Level Troubleshooting',
  'Onsite Call Type','Onsite Assigned To','Address with PIN code','Customer Name',
  'Customer Email Address','Customer Contact Number','Alternative Contact Number','Note'];
const NJ_ALIASES={
  'ticket id':'Ticket Number','ticket no':'Ticket Number','case id':'Ticket Number',
  'case number':'Ticket Number','case no':'Ticket Number','ticket':'Ticket Number',
  'sale type':'Priority Type','sales type':'Priority Type','priority':'Priority Type',
  'product description':'Item Model/Description','product model':'Item Model/Description',
  'model':'Item Model/Description','device model':'Item Model/Description',
  'product type':'Asset Type','device type':'Asset Type',
  'issue':'Suspected Issue','issue description':'Suspected Issue',
  'problem':'Suspected Issue','problem description':'Suspected Issue',
  'customer address':'Address with PIN code','address':'Address with PIN code',
  'address with pin':'Address with PIN code','requester name':'Customer Name',
  'customer':'Customer Name','contact name':'Customer Name',
  'customer email':'Customer Email Address','email id':'Customer Email Address',
  'customer mobile':'Customer Contact Number','phone number':'Customer Contact Number',
  'phone':'Customer Contact Number','mobile number':'Customer Contact Number',
  'contact number':'Customer Contact Number','mobile':'Customer Contact Number',
  'alternate contact':'Alternative Contact Number',
  'agent':'Onsite Assigned To','assigned to':'Onsite Assigned To',
  'last status changed on':'Onsite Scheduled Date',
  'status':'Note','case title':'Note','subject':'Note',
  'asp name':'Note'
};
function canonical_(label) {
  const n=norm_(label).replace(/\s*:\s*$/,'').replace(/\s+/g,' ');
  if(n.startsWith('first level troubleshoot'))return 'First Level Troubleshooting';
  return NJ_ALIASES[n]||NJ_FIELD_NAMES.find(f=>norm_(f)===n)||'';
}
function validCaseId_(s){return /^\d{4,9}$/.test(ticket_(s));}
function emptyCase_(){return {ticket:'',fields:{}};}
function putField_(fields,label,value){
  const key=canonical_(label),v=String(value||'').trim();
  if(key&&v&&!fields[key])fields[key]=v;
}
function caseFromFields_(fields){
  const ticket=ticket_(fields['Ticket Number']);
  return validCaseId_(ticket)?{ticket,fields}:null;
}
function htmlRows_(html){
  return (String(html||'').match(/<tr\b[^>]*>[\s\S]*?<\/tr>/gi)||[]).map(row=>{
    const cells=[],rx=/<(?:td|th)\b[^>]*>([\s\S]*?)<\/(?:td|th)>/gi;let m;
    while((m=rx.exec(row)))cells.push(htmlText_(m[1]));
    return cells;
  }).filter(x=>x.length);
}
function parseHeaderTables_(html){
  const found=[],rows=htmlRows_(html);
  for(let i=0;i<rows.length;i++){
    const headings=rows[i].map(canonical_),ticketCol=headings.indexOf('Ticket Number');
    // A real multi-column header must contain several recognized fields, not a label-value row.
    if(ticketCol<0||headings.filter(Boolean).length<3)continue;
    for(let j=i+1;j<rows.length;j++){
      const cells=rows[j];
      if(cells.length!==rows[i].length)break;
      const id=ticket_(cells[ticketCol]);
      if(!validCaseId_(id))break;
      const fields={};
      headings.forEach((label,k)=>{if(label&&cells[k])putField_(fields,label,cells[k]);});
      fields['Ticket Number']=id;
      found.push({ticket:id,fields});
    }
  }
  return found;
}
function parseLabelPairs_(html,plain){
  const fields={};
  htmlRows_(html).forEach(cells=>{
    // Existing two-column tables or label/value/label/value grids.
    for(let j=0;j+1<cells.length;j+=2){
      if(canonical_(cells[j])&&!canonical_(cells[j+1]))putField_(fields,cells[j],cells[j+1]);
    }
  });
  const lines=String(plain||'').split(/\r?\n/);
  lines.forEach((line,i)=>{
    const m=line.match(/^\s*([^:]{2,75})\s*:\s*(.*)$/);
    if(!m)return;
    const key=canonical_(m[1]);
    if(key&&!fields[key]){
      const next=lines.slice(i+1).find(x=>x.trim())||'';
      putField_(fields,m[1],m[2].trim()||next.trim());
    }
  });
  return fields;
}
function parsePlainTable_(plain){
  const results=[],lines=String(plain||'').split(/\r?\n/).map(x=>x.trim()).filter(Boolean);
  // Some senders send pipe/tab-separated tables with no HTML.
  for(let i=0;i<lines.length;i++){
    const sep=lines[i].includes('\t')?'\t':lines[i].includes('|')?'|':'';
    if(!sep)continue;
    const headers=lines[i].split(sep).map(x=>canonical_(x.trim()));
    const index=headers.indexOf('Ticket Number');
    if(index<0||headers.filter(Boolean).length<3)continue;
    for(let j=i+1;j<lines.length;j++){
      if(/^\s*[-|:\s]+$/.test(lines[j]))continue;
      const cells=lines[j].split(sep).map(x=>x.trim());
      if(cells.length!==headers.length||!validCaseId_(cells[index]))break;
      const fields={};headers.forEach((h,k)=>{if(h)putField_(fields,h,cells[k]);});
      fields['Ticket Number']=ticket_(cells[index]);
      results.push({ticket:fields['Ticket Number'],fields});
    }
  }
  return results;
}
function parseEdify_(subject,plain){
  if(!/\bedify\b/i.test(subject))return null;
  const lines=String(plain||'').split(/\r?\n/).map(x=>x.trim()).filter(Boolean)
    .filter(x=>!/^on .+wrote:|^from:|^thanks|^regards/i.test(x));
  const subId=(subject.match(/\bedify\s*[-:#]?\s*(\d{4,9})\b/i)||[])[1];
  const firstId=lines.findIndex(x=>/^#?\d{4,9}$/.test(x));
  const id=subId||(firstId>=0?ticket_(lines[firstId]):'');
  if(!validCaseId_(id))return null;
  const start=firstId>=0?firstId+1:0;
  const content=lines.slice(start);
  const fields={'Ticket Number':id};
  if(/^(B2B|B2C)$/i.test(content[0]||''))fields['Priority Type']=content.shift();
  if(/^(laptop|desktop|chromebook|monitor|printer|tablet|server)$/i.test(content[0]||''))fields['Asset Type']=content.shift();
  if(/^[A-Z][A-Z0-9]*[-/][A-Z0-9-]{3,}$/i.test(content[0]||''))fields['Serial Number']=content.shift();
  if(content.length)fields['Item Model/Description']=content.shift().replace(/^"|"$/g,'').trim();
  if(content.length)fields['Suspected Issue']=content.shift();
  if(content.length)fields['Customer Name']=content.shift();
  const phoneIndex=content.findIndex(x=>/(?:\+?91[\s-]?)?[6-9]\d{9}\b/.test(x.replace(/[\s-]/g,'')));
  if(phoneIndex>=0){
    fields['Customer Contact Number']=(content[phoneIndex].match(/(?:\+?91[\s-]?)?[6-9]\d{9}\b/)||[])[0]||content[phoneIndex];
    fields['Address with PIN code']=content.slice(phoneIndex+1).filter(x=>!/^(mob|phone)\s*:/i.test(x)).join('\n');
  }else fields['Address with PIN code']=content.join('\n');
  return {ticket:id,fields};
}


function subjectOnsiteRequest_(subject) {
  const s = String(subject || '');

  if (!/^\s*Onsite Request For\b/i.test(s)) {
    return null;
  }

  const id = s.match(
    /\bCase\s*(?:no\.?|number|id)?\s*[:#-]?\s*#?\s*(\d{4,9})\b/i
  );

  if (!id) return null;

  const issue = s.match(
    /^\s*Onsite Request For\s*\|\|\s*(.*?)\s*\|\|\s*Case\b/i
  );

  return {
    ticket: id[1],
    issue: issue ? issue[1].trim() : ''
  };
}


function parseMailCases_(msg){
  const subject=String(msg.getSubject()||''),html=String(msg.getBody()||''),plain=String(msg.getPlainBody()||'');
  let cases=parseHeaderTables_(html).concat(parsePlainTable_(plain));
  // With a valid multi-case table, NEVER invent an extra case from the subject.
  if(!cases.length){
    const f=parseLabelPairs_(html,plain),full=subject+'\n'+plain;
    
const onsite = subjectOnsiteRequest_(subject);

if (onsite) {
  if (!f['Ticket Number']) {
    f['Ticket Number'] = onsite.ticket;
  }

  if (!f['Suspected Issue'] && onsite.issue) {
    f['Suspected Issue'] = onsite.issue;
  }
}

    const explicit=(full.match(/\b(?:case|ticket)\s*(?:no\.?|number|id|#)?\s*[:#-]?\s*#?\s*(\d{4,9})\b/i)||[])[1];
    if(!f['Ticket Number']&&explicit)f['Ticket Number']=explicit;
    const labeled=caseFromFields_(f);
    if(labeled)cases.push(labeled);
    else {const edify=parseEdify_(subject,plain);if(edify)cases.push(edify);}
  }
  const unique={};
  cases.forEach(c=>{
    if(!validCaseId_(c.ticket))return;
    const existing=unique[c.ticket];
    if(!existing)unique[c.ticket]=c;
    else Object.keys(c.fields).forEach(k=>{if(!existing.fields[k])existing.fields[k]=c.fields[k];});
  });
  return Object.keys(unique).map(k=>unique[k]);
}
// Compatibility for any callers expecting the prior single-case API.
function parseMail_(msg){return parseMailCases_(msg)[0]||emptyCase_();}
function rowFor_(sheet,ticket,id) {
  const n=sheet.getLastRow();if(n<2)return 0;
  const grid=sheet.getRange(2,3,n-1,16).getDisplayValues();
  if(ticket)for(let i=0;i<grid.length;i++)if(ticket_(grid[i][0])===ticket_(ticket))return i+2;
  // Never collapse different cases from the same multi-case email onto one row.
  if(!ticket&&id)for(let i=0;i<grid.length;i++)if(String(grid[i][15]).trim()===id)return i+2;
  return 0;
}
function intakeSender_(msg){
  const sender=addr_(msg.getFrom());
  return clientConfig_().INTAKE_SENDERS.includes(sender);
}
function intakeMessage_(msg) {
  if (!intakeSender_(msg)) return false;
  const subject=String(msg.getSubject()||'');
  if (/^\s*(?:re|fw|fwd)\s*:/i.test(subject)) return false;
  if (new RegExp('\\['+escapeRegex_(clientConfig_().MARKER_NAME)+':','i')
      .test(freshReply_(msg.getPlainBody()))) return false;
  const request=subjectOnsiteRequest_(subject);
  return parseMailCases_(msg).some(c =>
    (request && ticket_(c.ticket)===request.ticket) ||
    c.fields['Item Model/Description'] || c.fields['Serial Number'] ||
    c.fields['Customer Contact Number'] || c.fields['Customer Name']
  );
}
function escalationMessage_(thread){return thread.getMessages().find(intakeMessage_);}
function getOrCreateLabel_(name) {return GmailApp.getUserLabelByName(name)||GmailApp.createLabel(name);}
function searchAll_(query,limit) {
  const results=[];const page=100;
  for(let offset=0;offset<limit;offset+=page){
    const part=GmailApp.search(query,offset,Math.min(page,limit-offset));
    if(!part.length)break;results.push(...part);if(part.length<page)break;
  }
  return results;
}
function sendMarker_(kind,ticket,detail) {
  // Persistent visible marker, used to recover after Gmail accepted mail but before a sheet/property write.
  return '['+clientConfig_().MARKER_NAME+': '+kind+'/'+ticket_(ticket)+(detail?'/'+detail:'')+']';
}
function outgoingExists_(thread,marker) {
  // Gmail may take a moment to update thread messages; this check is best-effort.
  return thread.getMessages().some(m=>freshReply_(m.getPlainBody()).includes(marker));
}
function onceReply_(msg,ticket,kind,body,detail){
  assertOutboundEnabled_(kind+' email');
  if(isForbiddenAssignmentClientReply_(kind,body))return false;
  const p=props_(),k=key_(kind,ticket,detail);
  if(p.getProperty(k))return false;
  const marker=sendMarker_(kind,ticket,detail);
  if(outgoingExists_(msg.getThread(),marker)){
    p.setProperty(k,'RECOVERED '+now_());return false;
  }
  // Mark attempt before sending: uncertain failures do not automatically re-send.
  p.setProperty(k,'ATTEMPTED '+now_());
  reply_(msg,body+'\n\n'+marker);
  p.setProperty(k,'SENT '+now_());
  return true;
}

/**
 * Gmail quota optimization. This is an append/update-only, hidden, local cache.
 * Search still has to run to discover NEW mail, but getMessages() is skipped
 * for already-seen unchanged threads, and ALWAYS skipped for terminal threads.
 * Keep this sheet and the original safety ledger across future upgrades.
 */
const NJ_INTAKE_CACHE = Object.freeze({TAB:'_NJ_Intake_Thread_Cache',
  HEADERS:['Gmail Thread ID','Last Message Epoch MS','Disposition','Ticket Numbers','Updated At']});
function terminalGmailLabelName_(){return clientConfig_().PROCESS_LABEL+'_Terminal_Skip';}
function intakeThreadCacheSheet_(ss,create){
  const book=ss||getSpreadsheet_();
  let sh=book.getSheetByName(NJ_INTAKE_CACHE.TAB);
  if(!sh&&create){
    sh=book.insertSheet(NJ_INTAKE_CACHE.TAB);
    sh.getRange(1,1,1,5).setValues([NJ_INTAKE_CACHE.HEADERS]);
    sh.setFrozenRows(1);sh.hideSheet();
  }
  return sh;
}
function intakeThreadCacheMap_(sh){
  const out=Object.create(null);
  if(!sh||sh.getLastRow()<2)return out;
  sh.getRange(2,1,sh.getLastRow()-1,5).getDisplayValues().forEach((r,i)=>{
    if(!r[0])return;
    out[String(r[0])]={row:i+2,last:Number(r[1])||0,state:r[2],
      tickets:String(r[3]||'').split('|').map(ticket_).filter(Boolean)};
  });
  return out;
}
function rememberIntakeThread_(sh,map,id,lastMs,state,ticketIds){
  const key=String(id),prior=map[key];
  const tickets=[...new Set([...(prior?prior.tickets:[]),...(ticketIds||[])].map(ticket_).filter(Boolean))];
  const effectiveState=(prior&&prior.state==='SKIP_TERMINAL')?'SKIP_TERMINAL':state;
  const values=[key,Math.max(Number(lastMs)||0,prior?prior.last:0),effectiveState,tickets.join('|'),new Date()];
  if(prior)sh.getRange(prior.row,1,1,5).setValues([values]);
  else {sh.appendRow(values);}
  map[key]={row:prior?prior.row:sh.getLastRow(),last:values[1],state:effectiveState,tickets};
}
function cacheTicketIsTerminal_(id,ledger){
  const entry=ledger[ticket_(id)];
  return !!entry&&(entry.state==='HISTORICAL'||entry.state==='CLOSED'||
    entry.state==='FAILED'||entry.state!==allowedLedgerState_());
}
function archiveTerminalThreadForTicket_(ticket){
  // Runs when an ACTIVE ticket first becomes CLOSED/FAILED. No Gmail body reads.
  const ss=getSpreadsheet_(),cache=intakeThreadCacheSheet_(ss,false);
  if(!cache)return;
  const map=intakeThreadCacheMap_(cache),ledger=ledgerMap_(ss),label=terminalGmailLabelName_();
  Object.keys(map).forEach(id=>{
    const item=map[id];
    if(item.state==='SKIP_TERMINAL'||!item.tickets.includes(ticket_(ticket)))return;
    if(!item.tickets.length||!item.tickets.every(x=>cacheTicketIsTerminal_(x,ledger)))return;
    rememberIntakeThread_(cache,map,id,item.last,'SKIP_TERMINAL',item.tickets);
    // One optional label operation on the transition, NEVER during routine scans.
    if(isAutomationArmed_())try{
      const thr=GmailApp.getThreadById(id);
      if(thr)thr.addLabel(getOrCreateLabel_(label));
    }catch(e){Logger.log('Terminal Gmail label unavailable for thread '+id+': '+error_(e));}
  });
}

function processNewjaisaEscalationsImpl_(){
  validateClientConfig_();
  if(skipOutsideWorkingHours_('processNewjaisaEscalations'))return false;
  const lock=getLock_(15000);if(!lock)return false;
  try{
    const sh=mainSheet_();validateLayout_(sh);
    const ss=sh.getParent(),cacheSheet=intakeThreadCacheSheet_(ss,true);
    const cache=intakeThreadCacheMap_(cacheSheet),registered=ledgerMap_(ss);
    const rowMap=Object.create(null),knownMessageIds=Object.create(null),last=sh.getLastRow();
    if(last>=2)sh.getRange(2,3,last-1,29).getDisplayValues().forEach((r,i)=>{
      const id=ticket_(r[0]);if(!id)return;
      rowMap[id]=i+2;
      const originalMessageId=String(r[15]||'').trim(); // R relative to C
      if(originalMessageId){
        const prior=registered[id];
        const terminal=!!prior&&(prior.state!==allowedLedgerState_()||
          !!terminalState_(r[17],r[28]));
        knownMessageIds[originalMessageId]={ticket:id,terminal};
      }
    });
    const scan=newIntakeSearch_(),processed=getOrCreateLabel_(clientConfig_().PROCESS_LABEL),
      ackLabel=getOrCreateLabel_(clientConfig_().ACK_LABEL);
    let errors=0,skippedTerminal=0,skippedUnchanged=0,skippedBySubject=0,readThreads=0;
    for(const thread of scan.threads){
      try{
        const threadId=String(thread.getId()),seen=cache[threadId];
        // FIRST check the local registry, before getMessages() or any case work.
        if(seen&&seen.state==='SKIP_TERMINAL'){skippedTerminal++;continue;}
        // NewJaisa's "Onsite Request ... Case no" subject provides the ticket ID
        // WITHOUT a Gmail message-body read. This also protects against Gmail's
        // documented thread-ID changes when messages are added to a conversation.
        const onsite=subjectOnsiteRequest_(thread.getFirstMessageSubject());
        const subjectTicket=onsite?ticket_(onsite.ticket):'';
        if(subjectTicket&&cacheTicketIsTerminal_(subjectTicket,registered)){
          rememberIntakeThread_(cacheSheet,cache,threadId,0,'SKIP_TERMINAL',[subjectTicket]);
          try{thread.addLabel(getOrCreateLabel_(terminalGmailLabelName_()));}
          catch(e){Logger.log('Terminal label unavailable for '+threadId+': '+error_(e));}
          skippedBySubject++;continue;
        }
        const lastMessageMs=thread.getLastMessageDate().getTime();
        // The 30-minute overlapping Gmail search can return the same thread
        // repeatedly. No message/body fetch unless the thread actually changed.
        if(seen&&lastMessageMs<=seen.last){skippedUnchanged++;continue;}
        readThreads++;
        let ingested=false,acknowledged=false,recognized=0,nonterminal=0,unresolved=false;
        const ticketIds=[];
        const allMessages=thread.getMessages();
        // Even if the new activity is merely "Re: ...", identify an old
        // terminal conversation from its ORIGINAL stored message ID. No reply
        // parsing or additional Gmail lookups are needed for that decision.
        let knownTerminal=false,knownActive=false;
        allMessages.forEach(m=>{
          const found=knownMessageIds[m.getId()];
          if(!found)return;
          ticketIds.push(found.ticket);
          if(found.terminal)knownTerminal=true;else knownActive=true;
        });
        for(const msg of allMessages){
          if(msg.getDate().getTime()<scan.since||msg.getDate().getTime()<cutoverMs_())continue;
          if(!intakeMessage_(msg))continue;
          for(const data of parseMailCases_(msg)){
            recognized++;
            const ticket=ticket_(data.ticket),prior=registered[ticket],row0=rowMap[ticket]||0;
            ticketIds.push(ticket);
            // Historical/terminal/other-mode tickets are NEVER acted on.
            if(prior&&prior.state!==allowedLedgerState_())continue;
            if((row0&&!prior)||(!row0&&prior)){
              // Inconsistent state should not be archived as completed.
              unresolved=true;continue;
            }
            let row=row0;
            if(row&&!rowAllowsEmailWork_(sh,row))continue;
            nonterminal++;
            if(!row){
              const f=data.fields;
              if(!registerFreshTicket_(ticket)){
                unresolved=true;continue;
              }
              registered[ticket]={state:allowedLedgerState_()};
              sh.appendRow([msg.getDate(),f['Onsite Scheduled Date']||'',ticket,f['Priority Type']||'',
                f['Serial Number']||'',f['Asset Type']||'',f['Item Model/Description']||'',
                f['Suspected Issue']||'',f['First Level Troubleshooting']||'',
                f['Onsite Call Type']||'',f['Onsite Assigned To']||'',f['Address with PIN code']||'',
                f['Customer Name']||'',f['Customer Email Address']||'',f['Customer Contact Number']||'',
                f['Alternative Contact Number']||'',msg.getSubject(),msg.getId(),new Date(),'In progress']);
              row=sh.getLastRow();rowMap[ticket]=row;ingested=true;
              sh.getRange(row,1).setNumberFormat('M/d/yyyy h:mm AM/PM');
              sh.getRange(row,clientConfig_().COL.SUBJECT+2).setNumberFormat('M/d/yyyy h:mm AM/PM');
            }else if(!val_(sh,row,clientConfig_().COL.MID)){
              sh.getRange(row,clientConfig_().COL.MID).setValue(msg.getId());
            }
            const ack=sh.getRange(row,clientConfig_().COL.ACK);
            if(['YES','SENT','TRUE'].includes(val_(sh,row,clientConfig_().COL.ACK).toUpperCase()))continue;
            const from=addr_(msg.getFrom());
            const replyTo=typeof msg.getReplyTo==='function'?addr_(msg.getReplyTo()):'';
            if(!(clientConfig_().INTAKE_SENDERS||[]).map(addr_).includes(from)||
              !recipientAllowed_(replyTo||from)||
              (replyTo&&!(clientConfig_().REPLY_RECIPIENTS||[]).map(addr_).includes(replyTo))){
              ack.setNote('Imported without acknowledgment; recipient not on allowlist.');
              unresolved=true;continue;
            }
            const body='Dear Support Team,\n\nWe have received and acknowledged the escalation for Case No. #'+ticket+'.\nOur team will proceed with the necessary action.\n\nRegards,\n'+clientConfig_().SIGNATURE+'\nThis is an automated email.';
            const sent=onceReply_(msg,ticket,'ACK',body);
            ack.setValue('YES').setNote('Acknowledged or duplicate suppressed '+now_());
            sh.getRange(row,clientConfig_().COL.ACK_AT).setValue(new Date()).setNumberFormat('M/d/yyyy h:mm AM/PM');
            acknowledged=acknowledged||sent; njNotice_('Acknowledgment','SUCCESS',ticket,'Acknowledged');
          }
        }
        if(ingested)thread.addLabel(processed);
        if(acknowledged)thread.addLabel(ackLabel);
        // Keep incomplete threads eligible for retries. Cache complete threads,
        // including historical-only, so they cannot drain Gmail repeatedly.
        if(!unresolved){
          const terminalOnly=(recognized>0&&nonterminal===0)||
            (recognized===0&&knownTerminal&&!knownActive);
          rememberIntakeThread_(cacheSheet,cache,threadId,
            thread.getLastMessageDate().getTime(),
            terminalOnly?'SKIP_TERMINAL':'SEEN',ticketIds);
          if(terminalOnly)try{
            thread.addLabel(getOrCreateLabel_(terminalGmailLabelName_()));
          }catch(e){Logger.log('Terminal label unavailable for '+threadId+': '+error_(e));}
        }
      }catch(e){errors++;njNotice_('Intake','FAILED','',error_(e)); Logger.log('Intake thread '+thread.getId()+': '+error_(e));}
    }
    if(!errors&&scan.threads.length<scan.limit)props_().setProperty(scan.key,String(scan.started));
    else Logger.log('Intake cursor held due to errors or overflow; threads '+scan.threads.length);
    Logger.log('Gmail intake quota summary: searchedThreads='+scan.threads.length+
      ', readMessagesForThreads='+readThreads+', skippedTerminal='+skippedTerminal+
      ', skippedUnchanged='+skippedUnchanged+', skippedBySubject='+skippedBySubject);
    return errors===0;
  }finally{lock.releaseLock();}
}

function approvalOnEditImpl_(e){

  if(!e || !e.range) return;

  if (
    e.range.getSheet().getParent().getId() !==
    '1AAHc2aYU4iE2_4ok2qzlsgs1KmnU5thESW75kgXi3p4'
  ) return;

  validateLayout_(mainSheet_());
  if (handleNJVendorQuotationEdit_(e)) return;
  const rg=e.range,sh=rg.getSheet(),col=rg.getColumn(),row=rg.getRow(),cfg=clientConfig_();
  if(sh.getName()!==cfg.MAIN||row<2)return;
  // Record terminal states on single edits AND multi-row/multi-column pastes,
  // even while outbound automation is paused. Do NOT send for these edits.
  const endCol=col+rg.getNumColumns()-1;
  if(col<=cfg.COL.CASE&&endCol>=cfg.COL.STATUS&&
     (col<=cfg.COL.STATUS&&endCol>=cfg.COL.STATUS||col<=cfg.COL.CASE&&endCol>=cfg.COL.CASE)){
    for(let r=row;r<row+rg.getNumRows();r++){
      const id=ticket_(val_(sh,r,cfg.COL.TICKET));
      const terminal=terminalState_(val_(sh,r,cfg.COL.STATUS),val_(sh,r,cfg.COL.CASE));
      if(id&&terminal&&cutoverMs_())markTicketTerminal_(id,terminal);
    }
    return;
  }
  if(rg.getNumRows()!==1||rg.getNumColumns()!==1)return;
  if(skipOutsideWorkingHours_('approvalOnEdit')||!rowAllowsEmailWork_(sh,row))return;
  if(col===cfg.COL.SENT&&norm_(val_(sh,row,col))==='send'){
    try{sendApprovalForRow(sh,row);}catch(err){Logger.log('Approval edit '+row+': '+error_(err));}
  }else if(col===cfg.COL.TECH&&val_(sh,row,col)){
    try{sendTechnicianAssignment(sh,row,val_(sh,row,col));}catch(err){Logger.log('Technician edit '+row+': '+error_(err));}
  }
}

function sendApprovalForRowImpl_(sh,row){
  if(skipOutsideWorkingHours_('sendApprovalForRow'))return false;
  const lock=getLock_(15000);if(!lock)return false;
  const cfg=clientConfig_(),col=cfg.COL,cell=sh.getRange(row,col.SENT);
  let attempt=false;
  try{
    if(!rowAllowsEmailWork_(sh,row))return false;
    validateLayout_(sh);
    if(norm_(val_(sh,row,col.SENT))!=='send')return false; // No legacy YES/TRUE retries
    const ticket=ticket_(val_(sh,row,col.TICKET)),id=val_(sh,row,col.MID);
    if (njApprovalVendorPending_(ticket,sh,row)) { njNotice_('Approval','DEFERRED',ticket,'Vendor batch not finalized'); return false; }
    const cost=val_(sh,row,col.COST),spare=val_(sh,row,col.SPARE);
    if(!ticket||!id||!cost||!spare)throw new Error('Missing ticket/message ID/cost/spare details');
    if(val_(sh,row,col.RECEIVED)){
      cell.setValue('BLOCKED').setNote('Approval response already exists; never request reapproval.');return false;
    }
    const p=props_(),once=key_('APPROVAL_ONCE',ticket);
    if(p.getProperty(once)||p.getProperty(key_('APPROVAL_ACTIVE',ticket))){
      cell.setValue('SENT').setNote('Previously requested; reapproval forbidden.');return false;
    }
    const msg=original_(id),messages=msg.getThread().getMessages();
    if(trackedApprovalRequest_(messages,ticket)){
      p.setProperty(once,'RECOVERED '+now_());
      cell.setValue('SENT').setNote('Existing Gmail approval request recovered; duplicate blocked.');return false;
    }
    const cycle=Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,cost+'\n'+spare)).slice(0,18);
    const body='Dear Support Team,\n\nWe require your approval to proceed with the repair for Case No. #'+ticket+'.\n\nCost: '+cost+'\nSpare Part Details: '+spare+'\n\nPlease reply APPROVED or NOT APPROVED.\n\nRegards,\n'+cfg.SIGNATURE+'\nThis is an automated email.';
    assertOutboundEnabled_('approval request');
    // Write permanent guard BEFORE Gmail send; uncertain failure requires manual review.
    p.setProperty(once,'ATTEMPTED '+now_());attempt=true;
    reply_(msg,body+'\n\n'+sendMarker_('APPROVAL',ticket,cycle));
    const at=Date.now();
    p.setProperty(key_('APPROVAL',ticket,cycle),String(at));
    p.setProperty(key_('APPROVAL_ACTIVE',ticket),cycle+'|'+at);
    p.setProperty(once,'SENT '+at);
    cell.setValue('SENT').setNote('Sent once '+now_()+'; this case can never be reapproved automatically.'); njNotice_('Approval','SUCCESS',ticket,'Email sent');
    return true;
  }catch(e){
    // If Gmail's response is ambiguous, NEVER automatically retry.
    cell.setValue('ERROR').setNote((attempt?'POSSIBLE SEND - MANUAL REVIEW REQUIRED':'Not sent - fix inputs')+' '+now_()+'\n'+error_(e));
    njNotice_('Approval','FAILED',String(row),error_(e)); Logger.log('Approval send blocked/failed row '+row+': '+error_(e));return false;
  }finally{lock.releaseLock();}
}


function freshReply_(body) {

  let text = String(body || '')
    .replace(/\r\n?/g, '\n');

  const markers = [

    // Gmail quoted headers, including multiline headers
    /(?:^|\n)On\s+[\s\S]{3,500}?wrote:[ \t]*(?=\n|$)/i,

    // Other email reply formats
    /(?:^|\n)From:\s/i,
    /(?:^|\n)-----Original Message-----/i,
    /(?:^|\n)Sent:\s/i,
    /(?:^|\n)_{5,}/,
    /(?:^|\n)[ \t]*>/

  ];

  let cut = text.length;

  markers.forEach(rx => {

    const match = rx.exec(text);

    if (match) {
      cut = Math.min(cut, match.index);
    }

  });

  return text
    .slice(0, cut)
    .replace(/^[ \t]*>.*$/gm, '')
    .trim();

}


function decision_(body) {

  const t = freshReply_(body)
    .toLowerCase()
    .replace(/[,!.]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();

  if (!t || t.includes('?') || t.includes(' or ')) {
    return '';
  }

  // Negative approval responses
  if (/^(?:not approved|not approve|approval rejected|approval denied|rejected|denied|no|do not proceed|dont proceed|don't proceed|do not go ahead|not confirmed|not approved please do not proceed)$/.test(t)) {
    return 'NO';
  }

  // Positive approval responses
  if (/^(?:approved|approve|yes|ok|okay|confirmed|go ahead|please proceed|approval granted|approval is given|accepted|proceed with the repair|approved please proceed|approved go ahead|approved proceed|approved proceed with the repair|yes please proceed|yes go ahead|okay please proceed|approved please go ahead)$/.test(t)) {
    return 'YES';
  }

  // Ambiguous responses require manual review
  return '';

}


function approvalRequestIndex_(messages,ticket,cycle) {
  const marker=sendMarker_('APPROVAL',ticket,cycle);
  // The original outgoing approval contains the marker in its *new* text.
  // Replies may quote the same marker, so don't inspect quoted portions.
  for(let i=messages.length-1;i>=0;i--){
    if(freshReply_(messages[i].getPlainBody()).includes(marker))return i;
  }
  return -1;
}
function approvalSentEpoch_(msg,ticket,cycle) {
  const messages=msg.getThread().getMessages();
  const i=approvalRequestIndex_(messages,ticket,cycle);
  return i>=0?messages[i].getDate().getTime():0;
}
/**
 * Take decisions only from the authenticated sender of a message.
 * If a trusted sender forwards a short one-line approval as its first quoted
 * block (as seen in the NewJaisa email), read that first line, not the
 * older request that may itself contain "APPROVED or NOT APPROVED".
 */
function approvalReplyDecision_(body){
  const text=String(body||'').replace(/\r\n?/g,'\n').trim();
  if(!text)return '';
  // Forwarded/quoted text is not an independent authenticated approval. Manual review.
  if(/^On [^\n]{5,240}wrote:\s*\n/i.test(text))return '';
  return decision_(freshReply_(text));
}

function trackedApprovalRequest_(messages,ticket) {
  const rx=new RegExp('\\['+escapeRegex_(clientConfig_().MARKER_NAME)+
    ':\\s*APPROVAL\\/'+escapeRegex_(ticket)+'\\/([^\\]]+)\\]','i');
  for(let i=messages.length-1;i>=0;i--){
    const fresh=freshReply_(messages[i].getPlainBody());
    const m=fresh.match(rx);
    if(m && fresh.includes('We require your approval to proceed with the repair')){
      return {index:i,cycle:m[1],epoch:messages[i].getDate().getTime()};
    }
  }
  return null;
}

function processApprovalResponsesOnlyImpl_(){
  if(skipOutsideWorkingHours_('processApprovalResponsesOnly'))return false;
  const lock=getLock_(15000);if(!lock)return false;
  try{
    const sh=mainSheet_();validateLayout_(sh);
    const cfg=clientConfig_(),col=cfg.COL,allowed=(cfg.APPROVAL_SENDERS||[]).map(addr_);
    // Only whitelisted ACTIVE tickets; no Gmail lookups for Closed/Failed/Historical.
    eligibleRows_(sh).forEach(item=>{
      const row=item.row,r=item.values;
      if(norm_(r[25])!=='sent'||r[26].trim())return; // AB/AC relative to C
      try{
        if(!rowAllowsEmailWork_(sh,row))return; // fresh check before Gmail
        const id=val_(sh,row,col.MID),ticket=item.ticket;if(!id)return;
        const messages=original_(id).getThread().getMessages();
        const request=trackedApprovalRequest_(messages,ticket);
        if(!request)return;
        for(let i=request.index+1;i<messages.length;i++){
          const reply=messages[i],sender=addr_(reply.getFrom());
          if(!allowed.includes(sender)||reply.getDate().getTime()<=request.epoch)continue;
          if(new RegExp('\\['+escapeRegex_(cfg.MARKER_NAME)+':','i').test(freshReply_(reply.getPlainBody())))continue;
          const decision=approvalReplyDecision_(reply.getPlainBody());if(!decision)continue;
          sh.getRange(row,col.RECEIVED).setValue(decision)
            .setNote('Approved sender '+sender+'; Gmail message '+reply.getId()+'; cycle '+request.cycle);
          njNotice_('Approval response','SUCCESS',ticket,decision); break;
        }
      }catch(e){njNotice_('Approval response','FAILED',item.ticket,error_(e)); Logger.log('Approval response #'+item.ticket+': '+error_(e));}
    });
  }finally{lock.releaseLock();}
}

function diagnoseApproval30272() {
  const ticket='30391', sh=mainSheet_(), col=clientConfig_().COL;
  const row=rowFor_(sh,ticket,'');
  if(!row)throw new Error('Case #'+ticket+' is missing from '+sh.getName());
  const id=val_(sh,row,col.MID);
  if(!id)throw new Error('Missing original Gmail ID in column R for case #'+ticket);
  const msgs=original_(id).getThread().getMessages();
  const request=trackedApprovalRequest_(msgs,ticket);
  const senders=(clientConfig_().APPROVAL_SENDERS||[]).map(addr_);
  Logger.log(JSON.stringify({ticket,row,
    approvalSent:val_(sh,row,col.SENT),approvalReceived:val_(sh,row,col.RECEIVED),
    trackedRequest:request,activeProperty:props_().getProperty(key_('APPROVAL_ACTIVE',ticket)),
    authorizedSenders:senders,totalMessages:msgs.length},null,2));
  msgs.forEach((m,i)=>{
    const from=addr_(m.getFrom()),body=m.getPlainBody();
    Logger.log(JSON.stringify({index:i,from,
      authorized:senders.includes(from),
      afterRequest:!!request&&i>request.index,
      startsWithQuotedHeader:/^On [^\n]{5,240}wrote:\s*\n/i.test(String(body||'').trim()),
      freshDecision:decision_(freshReply_(body)),
      parsedDecision:approvalReplyDecision_(body),
      isTrackedApprovalRequest:/We require your approval to proceed with the repair/i.test(freshReply_(body))
    }));
  });
}

function technicianEntry_(value) {
  const v=norm_(value);
  return clientConfig_().TECHNICIANS.find(t=>t.aliases.some(a=>norm_(a)===v) || norm_(t.email)===v) || null;
}
function technicianEmail_(value) { const t=technicianEntry_(value); return t?t.email:''; }
function technicianName_(value) { const t=technicianEntry_(value); return t?t.name:String(value||'').trim(); }
/**
 * Technician pickup decision from Sheet1 column AA (Spare Part Details).
 * Empty/explicit no-spare values mean NO; a named spare means pickup is needed.
 * This is independent of whether cost or approval columns have been filled.
 */
function sparePickupStatus_(details) {
  const s=norm_(details).replace(/\s+/g,' ');
  if (!s) return 'NO';
  if (/^(?:no|none|nil|n\/?a|not applicable|not required|not needed|no spares?(?: parts?)?(?: required| needed)?|no spare parts?(?: required| needed)?|no collection(?: required)?|collection not required|no pickup(?: required)?|pickup not required|do not collect|do not pick up|not to be collected|already available on[ -]?site|spare available on[ -]?site|provided by customer)(?=$|[\s:;,.\-])/.test(s)) return 'NO';
  return 'YES';
}

/** Exact seven-field format requested for assignment email. No client-facing update. */
function technicianAssignmentBody_(sh,row,ticket) {
  const cellValue = col => val_(sh,row,col)||'Not provided';
  const pickup = sparePickupStatus_(val_(sh,row,clientConfig_().COL.SPARE));
  const vendorName = val_(sh,row,clientConfig_().COL.VENDOR) || clientConfig_().VENDOR;
  return [
    'Case ID: #'+ticket,
    'Serial Number: '+cellValue(5),            // E
    'Suspected Issue: '+cellValue(8),          // H
    'Customer Name: '+cellValue(13),          // M
    'Customer Number: '+cellValue(15),        // O
    'Customer Address: '+cellValue(12),       // L
    'Spare parts needs to be collected: '+(pickup==='YES' ? 'Yes, from '+vendorName : 'NO')
  ].join('\n');
}

function sendTechnicianAssignmentImpl_(sh,row,technicianInput){
  if(skipOutsideWorkingHours_('sendTechnicianAssignment'))return false;
  const lock=getLock_(15000);if(!lock)return false;
  const cfg=clientConfig_(),cell=sh.getRange(row,cfg.COL.TECH);
  try{
    if(!rowAllowsEmailWork_(sh,row))return false;
    validateLayout_(sh);
    const ticket=ticket_(val_(sh,row,cfg.COL.TICKET)),email=technicianEmail_(technicianInput);
    if(!ticket||!email)throw new Error('Missing case ID or unrecognized technician');
    const clientEmails=[...(cfg.INTAKE_SENDERS||[]),...(cfg.APPROVAL_SENDERS||[]),...(cfg.REPLY_RECIPIENTS||[])].map(addr_);
    if(clientEmails.includes(addr_(email)))throw new Error('Technician email matches client email');
    const recipient=cfg.MODE==='TEST'?cfg.TEST_RECIPIENT:email;
    if(cfg.MODE==='TEST'&&!recipientAllowed_(recipient))throw new Error('Test recipient blocked');
    if(cfg.MODE==='LIVE'&&recipient!==email)throw new Error('Wrong live recipient');
    assertOutboundEnabled_('technician assignment');
    const subject='Technician Assignment - Case #'+ticket,body=technicianAssignmentBody_(sh,row,ticket);
    const p=props_(),k=key_('TECH',ticket,email);
    if(p.getProperty(k))return false;
    const oldMarker=sendMarker_('TECH',ticket,email);
    const previouslySent=GmailApp.search('in:sent to:'+recipient+' subject:"'+subject+'"',0,30)
      .some(thread=>thread.getMessages().some(m=>{
        const text=String(m.getPlainBody()||'');
        return addr_(m.getTo())===addr_(recipient)&&
          (text.includes(oldMarker)||(m.getSubject()===subject&&text.includes('Case ID: #'+ticket)));
      }));
    if(previouslySent){p.setProperty(k,'RECOVERED '+now_());return false;}
    p.setProperty(k,'ATTEMPTED '+now_()); // no automatic resend on ambiguous error
    const opts={htmlBody:escape_(body).replace(/\n/g,'<br>'),replyTo:cfg.REPLY_TO,name:cfg.SENDER_NAME};
    if(GmailApp.getAliases().map(addr_).includes(addr_(cfg.ALIAS)))opts.from=cfg.ALIAS;
    GmailApp.sendEmail(recipient,subject,body,opts);
    p.setProperty(k,'SENT '+now_());
    cell.setNote('Assignment '+(cfg.MODE==='TEST'?'TEST preview':'delivered')+' to '+recipient+' at '+now_()); njNotice_('Technician','SUCCESS',ticket,'Assignment sent');
    return true;
  }catch(e){cell.setNote('Assignment blocked/failed '+now_()+'\n'+error_(e));njNotice_('Technician','FAILED',String(row),error_(e)); Logger.log('TECH row '+row+': '+error_(e));return false;}
  finally{lock.releaseLock();}
}

function retryPendingApprovalRequestsImpl_(){
  if(skipOutsideWorkingHours_('retryPendingApprovalRequests'))return false;
  const sh=mainSheet_();
  eligibleRows_(sh).forEach(item=>{
    if(norm_(item.values[25])!=='send')return; // AB relative to C; explicit instruction ONLY
    try{sendApprovalForRow(sh,item.row);}catch(e){Logger.log('Approval queued #'+item.ticket+': '+error_(e));}
  });
}

function retryPendingTechnicianAssignmentsImpl_(){
  if(skipOutsideWorkingHours_('retryPendingTechnicianAssignments'))return false;
  const sh=mainSheet_(),p=props_();
  eligibleRows_(sh).forEach(item=>{
    const t=val_(sh,item.row,clientConfig_().COL.TECH),email=technicianEmail_(t);
    if(!email||p.getProperty(key_('TECH',item.ticket,email)))return;
    try{sendTechnicianAssignment(sh,item.row,t);}catch(e){Logger.log('TECH queued #'+item.ticket+': '+error_(e));}
  });
}

function retryPendingTechnicianClientUpdates() {
  Logger.log('Client notifications for technician assignment are disabled.');
  return false;
}

// FORM HANDLER: supports direct submit events and background recovery.
function getResponseSheets_(ss) {
  return ss.getSheets().filter(sh=>{
    if(sh.getName()===clientConfig_().MAIN||sh.getLastColumn()<2)return false;
    const headers=sh.getRange(1,1,1,sh.getLastColumn()).getDisplayValues()[0].map(norm_);
    return headers.includes('case id')&&headers.includes('status');
  });
}
function formColumns_(sh){
  const headers=sh.getRange(1,1,1,sh.getLastColumn()).getDisplayValues()[0].map(norm_);
  return {caseId:headers.indexOf('case id')+1,status:headers.indexOf('status')+1,photos:headers.indexOf('photos')+1};
}
function normalizeCaseStatus_(v) {

  const n = normalizedEmailStatus_(v);

  const closedStatuses = [
    'closed',
    'closed, on site',
    'closed, onsite',
    'closed, off site',
    'closed, offsite',
    'resolved',
    'completed',
    'case closed',
    'case resolved',
    'completed closed'
  ];

  if (closedStatuses.includes(n)) {
    return 'CLOSED';
  }

  if (['failed', 'case failed', 'unsuccessful'].includes(n)) {
    return 'FAILED';
  }

  if ([
    'not closed',
    'active',
    'open',
    'pending',
    'in progress',
    'case open'
  ].includes(n)) {
    return 'ACTIVE';
  }

  return '';
}

function technicianCaseFormSubmitImpl_(e){
  if(!e||skipOutsideWorkingHours_('technicianCaseFormSubmit'))return;
  let sheet=null,row=0;
  try{
    if(e.range&&e.range.getSheet){
      sheet=e.range.getSheet();row=e.range.getRow();
      if(!getResponseSheets_(e.source||getSpreadsheet_()).some(s=>s.getSheetId()===sheet.getSheetId()))return;
      if(!formRowAfterCutover_(sheet,row))return;
      processFormResponseRow_(sheet,row);
    }else if(e.namedValues){retryTechnicianFormResponses();}
  }catch(err){Logger.log('FORM ERROR '+(sheet?sheet.getName()+' row '+row:'')+' '+error_(err));throw err;}
}

function uploadedFileIds_(sh,row,col) {
  if(!col)return [];
  const cell=sh.getRange(row,col);
  const texts=[String(cell.getValue()||''),String(cell.getDisplayValue()||''),String(cell.getFormula()||'')];
  const rich=cell.getRichTextValue();
  if(rich){
    if(rich.getLinkUrl())texts.push(rich.getLinkUrl());
    rich.getRuns().forEach(run=>{if(run.getLinkUrl())texts.push(run.getLinkUrl());});
  }
  const ids=[];
  texts.forEach(text=>{
    const patterns=[/\/file\/d\/([a-zA-Z0-9_-]{20,})/g,/[?&]id=([a-zA-Z0-9_-]{20,})/g, /\/open\?id=([a-zA-Z0-9_-]{20,})/g, /\/uc\?[^\s\"']*?[?&]id=([a-zA-Z0-9_-]{20,})/g];
    patterns.forEach(rx=>{let m;while((m=rx.exec(text)))ids.push(m[1]);});
    // Google Forms may write a comma-separated list of bare file IDs.
    text.split(/[\s,;]+/).forEach(part=>{if(/^[a-zA-Z0-9_-]{25,}$/.test(part))ids.push(part);});
  });
  return [...new Set(ids)];
}
function photoParent_(){
  const p=props_(),key=clientConfig_().PHOTO_PARENT_PROPERTY;
  const old=p.getProperty(key);
  if(old){try{return DriveApp.getFolderById(old);}catch(e){p.deleteProperty(key);}}
  const found=DriveApp.getFoldersByName(clientConfig_().PHOTO_PARENT);
  const folder=found.hasNext()?found.next():DriveApp.createFolder(clientConfig_().PHOTO_PARENT);
  p.setProperty(key,folder.getId());
  return folder;
}
function casePhotoFolder_(caseId) {

  const parent = photoParent_();

  const name =
    ticket_(caseId) + ' - ' +
    clientConfig_().PHOTO_COMPANY_NAME;

  const matches = parent.getFoldersByName(name);

  const folder = matches.hasNext()
    ? matches.next()
    : parent.createFolder(name);

  if (clientConfig_().PHOTO_SHARING) {

    folder.setSharing(
      DriveApp.Access.ANYONE_WITH_LINK,
      DriveApp.Permission.VIEW
    );

  }

  return folder;
}
// Reconciles ALL photo uploads for a case, including already-processed form rows.
// Returns empty string for cases without photos; throws if an upload cannot be found/copied.
function ensureCasePhotos_Impl_(caseId){
  // Photo work is only allowed for a currently active admitted case.
  const sh=mainSheet_(),row=rowFor_(sh,ticket_(caseId),'');
  if(!row||!rowAllowsEmailWork_(sh,row))return '';
  let folder=null;
  const ss=getSpreadsheet_();
  getResponseSheets_(ss).forEach(response=>{
    const c=formColumns_(response);if(!c.photos)return;
    const start=Number(props_().getProperty(formBaselineKey_(response)));
    if(!formRowAfterCutover_(response,start+1))return;
    const last=response.getLastRow();if(last<=start)return;
    // One bulk read of new response IDs, then inspect photos ONLY for this active case.
    const idsInResponses=response.getRange(start+1,c.caseId,last-start,1).getDisplayValues();
    for(let i=0;i<idsInResponses.length;i++){
      if(ticket_(idsInResponses[i][0])!==ticket_(caseId))continue;
      const r=start+i+1;
      const ids=uploadedFileIds_(response,r,c.photos),raw=val_(response,r,c.photos);
      if(raw&&!ids.length)throw new Error('Unreadable photo links in '+response.getName()+' row '+r);
      if(!ids.length)continue;
      if(!folder)folder=casePhotoFolder_(caseId);
      ids.forEach(id=>{
        const file=DriveApp.getFileById(id),copyName=id+'__'+file.getName();
        if(!folder.getFilesByName(copyName).hasNext())file.makeCopy(copyName,folder);
      });
    }
  });
  if(folder)sh.getRange(row,clientConfig_().COL.PHOTO_FOLDER).setValue(folder.getUrl());
  return folder?folder.getUrl():'';
}

function processFormResponseRow_Impl_(responseSheet,responseRow){
  if(skipOutsideWorkingHours_('processFormResponseRow_'))return false;
  if(responseRow<2||!formRowAfterCutover_(responseSheet,responseRow))return false;
  const lock=getLock_(15000);if(!lock)return false;
  try{
    const c=formColumns_(responseSheet);if(!c.caseId||!c.status)return false;
    const sourceCell=responseSheet.getRange(responseRow,c.caseId);
    if(sourceCell.getNote().includes(clientConfig_().RESPONSE_MARKER))return true;
    const ticket=ticket_(val_(responseSheet,responseRow,c.caseId));
    const status=normalizeCaseStatus_(val_(responseSheet,responseRow,c.status));
    if(!ticket||!status){
      Logger.log('FORM ignored invalid response '+responseSheet.getName()+':'+responseRow);return false;
    }
    const sh=mainSheet_(),row=rowFor_(sh,ticket,'');
    // Zero Drive/Gmail work for historical, Closed, Failed, and otherwise inactive tickets.
    if(!row||!rowAllowsEmailWork_(sh,row)){
      const state=ledgerMap_()[ticket];
      if(state&&(['CLOSED','FAILED','HISTORICAL'].includes(state.state)||
        state.state!==allowedLedgerState_())){
        sourceCell.setNote(clientConfig_().RESPONSE_MARKER+'\nSAFETY IGNORED terminal/historical case');
      }
      return false;
    }
    const url=ensureCasePhotos_(ticket); // finish copying photos on active case only
    const col=clientConfig_().COL;
    if(status==='CLOSED'){
      // Only one closure notification, AT the active->closed transition.
      // It may fail without blocking closure; no background processing of Closed cases.
      try{sendCaseResolvedEmailIfNeeded(sh,row,ticket,url);}
      catch(e){Logger.log('CLOSURE NOTIFICATION NOT SENT for #'+ticket+': '+error_(e));}
      sh.getRange(row,col.CASE).setValue('CLOSED')
        .setNote('Closed via form '+now_()+(url?'\nPhotos: '+url:''));
      sh.getRange(row,col.STATUS).setValue('Closed');
      markTicketTerminal_(ticket,'CLOSED');
    }else if(status==='FAILED'){
      sh.getRange(row,col.CASE).setValue('FAILED');
      sh.getRange(row,col.STATUS).setValue('Failed');
      markTicketTerminal_(ticket,'FAILED');
    }else{
      // A form ACTIVE response never changes operational Status U or revives a terminal.
      sh.getRange(row,col.CASE).setValue('ACTIVE');
    }
    sourceCell.setNote(clientConfig_().RESPONSE_MARKER+'\nProcessed '+now_()+' #'+ticket+' '+status); njNotice_('Form','SUCCESS',ticket,status);
    return true;
  }finally{lock.releaseLock();}
}

function retryTechnicianFormResponsesImpl_(){
  if(skipOutsideWorkingHours_('retryTechnicianFormResponses'))return false;
  const ss=getSpreadsheet_(),live=Object.create(null);
  eligibleRows_(mainSheet_()).forEach(x=>{live[x.ticket]=true;});
  const cap=Number(clientConfig_().MAX_FORMS_PER_RUN)||20;
  getResponseSheets_(ss).forEach(sh=>{
    const c=formColumns_(sh),raw=props_().getProperty(formBaselineKey_(sh));
    if(raw===null)return; // unknown sheet: fail closed until setup stamps its baseline
    const start=Number(raw)+1,n=sh.getLastRow();if(n<start)return;
    const values=sh.getRange(start,c.caseId,n-start+1,1).getDisplayValues();
    const notes=sh.getRange(start,c.caseId,n-start+1,1).getNotes();
    let done=0;
    for(let i=0;i<values.length&&done<cap;i++){
      const id=ticket_(values[i][0]);
      if(!id||notes[i][0].includes(clientConfig_().RESPONSE_MARKER)||!live[id])continue;
      try{processFormResponseRow_(sh,start+i);}catch(e){Logger.log('FORM pending #'+id+': '+error_(e));}
      done++;
    }
  });
}

function sendCaseResolvedEmailIfNeededImpl_(sh,row,caseId,folderUrl){
  // No lock here: called ONLY by the already-locked active -> CLOSED form transition.
  if(skipOutsideWorkingHours_('sendCaseResolvedEmailIfNeeded')||!rowAllowsEmailWork_(sh,row))return false;
  const id=val_(sh,row,clientConfig_().COL.MID),msg=original_(id);
  const text='Dear Support Team,\n\nCase #'+ticket_(caseId)+' has been resolved and marked as closed.'+
    (folderUrl?'\n\nRepair photos: '+folderUrl:'')+
    '\n\nRegards,\n'+clientConfig_().SIGNATURE+'\nThis is an automated email.';
  return onceReply_(msg,caseId,'CLOSED',text);
}

function retryPendingClosureEmails(){
  // Intentionally disabled: no background scanning/Drive/Gmail work on CLOSED cases.
  Logger.log('Safety: closure email retries disabled; only one notification during close event.');
  return false;
}

function syncClosedFormStatuses(){
  // Disabled: never mutate old Closed/Failed cases automatically.
  Logger.log('Safety: closed-case backfill disabled. Existing terminal cases are quarantined.');
  return 0;
}

function testPhotosForConfiguredCase(){
  throw new Error('Safety: manual bulk photo replay disabled; photos are handled only on active form closure.');
}

function runBackgroundAutomationImpl_(){
  validateClientConfig_();
  if(skipOutsideWorkingHours_('runBackgroundAutomation'))return false;
  // Reconcile terminal state using ONE bulk sheet read (C:AE).
  // T = operational Status; AE = form Case Status. No Gmail/Drive on terminal rows.
  const sh=mainSheet_(),ledger=ledgerMap_();
  const n=sh.getLastRow();
  if(n>1)sh.getRange(2,3,n-1,29).getDisplayValues().forEach(r=>{
    const ticket=ticket_(r[0]),entry=ledger[ticket];
    if(!entry||!entry.state.startsWith('ACTIVE_'))return;
    const terminal=terminalState_(r[17],r[28]);
    if(terminal)markTicketTerminal_(ticket,terminal);
  });
  const stages=[processNewjaisaEscalations,retryPendingApprovalRequests,
    processApprovalResponsesOnly,retryPendingTechnicianAssignments,retryTechnicianFormResponses];
  stages.forEach(fn=>{try{fn();}catch(e){njNotice_(fn.name,'FAILED','',error_(e)); Logger.log('Background '+fn.name+': '+error_(e));}});
  return true;
}

function diagnoseNewjaisaAutomation(){
  const ss=getSpreadsheet_(),sh=mainSheet_();validateLayout_(sh);
  const triggers=ScriptApp.getProjectTriggers().map(t=>t.getHandlerFunction());
  const report={spreadsheet:ss.getId(),mainRows:sh.getLastRow()-1,
    responseSheets:getResponseSheets_(ss).map(s=>({name:s.getName(),rows:s.getLastRow()-1})),
    triggers,aliases:GmailApp.getAliases(),gmailMatches:GmailApp.search(clientConfig_().QUERY,0,10).length};
  Logger.log(JSON.stringify(report,null,2));return report;
}
function testNewjaisaAutomation(){return productionSafetyAudit();}
function testApprovalForSelectedRow(){
  // Dangerous historical test helper deliberately disabled.
  throw new Error('Safety: sending test from selected live row disabled. Edit AB=SEND on a new admitted ticket after dry-run.');
}

function testApprovalResponseForSelectedRow(){processApprovalResponsesOnly();}
function resetTechnicianSendGuardForSelectedRowImpl_(){
  throw new Error('Safety: clearing technician send guards is disabled to prevent duplicates.');
}

function setupApprovalEditTrigger(){setupProductionAutomation();}
function removeLegacyNewjaisaTriggers(){
  const legacy=['processNewjaisaEscalations','processApprovalResponsesOnly','processCostApprovalReplies'];
  ScriptApp.getProjectTriggers().forEach(t=>{if(legacy.includes(t.getHandlerFunction()))ScriptApp.deleteTrigger(t);});
}

// Safe parser-only test: does NOT call Gmail or write to Sheets.
function testIntakeParsersOnly(){
  const mock=(subject,body,html)=>({getSubject:()=>subject,getPlainBody:()=>body,getBody:()=>html||body});
  const table='<table><tr><th>Ticket ID</th><th>Serial Number</th><th>Product Description</th><th>Requester Name</th><th>Phone Number</th></tr>'+
    '<tr><td>29055</td><td>NJ-LP-653420</td><td>HP Chromebook C640</td><td>achal jain</td><td>9172127258</td></tr>'+
    '<tr><td>29056</td><td>NJ-LP-777777</td><td>Lenovo laptop</td><td>Example</td><td>9876543210</td></tr></table>';
  const edify='62784\n\nB2B\n\nLaptop\n\nEDIFY-23887\n\nLenovo ThinkPad T490 CORE i5 8TH GEN\n\ncharging issue\n\nManan Power System\n\n7974672124\n\nB-112 Taloja MIDC Raigad Maharashtra 410208 India';
  const a=parseMailCases_(mock('28/Oct/2026 Onsite Support Assigned Cases to Indirepair','',table));
  const b=parseMailCases_(mock('Edify 62784',edify,''));
  if(a.length!==2||a[0].ticket!=='29055'||a[1].ticket!=='29056')throw new Error('Multi-case table parsing failed '+JSON.stringify(a));
  if(b.length!==1||b[0].ticket!=='62784'||b[0].fields['Serial Number']!=='EDIFY-23887')throw new Error('Edify parsing failed '+JSON.stringify(b));
  Logger.log(JSON.stringify({table:a,edify:b},null,2));
  return 'PASS: multi-case table and Edify parsing. No messages sent; no spreadsheet changes.';
}

/** TEST: manually retry the most recent submitted form row without waiting for the trigger. */
function testLatestTechnicianClosure(){
  throw new Error('Safety: live form replay test disabled. Use a newly submitted form after cutover.');
}

function testGoogleDrivePermissions() {
  const testName = 'INDIREPAIR_PERMISSION_TEST_' + Date.now();

  Logger.log('Starting Google Drive permission test');

  let folder = null;

  try {
    // Verify permission to search Drive folders.
    const folders = DriveApp.getFoldersByName(
      clientConfig_().PHOTO_PARENT
    );

    Logger.log('PASS: Can search Google Drive folders');
    Logger.log('Existing parent folder found: ' +
      folders.hasNext());

    // Verify permission to create a folder.
    folder = DriveApp.createFolder(testName);

    Logger.log('PASS: Can create Google Drive folders');
    Logger.log('Test folder ID: ' + folder.getId());

    // Verify permission to access the created folder.
    const reopened = DriveApp.getFolderById(
      folder.getId()
    );

    Logger.log('PASS: Can access folders by ID');
    Logger.log('Folder name: ' + reopened.getName());

    // Verify permission to create a nested folder.
    const child = reopened.createFolder('TEST_CASE');

    Logger.log('PASS: Can create case subfolders');
    Logger.log('Child folder ID: ' + child.getId());

  } catch (error) {
    Logger.log('FAILED: ' + error.message);
    throw error;

  } finally {
    if (folder) {
      try {
        folder.setTrashed(true);
        Logger.log('Cleanup complete: test folder moved to Trash');
      } catch (cleanupError) {
        Logger.log('Cleanup failed: ' + cleanupError.message);
      }
    }
  }
}

/** Read-only deployment health check: no messages sent and no case records changed. */
function validateWorkingHoursDeployment() {
  validateClientConfig_();
  const triggers = ScriptApp.getProjectTriggers().map(t => ({
    handler: t.getHandlerFunction(), type: String(t.getEventType())
  }));
  Logger.log(JSON.stringify({
    currentIst: Utilities.formatDate(new Date(), WORKING_HOURS.TIME_ZONE, 'yyyy-MM-dd HH:mm:ss'),
    insideHours: isWithinWorkingHours_(),
    allowedWindow: '07:00-24:00 Asia/Kolkata',
    triggers: triggers
  }, null, 2));
  return triggers;
}


function diagnoseMissingSheetCases() {

  const config = clientConfig_();

  const savedId = PropertiesService
    .getScriptProperties()
    .getProperty(config.PROP_ID);

  const active = SpreadsheetApp.getActiveSpreadsheet();

  Logger.log('========== SPREADSHEET CHECK ==========');

  Logger.log(
    'Saved automation spreadsheet ID: ' + savedId
  );

  Logger.log(
    'Current bound spreadsheet ID: ' +
    (active ? active.getId() : 'Not available')
  );

  Logger.log(
    'IDs match: ' +
    (active ? savedId === active.getId() : 'Unknown')
  );

  const ss = getSpreadsheet_();

  Logger.log('AUTOMATION WRITES TO: ' + ss.getUrl());

  const sh = ss.getSheetByName(config.MAIN);

  if (!sh) {
    throw new Error('Sheet tab not found: ' + config.MAIN);
  }

  Logger.log('Tab name: ' + sh.getName());
  Logger.log('Last row: ' + sh.getLastRow());
  Logger.log('Last column: ' + sh.getLastColumn());
  Logger.log('Filter active: ' + !!sh.getFilter());

  const tickets = ['30177', '29791'];
  const last = sh.getLastRow();

  if (last < 2) {
    Logger.log('No case data found.');
    return;
  }

  const values = sh.getRange(
    2,
    config.COL.TICKET,
    last - 1,
    1
  ).getDisplayValues();

  tickets.forEach(ticket => {

    const matches = [];

    values.forEach((record, index) => {
      if (ticket_(record[0]) === ticket) {
        matches.push(index + 2);
      }
    });

    if (!matches.length) {
      Logger.log(
        'NOT FOUND in automation sheet: #' + ticket
      );
      return;
    }

    matches.forEach(row => {

      Logger.log(
        'FOUND CASE #' + ticket +
        ' at row ' + row
      );

      Logger.log(
        'Hidden by filter: ' +
        sh.isRowHiddenByFilter(row)
      );

      Logger.log(
        'Hidden manually: ' +
        sh.isRowHiddenByUser(row)
      );

      Logger.log(
        'OPEN ROW: ' +
        ss.getUrl() +
        '#gid=' + sh.getSheetId() +
        '&range=A' + row + ':AC' + row
      );

    });

  });

  Logger.log('========== CHECK COMPLETE ==========');

}


function pauseNewjaisaAutomation(){
  const p=props_();p.setProperty(NJ_SAFETY.PAUSE,'YES');
  p.deleteProperty(NJ_SAFETY.ARMED_MODE);
  Logger.log('SAFETY PAUSED: all guarded processing/outgoing mail blocked.');
}

function resumeNewjaisaAutomationImpl_(){
  validateClientConfig_();
  if(!cutoverMs_())throw new Error('No safety cutover; run setupProductionAutomation first');
  const audit=productionSafetyAudit();
  if(!isWithinWorkingHours_())throw new Error('Arm during operating hours, after verifying audit');
  if(clientConfig_().MODE==='LIVE'){
    const alias=addr_(clientConfig_().ALIAS),aliases=GmailApp.getAliases().map(addr_);
    const account=addr_(Session.getEffectiveUser().getEmail());
    if(alias!==account&&!aliases.includes(alias))throw new Error('LIVE blocked: send-from alias not available '+alias);
  }
  if(audit.duplicateTickets.length)throw new Error('Duplicate case IDs');
  const p=props_();p.setProperty(NJ_SAFETY.ARMED_MODE,clientConfig_().MODE);
  p.setProperty(NJ_SAFETY.PAUSE,'NO');
  Logger.log('Automation armed for '+clientConfig_().MODE+'; historical tickets remain quarantined.');
  return audit;
}

function diagnoseDishaTestIntake() {
  const cfg=clientConfig_(), ss=SpreadsheetApp.getActiveSpreadsheet();
  const sh=ss&&ss.getSheetByName(cfg.MAIN);
  const p=PropertiesService.getScriptProperties();
  const pause=p.getProperty('NJ_PAUSED');
  const result={
    scriptUser:Session.getEffectiveUser().getEmail(),
    mode:cfg.MODE,liveApproved:cfg.LIVE_APPROVED,
    paused:pause==='YES',withinWorkingHours:isWithinWorkingHours_(),
    savedSpreadsheetId:p.getProperty(cfg.PROP_ID),
    activeSpreadsheetId:ss?ss.getId():'',
    sheetName:cfg.MAIN,
    triggers:ScriptApp.getProjectTriggers().map(t=>t.getHandlerFunction()),
    intakeCursor:p.getProperty(cfg.PROPERTY_PREFIX+'INTAKE_LAST_SCAN_MS'),
    headers:sh?sh.getRange(1,17,1,16).getDisplayValues()[0]:[],
    checks:[]
  };
  try {validateClientConfig_();result.checks.push('Configuration PASS');}
  catch(e){result.checks.push('Configuration FAIL: '+error_(e));}
  if(sh){try{validateLayout_(sh);result.checks.push('Sheet layout PASS');}
    catch(e){result.checks.push('Sheet layout FAIL: '+error_(e));}}
  // Only recent candidates; includes already-imported and unparseable messages.
  const threads=GmailApp.search('from:disha.indirepair@gmail.com newer_than:7d',0,30);
  result.matchingThreads=threads.length;
  result.messages=[];
  threads.forEach(t=>t.getMessages().forEach(m=>{
    if(addr_(m.getFrom())!=='disha.indirepair@gmail.com')return;
    const parsed=parseMailCases_(m).map(c=>c.ticket);
    result.messages.push({
      sentAt:m.getDate().toISOString(),subject:m.getSubject(),
      sender:addr_(m.getFrom()),
      recipient:m.getTo(),
      eligible:intakeMessage_(m),tickets:parsed,
      sheetRows:sh?parsed.map(ticket=>({ticket,row:rowFor_(sh,ticket,m.getId())})):[]
    });
  }));
  Logger.log(JSON.stringify(result,null,2));
  return result;
}

/** Manual one-time retry for emails from the last 7 days (does not reset send guards). */
function retryRecentDishaIntake() {
  throw new Error('Safety: manual 7-day rewind disabled; intake is strictly bounded by production cutover.');
}


/**
 * READ-ONLY diagnosis for the current Apps Script project, no emails sent.
 * Other Apps Script projects can have triggers on the same spreadsheet; this
 * project cannot list those. Search all projects in script.google.com/triggers.
 */
function diagnoseTechnicianNotificationTriggers() {
  const cfg=clientConfig_();
  const report={
    projectMode:cfg.MODE,
    sourceAccount:Session.getEffectiveUser().getEmail(),
    technicianRecipientInTest:cfg.TEST_RECIPIENT,
    assignmentToClientDisabled:true,
    legacyONWAYBlocked:true,
    costApprovalRequiredForTechnicianAssignment:false,
    triggersInThisProject:ScriptApp.getProjectTriggers().map(t=>({
      handler:t.getHandlerFunction(),
      event:String(t.getEventType()),
      uniqueId:t.getUniqueId()
    })),
    note:'If ONWAY mail continues, locate another old file or Apps Script project/trigger; this code cannot disable another project.'
  };
  Logger.log(JSON.stringify(report,null,2));
  return report;
}


function approvalOnEdit(...args){return njRunLocked_("approvalOnEdit",()=>approvalOnEditImpl_(...args));}
function runBackgroundAutomation(...args){return njRunLocked_("runBackgroundAutomation",()=>runBackgroundAutomationImpl_(...args));}
function processNewjaisaEscalations(...args){return njRunLocked_("processNewjaisaEscalations",()=>processNewjaisaEscalationsImpl_(...args));}
function sendApprovalForRow(...args){return njRunLocked_("sendApprovalForRow",()=>sendApprovalForRowImpl_(...args));}
function processApprovalResponsesOnly(...args){return njRunLocked_("processApprovalResponsesOnly",()=>processApprovalResponsesOnlyImpl_(...args));}
function sendTechnicianAssignment(...args){return njRunLocked_("sendTechnicianAssignment",()=>sendTechnicianAssignmentImpl_(...args));}
function technicianCaseFormSubmit(...args){return njRunLocked_("technicianCaseFormSubmit",()=>technicianCaseFormSubmitImpl_(...args));}
function processFormResponseRow_(...args){return njRunLocked_("processFormResponseRow_",()=>processFormResponseRow_Impl_(...args));}
function retryPendingApprovalRequests(...args){return njRunLocked_("retryPendingApprovalRequests",()=>retryPendingApprovalRequestsImpl_(...args));}
function retryPendingTechnicianAssignments(...args){return njRunLocked_("retryPendingTechnicianAssignments",()=>retryPendingTechnicianAssignmentsImpl_(...args));}
function retryTechnicianFormResponses(...args){return njRunLocked_("retryTechnicianFormResponses",()=>retryTechnicianFormResponsesImpl_(...args));}
function setupProductionAutomation(...args){return njRunLocked_("setupProductionAutomation",()=>setupProductionAutomationImpl_(...args));}
function resumeNewjaisaAutomation(...args){return njRunLocked_("resumeNewjaisaAutomation",()=>resumeNewjaisaAutomationImpl_(...args));}
function ensureCasePhotos_(...args){return njRunLocked_("ensureCasePhotos_",()=>ensureCasePhotos_Impl_(...args));}
function sendCaseResolvedEmailIfNeeded(...args){return njRunLocked_("sendCaseResolvedEmailIfNeeded",()=>sendCaseResolvedEmailIfNeededImpl_(...args));}
function resetTechnicianSendGuardForSelectedRow(...args){return njRunLocked_("resetTechnicianSendGuardForSelectedRow",()=>resetTechnicianSendGuardForSelectedRowImpl_(...args));}

// Approval-specific vendor validation; does not replace other vendor helpers.
function njApprovalVendorPending_(ticket, sh, row) {

  const rows = vendorRowsV4_(false);
  const batch = rows.filter(d=>ticket_(d[12])===ticket_(ticket)&&norm_(d[13])==='nj');
  if (!batch.length) return true;
  const markup={Battery:300,Fan:300,Keyboard:300,Touchpad:300,Camera:300,RAM:400,SSD:400,Display:500,'Body Replacement':500,Miscellaneous:150};
  let total=0; const details=[];
  for(const d of batch){
    const q=Number(d[2]),c=Number(d[3]),part=String(d[0]).trim();
    if(!['order requested','order placed'].includes(norm_(d[7]))||norm_(d[6])!=='place order'||!d[8]||!String(d[4]).trim()||!Number.isSafeInteger(q)||q<1||!Number.isFinite(c)||c<=0||!Object.prototype.hasOwnProperty.call(markup,part))return true;
    const sell=Math.round((c+markup[part])*100)/100;
    total+=Math.round(sell*q*100)/100;
    details.push(part+' — '+q+' unit(s) — ₹'+sell+' per unit — '+d[4]+' warranty');
  }
  const col=clientConfig_().COL;
  const actual=sh.getRange(row,col.COST).getValue();
  const saved=val_(sh,row,col.SPARE).split(/\r?\n/).map(norm_).sort();
  return Math.abs(Number(actual)-total)>0.001 || !Number.isFinite(Number(actual)) || JSON.stringify(saved)!==JSON.stringify(details.map(norm_).sort());
}

function autoSendVendorApprovals(){
  return njRunLocked_('autoSendVendorApprovals',()=>{
    if(skipOutsideWorkingHours_('autoSendVendorApprovals'))return;
    const sh=mainSheet_(),col=clientConfig_().COL;
    validateLayout_(sh);
    for(const item of eligibleRows_(sh)){
      const row=item.row;
      try{
        const state=norm_(val_(sh,row,col.SENT));
        if(!['','send'].includes(state)||val_(sh,row,col.RECEIVED)||!val_(sh,row,col.COST)||!val_(sh,row,col.SPARE))continue;
        if(njApprovalVendorPending_(item.ticket,sh,row))continue;
        sh.getRange(row,col.SENT).setValue('SEND');
        SpreadsheetApp.flush();
        sendApprovalForRow(sh,row);
      }catch(e){Logger.log('Auto approval #'+item.ticket+': '+error_(e));}
    }
  });
}

function setupAutoVendorApprovals(){
  validateLayout_(mainSheet_());
  ScriptApp.getProjectTriggers().filter(t=>t.getHandlerFunction()==='autoSendVendorApprovals').forEach(t=>ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('autoSendVendorApprovals').timeBased().everyMinutes(1).create();
}
