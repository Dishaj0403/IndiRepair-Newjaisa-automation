let NJ_LOCK_DEPTH=0;
function njNotice_(operation,status,ticket,message){
 Logger.log([operation,status,ticket,message].join(' | '));
 try{const ss=SpreadsheetApp.openById(NJ_TEST_VENDOR.SOURCE_ID);ss.toast(String(message),operation+' '+status,5);
 let log=ss.getSheetByName('Automation_Log');if(!log){log=ss.insertSheet('Automation_Log');log.appendRow(['Time','Function','Status','Ticket','Message']);log.setFrozenRows(1);}
 log.appendRow([new Date(),operation,status,safeTestVendorText_(ticket),safeTestVendorText_(message)]);
 }catch(e){Logger.log('Notification failed: '+e.message);}
}
function njRunLocked_(name,fn){
 if(NJ_LOCK_DEPTH)return fn();
 const lock=LockService.getScriptLock();if(!lock.tryLock(25000)){Logger.log(name+' deferred: busy');return false;}
 NJ_LOCK_DEPTH=1;
 try{const result=fn();if(result===false)njNotice_(name,'DEFERRED','','No work or blocked; see execution log');return result;}
 catch(e){njNotice_(name,'FAILED','',error_(e));throw e;}
 finally{try{SpreadsheetApp.flush();}finally{NJ_LOCK_DEPTH=0;lock.releaseLock();}}
}
