// Only rows explicitly queued by V4 are eligible. Blank history stays untouched.
function setupWhatsApp(){
  const p=props_();
  if(!/^https:\/\/[a-z0-9.-]+\.run\.app$/.test(p.getProperty('WA_URL')||'') ||
     (p.getProperty('WA_KEY')||'').length<32) throw Error('Set WA_URL and WA_KEY first.');
  vendorTabsV4_();
  ScriptApp.getProjectTriggers().filter(t=>t.getHandlerFunction()==='sendVendorAlerts').forEach(t=>ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('sendVendorAlerts').timeBased().everyMinutes(5).create();
}
function sendVendorAlerts(){
  const p=props_();
  if(p.getProperty('WA_ENABLED')!=='YES'||!isAutomationArmed_())return;
  const url=p.getProperty('WA_URL');
  if(!/^https:\/\/[a-z0-9.-]+\.run\.app$/.test(url))throw Error('Invalid WA_URL');
  const source=mainSheet_();
  validateLayout_(source);
  const start=Date.now();
  let count=0;
  for(const t of vendorTabsV4_()){
    const rows=tabRowsV4_(t,false);
    for(let i=0;i<rows.length;i++){
      const d=rows[i];
      for(const col of [10,11]){
        const marker=String(d[col-1]);
        if(!/^WA_PENDING_\d+$/.test(marker))continue;
        const row=i+2, cell=t.getRange(row,col), order=col===11;
        if(!order && ['Order Requested','Order Placed'].includes(d[7])){
          cell.setValue('Skipped after order');continue;
        }
        if(Date.now()-Number(marker.slice(11))>86400000){cell.setValue('Expired - review manually');continue;}
        if(Date.now()-start>200000 || count>=60)return;
        try{
          const a=t.getRange(row,1,1,14).getDisplayValues()[0].map(v=>v.trim());
          if(a[col-1]!==marker || a[11]!==String(d[11]))continue;
          if(!a[11]||!a[12]||!a[0]||!a[1]||!a[13]||!Number.isSafeInteger(+a[2])||+a[2]<1)throw Error('Incomplete request');
          if(order && (a[6]!=='Place Order'||!['Order Requested','Order Placed'].includes(a[7])||!a[8]||!(Number(d[3])>0)||!a[4]))throw Error('Check order status');
          if(!order && (a[6]||!['','Quotation Requested','Pending'].includes(a[7])||a[3])){
            cell.setValue('Skipped - already actioned');continue;
          }
          if(a[13]==='NJ'){
            const r=njFindCase_(source,a[12]);
            if(terminalState_(val_(source,r,20),val_(source,r,31))){cell.setValue('Skipped - closed');continue;}
            if(val_(source,r,23)!==t.getName()||val_(source,r,7)!==a[1])throw Error('Check master vendor and model');
          }
          count++;
          const response=UrlFetchApp.fetch(url+'/send',{method:'post',contentType:'application/json',
            followRedirects:false,muteHttpExceptions:true,headers:{Authorization:'Bearer '+p.getProperty('WA_KEY')},
            payload:JSON.stringify({vendor:t.getName(),id:a[11],kind:order?'order':'quote',ticket:a[12],model:a[1],part:a[0],qty:+a[2]})});
          if(response.getResponseCode()!==200)throw Error('Cloud Run HTTP '+response.getResponseCode());
          const result=JSON.parse(response.getContentText());
          if(cell.getDisplayValue()!==marker||val_(t,row,12)!==a[11])continue;
          if(result.state==='accepted')cell.setValue(new Date()).setNote('Accepted by WhatsApp. Check delivery in Cloud Firestore.');
          else if(result.state==='waiting')cell.setNote('Waiting for this vendor to message IndiRepair.');
          else cell.setValue('Review '+result.state).setNote('Check Firestore before sending manually.');
        }catch(e){cell.setNote(String(e.message).slice(0,180));console.warn(t.getName()+' row '+row+': '+e.message);}
      }
    }
  }
}
