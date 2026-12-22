const V4_NAMES = ['Vendor 1','Vendor 2','Vendor 3','Vendor 4'];
function vendorTabsV4_(){
const b=SpreadsheetApp.openById(NJ_TEST_VENDOR.VENDOR_ID);
return V4_NAMES.map(name=>{
const t=b.getSheetByName(name);
if(!t) throw Error('Run setupVendorManagement first. Missing '+name);
njTestVendorColumns_(t,false);
return t;
});
}
function tabRowsV4_(t,display){
if(t.getLastRow()<2) return [];
const r=t.getRange(2,1,t.getLastRow()-1,14);
return display?r.getDisplayValues():r.getValues();
}
function vendorRowsV4_(display){
return vendorTabsV4_().flatMap(t=>tabRowsV4_(t,display));
}
function migrateNewjaisaTestSheet(){
return njRunLocked_('V4 migration',()=>{
const ss=SpreadsheetApp.getActiveSpreadsheet();
if(!ss||ss.getId()!==NJ_TEST_VENDOR.SOURCE_ID) throw Error('Wrong master');
if(isAutomationArmed_()) throw Error('Run pauseNewjaisaAutomation first');
const sh=ss.getSheetByName(NJ_TEST_VENDOR.SOURCE_TAB);
const routes=new Map();
for(const t of vendorTabsV4_()){
for(const d of tabRowsV4_(t,true)){
const id=d[12].trim();
if(!id || d[13].trim().toUpperCase()!=='NJ')continue;
if(routes.has(id)&&routes.get(id)!==t.getName())throw Error('Multiple vendors for NJ case '+id+'. Review before migrating.');
routes.set(id,t.getName());
}
}
const header=sh.getRange(1,1,1,sh.getLastColumn()).getDisplayValues()[0].map(norm_);
const insert=header[22]==='quantity';
if(!insert && !['','vendor'].includes(header[22]))throw Error('Check W1 before migration');
if(header.some((v,i)=>v==='vendor' && i!==22))throw Error('Vendor header exists elsewhere');
for(const [col,aliases] of Object.entries(NJ_HEADERS)){
const c=Number(col);
if(c!==23 && !aliases.map(norm_).includes(header[c-1-(insert && c>23?1:0)]))throw Error('Check header '+aliases[0]);
}
if(insert){
sh.copyTo(ss).setName('Backup_V3_'+Date.now());
sh.insertColumnAfter(22);
SpreadsheetApp.flush();
}
// W may have inherited the validation from V, even after a failed migration.
sh.getRange('W1:W').clearDataValidations();
if(header[22]!=='vendor')sh.getRange('W1').setValue('Vendor');
sh.getRange('W2:W').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(V4_NAMES,true).setAllowInvalid(false).build());
SpreadsheetApp.flush();
validateLayout_(sh);
const n=sh.getLastRow()-1;
if(n>0){
const ids=sh.getRange(2,3,n,1).getDisplayValues();
const range=sh.getRange(2,23,n,1);
const values=range.getDisplayValues(), formulas=range.getFormulas();
const pending=[];
ids.forEach(([id],i)=>{
const value=values[i][0], route=routes.get(id.trim());
if(value && (!V4_NAMES.includes(value)||(route && route!==value)))throw Error('Review existing vendor in W'+(i+2)+'. No vendor values overwritten.');
if(!value && !formulas[i][0] && route)pending.push([i+2,route]);
});
for(const [row,name] of pending)sh.getRange(row,23).setValue(name);
SpreadsheetApp.flush();
Logger.log('Vendor assignments restored: '+pending.length);
}
sh.getRange('X2:X').setDataValidation(SpreadsheetApp.newDataValidation().requireFormulaSatisfied('=OR(X2="",AND(ISNUMBER(X2),X2>=1,MOD(X2,1)=0))').setAllowInvalid(false).build());
sh.setColumnWidth(23,130);
const ledger=SpreadsheetApp.openById(NJ_COST_ID).getSheetByName('Internal_Orders');
const first=ledger && ledger.getLastRow()?val_(ledger,1,1):'Order ID';
if(!['Client','Order ID'].includes(first))throw Error('Inspect Internal_Orders headers');
Logger.log('Run setupInternalPricing ONLY in '+(first==='Client'?'INTERNAL Pricing sheet':'master sheet'));
});
}