// Pump Log backend (no login). Paste into Extensions > Apps Script of your Google Sheet.
// Run setup() once, then Deploy > New deployment > Web app: Execute as "Me", Who has access "Anyone".
const HEAD=['id','start','end','ml','letdowns','data'];
function setup(){
  const ss=SpreadsheetApp.getActive();
  const s=ss.getSheetByName('Sessions')||ss.insertSheet('Sessions');
  s.getRange(1,1,1,6).setValues([HEAD]); s.setFrozenRows(1);
  s.getRange('B:C').setNumberFormat('yyyy-mm-dd h:mm am/pm');
  const d=ss.getSheetByName('Daily')||ss.insertSheet('Daily');
  d.getRange('A1').setFormula("=QUERY(Sessions!B2:D,\"select toDate(B), sum(D)/29.5735 where B is not null group by toDate(B) order by toDate(B) desc label toDate(B) 'Date', sum(D)/29.5735 'Total oz'\",0)");
  d.getRange('B:B').setNumberFormat('0.0');
}
function out(o){return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);}
function doPost(e){
  const q=JSON.parse(e.postData.contents);
  const lock=LockService.getScriptLock(); lock.waitLock(20000);
  try{
    const sh=SpreadsheetApp.getActive().getSheetByName('Sessions');
    const n=sh.getLastRow()-1, rows=n>0?sh.getRange(2,1,n,6).getValues():[];
    const map={}; rows.forEach(r=>{if(r[0])map[r[0]]=r;});
    if(q.action=='save'){
      Object.keys(q.ops).forEach(id=>{
        const s=q.ops[id];
        if(!s) delete map[id];
        else map[id]=[id,new Date(s.start),new Date(s.end),s.ml,s.text||'',JSON.stringify({lds:s.lds,parts:s.parts})];
      });
      const next=Object.values(map).sort((a,b)=>b[1]-a[1]);
      if(next.length) sh.getRange(2,1,next.length,6).setValues(next);
      if(n>next.length) sh.getRange(2+next.length,1,n-next.length,6).clearContent();
      return out({ok:true});
    }
    return out({sessions:Object.values(map).map(r=>Object.assign(JSON.parse(r[5]||'{"lds":[]}'),{id:r[0],start:r[1].getTime(),end:r[2]?r[2].getTime():r[1].getTime(),ml:+r[3]}))});
  }finally{lock.releaseLock();}
}
