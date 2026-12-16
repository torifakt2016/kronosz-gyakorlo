// Krónosz gyakorló – haladás mentése Google Táblázatba.
// A táblázat első munkalapja: A=belépő kód, B=név, C=haladás-kód, D=frissítve
function sheet_(){return SpreadsheetApp.getActiveSpreadsheet().getSheets()[0]}
function find_(sh,k){const v=sh.getRange(1,1,Math.max(sh.getLastRow(),1),1).getValues();for(let i=0;i<v.length;i++)if(String(v[i][0])===k)return i+1;return 0}
function json_(o){return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON)}
function doGet(e){
  const k=String((e.parameter||{}).k||'').trim().toUpperCase();
  if(!k)return json_({ok:false});
  const sh=sheet_(),r=find_(sh,k);
  if(!r)return json_({ok:true,found:false});
  const row=sh.getRange(r,1,1,4).getValues()[0];
  return json_({ok:true,found:true,name:row[1],data:row[2]});
}
function doPost(e){
  const lock=LockService.getScriptLock();lock.waitLock(20000);
  try{
    const b=JSON.parse(e.postData.contents);
    const k=String(b.k||'').trim().toUpperCase();
    if(!k||k.length<4||k.length>40||String(b.data||'').length>4000)return json_({ok:false});
    const sh=sheet_();let r=find_(sh,k);
    if(!r){r=sh.getLastRow()+1}
    sh.getRange(r,1,1,4).setValues([[k,String(b.name||'').slice(0,40),String(b.data||''),new Date()]]);
    return json_({ok:true});
  }finally{lock.releaseLock()}
}
