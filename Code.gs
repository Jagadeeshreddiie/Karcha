// Paste into Extensions > Apps Script of your Google Sheet, set TOKEN, then Deploy > Web app (Run as: Me, Access: Anyone).
const TOKEN='CHANGE-ME-TO-A-SECRET';
const HD=['Date','Day','Category','Description','Amount (₹)','Payment Type','Payment Mode','Split With','My Share (₹)','Received (₹)','Pending to receive (₹)','Net expense (₹)','Tags','Expense ID'];
const N=HD.length,T=N+1,MON=['January','February','March','April','May','June','July','August','September','October','November','December'],DAY=['Sun','Mon','Tue','Wed','Thu','Fri','Sat'];
const out=o=>ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
function doGet(e){return out(e.parameter.token===TOKEN?{ok:true}:{ok:false,error:'Wrong token'})}
function doPost(e){
  const b=JSON.parse(e.postData.contents);
  if(b.token!==TOKEN)return out({ok:false,error:'Wrong token'});
  const lock=LockService.getScriptLock();lock.waitLock(30000);
  try{const yrs={};b.ops.forEach(o=>o.type==='upsert'?upsert(o.e,yrs):del(o.id,yrs));Object.keys(yrs).forEach(summary);return out({ok:true})}
  catch(err){return out({ok:false,error:String(err)})}finally{lock.releaseLock()}
}
function ysheet(y){const ss=SpreadsheetApp.getActive();let s=ss.getSheetByName(y);if(s&&s.getRange(1,N).getValue()!==HD[N-1]){s.setName(y+' old '+Date.now());s=null}if(!s){s=ss.insertSheet(y);s.getRange(1,1,1,N).setValues([HD]).setFontWeight('bold').setBackground('#0f766e').setFontColor('#ffffff');s.setFrozenRows(1);s.setColumnWidth(4,230);s.hideColumns(T)}return s}
function types(s){const n=s.getLastRow();return n<2?[]:s.getRange(2,T,n-1,1).getValues().map(x=>String(x[0]))}
function find(s,id){const n=s.getLastRow();if(n<2)return 0;const v=s.getRange(2,N,n-1,1).getValues();for(let i=0;i<v.length;i++)if(v[i][0]===id)return i+2;return 0}
function recalc(s,k){const t=types(s),h=t.indexOf('H:'+k)+2,r=t.indexOf('T:'+k)+2;['E','I','J','K','L'].forEach(c=>s.getRange(r,c.charCodeAt(0)-64).setFormula(`=SUM(${c}${h+1}:${c}${r-1})`))}
function rm(s,r){const k=String(s.getRange(r,T).getValue()).slice(2);s.deleteRow(r);const t=types(s),h=t.indexOf('H:'+k);if(h<0)return;if(t.indexOf('T:'+k)-h===1)s.deleteRows(h+2,3);else recalc(s,k)}
function del(id,yrs){SpreadsheetApp.getActive().getSheets().forEach(s=>{if(/^\d{4}$/.test(s.getName())){const r=find(s,id);if(r){rm(s,r);yrs[s.getName()]=1}}})}
function upsert(e,yrs){
  const y=e.date.slice(0,4),k=e.date.slice(0,7);del(e.id,yrs);yrs[y]=1;const s=ysheet(y);let t=types(s),hi=t.indexOf('H:'+k);
  if(hi<0){
    const at=t.findIndex(x=>x[0]==='H'&&x.slice(2)>k),row=at<0?s.getLastRow()+1:at+2;
    if(at>=0)s.insertRowsBefore(row,3);else if(row+2>s.getMaxRows())s.insertRowsAfter(s.getMaxRows(),3);
    s.getRange(row,1,3,T).clear();
    s.getRange(row,1).setValue(MON[+k.slice(5)-1]+' '+k.slice(0,4));s.getRange(row,1,1,N).setBackground('#ccfbf1').setFontWeight('bold');
    s.getRange(row+1,1).setValue('Total');s.getRange(row+1,1,1,N).setFontWeight('bold').setBorder(true,null,null,null,null,null);s.getRange(row+1,5,1,8).setNumberFormat('#,##0.00');
    s.getRange(row,T,3,1).setValues([['H:'+k],['T:'+k],['S:'+k]]);t=types(s);hi=t.indexOf('H:'+k);
  }
  const h=hi+2,tr=t.indexOf('T:'+k)+2,d=new Date(+e.date.slice(0,4),+e.date.slice(5,7)-1,+e.date.slice(8,10));let pos=tr;
  if(tr-h>1){const ds=s.getRange(h+1,1,tr-h-1,1).getValues();for(let i=0;i<ds.length;i++)if(ds[i][0].getTime()>d.getTime()){pos=h+1+i;break}}
  s.insertRowsBefore(pos,1);
  s.getRange(pos,1,1,T).clear().setValues([[d,DAY[d.getDay()],e.category,e.description,e.amount,e.paymentType,e.paymentMode,e.splitWith,e.myShare,e.received,e.pending,e.net,e.tags,e.id,'D:'+k]]);
  s.getRange(pos,1).setNumberFormat('dd-mmm-yyyy');s.getRange(pos,5).setNumberFormat('#,##0.00');s.getRange(pos,9,1,4).setNumberFormat('#,##0.00');if(e.pending>0)s.getRange(pos,1,1,N).setBackground('#fef3c7');
  recalc(s,k);
}
function summary(y){
  const s=ysheet(y),t=types(s),cats=[];
  if(t.length){s.getRange(2,3,t.length,1).getValues().forEach((v,i)=>{if(t[i][0]==='D'&&v[0]&&cats.indexOf(v[0])<0)cats.push(v[0])})}
  const ss=SpreadsheetApp.getActive(),nm='Summary '+y,m=ss.getSheetByName(nm)||ss.insertSheet(nm);m.clear();
  m.getRange(1,1,1,14).setValues([['Category'].concat(MON.map(x=>x.slice(0,3)),['Total'])]).setFontWeight('bold').setBackground('#0f766e').setFontColor('#ffffff');
  const f=cats.map((c,i)=>{const r=i+2,row=[c];for(let j=2;j<=13;j++)row.push(`=SUMIFS('${y}'!$L:$L,'${y}'!$C:$C,$A${r},'${y}'!$A:$A,">="&DATE(${y},COLUMN()-1,1),'${y}'!$A:$A,"<"&DATE(${y},COLUMN(),1))`);row.push(`=SUM(B${r}:M${r})`);return row});
  if(f.length){const e=f.length+1,tot=['Total'];for(let j=2;j<=14;j++){const L=String.fromCharCode(64+j);tot.push(`=SUM(${L}2:${L}${e})`)}f.push(tot);m.getRange(2,1,f.length,14).setFormulas(f);m.getRange(2,2,f.length,13).setNumberFormat('#,##0');m.getRange(f.length+1,1,1,14).setFontWeight('bold')}
  m.setFrozenRows(1);m.setColumnWidth(1,150);
}
