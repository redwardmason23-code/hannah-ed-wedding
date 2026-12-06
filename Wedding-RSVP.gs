const SHEET_ID = '1-owh1zxorOG3QppwIqUmd5U_NSdfbBYins6bs2rZ5pk';
const TAB = 'Invitation Tracker';
function tracker(){return SpreadsheetApp.openById(SHEET_ID).getSheetByName(TAB);}
function setupRSVP(){
 const s=tracker(), lock=LockService.getScriptLock(); lock.waitLock(10000);
 try {
 const headers=['RSVP token','Provisional RSVP','Expected attendance','RSVP response date','RSVP notes'];
 if(s.getMaxColumns()<22)s.insertColumnsAfter(s.getMaxColumns(),22-s.getMaxColumns());
 const existing=s.getRange(1,18,1,5).getValues()[0];
 if(existing.some((v,i)=>v && v!==headers[i]))throw Error('Columns R:V already contain other headers. Stop and review.');
 s.getRange(1,18,1,5).setValues([headers]).setBackground('#581e32').setFontColor('#ffffff').setFontWeight('bold').setWrap(true);
 const n=s.getMaxRows()-1, rows=s.getRange(2,1,n,22).getValues();
 const tokens=rows.map(r=>[r[17] || (r[1]?Utilities.getUuid():'')]);
 s.getRange(2,18,n,1).setValues(tokens);
 s.getRange(2,21,n,1).setNumberFormat('dd mmm yyyy hh:mm');
 // Preserve the existing name and evening URL format, adding a private token.
 const formulas=rows.map((r,i)=>{const k=i+2;return [`=IF(TRIM(B${k})="","","https://redwardmason23-code.github.io/hannah-ed-wedding/#to="&ENCODEURL(TRIM(B${k}))&IF(Q${k}="Evening","&type=evening","")&IF(R${k}="","","&rsvp="&ENCODEURL(R${k})))`];});
 s.getRange(2,16,n,1).setFormulas(formulas);
 }finally{lock.releaseLock();}
}
function lookup(token){
 if(!/^[a-f0-9-]{36}$/i.test(String(token||'')))throw Error('Invalid invitation link.');
 const s=tracker(), rows=s.getRange(2,1,s.getLastRow()-1,22).getValues();
 const matches=rows.map((r,i)=>({r,row:i+2})).filter(x=>x.r[17]===token && x.r[1]);
 if(matches.length!==1)throw Error('Invitation not found. Please contact Hannah or Ed.');
 return matches[0];
}
function getRSVP(token){const {r}=lookup(token);return {name:String(r[1]),max:Number(r[4]),type:r[16]==='Evening'?'Evening reception':'Wedding day',status:String(r[18]||''),count:r[19],notes:String(r[21]||'')};}
function saveRSVP(token,status,count,notes){
 const lock=LockService.getScriptLock();lock.waitLock(10000);
 try{const {r,row}=lookup(token), max=Number(r[4]);
 if(!['Yes','No','Unsure'].includes(status)||!Number.isInteger(max)||max<1)throw Error('Invalid response.');
 if(status==='Yes'){if(!Number.isInteger(count)||count<1||count>max)throw Error('Choose a valid guest count.');}
 else count=status==='No'?0:'';
 notes=String(notes||'').trim();if(notes.length>500)throw Error('Notes must be under 500 characters.');
 if(/^[=+\-@]/.test(notes))notes="'"+notes;
 tracker().getRange(row,19,1,4).setValues([[status==='Yes'&&count<max?'Partial':status,count,new Date(),notes]]);
 SpreadsheetApp.flush();return true;
 }finally{lock.releaseLock();}
}
function doGet(e){
 const token=String(e.parameter.rsvp||'');
 try{lookup(token);}catch(err){return HtmlService.createHtmlOutput('Invitation link not recognised. Please contact Hannah or Ed.');}
 const safe=JSON.stringify(token);
 return HtmlService.createHtmlOutput(`<!doctype html><html><head><meta name="viewport" content="width=device-width,initial-scale=1"><style>*{box-sizing:border-box}body{background:#eee5d9;color:#581e32;font:16px Georgia,serif;padding:24px}main{max-width:420px;margin:30px auto}h1{text-align:center;font-weight:normal}label{display:block;margin:14px 0}select,textarea,button{font:inherit;width:100%;padding:12px}button{background:#581e32;color:#fff;border:0;margin-top:16px}textarea{resize:vertical}small{line-height:1.5}</style></head><body><main><h1>Hannah &amp; Ed</h1><p id="name"></p><p id="type"></p><p>Do you think you will be able to celebrate with us?</p><small>This is a provisional response, not a formal RSVP.</small><form id="f" hidden><label>Attendance<select id="status" required><option value="">Please select</option><option>Yes</option><option>No</option><option>Unsure</option></select></label><label id="countLabel">Number attending<select id="count"></select></label><label>Optional notes<textarea id="notes" maxlength="500"></textarea></label><button id="submit">Save response</button></form><p id="msg" role="status">Loading…</p></main><script>const token=${safe};const el=id=>document.getElementById(id);function toggle(){el('countLabel').hidden=el('status').value!=='Yes';}el('status').onchange=toggle;google.script.run.withSuccessHandler(d=>{el('name').textContent=d.name;el('type').textContent=d.type;for(let i=1;i<=d.max;i++){const o=document.createElement('option');o.value=i;o.textContent=i;el('count').append(o);}el('status').value=d.status==='Partial'?'Yes':d.status;el('count').value=d.count||d.max;el('notes').value=d.notes;toggle();el('f').hidden=false;el('msg').textContent='';}).withFailureHandler(()=>el('msg').textContent='Unable to load invitation. Please try again.').getRSVP(token);el('f').onsubmit=e=>{e.preventDefault();el('submit').disabled=true;google.script.run.withSuccessHandler(()=>{el('msg').textContent='Thank you! Your response has been saved. You can return to this link to change it.';el('submit').disabled=false;}).withFailureHandler(()=>{el('msg').textContent='Unable to save. Please try again.';el('submit').disabled=false;}).saveRSVP(token,el('status').value,Number(el('count').value),el('notes').value);};</script></body></html>`).setTitle('Hannah & Ed – Provisional RSVP');
}
