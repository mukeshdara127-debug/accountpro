const $=s=>document.querySelector(s),main=$('main');
const blank=()=>({bank:[],bills:[],reco:null});
let db=blank();try{db={...db,...JSON.parse(localStorage.ap_db||'{}')}}catch{}
let view=history.state?.v||'Dashboard',tab=0,pending=null;
const esc=v=>String(v??'').replace(/[&<>"']/g,c=>`&#${c.charCodeAt(0)};`);
function toast(m,err){const d=document.createElement('div');d.textContent=m;if(err)d.className='err';$('#toast').append(d);setTimeout(()=>d.remove(),6000)}
function save(){try{localStorage.ap_db=JSON.stringify(db)}catch{toast('Browser storage is full. Export a backup, then clear data.',1)}}
const num=v=>Math.round((parseFloat(String(v??'').replace(/[^\d.-]/g,''))||0)*100)/100;
const iso=(y,m,d)=>{const t=new Date(Date.UTC(y,m-1,d));return t.getUTCMonth()==m-1&&t.getUTCDate()==d?t.toISOString().slice(0,10):''};
function date(v){
 if(typeof v=='number')return new Date(Math.round((v-25569)*864e5)).toISOString().slice(0,10);
 const s=String(v??'').trim();let m=s.match(/^(\d{4})-(\d\d?)-(\d\d?)/);if(m)return iso(+m[1],+m[2],+m[3]);
 m=s.match(/^(\d\d?)[\/\-. ](\d\d?|[A-Za-z]{3,9})[\/\-. ,]+(\d{4}|\d\d)/);if(!m)return'';
 const mon=+m[2]||'janfebmaraprmayjunjulaugsepoctnovdec'.indexOf(m[2].slice(0,3).toLowerCase())/3+1;
 return iso(m[3].length==2?2000+ +m[3]:+m[3],mon,+m[1]);
}
const sum=(a,f)=>a.reduce((s,r)=>s+f(r),0),tax=r=>num(r.cgst)+num(r.sgst)+num(r.igst),money=n=>'₹'+n.toLocaleString('en-IN',{maximumFractionDigits:2});

/* files */
async function sheetRows(file,prefer){
 if(!/\.(csv|xlsx?)$/i.test(file.name))throw Error('Use a CSV or Excel file.');
 const wb=XLSX.read(await file.arrayBuffer(),{type:'array',raw:true});
 const name=wb.SheetNames.find(n=>n==prefer)||wb.SheetNames[0];
 return XLSX.utils.sheet_to_json(wb.Sheets[name],{header:1,defval:''}).filter(r=>r.some(c=>c!==''));
}
function findCols(head,rx){const m={};for(const k in rx)m[k]=head.findIndex(h=>rx[k].test(String(h).trim()));return m}
const BANK={date:/date/i,narration:/narration|description|particular|remark|details/i,ref:/ref|chq|cheque|utr/i,debit:/debit|withdraw|\(dr\)|^dr( amount)?$/i,credit:/credit|deposit|\(cr\)|^cr( amount)?$/i,amount:/^(transaction )?amount/i,drcr:/dr ?\/ ?cr|cr ?\/ ?dr|^type/i};
const BILL={party:/trade|legal|(supplier|customer|party|vendor) ?name|^party$/i,gstin:/gstin/i,inv:/(invoice|bill|voucher|document) ?(no|num|#)/i,date:/date/i,taxable:/taxable/i,cgst:/cgst|central/i,sgst:/sgst|utgst|state.*tax/i,igst:/igst|integrated/i,total:/invoice value|total|gross/i};
const NUMS=['taxable','cgst','sgst','igst','total'];
function toBill(o){const b={party:o.party||'',gstin:String(o.gstin||'').toUpperCase().trim(),inv:String(o.inv??'').trim(),date:date(o.date)};NUMS.forEach(k=>b[k]=num(o[k]));return b}
function billRows(rows){
 for(let i=0;i<Math.min(rows.length,15);i++)for(const two of [0,1]){
  const head=Array.from({length:Math.max(rows[i].length,two?rows[i+1]?.length||0:0)},(_,j)=>(rows[i][j]||'')+(two?' '+(rows[i+1]?.[j]||''):''));
  const m=findCols(head,BILL);
  if(m.gstin>=0&&m.inv>=0&&m.taxable>=0)return rows.slice(i+1+two).map(r=>toBill(Object.fromEntries(Object.keys(BILL).map(k=>[k,r[m[k]]])))).filter(b=>b.inv&&b.gstin);
 }
 throw Error('Columns not found. The file needs GSTIN, Invoice Number and Taxable Value headings.');
}

/* Gemini */
async function gemini(file,prompt){
 const key=localStorage.ap_key;if(!key){$('#set').showModal();throw Error('Add your Gemini API key first.')}
 if(file.size>14e6)throw Error('File is over 14 MB. Split it and try again.');
 const data=await new Promise((ok,no)=>{const f=new FileReader;f.onload=()=>ok(f.result.split(',')[1]);f.onerror=no;f.readAsDataURL(file)});
 const res=await fetch(`https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(localStorage.ap_model||'gemini-3.5-flash')}:generateContent`,{method:'POST',headers:{'Content-Type':'application/json','x-goog-api-key':key},
  body:JSON.stringify({contents:[{parts:[{inline_data:{mime_type:file.type||'application/pdf',data}},{text:prompt+' Return only a JSON array. Dates as YYYY-MM-DD. Numbers without commas. Never invent values; use "" or 0 if absent.'}]}],generationConfig:{responseMimeType:'application/json'}})});
 const j=await res.json();if(!res.ok)throw Error(j.error?.message||'Gemini request failed.');
 const c=j.candidates?.[0];if(c?.finishReason!='STOP')throw Error('Gemini did not finish reading. Try fewer pages.');
 return [].concat(JSON.parse(c.content.parts.map(p=>p.text||'').join('')));
}

/* bank */
function addBank(list){
 const out=list.map(r=>({date:date(r.date),narration:String(r.narration||''),ref:String(r.ref||''),debit:Math.abs(num(r.debit)),credit:Math.abs(num(r.credit)),ledger:/charge|chrg|sms|amc/i.test(r.narration)?'Bank Charges':'Suspense A/c',type:/\b(atm|cash)\b|self/i.test(r.narration)?'Contra':num(r.debit)?'Payment':'Receipt'})).filter(r=>r.date&&(r.debit||r.credit));
 if(!out.length)throw Error('No transactions with a date and amount were found.');
 db.bank.push(...out);pending=null;save();render();toast(out.length+' transactions added.');
}
function mapped(rows,h,m){
 addBank(rows.slice(h+1).map(r=>{const o={};for(const k in m)o[k]=r[m[k]];
  if(o.debit===undefined&&o.credit===undefined){const a=num(o.amount),dr=o.drcr?/^d/i.test(o.drcr):a<0;o[dr?'debit':'credit']=a}return o}));
}
async function upload(kind,file){
 if(!file)return;toast('Reading '+file.name);
 try{
  const ai=/\.(pdf|jpe?g|png)$/i.test(file.name);
  if(kind=='bank'){
   if(/\.pdf$/i.test(file.name))return addBank(await gemini(file,'Extract every transaction from this Indian bank statement. Keys: date, narration, ref, debit (withdrawal), credit (deposit).'));
   const rows=await sheetRows(file);
   let h=rows.findIndex(r=>{const m=findCols(r,BANK);return m.date>=0&&(m.debit>=0||m.credit>=0||m.amount>=0)});
   if(h>=0){const m=findCols(rows[h],BANK);for(const k in m)if(m[k]<0)delete m[k];return mapped(rows,h,m)}
   pending={rows};render();return toast('Columns not recognised. Map them below.',1);
  }
  const list=ai?(await gemini(file,'Extract each invoice. Keys: party (the '+(kind=='Sales'?'customer':'supplier')+' name), gstin (of that party), inv, date, taxable, cgst, sgst, igst, total.')).map(toBill):billRows(await sheetRows(file));
  if(!list.length)throw Error('No invoices found.');
  db.bills.push(...list.map(b=>({kind,...b,ledger:kind+' A/c'})));save();render();toast(list.length+' bills added.');
 }catch(e){toast(e.message,1)}
}

/* exports */
function download(name,text,type){const a=document.createElement('a');a.href=URL.createObjectURL(new Blob([text],{type}));a.download=name;a.click();setTimeout(()=>URL.revokeObjectURL(a.href),1000)}
function excel(name,sheets){const wb=XLSX.utils.book_new();for(const [n,rows] of Object.entries(sheets))XLSX.utils.book_append_sheet(wb,XLSX.utils.json_to_sheet(rows),n);XLSX.writeFile(wb,name+'.xlsx')}
const entry=(ledger,amt,dr)=>`<ALLLEDGERENTRIES.LIST><LEDGERNAME>${esc(ledger)}</LEDGERNAME><ISDEEMEDPOSITIVE>${dr?'Yes':'No'}</ISDEEMEDPOSITIVE><AMOUNT>${(dr?-amt:amt).toFixed(2)}</AMOUNT></ALLLEDGERENTRIES.LIST>`;
const voucher=(type,d,narr,extra,entries)=>`<TALLYMESSAGE xmlns:UDF="TallyUDF"><VOUCHER VCHTYPE="${type}" ACTION="Create"><DATE>${d.replace(/-/g,'')}</DATE><VOUCHERTYPENAME>${type}</VOUCHERTYPENAME><NARRATION>${esc(narr)}</NARRATION>${extra}${entries}</VOUCHER></TALLYMESSAGE>`;
function xml(name,v){download(name+'.xml',`<ENVELOPE><HEADER><TALLYREQUEST>Import Data</TALLYREQUEST></HEADER><BODY><IMPORTDATA><REQUESTDESC><REPORTNAME>Vouchers</REPORTNAME></REQUESTDESC><REQUESTDATA>${v.join('')}</REQUESTDATA></IMPORTDATA></BODY></ENVELOPE>`,'application/xml')}
function bankXml(){
 const bank=$('#bankName').value.trim();if(!bank||!db.bank.length)return toast('Enter the bank ledger name and add transactions.',1);
 if(db.bank.some(r=>!date(r.date)||!r.ledger.trim()||!(num(r.debit)>0^num(r.credit)>0)))return toast('Each row needs a date, ledger and either a debit or a credit.',1);
 localStorage.ap_bank=bank;
 xml('bank-vouchers',db.bank.map(r=>{const out=num(r.debit)>0,a=num(r.debit)||num(r.credit);return voucher(r.type,date(r.date),r.narration+' '+r.ref,'',out?entry(r.ledger,a,true)+entry(bank,a,false):entry(bank,a,true)+entry(r.ledger,a,false))}));
}
function billXml(){
 if(!db.bills.length)return toast('Add bills first.',1);
 const bad=db.bills.find(b=>!date(b.date)||!b.party||!b.ledger||!num(b.total)||Math.abs(num(b.total)-num(b.taxable)-tax(b))>1);
 if(bad)return toast(`Check bill ${bad.inv}: party, date, ledger, or total does not equal taxable plus GST.`,1);
 xml('bill-vouchers',db.bills.map(b=>{const p=b.kind=='Purchase',diff=Math.round((num(b.total)-num(b.taxable)-tax(b))*100)/100;
  let e=entry(b.party,num(b.total),!p)+entry(b.ledger,num(b.taxable),p);
  for(const k of ['cgst','sgst','igst'])if(num(b[k]))e+=entry((p?'Input ':'Output ')+k.toUpperCase(),num(b[k]),p);
  if(diff)e+=entry('Round Off',Math.abs(diff),p==diff>0);
  return voucher(b.kind,date(b.date),'Invoice '+b.inv,`<REFERENCE>${esc(b.inv)}</REFERENCE><PARTYLEDGERNAME>${esc(b.party)}</PARTYLEDGERNAME>`,e)}));
}

/* reconciliation */
const invKey=r=>r.gstin+'|'+String(r.inv).toUpperCase().replace(/[^A-Z0-9]/g,'').replace(/^0+/,'');
function group(list){const m=new Map;for(const r of list){const k=invKey(r),o=m.get(k);if(o)NUMS.forEach(n=>o[n]=num(o[n]+r[n]));else m.set(k,{...r})}return m}
function compare(a,b){const d=[];for(const k of ['taxable','cgst','sgst','igst'])if(Math.abs(a[k]-b[k])>2)d.push(`${k.toUpperCase()}: books ${a[k]}, 2B ${b[k]}`);if(a.date!=b.date)d.push(`Date: books ${a.date}, 2B ${b.date}`);return d}
async function reconcile(){
 try{
  const f1=$('#books').files[0],f2=$('#portal').files[0];if(!f1||!f2)throw Error('Choose both the Purchase Register and GSTR-2B files.');
  const books=group(billRows(await sheetRows(f1))),portal=group(billRows(await sheetRows(f2,'B2B')));
  const res=[[],[],[],[]],left=[],itc2b=sum([...portal.values()],tax);
  const pair=(a,b,extra=[])=>{const d=[...extra,...compare(a,b)];res[d.length?1:0].push({...a,difference:d.join('; '),impact:d.length?Math.abs(tax(a)-tax(b)):tax(a)})};
  for(const [k,a] of books){const b=portal.get(k);if(b){pair(a,b);portal.delete(k)}else left.push(a)}
  for(const a of left){const hit=[...portal].find(([,b])=>b.gstin==a.gstin&&b.date==a.date&&Math.abs(tax(a)-tax(b))<=2);
   if(hit){pair(a,hit[1],[`Invoice no: books ${a.inv}, 2B ${hit[1].inv}`]);portal.delete(hit[0])}else res[2].push({...a,impact:tax(a)})}
  res[3]=[...portal.values()].map(b=>({...b,impact:tax(b)}));
  db.reco={res,itc2b};save();tab=0;render();toast('Reconciliation complete.');
 }catch(e){toast(e.message,1)}
}
const TABS=['Exact match','Mismatched','Missing in 2B (ITC risk)','Missing in books'];

/* UI */
const table=(rows,cols,key)=>rows.length?`<div class="scroll"><table><tr>${cols.map(c=>`<th>${c}</th>`).join('')}${key?'<th></th>':''}</tr>${rows.map((r,i)=>`<tr>${cols.map(c=>`<td>${!key?esc(r[c]):c=='type'?`<select data-k="${key}.${i}.${c}">${['Payment','Receipt','Contra'].map(o=>`<option ${o==r[c]?'selected':''}>${o}</option>`).join('')}</select>`:`<input data-k="${key}.${i}.${c}" value="${esc(r[c])}">`}</td>`).join('')}${key?`<td><button data-del="${key}.${i}" aria-label="Delete row">✕</button></td>`:''}</tr>`).join('')}</table></div>`:'<div class="box">Nothing here yet. Upload a file to begin.</div>';
const pick=(label,kind,accept,extra='')=>`<label class="btn">${label}<input hidden type="file" data-up="${kind}" accept="${accept}" ${extra}></label>`;
const views={
Dashboard(){
 const r=db.reco?.res,buy=db.bills.filter(b=>b.kind=='Purchase'),sell=db.bills.filter(b=>b.kind=='Sales'),itc=sum(buy,tax),out=sum(sell,tax),max=Math.max(itc,out,1);
 const bad=r?r[1].length+r[2].length+r[3].length:0;
 const bar=(label,v,c)=>`<div>${label}: <b>${money(v)}</b></div><div class="bar ${c}"><i style="width:${v/max*100}%"></i></div>`;
 const tile=(go,icon,note)=>`<button data-go="${go}"><span>${icon}</span><b>${go}</b><small>${note}</small></button>`;
 const last=[...db.bills.slice(-4).map(b=>[b.party,num(b.total)]),...db.bank.slice(-4).map(b=>[b.narration,num(b.debit)||num(b.credit)])].slice(0,5);
 return`<div class="hero">Vouchers ready for Tally<big>${db.bank.length+db.bills.length}</big>${r?bad+' GST mismatches to check':'GST reconciliation not run yet'}<div class="split"><div><b>${db.bank.length}</b>Bank</div><div><b>${buy.length}</b>Purchase</div><div><b>${sell.length}</b>Sales</div></div></div>
 <div class="gst"><h3 style="margin-top:0">GST on uploaded bills</h3>${bar('Purchase GST',itc,'')}${bar('Sales GST',out,'out')}<small>Totals of bills in this app only, not your return figures.</small></div>
 <div class="tiles">${tile('Bank to Tally','🏦','Statement to XML')}${tile('Bills to Tally','🧾','Scan or upload bills')}${tile('GST Reconciliation','⚖️','Match books with 2B')}${tile('Sync & Export','🔄','Backup and restore')}</div>
 <div class="gst"><b>Latest entries</b>${last.map(([n,a])=>`<div class="row"><span>${esc(n)}</span><b>${money(a)}</b></div>`).join('')||'<p>No entries yet. Upload a bill or statement.</p>'}</div>`},
'Bank to Tally'(){let map='';if(pending)map=`<div class="box">Header row number <input id="hrow" type="number" value="1" min="1"><br>${Object.keys(BANK).map(k=>`<label>${k} <select data-map="${k}"><option value="">Not in file</option>${Array.from({length:Math.max(...pending.rows.map(r=>r.length))},(_,i)=>`<option value="${i}">Column ${i+1}</option>`).join('')}</select></label> `).join('')}<button id="applyMap">Import with this mapping</button>${table(pending.rows.slice(0,8).map(r=>({...r})),[...pending.rows[0].keys()])}</div>`;
 return`<div class="box">${pick('Upload statement','bank','.csv,.xls,.xlsx,.pdf')} Bank ledger in Tally <input id="bankName" value="${esc(localStorage.ap_bank||'Bank A/c')}"></div>${map}${table(db.bank,['date','narration','ref','debit','credit','ledger','type'],'bank')}<button id="bx">Export Tally XML</button><button id="be">Export Excel</button>`},
'Bills to Tally'(){const a='.pdf,.jpg,.jpeg,.png,.csv,.xls,.xlsx';return`<div class="box">${['Purchase','Sales'].map(k=>pick('Upload '+k.toLowerCase(),k,a)+pick('Photo of '+k.toLowerCase()+' bill',k,'image/*','capture="environment"')).join('')}</div>${table(db.bills,['kind','party','gstin','inv','date',...NUMS,'ledger'],'bills')}<button id="vx">Export Tally XML</button><button id="ve">Export Excel</button>`},
'GST Reconciliation'(){const q=db.reco,out=sum(db.bills.filter(b=>b.kind=='Sales'),tax);let h=`<div class="box"><p>Books Purchase Register <input type="file" id="books" accept=".csv,.xls,.xlsx"></p><p>GSTR-2B (B2B sheet) <input type="file" id="portal" accept=".csv,.xls,.xlsx"></p><button id="run">Reconcile</button></div>
 <div class="box">Optional return check<p>GSTR-1 output tax <input id="g1" type="number"> GSTR-3B output tax <input id="g3" type="number"> GSTR-3B ITC claimed <input id="gi" type="number"></p><button id="chk">Check returns</button><div id="chkOut"></div><small>Sales tax from uploaded bills: ${money(out)}</small></div>`;
 if(q)h+=TABS.map((t,i)=>`<button class="tab c${i} ${i==tab?'on':''}" data-tab="${i}">${t}: ${q.res[i].length}, ${money(sum(q.res[i],r=>r.impact))}</button>`).join('')+table(q.res[tab],['party','gstin','inv','date',...NUMS,...(tab==1?['difference']:[])])+'<button id="rx">Export report to Excel</button>';return h},
'Sync & Export'(){return`<div class="box"><p>Records are stored only in this browser. To move them to another device, export a backup there and import it here. Import replaces current records.</p><button id="bk">Export backup</button>${pick('Import backup','backup','.json')}<button id="clr">Clear all records</button></div>`}};
function render(){$('nav').innerHTML='<b>AccountPro</b>'+Object.keys(views).map(v=>`<button data-go="${v}" class="${v==view?'on':''}">${v}</button>`).join('')+'<button id="gear">Settings</button>';main.innerHTML=(view=='Dashboard'?'':'<button data-go="Dashboard">← Back</button>')+`<h2>${view}</h2>`+views[view]()}
function go(v){
 $('nav').classList.remove('open');
 if(v!=view){if(v=='Dashboard'&&history.state)return history.back();history[history.state?'replaceState':'pushState']({v},'');view=v}
 render();
}
addEventListener('popstate',e=>{view=e.state?.v||'Dashboard';$('#set').close();$('nav').classList.remove('open');render()});
document.addEventListener('click',e=>{
 const t=e.target.closest('button');if(!t)return;const d=t.dataset;
 if(d.go)go(d.go);
 if(d.tab){tab=+d.tab;render()}
 if(d.del){const [k,i]=d.del.split('.');db[k].splice(i,1);save();render()}
 ({menu:()=>$('nav').classList.toggle('open'),gear:()=>{$('#key').value=localStorage.ap_key||'';$('#model').value=localStorage.ap_model||'gemini-3.5-flash';$('#set').showModal()},
 saveSet:()=>{localStorage.ap_key=$('#key').value.trim();localStorage.ap_model=$('#model').value.trim();$('#set').close();toast('Settings saved.')},
 applyMap:()=>{const m={};document.querySelectorAll('[data-map]').forEach(s=>{if(s.value)m[s.dataset.map]=+s.value});try{mapped(pending.rows,$('#hrow').value-1,m)}catch(x){toast(x.message,1)}},
 bx:bankXml,vx:billXml,
 be:()=>db.bank.length?excel('bank-statement',{Bank:db.bank}):toast('Nothing to export.',1),
 ve:()=>db.bills.length?excel('bill-summary',{Bills:db.bills}):toast('Nothing to export.',1),
 run:reconcile,
 rx:()=>excel('gst-reconciliation',Object.fromEntries(['Matched','Mismatched','Missing in 2B','Missing in books'].map((n,i)=>[n,db.reco.res[i]]))),
 chk:()=>{const line=(label,id,ref)=>{const v=$('#'+id).value;if(v==='')return'';const x=num(v)-ref;return`<p>${label}: ${Math.abs(x)<=2?'matches':'differs by '+money(x)}</p>`};
  const q=db.reco,itc=q?q.itc2b:null;let h=line('GSTR-1 vs sales bills','g1',sum(db.bills.filter(b=>b.kind=='Sales'),tax));
  if($('#g1').value!=='')h+=line('GSTR-3B output vs GSTR-1','g3',num($('#g1').value));
  if(itc!==null)h+=line('GSTR-3B ITC vs GSTR-2B','gi',itc);else if($('#gi').value!=='')h+='<p>Run reconciliation to check ITC.</p>';
  $('#chkOut').innerHTML=h||'<p>Enter at least one figure.</p>'},
 bk:()=>download('accountpro-backup.json',JSON.stringify(db),'application/json'),
 clr:()=>{if(confirm('Delete all records on this device?')){db=blank();save();render()}}})[t.id]?.();
});
document.addEventListener('change',async e=>{
 const t=e.target,d=t.dataset;
 if(d.k){const [k,i,c]=d.k.split('.');db[k][i][c]=['debit','credit',...NUMS].includes(c)?num(t.value):t.value;save()}
 if(!d.up)return;const f=t.files[0];t.value='';
 if(d.up!='backup')return upload(d.up,f);
 try{const j=JSON.parse(await f.text());if(!Array.isArray(j.bank)||!Array.isArray(j.bills))throw 0;db={...blank(),...j};save();render();toast('Backup imported.')}catch{toast('That is not an AccountPro backup file.',1)}
});
render();
if('serviceWorker' in navigator)navigator.serviceWorker.register('sw.js').catch(()=>{});
