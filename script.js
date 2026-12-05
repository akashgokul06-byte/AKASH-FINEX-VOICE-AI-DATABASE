// Paste your deployed Google Apps Script Web App URL below.
const API_URL = 'https://script.google.com/macros/s/AKfycbw7yD9waI57gUHsQdto-f-sttur9H7U4StMiYRZFQnphl8n4O5l1CsfyV_l5Tl586PO/exec';
const $ = id => document.getElementById(id);
const months = ['January','February','March','April','May','June','July','August','September','October','November','December'];
let detectedQuantity = null, recognition = null, appRate = 0, availableYears = [];
let afvAnalyticsLoadPromise = null;
function localISO(d=new Date()){const x=new Date(d.getTime()-d.getTimezoneOffset()*60000);return x.toISOString().slice(0,10)}
function showStatus(message,error=false){$('saveStatus').textContent=message;$('saveStatus').classList.toggle('error',error)}
const afvInFlight=new Map();
const AFV_DB_NAME='AFV_AI_LOCAL',AFV_DB_VERSION=1,AFV_STORE='responses';
let afvDbPromise=null;
function afvDB(){
 if(!('indexedDB' in window))return Promise.resolve(null);
 if(!afvDbPromise)afvDbPromise=new Promise(resolve=>{
  const req=indexedDB.open(AFV_DB_NAME,AFV_DB_VERSION);
  req.onupgradeneeded=()=>{const db=req.result;if(!db.objectStoreNames.contains(AFV_STORE))db.createObjectStore(AFV_STORE,{keyPath:'key'})};
  req.onsuccess=()=>resolve(req.result);req.onerror=()=>resolve(null);
 });
 return afvDbPromise;
}
function afvCacheKey(p){return [p.action,p.year||'',p.month||''].join('|')}
async function afvCacheGet(p){
 const db=await afvDB();if(!db)return null;
 return new Promise(resolve=>{try{const tx=db.transaction(AFV_STORE,'readonly'),q=tx.objectStore(AFV_STORE).get(afvCacheKey(p));q.onsuccess=()=>resolve(q.result?.data||null);q.onerror=()=>resolve(null)}catch(_){resolve(null)}});
}
async function afvCachePut(p,data){
 const db=await afvDB();if(!db||!data?.ok)return;
 return new Promise(resolve=>{try{const tx=db.transaction(AFV_STORE,'readwrite');tx.objectStore(AFV_STORE).put({key:afvCacheKey(p),action:p.action,data,savedAt:Date.now()});tx.oncomplete=()=>resolve();tx.onerror=()=>resolve()}catch(_){resolve()}});
}
async function afvCacheInvalidate(actions){
 const db=await afvDB();if(!db)return;
 return new Promise(resolve=>{try{const tx=db.transaction(AFV_STORE,'readwrite'),store=tx.objectStore(AFV_STORE),q=store.openCursor();q.onsuccess=()=>{const c=q.result;if(!c)return;if(actions.includes(c.value.action))c.delete();c.continue()};tx.oncomplete=()=>resolve();tx.onerror=()=>resolve()}catch(_){resolve()}});
}
function afvInvalidations(action){
 if(action==='removeDue')return ['expenses','otherExpenses','paymentData','month'];
 if(['markPaid','recordPayments'].includes(action))return ['month','expenses','otherExpenses','paymentData'];
 if(['save','updateMilk','deleteMilk','delete','markPaid'].includes(action))return ['month','paymentData'];
 if(['saveExpense','updateExpense','deleteExpense','markPaid'].includes(action))return ['expenses','paymentData'];
 if(['saveOtherExpense','updateOtherExpense','deleteOtherExpense','markPaid'].includes(action))return ['otherExpenses','paymentData'];
 if(['rate','editRateHistory','deleteRateHistory'].includes(action))return ['init','month','rateHistory'];
 if(['addOtherHead','addOtherSubhead','addOtherSubsubhead','addOtherDeep'].includes(action))return ['otherSetup'];
 if(['addGroceryHead','addGrocerySubhead','addGrocerySubsubhead','addGroceryDeep'].includes(action))return ['grocerySetup'];
 if(['renameGroceryCategory','deleteGroceryCategory'].includes(action))return ['grocerySetup','expenses','paymentData'];
 if(['renameOtherCategory','deleteOtherCategory'].includes(action))return ['otherSetup','otherExpenses','paymentData'];
 if(action==='applyCleanStructure')return ['otherSetup','grocerySetup','expenses','otherExpenses','paymentData'];
 return [];
}
function afvSetSyncStatus(label,state=''){
 const el=$('afvSyncStatus');if(!el)return;el.className='afv-sync-status'+(state?' '+state:'');const span=el.querySelector('span');if(span)span.textContent=label;
}
window.addEventListener('online',()=>afvSetSyncStatus('SYNCING','is-syncing'));
window.addEventListener('offline',()=>afvSetSyncStatus('OFFLINE · LOCAL DATA','is-offline'));
function afvFriendlyError(m){
 m=String(m||'Request failed.');
 if(/lock timeout|another process was holding the lock/i.test(m))return 'Google Sheets was busy finishing another save, so this was not applied. Wait a few seconds and try again.';
 return m;
}
function apiNetwork(params){
 const key=JSON.stringify(params);
 if(afvInFlight.has(key))return afvInFlight.get(key);
 const request=new Promise((resolve,reject)=>{
  if(!API_URL.startsWith('https://script.google.com/'))return reject(new Error('Add your Apps Script Web App URL in script.js first.'));
  const cb='milkCb'+Date.now()+Math.floor(Math.random()*10000),script=document.createElement('script');
  const timer=setTimeout(()=>{cleanup();reject(new Error('Google Sheets did not answer within 60 seconds. Your last action may still have gone through, so refresh and check before trying it again.'));},/^pdf/i.test(String(params.action||''))?170000:60000);
  function cleanup(){clearTimeout(timer);delete window[cb];script.remove()}
  window[cb]=data=>{cleanup();if(data&&data.ok)resolve(data);else reject(new Error(afvFriendlyError(data?.error)))};
  script.onerror=()=>{cleanup();reject(new Error('Could not connect to Google Sheets.'))};
  script.src=API_URL+'?'+new URLSearchParams({...params,callback:cb}).toString();document.body.appendChild(script);
 });
 afvInFlight.set(key,request);
 try{afvBusyTrack(params.action,request)}catch(_){}
 request.finally(()=>{if(afvInFlight.get(key)===request)afvInFlight.delete(key)}).catch(()=>{});
 return request;
}
async function apiWithRetry(params,retries=3,forceNetwork=false){
 let lastError;
 for(let attempt=0;attempt<=retries;attempt++){
  try{
   if(forceNetwork){const fresh=await apiNetwork(params);if(!fresh||fresh.ok!==true)throw new Error(fresh&&fresh.error?fresh.error:'Google Sheets returned an incomplete response.');await afvCachePut(params,fresh);afvSetSyncStatus('SYNCED WITH SHEETS');return fresh;}
   return await api(params);
  }catch(error){
   lastError=error;
   if(attempt<retries&&navigator.onLine){afvSetSyncStatus('RECONNECTING TO SHEETS · '+(attempt+1)+'/'+retries,'is-syncing');await new Promise(resolve=>setTimeout(resolve,[1200,2500,4500][attempt]||4500));}
  }
 }
 throw lastError;
}
async function api(params){
 const readActions=['init','month','expenses','otherExpenses','otherSetup','grocerySetup','rateHistory'];
 if(readActions.includes(params.action)){
  const cached=await afvCacheGet(params);
  if(cached){
   afvSetSyncStatus(navigator.onLine?'LOCAL DATA · SYNCING':'OFFLINE · LOCAL DATA',navigator.onLine?'is-syncing':'is-offline');
   apiWithRetry(params,2,true).then(async fresh=>{
    afvSetSyncStatus('SYNCED WITH SHEETS');
    window.dispatchEvent(new CustomEvent('afv:cache-updated',{detail:{action:params.action,params,data:fresh}}));
   }).catch(()=>afvSetSyncStatus(navigator.onLine?'LOCAL DATA · SYNC PENDING':'OFFLINE · LOCAL DATA',navigator.onLine?'is-syncing':'is-offline'));
   return cached;
  }
  afvSetSyncStatus(navigator.onLine?'CONNECTING TO SHEETS':'OFFLINE','is-syncing');
  const fresh=await apiNetwork(params);await afvCachePut(params,fresh);afvSetSyncStatus('SYNCED WITH SHEETS');return fresh;
 }
 const result=await apiNetwork(params);
 const invalidations=afvInvalidations(params.action);
 if(invalidations.length)await afvCacheInvalidate(invalidations);
 return result;
}
window.addEventListener('online',()=>window.dispatchEvent(new CustomEvent('afv:connection',{detail:{online:true}})));
window.addEventListener('offline',()=>window.dispatchEvent(new CustomEvent('afv:connection',{detail:{online:false}})));

function parseQuantity(text){
 const s=String(text).toLowerCase().replace(/,/g,'.').replace(/litres?|liters?|லிட்டர்|லிட்டர்கள்/g,' ').trim();
 const phrases=[
  [/\b(one|1)\s+and\s+(?:a\s+)?half\b|\b(one|1)\s+half\b|ஒன்றரை/,1.5],
  [/\b(one|1)\s+and\s+(?:a\s+)?quarter\b|\b(one|1)\s+quarter\b|ஒன்றே கால்/,1.25],
  [/\b(one|1)\s+and\s+(?:three\s+quarters|three\s+quarter)\b|ஒன்றே முக்கால்/,1.75],
  [/\bone\s+point\s+five\b|\b1\s+point\s+5\b/,1.5],
  [/\bone\s+point\s+two\s+five\b|\b1\s+point\s+25\b/,1.25],
  [/\bone\s+point\s+seven\s+five\b|\b1\s+point\s+75\b/,1.75],
  [/\bhalf\b|அரை/,0.5]
 ];
 for(const [re,n] of phrases)if(re.test(s))return n;
 const digit=s.match(/(?:^|\s)(\d+(?:\.\d+)?)(?=\s|$)/);
 if(digit){const n=Number(digit[1]);return n>0&&n<=100?n:null;}
 const words=[[/\bone\b|ஒன்று|ஒரு/,1],[/\btwo\b|இரண்டு/,2],[/\bthree\b|மூன்று/,3],[/\bfour\b|நான்கு/,4]];
 for(const [re,n] of words)if(re.test(s))return n;
 return null;
}
function extractSpokenDate(text){
 let clean=String(text),match=null;
 const names=['january','february','march','april','may','june','july','august','september','october','november','december'];
 const mp=names.join('|'),monthNum=n=>names.indexOf(String(n).toLowerCase())+1;
 let m=clean.match(new RegExp('\\b('+mp+')\\s+(\\d{1,2})(?:st|nd|rd|th)?(?:,?\\s+(\\d{4}))?\\b','i'));
 if(m)match={y:Number(m[3]||new Date().getFullYear()),mo:monthNum(m[1]),d:Number(m[2]),raw:m[0]};
 if(!match){m=clean.match(new RegExp('\\b(\\d{1,2})(?:st|nd|rd|th)?\\s+('+mp+')\\s+(\\d{4})\\b','i'));if(m)match={y:Number(m[3]),mo:monthNum(m[2]),d:Number(m[1]),raw:m[0]};}
 if(!match){m=clean.match(/\b(\d{4})-(\d{1,2})-(\d{1,2})\b/);if(m)match={y:+m[1],mo:+m[2],d:+m[3],raw:m[0]};}
 if(!match){m=clean.match(/\b(\d{1,2})[\/.-](\d{1,2})[\/.-](\d{4})\b/);if(m)match={y:+m[3],mo:+m[2],d:+m[1],raw:m[0]};}
 if(!match)return {date:localISO(),text:clean};
 const dt=new Date(match.y,match.mo-1,match.d);
 if(dt.getFullYear()!==match.y||dt.getMonth()!==match.mo-1||dt.getDate()!==match.d)return {date:localISO(),text:clean};
 clean=clean.replace(match.raw,' ').replace(/\s+/g,' ').trim();
 return {date:localISO(dt),text:clean};
}
let commonDrafts=[];
function splitVoiceSegments(text){
  // Keep decimal quantities such as 1.25 intact while splitting spoken entries.
  return text.split(/(?<!\d)\.(?!\d)|[;\n]+/).map(x=>x.trim()).filter(Boolean).flatMap(afvSplitByAmounts);
}
/* v98: “Repairs Activa 500 Petrol Activa 200” (no pause) → two entries. A cut is made after an amount (and its rupee / cash / UPI words)
   only when the next piece has its own words and its own amount; dates (December 3, 3rd, 2026-12-03) and quantities (5 kg, 1.5 litres) are never taken as amounts. */
const AFV_VMONTHS=new Set(['january','february','march','april','may','june','july','august','september','october','november','december']);
const AFV_UNITS=new Set(['kg','kgs','g','gm','gms','gram','grams','l','lt','ltr','litre','litres','liter','liters','ml','piece','pieces','pcs','packet','packets','dozen','nos','no','kilo','kilos','half','quarter']);
const AFV_TAIL=new Set(['rs','rupee','rupees','cash','upi','gpay','paytm','phonepe','online','credit','google','pay','g','phone','pe','ரூபாய்']);
function afvSplitByAmounts(part){
 const tk=part.split(/\s+/).filter(Boolean),low=tk.map(x=>x.toLowerCase().replace(/[,;]+$/,''));
 const isAmt=i=>{const w=low[i].replace(/^₹/,'');if(!/^\d+(?:[.,]\d{1,2})?$/.test(w))return false;
  const prev=low[i-1]||'',next=low[i+1]||'';
  if(AFV_VMONTHS.has(prev)||AFV_VMONTHS.has(next))return false;if(AFV_UNITS.has(next))return false;if(/^(st|nd|rd|th)$/.test(next))return false;
  if(/^\d{4}$/.test(w)&&AFV_VMONTHS.has(prev))return false;return true};
 const isWord=i=>/\p{L}/u.test(low[i])&&!AFV_FILLER.has(low[i])&&!AFV_TAIL.has(low[i])&&!AFV_VMONTHS.has(low[i])&&!/^\d+(st|nd|rd|th)$/.test(low[i]);
 const amts=[];for(let i=0;i<tk.length;i++)if(isAmt(i))amts.push(i);
 if(amts.length<2)return [part];
 const cuts=[];let segStart=0;
 for(let k=0;k<amts.length-1;k++){
  let end=amts[k]+1;while(end<tk.length&&AFV_TAIL.has(low[end])&&!isAmt(end))end++;
  const hasOwn=(()=>{for(let i=segStart;i<amts[k];i++)if(isWord(i))return true;return false})();
  const nextHasWords=(()=>{for(let i=end;i<amts[k+1];i++)if(isWord(i))return true;return false})();
  if(hasOwn&&nextHasWords){cuts.push(end);segStart=end}
 }
 if(!cuts.length)return [part];
 const out=[];let s=0;cuts.concat([tk.length]).forEach(c=>{const seg=tk.slice(s,c).join(' ').trim();if(seg)out.push(seg);s=c});return out;
}
function amountFrom(text){
  const m=text.match(/(?:₹|rs\.?|rupees?|ரூபாய்)\s*(\d+(?:[,.]\d{1,2})?)|(\d+(?:[,.]\d{1,2})?)\s*(?:rupees?|rs\.?|ரூபாய்)/i);
  if(m)return Number((m[1]||m[2]).replace(',','.'));
  const n=text.match(/\d+(?:[,.]\d{1,2})?/g);return n?Number(n[n.length-1].replace(',','.')):null;
}
/* ---------- Generic voice entry ----------
   Say:  [date]  [final category name]  [amount]  [cash / upi / credit]
   e.g. “3rd December Vijaya 500 cash”.  The category is found by matching the spoken words against the LAST level of
   every head you created (Other and Grocery) — nothing is hard-coded to particular expenses. */
let afvVoiceCatalog=null,afvVoiceCatalogAt=0;
async function afvLoadVoiceCatalog(force){
 if(!force&&afvVoiceCatalog&&Date.now()-afvVoiceCatalogAt<30000)return afvVoiceCatalog;
 const [o,g]=await Promise.all([api({action:'otherSetup'}),api({action:'grocerySetup'})]);
 const leaves=[];
 const add=(type,heads)=>(heads||[]).forEach(h=>{
  const subs=h.subheads||[];
  if(!subs.length){leaves.push({type,head:h.name,sub:'',subsub:'',leaf:h.name});return}
  subs.forEach(sb=>{const ss=sb.subsubheads||[];
   if(!ss.length){leaves.push({type,head:h.name,sub:sb.name,subsub:'',leaf:sb.name});return}
   ss.forEach(z=>{const nodes=(sb.deep||{})[z]||[];
    if(!nodes.length){leaves.push({type,head:h.name,sub:sb.name,subsub:z,subsubsub:'',leaf:z});return}
    const walk=(arr,pre)=>arr.forEach(nd=>{const pth=pre.concat([nd.name]);if(!(nd.children||[]).length)leaves.push({type,head:h.name,sub:sb.name,subsub:z,subsubsub:pth.join(AFV_DEEP_SEP),leaf:nd.name});else walk(nd.children,pth)});walk(nodes,[])})})});
 add('other',o.heads);add('grocery',g.heads);
 leaves.forEach((l,i)=>{l.id=String(i);l.label=[l.head,l.sub,l.subsub,l.subsubsub].filter(Boolean).join(' › ')+(l.type==='grocery'?'  · Grocery':'')});
 afvVoiceCatalog={leaves};afvVoiceCatalogAt=Date.now();return afvVoiceCatalog;
}
const AFV_FILLER=new Set(['rs','rupee','rupees','paid','pay','by','in','on','for','the','a','an','of','to','and','with','amount','date','mode','payment','spent','spend','bought','today','yesterday','at','ரூபாய்','இன்று','நேற்று']);
const AFV_ALIASES={vegetables:['காய்கறி','காய்கறிகள்','vegetable','veggies'],fruits:['பழம்','பழங்கள்','fruit'],groceries:['மளிகை','கிராசரி','grocery'],household:['வீட்டு','home']};
function afvNorm(t){return String(t||'').toLowerCase().replace(/[^\p{L}\p{N}\s]/gu,' ').replace(/\s+/g,' ').trim()}
function afvLev(a,b){const m=a.length,n=b.length;if(Math.abs(m-n)>1)return 9;const d=Array.from({length:m+1},(_,i)=>[i]);for(let j=1;j<=n;j++)d[0][j]=j;for(let i=1;i<=m;i++)for(let j=1;j<=n;j++)d[i][j]=Math.min(d[i-1][j]+1,d[i][j-1]+1,d[i-1][j-1]+(a[i-1]===b[j-1]?0:1));return d[m][n]}
function afvWordHit(tok,words){return words.some(w=>w===tok||(tok.length>=5&&w.length>=5&&afvLev(tok,w)<=1))}
function afvLeafAncestors(l){const deep=String(l.subsubsub||'').split('›').map(x=>x.trim()).filter(Boolean);return [l.sub,l.subsub].concat(deep.slice(0,-1),[l.head]).filter(Boolean)}
function afvScoreLeaf(l,words,norm){
 const ln=afvNorm(l.leaf);if(!ln)return 0;const hay=' '+norm+' ',toks=ln.split(' ');let sc=0;
 if(hay.includes(' '+ln+' '))sc=100+ln.length;
 else{const hit=toks.filter(t=>afvWordHit(t,words)).length;if(hit===toks.length)sc=80+ln.length;else if(toks.length>1&&hit/toks.length>=0.5)sc=40*hit/toks.length;else if((AFV_ALIASES[ln]||[]).some(a=>hay.includes(' '+a)))sc=90;else return 0}
 afvLeafAncestors(l).forEach(n=>{const nn=afvNorm(n);if(nn&&nn!==ln&&hay.includes(' '+nn+' '))sc+=5});
 return sc;
}
function afvSpokenMode(t){
 if(/\b(upi|gpay|g pay|google pay|phonepe|phone pe|paytm|online)\b|யுபிஐ|ஜிபே/i.test(t))return 'UPI';
 if(/\bcredit\b|\bon credit\b|கடன்|கிரெடிட்/i.test(t))return 'CREDIT';
 if(/\bcash\b|கேஷ்|ரொக்கம்/i.test(t))return 'CASH';
 return '';
}
const AFV_MODE_RE=/\b(upi|gpay|g pay|google pay|phonepe|phone pe|paytm|online|credit|cash)\b|யுபிஐ|ஜிபே|கடன்|கிரெடிட்|கேஷ்|ரொக்கம்/ig;
async function parseCommonSpeech(text){
 let cat={leaves:[]};try{cat=await afvLoadVoiceCatalog()}catch(e){}
 const drafts=[],parts=splitVoiceSegments(text);let lastDate=localISO(),pendingMilk=false;
 for(const part of parts){
  const ex=extractSpokenDate(part),l=part.toLowerCase();
  let date=ex.text!==part?ex.date:null;
  if(!date&&/\byesterday\b|நேற்று/.test(l))date=localISO(new Date(Date.now()-86400000));
  if(!date&&/\btoday\b|இன்று/.test(l))date=localISO();
  if(!date)date=lastDate;lastDate=date;
  const cleaned=ex.text.replace(/\btoday\b|\byesterday\b|\bon\b|இன்று|நேற்று/ig,' ').replace(/\s+/g,' ').trim();
  const hasMoney=/₹|\brs\.?\b|rupee|ரூபாய்/i.test(part);
  if(/milk|மில்க்|பால்/.test(l)&&!hasMoney)pendingMilk=true;
  if(pendingMilk){
   const qty=parseQuantity(cleaned);
   if(qty){drafts.push({type:'milk',date,quantity:qty,label:'Milk',detail:qty+' litres',amount:null});pendingMilk=false;continue}
   if(/milk|மில்க்|பால்/.test(l))continue;
  }
  const mode=afvSpokenMode(cleaned),rest=cleaned.replace(AFV_MODE_RE,' ').replace(/\s+/g,' ').trim();
  const amt=amountFrom(rest);if(!(amt>0))continue;
  const norm=afvNorm(rest.replace(/₹?\s*\d+(?:[.,]\d+)?/g,' ')),words=norm.split(' ').filter(Boolean);
  const scored=cat.leaves.map(x=>({x,sc:afvScoreLeaf(x,words,norm)})).filter(z=>z.sc>0).sort((a,b)=>b.sc-a.sc),tie=scored.length>1&&scored[0].sc===scored[1].sc&&scored[0].x.id!==scored[1].x.id,best=(scored.length&&!tie)?scored[0].x:null;
  const used=new Set();if(best)[best.leaf].concat(afvLeafAncestors(best)).forEach(n=>afvNorm(n).split(' ').forEach(w=>used.add(w)));
  const desc=words.filter(w=>!used.has(w)&&!AFV_FILLER.has(w)&&!/^\d+$/.test(w)&&!(best&&afvWordHit(w,afvNorm(best.leaf).split(' ')))).join(' ');
  drafts.push({type:best?best.type:'other',date,amount:amt,paymentMode:mode,leafId:best?best.id:'',head:best?best.head:'',sub:best?best.sub:'',subsub:best?best.subsub:'',subsubsub:best?(best.subsubsub||''):'',description:best?desc:desc,label:best?best.label:'Choose a category'});
 }
 commonDrafts=drafts;renderCommonDrafts();
 $('parseMessage').textContent=drafts.length?(drafts.some(d=>d.type!=='milk'&&!d.leafId)?'Some entries need a category — pick it from the list. ':'')+drafts.length+' expense item(s) detected. Check each one before saving.':'Nothing understood. Say the date, the category name, the amount and cash / UPI / credit — for example: “3rd December Vijaya 500 cash”. For milk say: “Milk one and a half litres”.';
 $('saveBtn').disabled=!drafts.length;$('retryBtn').hidden=!drafts.length;
}
function renderCommonDrafts(){
  const host=$('commonDrafts'),leaves=(afvVoiceCatalog&&afvVoiceCatalog.leaves)||[];
  const modeSel=d=>`<label>Payment mode<select data-i="${commonDrafts.indexOf(d)}" data-k="paymentMode"><option value="" ${d.paymentMode?'':'selected'}>Not specified</option><option value="CASH" ${d.paymentMode==='CASH'?'selected':''}>Cash — no due</option><option value="UPI" ${d.paymentMode==='UPI'?'selected':''}>UPI — no due</option><option value="CREDIT" ${d.paymentMode==='CREDIT'?'selected':''}>Credit — pending due</option></select></label>`;
  host.innerHTML=commonDrafts.map((d,i)=>{
   if(d.type==='milk')return `<div class="common-draft"><div class="common-draft-top"><strong>Milk</strong><span>MILK</span></div><div class="common-draft-fields"><label>Litres<input data-i="${i}" data-k="quantity" type="number" min="0.01" step="0.01" value="${d.quantity}"></label><label>Date<input data-i="${i}" data-k="date" type="date" value="${d.date}"></label><span class="draft-rate">Rate applied automatically: ₹${appRate.toFixed(2)}/L</span></div></div>`;
   const opts='<option value="">— choose category —</option>'+leaves.map(x=>`<option value="${x.id}" ${x.id===d.leafId?'selected':''}>${escapeHtml(x.label)}</option>`).join('');
   return `<div class="common-draft"><div class="common-draft-top"><strong>${escapeHtml(d.label)}</strong><span>${d.type==='grocery'?'GROCERY':'OTHER'}</span></div><div class="common-draft-fields"><label>Category<select data-i="${i}" data-k="leafId">${opts}</select></label><label>Amount (₹)<input data-i="${i}" data-k="amount" type="number" min="1" step="0.01" value="${d.amount}"></label>${modeSel(d)}<label>Note (optional)<input data-i="${i}" data-k="description" value="${escapeHtml(d.description||'')}"></label><label>Date<input data-i="${i}" data-k="date" type="date" value="${d.date}"></label></div></div>`;
  }).join('');
  host.querySelectorAll('input,select').forEach(el=>el.addEventListener(el.tagName==='SELECT'?'change':'input',()=>{
   const d=commonDrafts[Number(el.dataset.i)],k=el.dataset.k;
   if(k==='leafId'){const x=leaves.find(v=>v.id===el.value);d.leafId=el.value;d.type=x?x.type:'other';d.head=x?x.head:'';d.sub=x?x.sub:'';d.subsub=x?x.subsub:'';d.subsubsub=x?(x.subsubsub||''):'';d.label=x?x.label:'Choose a category';const t=el.closest('.common-draft').querySelector('.common-draft-top');if(t){t.querySelector('strong').textContent=d.label;t.querySelector('span').textContent=d.type==='grocery'?'GROCERY':'OTHER'}return}
   d[k]=k==='amount'||k==='quantity'?Number(el.value):el.value;
  }));
}
function initSpeech(){
 const SR=window.SpeechRecognition||window.webkitSpeechRecognition;
 if(!SR){$('micStatus').textContent='VOICE NOT SUPPORTED';$('parseMessage').textContent='Use Chrome on Android for voice recognition.';return}
 recognition=new SR();recognition.continuous=false;recognition.interimResults=false;
 recognition.onstart=()=>{$('micBtn').classList.add('recording');$('micStatus').textContent='LISTENING…';$('transcript').textContent='Listening…';showStatus('')};
 recognition.onerror=e=>{$('micBtn').classList.remove('recording');$('micStatus').textContent='TAP TO SPEAK';showStatus(e.error==='not-allowed'?'Microphone permission denied. Allow microphone access.':'Could not recognise speech. Please try again.',true)};
 recognition.onend=()=>{$('micBtn').classList.remove('recording');$('micStatus').textContent='TAP TO SPEAK'};
 recognition.onresult=async e=>{const spoken=e.results[0][0].transcript;$('transcript').textContent='“'+spoken+'”';const m=spoken.toLowerCase().match(/(?:change|set|update|மாற்று)[^0-9]{0,45}(?:milk|rate|பால்|விலை|ரேட்)[^0-9]{0,25}(\d+(?:[.,]\d+)?)/i)||spoken.toLowerCase().match(/(?:milk|பால்)[^0-9]{0,25}(?:rate|விலை|ரேட்)[^0-9]{0,20}(\d+(?:[.,]\d+)?)/i);if(m){const rate=Number(m[1].replace(',','.'));if(rate>0){try{const r=await api({action:'rate',rate:String(rate),effectiveDate:localISO()});appRate=r.rate;$('rateDisplay').textContent='₹'+appRate.toFixed(2)+' / litre';showStatus('Milk rate saved: ₹'+appRate+' per litre.');$('parseMessage').textContent='Milk rate updated successfully.';}catch(err){showStatus('Rate update failed: '+err.message,true)}return}}parseCommonSpeech(spoken)};
}
$('micBtn').addEventListener('click',()=>{if(!recognition)initSpeech();if(!recognition)return;recognition.lang=$('voiceLanguage').value;try{recognition.start()}catch(e){showStatus('Microphone is already active. Please wait.',true)}});
$('retryBtn').addEventListener('click',()=>{commonDrafts=[];renderCommonDrafts();$('saveBtn').disabled=true;$('transcript').textContent='Your spoken expenses will appear here…';$('retryBtn').hidden=true;showStatus('')});
$('saveBtn').addEventListener('click',async()=>{
 if(!commonDrafts.length)return;
 if(commonDrafts.some(d=>d.type!=='milk'&&!d.leafId)){showStatus('Choose a category for every entry before saving.',true);return}
 $('saveBtn').disabled=true;showStatus('Saving expenses…');let saved=0;
 try{
  for(const d of commonDrafts){
   if(d.type==='milk')await api({action:'save',date:d.date,quantity:String(d.quantity)});
   else if(d.type==='grocery')await api({action:'saveExpense',date:d.date,category:d.head,subcategory:d.sub||'',subsubcategory:d.subsub||'',subsubsubcategory:d.subsubsub||'',item:d.description||'',amount:String(d.amount),notes:'',paymentMode:d.paymentMode||''});
   else await api({action:'saveOtherExpense',date:d.date,head:d.head,subhead:d.sub||'',subsubhead:d.subsub||'',subsubsubhead:d.subsubsub||'',description:d.description||'',amount:String(d.amount),paymentMode:d.paymentMode||''});
   saved++;
  }
  const savedTypes=new Set(commonDrafts.map(x=>x.type));showStatus(`Successfully saved ${saved} expense item(s).`);commonDrafts=[];renderCommonDrafts();$('transcript').textContent='Saved successfully.';$('parseMessage').textContent='Your expenses have been added to their respective records.';$('retryBtn').hidden=true;if(savedTypes.has('milk'))loadMonth();if(savedTypes.has('grocery'))loadGrocery();if(savedTypes.has('other'))loadOtherExpenses();
 }catch(e){showStatus(`Saved ${saved} item(s). ${e.message}`,true);commonDrafts=commonDrafts.slice(saved);renderCommonDrafts()}finally{$('saveBtn').disabled=!commonDrafts.length}
});
function setupFilters(init){
 const now=new Date(),month=Number(init.currentMonth)||now.getMonth()+1,year=Number(init.currentYear)||now.getFullYear();
 const years=[...(init.years||[]).map(String)];if(!years.includes(String(year)))years.unshift(String(year));if(!years.length)years.push(String(year));availableYears=years;const ay=$('analyticsYear');if(ay){ay.innerHTML='<option value="">ALL YEARS</option>'+years.map(y=>'<option value="'+y+'">'+y+'</option>').join('');ay.value=String(year);$('analyticsMonth').value=String(month);}
 const monthOptions=months.map((m,i)=>`<option value="${i+1}">${m}</option>`).join(''),yearOptions=years.map(y=>`<option value="${y}">${y}</option>`).join('');
 ['monthSelect','groceryMonth','otherMonth'].forEach(id=>{$(id).innerHTML=monthOptions;$(id).value=String(month)});
 ['yearSelect','groceryYear','otherYear'].forEach(id=>{$(id).innerHTML=yearOptions;$(id).value=String(year)});
 // Populate controls without firing change handlers during startup; firing them here races the initial data fetch.
 syncReportTypeControls();
}
let afvMilkLoadSequence=0;
async function loadMonth(freshData=null,forceNetwork=false){
 const loadSequence=++afvMilkLoadSequence;
 let month=Number($('monthSelect').value),year=Number($('yearSelect').value);const now=new Date();
 if(!(month>=1&&month<=12)){$('monthSelect').value=String(now.getMonth()+1);month=now.getMonth()+1;}
 if(!(year>=2000&&year<=2100)){$('yearSelect').value=String(now.getFullYear());year=now.getFullYear();}
 $('totalLitres').textContent='—';$('totalExpense').textContent='—';$('entryCount').textContent='—';$('dailyAverage').textContent='—';
 $('recordsBody').innerHTML='<tr><td colspan="4" class="empty is-loading"><span class="afv-loading-mark"></span><span>Loading records…</span></td></tr>';
 try{let d=null;if(freshData)d=freshData;else if(window.__afvPrefetchedMonth&&window.__afvPrefetchedMonth.month===month&&window.__afvPrefetchedMonth.year===year){d=window.__afvPrefetchedMonth.data;window.__afvPrefetchedMonth=null;}else{d=await api({action:'month',month:String(month),year:String(year)});}if(loadSequence!==afvMilkLoadSequence||month!==Number($('monthSelect').value)||year!==Number($('yearSelect').value))return;if(!d||!d.ok)throw new Error(d?.error||'Could not load milk records.');const entries=Array.isArray(d.entries)?d.entries:[];window.__afvMilkEntries=entries;const litres=Number(d.totalLitres)||0,total=Number(d.totalExpense)||0;
 $('totalLitres').innerHTML=litres.toFixed(2)+' <small>L</small>';$('totalExpense').textContent='₹'+total.toFixed(2);$('entryCount').textContent=entries.length+' DAYS';$('dailyAverage').textContent=(entries.length?litres/entries.length:0).toFixed(2)+' L';
 $('recordsBody').innerHTML=entries.length?entries.slice().sort((a,b)=>String(b.date).localeCompare(String(a.date))).map(x=>`<tr><td>${formatDate(x.date)}</td><td>${(Number(x.quantity)||0).toFixed(2)} L</td><td>₹${(Number(x.amount)||0).toFixed(2)}</td><td><span class="row-actions"><button class="row-edit" aria-label="Edit milk entry" title="Edit entry" data-edit-type="milk" data-edit-month="${month}" data-edit-year="${year}" data-row-index="${x.rowIndex}"><svg viewBox="0 0 24 24" aria-hidden="true"><path d="M12 20h9"/><path d="M16.5 3.5a2.12 2.12 0 0 1 3 3L8 18l-4 1 1-4Z"/></svg></button><button class="row-delete" aria-label="Delete milk entry" title="Delete entry" data-delete-type="milk" data-row-index="${x.rowIndex}" data-delete-month="${month}"><svg viewBox="0 0 24 24" aria-hidden="true"><path d="M4 7h16M9 7V4h6v3m3 0-.8 13H6.8L6 7m3 3v7m6-7v7"/></svg></button></span></td></tr>`).join(''):'<tr><td colspan="4" class="empty">No entries for this month.</td></tr>';
 }catch(e){if(loadSequence!==afvMilkLoadSequence||month!==Number($('monthSelect').value)||year!==Number($('yearSelect').value))return;const cachedFallback=await afvCacheGet({action:'month',month:String(month),year:String(year)});if(cachedFallback&&cachedFallback.ok===true){const entries=Array.isArray(cachedFallback.entries)?cachedFallback.entries:[];window.__afvMilkEntries=entries;const litres=Number(cachedFallback.totalLitres)||0,total=Number(cachedFallback.totalExpense)||0;$('totalLitres').innerHTML=litres.toFixed(2)+' <small>L</small>';$('totalExpense').textContent='₹'+total.toFixed(2);$('entryCount').textContent=entries.length+' DAYS';$('dailyAverage').textContent=(entries.length?litres/entries.length:0).toFixed(2)+' L';$('recordsBody').innerHTML=entries.length?entries.slice().sort((a,b)=>String(b.date).localeCompare(String(a.date))).map(x=>`<tr><td>${formatDate(x.date)}</td><td>${(Number(x.quantity)||0).toFixed(2)} L</td><td>₹${(Number(x.amount)||0).toFixed(2)}</td><td><span class="row-actions"><button class="row-edit" aria-label="Edit milk entry" title="Edit entry" data-edit-type="milk" data-edit-month="${month}" data-edit-year="${year}" data-row-index="${x.rowIndex}">EDIT</button><button class="row-delete" aria-label="Delete milk entry" title="Delete entry" data-delete-type="milk" data-row-index="${x.rowIndex}" data-delete-month="${month}">DELETE</button></span></td></tr>`).join(''):'<tr><td colspan="4" class="empty">No entries for this month.</td></tr>';afvSetSyncStatus('LOCAL DATA · SHEETS RETRYING','is-syncing');return;}afvSetSyncStatus(navigator.onLine?'SHEETS CONNECTION FAILED':'OFFLINE · LOCAL DATA','is-offline');$('totalLitres').textContent='0.00 L';$('totalExpense').textContent='₹0.00';$('entryCount').textContent='0 DAYS';$('dailyAverage').textContent='0.00 L';$('recordsBody').innerHTML=`<tr><td colspan="4" class="empty"><strong>MILK DATA COULD NOT BE LOADED</strong><br><span class="load-error-detail">${escapeHtml(e&&e.message?e.message:'Unknown error')} · ${months[month-1].toUpperCase()} ${year}</span><br><button type="button" class="text-btn" onclick="loadMonth(null,true)">RETRY</button></td></tr>`}
}

function updateManualFields(){
 const type=$('manualType').value;
 document.querySelectorAll('.manual-milk-field').forEach(e=>e.hidden=type!=='milk');
 document.querySelectorAll('.manual-grocery-field').forEach(e=>e.hidden=type!=='grocery');
 document.querySelectorAll('.manual-other-field').forEach(e=>e.hidden=type!=='other');
 document.querySelectorAll('.manual-amount-field').forEach(e=>e.hidden=type==='milk');
 document.querySelectorAll('.manual-credit-field').forEach(e=>e.hidden=type==='milk');
}
$('manualType').addEventListener('change',updateManualFields);
$('manualDate').value=localISO();
updateManualFields();
$('manualSaveBtn').addEventListener('click',async()=>{
 const type=$('manualType').value,date=$('manualDate').value,btn=$('manualSaveBtn'),status=$('manualStatus');
 if(!date){status.textContent='Select a date.';status.classList.add('error');return;}
 btn.disabled=true;status.classList.remove('error');status.textContent='Saving…';
 try{
  if(type==='milk'){
   const quantity=Number($('manualQuantity').value);
   if(!(quantity>0))throw new Error('Enter a valid milk quantity in litres.');
   await api({action:'save',date,quantity:String(quantity)});
   $('manualQuantity').value='';
  }else if(type==='grocery'){
   const category=$('manualCategory').value,subcategory=$('manualSubcategory').value,subsubcategory=$('manualSubsubcategory').value,subsubsubcategory=afvDeepValue($('manualDeepHost')),item=$('manualItem').value.trim(),amount=Number($('manualAmount').value);
   if(!category||!(amount>0))throw new Error('Choose a grocery head and enter a valid amount.');
   await api({action:'saveExpense',date,category,subcategory,subsubcategory,subsubsubcategory,item,amount:String(amount),notes:'',paymentMode:$('manualPaymentMode').value,...afvSplitParams('manualPaymentMode')});
   $('manualItem').value='';$('manualAmount').value='';
  }else{
   const head=$('manualHead').value.trim(),subhead=$('manualSubhead').value.trim(),description=$('manualDescription').value.trim(),amount=Number($('manualAmount').value);
   if(!head||!(amount>0))throw new Error('Enter an expense head and a valid amount.');
   let setup=await api({action:'otherSetup'}),h=(setup.heads||[]).find(x=>x.name.toLowerCase()===head.toLowerCase());
   if(!h){await api({action:'addOtherHead',name:head});}
   if(subhead){setup=await api({action:'otherSetup'});h=(setup.heads||[]).find(x=>x.name.toLowerCase()===head.toLowerCase());if(!((h?.subheads||[]).some(x=>(typeof x==='string'?x:x.name).toLowerCase()===subhead.toLowerCase())))await api({action:'addOtherSubhead',head,name:subhead});}
   await api({action:'saveOtherExpense',date,head,subhead,subsubhead:'',description,amount:String(amount),paymentMode:$('manualPaymentMode').value,...afvSplitParams('manualPaymentMode')});
   $('manualHead').value='';$('manualSubhead').value='';$('manualDescription').value='';$('manualAmount').value='';
  }
  {const pm=type==='milk'?'':$('manualPaymentMode').value;status.textContent=(type!=='milk'&&afvSplitActive('manualPaymentMode'))?'Saved with a Cash + UPI split — no due created.':pm==='CREDIT'?'Saved as a credit purchase — a pending due was created in the Payment Centre.':pm==='CASH'?'Saved as a cash expense — no due created.':pm==='UPI'?'Saved as a UPI expense — no due created.':'Entry saved successfully.';if(type!=='milk'){afvSplitReset('manualPaymentMode');$('manualPaymentMode').value='';$('manualPaymentMode').dispatchEvent(new Event('change',{bubbles:true}))}}
  if(type==='milk'){ $('monthSelect').value=String(Number(date.slice(5,7)));$('yearSelect').value=date.slice(0,4);if(!$('yearSelect').querySelector(`option[value="${date.slice(0,4)}"]`))$('yearSelect').insertAdjacentHTML('beforeend',`<option value="${date.slice(0,4)}">${date.slice(0,4)}</option>`);loadMonth();}
  if(type==='grocery')loadGrocery();
  if(type==='other')loadOtherExpenses();
 }catch(e){status.textContent=e.message;status.classList.add('error');}
 finally{btn.disabled=false;}
});

function formatDate(s){const [y,m,d]=s.split('-');return `${d}-${m}-${y}`}
function escapeHtml(s){return String(s).replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]))}

/* =====================================================================
   v82 — AFV reusable dialog system (confirm / alert / progress / success / error)
   ===================================================================== */
const AFVDialog=(()=>{
 const ICONS={info:'<circle cx="12" cy="12" r="9"/><path d="M12 11v5M12 7.6v.1"/>',success:'<circle cx="12" cy="12" r="9"/><path d="m8 12.5 2.7 2.7L16 9.5"/>',error:'<circle cx="12" cy="12" r="9"/><path d="M12 7.5v5.5M12 16.4v.1"/>',trash:'<path d="M4 7h16M9 7V4h6v3m3 0-.8 13H6.8L6 7m3 3v7m6-7v7"/>',doc:'<path d="M7 3h7l4 4v14H7zM14 3v4h4M9.5 13h5M9.5 16.5h5"/>',warn:'<path d="M12 3.5 21 19H3z"/><path d="M12 10v4.5M12 17v.1"/>'};
 let seq=0;const stack=[];
 function show(o){
  o=o||{};const id='afvd'+(++seq),prevFocus=document.activeElement;let done=false,resolve,dismissable=false,cancelValue=o.cancelValue;
  const result=new Promise(r=>resolve=r),el=document.createElement('div');
  el.className='afvd-overlay';
  el.innerHTML='<div class="afvd-card" aria-modal="true" aria-labelledby="'+id+'t" aria-describedby="'+id+'m" tabindex="-1"><div class="afvd-head"><span class="afvd-icon"><svg viewBox="0 0 24 24" aria-hidden="true"></svg></span><div><p class="afvd-eyebrow"></p><h2 class="afvd-title" id="'+id+'t"></h2></div></div><p class="afvd-msg" id="'+id+'m"></p><div class="afvd-details" hidden></div><div class="afvd-progress" hidden><div class="afvd-track" role="progressbar" aria-valuemin="0" aria-valuemax="100" aria-valuenow="0"></div><span class="afvd-pct">0%</span></div><div class="afvd-actions" hidden></div></div>';
  const q=s=>el.querySelector(s),card=q('.afvd-card');
  function setActions(list){const box=q('.afvd-actions');box.innerHTML='';box.hidden=!list.length;list.forEach(a=>{const b=document.createElement('button');b.type='button';b.className='afvd-btn afvd-'+(a.variant||'ghost');b.textContent=a.label;b.addEventListener('click',()=>close(a.value));box.appendChild(b)})}
  function update(u){
   if(u.kind!==undefined){el.className='afvd-overlay afvd-'+u.kind+(el.classList.contains('is-open')?' is-open':'');card.setAttribute('role',u.kind==='error'?'alertdialog':'dialog');if(u.icon===undefined)u.icon=u.kind}
   if(u.icon!==undefined)q('.afvd-icon svg').innerHTML=ICONS[u.icon]||ICONS.info;
   if(u.eyebrow!==undefined)q('.afvd-eyebrow').textContent=u.eyebrow;
   if(u.title!==undefined)q('.afvd-title').textContent=u.title;
   if(u.message!==undefined)q('.afvd-msg').textContent=u.message;
   if(u.details!==undefined){const box=q('.afvd-details');box.innerHTML='';box.hidden=!u.details.length;u.details.forEach(([k,v])=>{const r=document.createElement('div');r.className='afvd-row';const a=document.createElement('span');a.textContent=k;const b=document.createElement('strong');b.textContent=v;if(k==='FILE'||k==='DETAILS')b.className='afvd-keepcase';r.append(a,b);box.appendChild(r)})}
   if(u.progress!==undefined){const pr=q('.afvd-progress');if(u.progress===null)pr.hidden=true;else{pr.hidden=false;const v=Math.max(0,Math.min(100,Math.round(u.progress))),t=q('.afvd-track');t.style.setProperty('--p',v+'%');t.setAttribute('aria-valuenow',v);q('.afvd-pct').textContent=v+'%'}}
   if(u.actions!==undefined){setActions(u.actions);const f=q('.afvd-primary')||q('.afvd-btn');if(f&&el.isConnected)try{f.focus({preventScroll:true})}catch(_){}}
   if(u.dismissable!==undefined)dismissable=u.dismissable;
   if(u.cancelValue!==undefined)cancelValue=u.cancelValue;
  }
  function close(v){
   if(done)return;done=true;const i=stack.indexOf(api);if(i>-1)stack.splice(i,1);if(!stack.length)document.documentElement.classList.remove('afvd-open');
   el.classList.remove('is-open');setTimeout(()=>el.remove(),200);resolve(v);
   if(prevFocus&&prevFocus.isConnected&&!stack.length)try{prevFocus.focus({preventScroll:true})}catch(_){}
  }
  const api={el,close,update,result};
  el.addEventListener('mousedown',e=>{if(e.target===el&&dismissable)close(cancelValue)});
  el.addEventListener('keydown',e=>{
   if(e.key==='Escape'){e.stopPropagation();if(dismissable)close(cancelValue);return}
   if(e.key==='Tab'){const f=[...el.querySelectorAll('button:not([disabled])')];if(!f.length){e.preventDefault();card.focus();return}const first=f[0],last=f[f.length-1];if(e.shiftKey&&(document.activeElement===first||document.activeElement===card)){e.preventDefault();last.focus()}else if(!e.shiftKey&&document.activeElement===last){e.preventDefault();first.focus()}}
  });
  update({kind:o.kind||'info',icon:o.icon,eyebrow:o.eyebrow||'',title:o.title||'',message:o.message||'',details:o.details||[],progress:o.progress==null?null:o.progress,actions:o.actions||[],dismissable:o.dismissable!==false&&(o.actions||[]).length>0,cancelValue:o.cancelValue});
  document.body.appendChild(el);stack.push(api);document.documentElement.classList.add('afvd-open');void el.offsetWidth;el.classList.add('is-open');
  if(!q('.afvd-btn'))card.focus({preventScroll:true});
  return api;
 }
 function confirm(title,message,okLabel,opts){opts=opts||{};return show({kind:'confirm',icon:opts.icon||(opts.danger?'trash':'warn'),eyebrow:opts.eyebrow||'CONFIRM ACTION',title,message,cancelValue:false,actions:[{label:opts.cancelLabel||'CANCEL',value:false,variant:'ghost'},{label:okLabel||'CONFIRM',value:true,variant:'primary'}]}).result}
 function alert(title,message,opts){opts=opts||{};return show({kind:opts.kind||'info',eyebrow:opts.eyebrow||(opts.kind==='error'?'SOMETHING WENT WRONG':'AFV AI'),title,message,cancelValue:true,actions:[{label:opts.okLabel||'OK',value:true,variant:'primary'}]}).result}
 return{show,confirm,alert};
})();
const menuToggle=$('menuToggle'),navigationDrawer=$('navigationDrawer'),navBackdrop=$('navBackdrop');
/* Navigation is an overlay on every screen size: it never takes space in the page, so the microphone and content never move. */
function placeNavigation(){
 const bar=document.querySelector('.topbar'),shell=document.querySelector('.app-shell');if(!bar||!shell||!navigationDrawer)return;
 const r=bar.getBoundingClientRect(),sr=shell.getBoundingClientRect(),width=Math.min(420,window.innerWidth-24),left=Math.max(12,Math.min(sr.left+14,window.innerWidth-width-12));
 navigationDrawer.style.setProperty('--nav-top',Math.max(0,Math.round(r.bottom-4))+'px');navigationDrawer.style.setProperty('--nav-left',left+'px');navigationDrawer.style.setProperty('--nav-width',width+'px');
}
function openNavigation(){
 if(!menuToggle||!navigationDrawer)return;placeNavigation();clearTimeout(navigationDrawer._t);navigationDrawer.hidden=false;if(navBackdrop)navBackdrop.hidden=false;void navigationDrawer.offsetWidth;navigationDrawer.classList.add('is-open');
 menuToggle.setAttribute('aria-expanded','true');menuToggle.setAttribute('aria-label','Close navigation menu');document.documentElement.classList.add('nav-open');
 const active=navigationDrawer.querySelector('.tab.active')||navigationDrawer.querySelector('.tab');if(active)try{active.focus({preventScroll:true})}catch(_){}
}
function closeNavigation(returnFocus=false){
 if(!menuToggle||!navigationDrawer)return;const wasOpen=navigationDrawer.classList.contains('is-open');
 navigationDrawer.classList.remove('is-open');clearTimeout(navigationDrawer._t);navigationDrawer._t=setTimeout(()=>{if(!navigationDrawer.classList.contains('is-open'))navigationDrawer.hidden=true},260);if(navBackdrop)navBackdrop.hidden=true;menuToggle.setAttribute('aria-expanded','false');menuToggle.setAttribute('aria-label','Open navigation menu');document.documentElement.classList.remove('nav-open');
 if(wasOpen&&returnFocus)try{menuToggle.focus({preventScroll:true})}catch(_){}
}
menuToggle.addEventListener('click',e=>{e.preventDefault();e.stopPropagation();navigationDrawer.classList.contains('is-open')?closeNavigation(true):openNavigation()});
if(navBackdrop)navBackdrop.addEventListener('click',()=>closeNavigation(true));
document.addEventListener('click',e=>{if(navigationDrawer&&navigationDrawer.classList.contains('is-open')&&!e.target.closest('#navigationDrawer')&&!e.target.closest('#menuToggle'))closeNavigation()});
document.addEventListener('keydown',e=>{if(e.key==='Escape'&&navigationDrawer&&navigationDrawer.classList.contains('is-open'))closeNavigation(true)});
window.addEventListener('resize',()=>{if(navigationDrawer&&navigationDrawer.classList.contains('is-open'))placeNavigation()});
document.querySelectorAll('.tab').forEach(b=>b.addEventListener('click',()=>{document.querySelectorAll('.tab').forEach(x=>x.classList.toggle('active',x===b));['voice','data','grocery','other','payments','recurring','reports'].forEach(t=>{const p=$(t+'Panel');if(p)p.hidden=b.dataset.tab!==t});if(b.dataset.tab==='data')loadMonth();if(b.dataset.tab==='grocery')loadGrocery();if(b.dataset.tab==='other'){loadOtherHeads();loadOtherExpenses()}if(b.dataset.tab==='payments')loadPayments();if(b.dataset.tab==='recurring')loadRecurringTab();if(b.dataset.tab==='reports')ensureAFVAnalytics();closeNavigation();window.scrollTo({top:0})}));$('monthSelect').addEventListener('change',()=>loadMonth());$('yearSelect').addEventListener('change',()=>loadMonth());$('refreshBtn').addEventListener('click',()=>loadMonth(null,true));
$('groceryMonth').addEventListener('change',()=>loadGrocery());$('groceryYear').addEventListener('change',()=>loadGrocery());$('refreshGroceryBtn').addEventListener('click',()=>loadGrocery());
function setExpenseStatus(message,error=false){$('expenseStatus').textContent=message;$('expenseStatus').classList.toggle('error',error)}
async function loadGrocery(freshData=null){const month=Number($('groceryMonth').value),year=Number($('groceryYear').value);$('groceryRecords').innerHTML='<tr><td colspan="3" class="empty">Loading…</td></tr>';try{const d=freshData||await api({action:'expenses',month:String(month),year:String(year)});window.__afvGroceryEntries=d.entries||[];$('groceryTotal').textContent='₹'+d.totalExpense.toFixed(2);$('groceryCount').textContent=String(d.entryCount||0);$('groceryRecords').innerHTML=d.entries.length?d.entries.map(x=>`<tr><td>${formatDate(x.date)}</td><td><strong>${escapeHtml(x.category)}</strong><br><small>${escapeHtml([x.subcategory,x.subsubcategory,x.subsubsubcategory,x.item].filter(Boolean).join(' · '))}${x.notes?(x.subcategory||x.subsubcategory||x.subsubsubcategory||x.item?' · ':'')+escapeHtml(x.notes):''}</small>${afvModeChip(x)}</td><td>₹${x.amount.toFixed(2)}</td><td><span class="row-actions"><button class="row-edit" aria-label="Edit grocery entry" title="Edit entry" data-edit-type="grocery" data-edit-month="${month}" data-edit-year="${year}" data-row-index="${x.rowIndex}"><svg viewBox="0 0 24 24" aria-hidden="true"><path d="M12 20h9"/><path d="M16.5 3.5a2.12 2.12 0 0 1 3 3L8 18l-4 1 1-4Z"/></svg></button><button class="row-delete" aria-label="Delete grocery entry" title="Delete entry" data-delete-type="grocery" data-row-index="${x.rowIndex}"><svg viewBox="0 0 24 24" aria-hidden="true"><path d="M4 7h16M9 7V4h6v3m3 0-.8 13H6.8L6 7m3 3v7m6-7v7"/></svg></button></span></td></tr>`).join(''):'<tr><td colspan="3" class="empty">No grocery expenses for this month.</td></tr>'}catch(e){$('groceryRecords').innerHTML=`<tr><td colspan="3" class="empty">${escapeHtml(e.message)}</td></tr>`}}
$('saveExpenseBtn').addEventListener('click',async()=>{const date=$('expenseDate').value,category=$('expenseCategory').value,subcategory=$('expenseSubcategory').value,subsubcategory=$('expenseSubsubcategory').value,subsubsubcategory=afvDeepValue($('expenseDeepHost')),item=$('expenseItem').value.trim(),amount=Number($('expenseAmount').value),notes=$('expenseNotes').value.trim();if(!date||!category||!(amount>0)){setExpenseStatus('Choose the date, a grocery head and a valid amount.',true);return}$('saveExpenseBtn').disabled=true;setExpenseStatus('Saving expense…');try{const r=await api({action:'saveExpense',date,category,subcategory,subsubcategory,subsubsubcategory,item,amount:String(amount),notes,paymentMode:$('groceryPaymentMode')?.value||'',...afvSplitParams('groceryPaymentMode')});setExpenseStatus(`${r.message} ${[r.category,r.subcategory,r.subsubcategory,r.subsubsubcategory,r.item].filter(Boolean).join(' · ')} · ₹${r.amount.toFixed(2)}`);$('expenseItem').value='';$('expenseAmount').value='';$('expenseNotes').value='';if($('groceryPaymentMode')){afvSplitReset('groceryPaymentMode');$('groceryPaymentMode').value='';$('groceryPaymentMode').dispatchEvent(new Event('change',{bubbles:true}))}$('groceryMonth').value=String(Number(date.slice(5,7)));$('groceryYear').value=date.slice(0,4);if(!$('groceryYear').querySelector(`option[value="${date.slice(0,4)}"]`)){$('groceryYear').insertAdjacentHTML('beforeend',`<option value="${date.slice(0,4)}">${date.slice(0,4)}</option>`)}loadGrocery()}catch(e){setExpenseStatus(e.message,true)}finally{$('saveExpenseBtn').disabled=false}});

async function loadRateHistory(freshData=null){
 $('rateHistoryBody').innerHTML='<tr><td colspan="4" class="empty">Loading rate history…</td></tr>';
 try{const d=freshData||await api({action:'rateHistory'});const rows=d.entries||[];
 $('rateHistoryBody').innerHTML=rows.length?rows.map(x=>`<tr><td>${formatDate(x.effectiveDate)}</td><td>₹${Number(x.rate).toFixed(2)}</td><td>${x.endDate?formatDate(x.endDate):'Current'}</td><td>${x.days===null?'—':x.days+' days'}</td><td><span class="row-actions"><button class="row-edit rate-history-edit" type="button" title="Edit this rate" aria-label="Edit rate effective ${x.effectiveDate}" data-rate-edit-date="${x.effectiveDate}" data-rate-edit-value="${Number(x.rate)}"><svg viewBox="0 0 24 24" aria-hidden="true"><path d="M12 20h9"/><path d="M16.5 3.5a2.12 2.12 0 0 1 3 3L8 18l-4 1 1-4Z"/></svg></button>${x.endDate?'<button class="row-delete rate-history-delete" type="button" title="Delete this rate" aria-label="Delete rate effective '+x.effectiveDate+'" data-rate-delete-date="'+x.effectiveDate+'"><svg viewBox="0 0 24 24" aria-hidden="true"><path d="M4 7h16M9 7V4h6v3m3 0-.8 13H6.8L6 7m3 3v7m6-7v7"/></svg></button>':'<span class="rate-current-lock" title="The current active rate cannot be deleted">ACTIVE</span>'}</span></td></tr>`).join(''):'<tr><td colspan="5" class="empty">No rate changes recorded yet.</td></tr>';
 }catch(e){$('rateHistoryBody').innerHTML=`<tr><td colspan="4" class="empty">${escapeHtml(e.message)}</td></tr>`}
}
function openRateHistoryEdit(oldDate,oldRate){
 let m=document.getElementById('rateHistoryEditModal');
 if(!m){
  m=document.createElement('div');m.id='rateHistoryEditModal';m.className='afv-edit-overlay';
  m.innerHTML='<div class="afv-edit-card" role="dialog" aria-modal="true" aria-labelledby="rateHistoryEditTitle"><button type="button" class="afv-edit-close" aria-label="Close">×</button><p class="eyebrow">RATE HISTORY</p><h2 id="rateHistoryEditTitle">Edit milk rate</h2><div class="afv-edit-fields"><label>Effective from<input id="historyEditDate" type="date" required></label><label>Rate per litre (₹)<input id="historyEditRate" type="number" min="0.01" step="0.01" required></label></div><p class="afv-edit-note">Saving recalculates all saved milk entries according to the corrected effective-date rate history. This may change previous daily and monthly totals.</p><div class="afv-edit-actions"><button type="button" class="afv-edit-cancel">CANCEL</button><button type="button" class="afv-edit-save">SAVE RATE</button></div><p class="afv-edit-status" role="status"></p></div>';
  document.body.appendChild(m);
  m.querySelector('.afv-edit-close').onclick=()=>m.remove();
  m.querySelector('.afv-edit-cancel').onclick=()=>m.remove();
 }
 m.dataset.oldDate=oldDate;m.querySelector('#historyEditDate').value=oldDate;m.querySelector('#historyEditRate').value=oldRate;m.querySelector('.afv-edit-status').textContent='';
 m.hidden=false;
 m.querySelector('.afv-edit-save').onclick=async()=>{
  const effectiveDate=m.querySelector('#historyEditDate').value,rate=Number(m.querySelector('#historyEditRate').value),status=m.querySelector('.afv-edit-status'),btn=m.querySelector('.afv-edit-save');
  if(!effectiveDate||!(rate>0)){status.textContent='Enter a valid effective date and rate.';return}
  btn.disabled=true;status.textContent='Updating rate history and recalculating entries…';
  try{const r=await api({action:'editRateHistory',oldEffectiveDate:m.dataset.oldDate,effectiveDate,rate:String(rate)});appRate=r.rate;$('rateDisplay').textContent='₹'+appRate.toFixed(2)+' / litre';$('rateStatus').textContent=r.message||'Rate history updated.';m.remove();await loadRateHistory();await loadMonth();}
  catch(e){status.textContent='Update failed: '+e.message}
  finally{if(btn.isConnected)btn.disabled=false}
 };
}
function confirmRateHistoryDelete(date){return AFVDialog.confirm('Delete milk rate?','Delete the rate effective '+formatDate(date)+'? All saved milk amounts will be recalculated using the remaining rate history.','DELETE RATE',{danger:true})}
$('rateHistoryBody').addEventListener('click',async e=>{
 const edit=e.target.closest('[data-rate-edit-date]');
 if(edit){openRateHistoryEdit(edit.dataset.rateEditDate,Number(edit.dataset.rateEditValue));return}
 const del=e.target.closest('[data-rate-delete-date]');
 if(!del)return;
 const date=del.dataset.rateDeleteDate;
 if(!(await confirmRateHistoryDelete(date)))return;
 del.disabled=true;
 try{const r=await api({action:'deleteRateHistory',effectiveDate:date});if(!r||!r.ok)throw new Error(r?.error||'Could not delete rate history entry.');appRate=r.rate;$('rateDisplay').textContent='₹'+appRate.toFixed(2)+' / litre';$('rateStatus').textContent=r.message||'Rate history entry deleted.';await loadRateHistory();await loadMonth()}
 catch(err){$('rateStatus').textContent='Delete failed: '+err.message;del.disabled=false}
});
$('editRateBtn').addEventListener('click',()=>{$('newRate').value=appRate;$('effectiveDate').value=localISO();$('rateModal').hidden=false;loadRateHistory()});$('closeModal').addEventListener('click',()=>$('rateModal').hidden=true);$('saveRateBtn').addEventListener('click',async()=>{const rate=Number($('newRate').value),effectiveDate=$('effectiveDate').value;if(!(rate>0)||!effectiveDate){$('rateStatus').textContent='Enter a valid rate and effective date.';return}try{const r=await api({action:'rate',rate:String(rate),effectiveDate});appRate=r.rate;$('rateDisplay').textContent='₹'+appRate.toFixed(2)+' / litre';$('rateStatus').textContent='Rate updated successfully.';await loadRateHistory();await loadMonth();setTimeout(()=>$('rateModal').hidden=true,1200)}catch(e){$('rateStatus').textContent=e.message}});
// Optional date label: this element is not present in every layout. Never let it stop app startup.
if($('todayDate')) $('todayDate').textContent=new Date().toLocaleDateString('en-IN',{day:'2-digit',month:'short',year:'numeric'});
$('effectiveDate').value=localISO();$('expenseDate').value=localISO();$('otherDate').value=localISO();

window.addEventListener('afv:cache-updated',e=>{
 const {action,params,data}=e.detail||{};
 if(!data?.ok)return;
 if(action==='init'){appRate=Number(data.rate)||0;$('rateDisplay').textContent='₹'+appRate.toFixed(2)+' / litre';setupFilters(data);return;}
 if(action==='month'&&Number(params.month)===Number($('monthSelect').value)&&Number(params.year)===Number($('yearSelect').value))loadMonth(data);
 if(action==='expenses'&&Number(params.month)===Number($('groceryMonth').value)&&Number(params.year)===Number($('groceryYear').value))loadGrocery(data);
 if(action==='otherExpenses'&&Number(params.month)===Number($('otherMonth').value)&&Number(params.year)===Number($('otherYear').value))loadOtherExpenses(data);
 if(action==='otherSetup')loadOtherHeads(data);
 if(action==='grocerySetup')loadGroceryHeads(data);
 if(action==='rateHistory'&&!$('rateModal').hidden)loadRateHistory(data);
});

(async function boot(){
 initSpeech();
 $('rateDisplay').textContent='Loading rate…';
 const now=new Date(),month=now.getMonth()+1,year=now.getFullYear();
 try{
  const [d,milkData]=await Promise.all([
   apiWithRetry({action:'init'},2),
   apiWithRetry({action:'month',month:String(month),year:String(year)},2)
  ]);
  appRate=Number(d.rate)||0;
  $('rateDisplay').textContent='₹'+appRate.toFixed(2)+' / litre';
  setupFilters(d);
  window.__afvPrefetchedMonth={month,year,data:milkData};
  await loadMonth();
 }catch(e){
  $('rateDisplay').textContent='Rate unavailable';
  showStatus('Connection error: '+e.message,true);
  setupFilters({years:[String(year)],currentYear:year,currentMonth:month});
 }
})();

if ('serviceWorker' in navigator && location.protocol.startsWith('http')) {
 window.addEventListener('load', async () => {
  try {
   const reg = await navigator.serviceWorker.register('./sw.js', { scope: './', updateViaCache: 'none' });
   await reg.update();
   navigator.serviceWorker.addEventListener('controllerchange', () => {
    if (window.__afvTouched) { try{showAFVToast('Update downloaded — it will apply the next time you open the app.')}catch(_){} return; }
    if (!sessionStorage.getItem('afv-sw-reloaded-v34')) {
     sessionStorage.setItem('afv-sw-reloaded-v34','1');
     location.reload();
    }
   });
  } catch (e) { console.warn('AFV update check unavailable', e); }
 });
}


// CUSTOM OTHER EXPENSES: user-created heads and subheads, with voice-first capture.
let otherRecognition=null, otherHeads=[];
function otherStatus(msg,error=false){$('otherStatus').textContent=msg;$('otherStatus').classList.toggle('error',error)}
function headStatus(msg,error=false){$('headStatus').textContent=msg;$('headStatus').classList.toggle('error',error)}
function populateHeadSelects(){
  const opts=otherHeads.map(h=>`<option value="${escapeHtml(h.name)}">${escapeHtml(h.name)}</option>`).join('');
  $('otherHead').innerHTML=opts||'<option value="">Add an expense head first</option>';
  $('otherSubhead').innerHTML='';
  updateSubheadOptions();
}
function updateSubheadOptions(){
  const h=otherHeads.find(x=>x.name===$('otherHead').value);
  const subs=(h&&h.subheads)||[];
  $('otherSubhead').innerHTML=subs.length?subs.map(s=>`<option value="${escapeHtml(typeof s==='string'?s:s.name)}">${escapeHtml(typeof s==='string'?s:s.name)}</option>`).join(''):'<option value="">No subhead yet – add one below</option>';afvShowLevel($('otherSubhead'),subs.length>0);updateSubsubheadOptions();
}
async function loadOtherHeads(freshData=null){
  try{const d=freshData||await api({action:'otherSetup'});otherHeads=d.heads||[];populateHeadSelects();fillExpenseFilterOptions()}
  catch(e){headStatus(e.message,true)}
}
$('otherHead').addEventListener('change',updateSubheadOptions);$('otherSubhead').addEventListener('change',updateSubsubheadOptions);
function updateSubsubheadOptions(){const h=otherHeads.find(x=>x.name===$('otherHead').value);const s=(h?.subheads||[]).find(x=>(typeof x==='string'?x:x.name)===$('otherSubhead').value);const arr=(s&&s.subsubheads)||[];const el=$('otherSubsubhead');if(el)el.innerHTML=arr.length?arr.map(v=>`<option value="${escapeHtml(v)}">${escapeHtml(v)}</option>`).join(''):'<option value="">No sub-subcategory</option>';afvShowLevel(el,arr.length>0);otherFillDeep();}
function otherFillDeep(keep){const host=$('otherDeepHost');if(!host)return;const ss=$('otherSubsubhead')?.value||'';afvDeepRender(host,ss?afvDeepNodes(otherHeads,$('otherHead').value,$('otherSubhead').value,ss):[],keep);otherDeepTarget()}
function otherDeepTarget(){const el=$('otherDeepTarget');if(!el)return;const ss=$('otherSubsubhead')?.value;const parts=[$('otherHead').value,$('otherSubhead').value,ss].concat(afvDeepPath($('otherDeepHost'))).filter(Boolean);el.textContent=ss?'NEW LEVEL UNDER: '+parts.join(AFV_DEEP_SEP):'NEW LEVEL — FIRST CHOOSE A SUB-SUBCATEGORY ABOVE';}
$('otherSubsubhead')?.addEventListener('change',()=>otherFillDeep());$('otherDeepHost')?.addEventListener('afvdeep',otherDeepTarget);
$('addOtherDeepBtn')?.addEventListener('click',async()=>{
 const head=$('otherHead').value,subhead=$('otherSubhead').value,subsubhead=$('otherSubsubhead').value,path=afvDeepPath($('otherDeepHost')),name=$('newOtherDeepName').value.trim();
 if(!head||!subhead||!subsubhead||!name){headStatus('Choose a main category, subcategory and sub-subcategory above, then type the new level.',true);return}
 try{await api({action:'addOtherDeep',head,subhead,subsubhead,path:path.join(AFV_DEEP_SEP),name});$('newOtherDeepName').value='';await loadOtherHeads();$('otherHead').value=head;updateSubheadOptions();$('otherSubhead').value=subhead;updateSubsubheadOptions();$('otherSubsubhead').value=subsubhead;otherFillDeep(path);headStatus('Added “'+name+'”. Pick it in the new dropdown to add another level under it.')}catch(e){headStatus(e.message,true)}
});

$('addHeadBtn').addEventListener('click',async()=>{
  const name=$('newHeadName').value.trim();if(!name){headStatus('Enter a new expense head.',true);return}
  try{await api({action:'addOtherHead',name});$('newHeadName').value='';await loadOtherHeads();$('otherHead').value=name;updateSubheadOptions();headStatus('Expense head created: '+name)}
  catch(e){headStatus(e.message,true)}
});
$('addSubheadBtn').addEventListener('click',async()=>{
  const head=$('otherHead').value,name=$('newSubheadName').value.trim();if(!head||!name){headStatus('Select a head and enter a subhead.',true);return}
  try{await api({action:'addOtherSubhead',head,name});$('newSubheadName').value='';await loadOtherHeads();$('otherHead').value=head;updateSubheadOptions();$('otherSubhead').value=name;headStatus('Subhead created under '+head)}
  catch(e){headStatus(e.message,true)}
});
$('addSubsubheadBtn').addEventListener('click',async()=>{const head=$('otherHead').value,subhead=$('otherSubhead').value,name=$('newSubsubheadName').value.trim();if(!head||!subhead||!name){headStatus('Select a main category and subcategory, then enter a sub-subcategory.',true);return}try{await api({action:'addOtherSubsubhead',head,subhead,name});$('newSubsubheadName').value='';await loadOtherHeads();$('otherHead').value=head;updateSubheadOptions();$('otherSubhead').value=subhead;updateSubsubheadOptions();$('otherSubsubhead').value=name;headStatus('Sub-subcategory added.')}catch(e){headStatus(e.message,true)}});
function initOtherSpeech(){
  const SR=window.SpeechRecognition||window.webkitSpeechRecognition;
  if(!SR){$('otherMicStatus').textContent='VOICE NOT SUPPORTED';$('otherParseMessage').textContent='Use Chrome on Android for voice recognition.';return}
  otherRecognition=new SR();otherRecognition.continuous=false;otherRecognition.interimResults=false;
  otherRecognition.onstart=()=>{$('otherMicBtn').classList.add('recording');$('otherMicStatus').textContent='LISTENING…';otherStatus('')};
  otherRecognition.onerror=e=>{$('otherMicBtn').classList.remove('recording');$('otherMicStatus').textContent='TAP TO SPEAK';otherStatus(e.error==='not-allowed'?'Allow microphone permission in your browser.':'Could not recognise speech. Try again.',true)};
  otherRecognition.onend=()=>{$('otherMicBtn').classList.remove('recording');$('otherMicStatus').textContent='TAP TO SPEAK'};
  otherRecognition.onresult=e=>{const spoken=e.results[0][0].transcript;$('otherTranscript').textContent='“'+spoken+'”';parseOtherSpeech(spoken)};
}
function parseOtherSpeech(spoken){
  const lower=spoken.toLowerCase();
  const amountMatch=lower.match(/(?:₹|rs\.?|rupees?|ரூபாய்)\s*(\d+(?:[.,]\d{1,2})?)|(?:(\d+(?:[.,]\d{1,2})?)\s*(?:rupees?|rs\.?|ரூபாய்))/i) || (()=>{const all=[...lower.matchAll(/\d+(?:[.,]\d{1,2})?/g)];return all.length?{0:all[all.length-1][0],1:all[all.length-1][0]}:null})();
  const spokenAmount=amountMatch?(amountMatch[1]||amountMatch[2]||amountMatch[0]):'';
  if(amountMatch){$('otherAmount').value=Number(spokenAmount.replace(',','.'))}
  const normal=s=>String(s||'').toLowerCase().replace(/[^a-z0-9அ-ஹா-ூெ-ைொ-்]/gi,'').trim();
  let foundHead=null,foundSub=null,foundSubsub=null;
  for(const h of otherHeads){if(normal(lower).includes(normal(h.name))){foundHead=h;break}}
  if(foundHead){$('otherHead').value=foundHead.name;updateSubheadOptions();for(const sub of foundHead.subheads||[]){const subName=typeof sub==='string'?sub:sub.name;if(normal(lower).includes(normal(subName))){foundSub=subName;break}}}
  if(foundSub)$('otherSubhead').value=foundSub;updateSubsubheadOptions();if(foundHead){const ss=(foundHead.subheads||[]).find(x=>(typeof x==='string'?x:x.name)===foundSub);for(const v of (ss?.subsubheads||[])){if(normal(lower).includes(normal(v))){foundSubsub=v;break}}}if(foundSubsub){$('otherSubsubhead').value=foundSubsub;otherFillDeep();let lvl=afvDeepNodes(otherHeads,foundHead.name,foundSub,foundSubsub),pth=[];while(lvl&&lvl.length){const m=lvl.find(nd=>normal(lower).includes(normal(nd.name)));if(!m)break;pth.push(m.name);lvl=m.children}if(pth.length)otherFillDeep(pth)}
  let desc=spoken;
  if(amountMatch)desc=desc.replace(amountMatch[0],' ');
  if(foundHead)desc=desc.replace(new RegExp(foundHead.name.replace(/[.*+?^${}()|[\]\\]/g,'\\$&'),'i'),' ');
  if(foundSubsub)desc=desc.replace(new RegExp(foundSubsub.replace(/[.*+?^${}()|[\]\\]/g,'\\$&'),'i'),' ');
  if(foundSub)desc=desc.replace(new RegExp(foundSub.replace(/[.*+?^${}()|[\]\\]/g,'\\$&'),'i'),' ');
  desc=desc.replace(/\b(rupees?|rs\.?|ரூபாய்|under|head|expense|for|இல்|க்கு)\b/gi,' ').replace(/[,:-]/g,' ').replace(/\s+/g,' ').trim();
  $('otherDescription').value=desc;
  $('otherParseMessage').textContent=amountMatch?'Amount detected. Check head, subhead and description; correct anything needed before saving.':'Could not detect an amount. Enter it below after checking the transcript.';
  $('saveOtherBtn').disabled=!(Number($('otherAmount').value)>0);
}
$('otherMicBtn').addEventListener('click',()=>{if(!otherRecognition)initOtherSpeech();if(!otherRecognition)return;otherRecognition.lang=$('otherVoiceLanguage').value;try{otherRecognition.start()}catch(e){otherStatus('Microphone is already active. Wait and try again.',true)}});
$('otherAmount').addEventListener('input',()=>$('saveOtherBtn').disabled=!(Number($('otherAmount').value)>0));
$('saveOtherBtn').addEventListener('click',async()=>{
  const date=$('otherDate').value,head=$('otherHead').value,subhead=$('otherSubhead').value,subsubhead=$('otherSubsubhead').value,subsubsubhead=afvDeepValue($('otherDeepHost')),description=$('otherDescription').value.trim(),amount=Number($('otherAmount').value);
  if(!date||!head||!(amount>0)){otherStatus('Check date, expense head and amount.',true);return}
  $('saveOtherBtn').disabled=true;otherStatus('Saving expense…');
  try{const r=await api({action:'saveOtherExpense',date,head,subhead,subsubhead,subsubsubhead,description,amount:String(amount),paymentMode:$('otherPaymentMode')?.value||'',...afvSplitParams('otherPaymentMode')});otherStatus('Saved '+r.head+(r.subhead?' · '+r.subhead:'')+(r.subsubhead?' · '+r.subsubhead:'')+(r.subsubsubhead?' · '+r.subsubsubhead:'')+' · ₹'+r.amount.toFixed(2));$('otherDescription').value='';$('otherAmount').value='';if($('otherPaymentMode')){afvSplitReset('otherPaymentMode');$('otherPaymentMode').value='';$('otherPaymentMode').dispatchEvent(new Event('change',{bubbles:true}))}$('otherTranscript').textContent='Your spoken expense will appear here…';$('otherMonth').value=String(Number(date.slice(5,7)));$('otherYear').value=date.slice(0,4);if(!$('otherYear').querySelector(`option[value="${date.slice(0,4)}"]`))$('otherYear').insertAdjacentHTML('beforeend',`<option value="${date.slice(0,4)}">${date.slice(0,4)}</option>`);loadOtherExpenses()}
  catch(e){otherStatus(e.message,true)}finally{$('saveOtherBtn').disabled=!(Number($('otherAmount').value)>0)}
});
let otherAllEntries=[];
function renderOtherExpenseRows(){
 const head=$('otherFilterHead')?.value||'',sub=$('otherFilterSubhead')?.value||'',subsub=$('otherFilterSubsubhead')?.value||'';
 const rows=otherAllEntries.filter(x=>(!head||x.head===head)&&(!sub||x.subhead===sub)&&(!subsub||x.subsubhead===subsub));
 const total=rows.reduce((s,x)=>s+Number(x.amount||0),0);
 $('otherTotal').textContent='₹'+total.toFixed(2);$('otherCount').textContent=String(rows.length);
 $('otherRecords').innerHTML=rows.length?rows.map(x=>`<tr><td>${formatDate(x.date)}</td><td><strong>${escapeHtml(x.head)}</strong><br><small>${escapeHtml(x.subhead||'')}${x.subsubhead?' · '+escapeHtml(x.subsubhead):''}${x.subsubsubhead?' · '+escapeHtml(x.subsubsubhead):''}${x.description?' · '+escapeHtml(x.description):''}</small>${afvModeChip(x)}</td><td>₹${Number(x.amount).toFixed(2)}</td><td><span class="row-actions"><button class="row-edit" aria-label="Edit other expense" title="Edit entry" data-edit-type="other" data-row-index="${x.rowIndex}"><svg viewBox="0 0 24 24" aria-hidden="true"><path d="M12 20h9"/><path d="M16.5 3.5a2.12 2.12 0 0 1 3 3L8 18l-4 1 1-4Z"/></svg></button><button class="row-delete" aria-label="Delete other expense" title="Delete entry" data-delete-type="other" data-row-index="${x.rowIndex}"><svg viewBox="0 0 24 24" aria-hidden="true"><path d="M4 7h16M9 7V4h6v3m3 0-.8 13H6.8L6 7m3 3v7m6-7v7"/></svg></button></span></td></tr>`).join(''):'<tr><td colspan="4" class="empty">No expenses match these filters.</td></tr>';
}
function fillExpenseFilterOptions(){
 const head=$('otherFilterHead'), report=$('reportMainCategory');
 const options='<option value="">All main categories</option>'+otherHeads.map(h=>`<option value="${escapeHtml(h.name)}">${escapeHtml(h.name)}</option>`).join('');
 if(head)head.innerHTML=options;
 if(report)report.innerHTML=options;
 updateExpenseFilterOptions();
}
function updateExpenseFilterOptions(){
 const h=$('otherFilterHead')?.value||'', r=$('reportMainCategory')?.value||'';
 const make=(headId,subId,ssId)=>{
  const head=otherHeads.find(x=>x.name===$(headId).value);
  const subs=(head?.subheads||[]).map(x=>typeof x==='string'?{name:x,subsubheads:[]}:x);
  $(subId).innerHTML='<option value="">All subcategories</option>'+subs.map(x=>`<option value="${escapeHtml(x.name)}">${escapeHtml(x.name)}</option>`).join('');
  const sub=subs.find(x=>x.name===$(subId).value);
  $(ssId).innerHTML='<option value="">All sub-subcategories</option>'+((sub?.subsubheads)||[]).map(x=>`<option value="${escapeHtml(x)}">${escapeHtml(x)}</option>`).join('');
 };
 if($('otherFilterHead'))make('otherFilterHead','otherFilterSubhead','otherFilterSubsubhead');
 if($('reportMainCategory'))make('reportMainCategory','reportSubcategory','reportSubsubcategory');
}
async function loadOtherExpenses(freshData=null){
 const month=Number($('otherMonth').value),year=Number($('otherYear').value);if(!month||!year)return;
 $('otherRecords').innerHTML='<tr><td colspan="4" class="empty">Loading…</td></tr>';
 try{const d=freshData||await api({action:'otherExpenses',month:String(month),year:String(year)});otherAllEntries=d.entries||[];renderOtherExpenseRows();}
 catch(e){$('otherRecords').innerHTML=`<tr><td colspan="4" class="empty">${escapeHtml(e.message)}</td></tr>`;}
}
$('otherFilterHead')?.addEventListener('change',()=>{updateExpenseFilterOptions();renderOtherExpenseRows()});
$('otherFilterSubhead')?.addEventListener('change',()=>{updateExpenseFilterOptions();renderOtherExpenseRows()});
$('otherFilterSubsubhead')?.addEventListener('change',renderOtherExpenseRows);
$('otherMonth').addEventListener('change',()=>loadOtherExpenses());$('otherYear').addEventListener('change',()=>loadOtherExpenses());
let pendingDelete=null;
function closeDeleteModal(){ $('deleteModal').hidden=true; pendingDelete=null; $('deleteError').textContent=''; $('confirmDeleteBtn').disabled=false; }
document.addEventListener('click',e=>{
 const b=e.target.closest('[data-delete-type]'); if(!b)return;
 pendingDelete={type:b.dataset.deleteType,rowIndex:Number(b.dataset.rowIndex),month:Number(b.dataset.deleteMonth||$('monthSelect').value),year:Number(b.dataset.deleteType==='milk'?$('yearSelect').value:b.dataset.deleteType==='grocery'?$('groceryYear').value:$('otherYear').value)};
 if(!pendingDelete.rowIndex||!pendingDelete.year||!pendingDelete.month)return;
 $('deleteDescription').textContent='This permanently removes only this selected transaction. Categories, rate history and setup data will not be changed.';
 $('deleteModal').hidden=false;
});
$('cancelDeleteBtn').addEventListener('click',closeDeleteModal);
$('deleteModal').addEventListener('click',e=>{if(e.target===$('deleteModal'))closeDeleteModal()});
$('confirmDeleteBtn').addEventListener('click',async()=>{
 if(!pendingDelete)return;
 const p={...pendingDelete}; const action=p.type==='milk'?'deleteMilk':p.type==='grocery'?'deleteExpense':'deleteOtherExpense';
 $('confirmDeleteBtn').disabled=true; $('deleteError').textContent='Deleting transaction…';
 try{
   const delParams={action,year:String(p.year),month:String(p.month),rowIndex:String(p.rowIndex)};
   let r;
   try{r=await api(delParams)}catch(err){
    const hp=String(err&&err.message||'').match(/^HAS_PAYMENTS\|(\d+)\|([\d.]+)/);if(!hp)throw err;
    closeDeleteModal();
    const yes=await AFVDialog.confirm('Delete credit purchase and its payments?','This credit purchase has '+hp[1]+' payment record'+(hp[1]==='1'?'':'s')+' totalling ₹'+hp[2]+'. Deleting it will also permanently remove those payment records and its due, so nothing is left orphaned.','DELETE ALL',{danger:true});
    if(!yes)return;
    r=await api({...delParams,confirmCascade:'1'});
   }
   if(!r||!r.ok)throw new Error(r?.error||'Could not delete transaction.');
  closeDeleteModal();
  if(p.type==='milk')await loadMonth();else if(p.type==='grocery')await loadGrocery();else await loadOtherExpenses();
 }catch(err){$('deleteError').textContent=err.message;$('confirmDeleteBtn').disabled=false;}
});
function showAFVToast(message,error=false){
 let toast=document.getElementById('afvToast');
 if(!toast){toast=document.createElement('div');toast.id='afvToast';toast.className='afv-toast';toast.setAttribute('role','status');document.body.appendChild(toast);}
 toast.textContent=message;toast.classList.toggle('is-error',error);toast.classList.add('is-visible');
 clearTimeout(window.__afvToastTimer);window.__afvToastTimer=setTimeout(()=>toast.classList.remove('is-visible'),2800);
}
function openMilkEditForm(x,year,month,row){
 let modal=document.getElementById('milkEditModal');
 if(!modal){
  modal=document.createElement('div');modal.id='milkEditModal';modal.className='afv-edit-overlay';
  modal.innerHTML='<div class="afv-edit-card" role="dialog" aria-modal="true" aria-labelledby="milkEditTitle"><button type="button" class="afv-edit-close" aria-label="Close">×</button><p class="eyebrow">UPDATE TRANSACTION</p><h2 id="milkEditTitle">Edit milk entry</h2><div class="afv-edit-fields"><label>Date<input id="milkEditDate" type="date" required></label><label>Quantity (litres)<input id="milkEditQuantity" type="number" min="0.01" max="100" step="0.01" required></label></div><p class="afv-edit-note">The amount will be recalculated using the milk rate effective on the selected date, including historical rates.</p><div class="afv-edit-actions"><button type="button" class="afv-edit-cancel">CANCEL</button><button type="button" class="afv-edit-save">SAVE CHANGES</button></div><p class="afv-edit-status" role="status"></p></div>';
  document.body.appendChild(modal);
  modal.querySelector('.afv-edit-close').onclick=()=>modal.remove();
  modal.querySelector('.afv-edit-cancel').onclick=()=>modal.remove();
 }
 modal.dataset.year=year;modal.dataset.month=month;modal.dataset.row=row;
 modal.querySelector('#milkEditDate').value=x.date;
 modal.querySelector('#milkEditQuantity').value=Number(x.quantity).toFixed(2);
 modal.querySelector('.afv-edit-status').textContent='';
 modal.hidden=false;
 modal.querySelector('.afv-edit-save').onclick=async()=>{
  const date=modal.querySelector('#milkEditDate').value,quantity=modal.querySelector('#milkEditQuantity').value;
  const status=modal.querySelector('.afv-edit-status'),save=modal.querySelector('.afv-edit-save');
  if(!date||!(Number(quantity)>0)||Number(quantity)>100){status.textContent='Enter a valid date and quantity.';return}
  save.disabled=true;status.textContent='Saving…';
  try{
   const d=await api({action:'updateMilk',year:String(year),month:String(month),rowIndex:String(row),date:date,quantity:String(quantity)});
   if(!d||!d.ok)throw new Error(d?.error||'Could not update this entry.');
   modal.remove();showAFVToast(d.message||'Milk entry updated.');
   const parts=date.split('-');$('monthSelect').value=String(Number(parts[1]));$('yearSelect').value=parts[0];
   if(!$('yearSelect').querySelector('option[value="'+parts[0]+'"]'))$('yearSelect').insertAdjacentHTML('beforeend','<option value="'+parts[0]+'">'+parts[0]+'</option>');
   await loadMonth();
  }catch(e){status.textContent='Update failed: '+e.message}
  finally{if(save.isConnected)save.disabled=false}
 };
}
async function editAFVRecord(b){
 const t=b.dataset.editType,month=Number(b.dataset.editMonth||(t==='other'?$('otherMonth').value:t==='grocery'?$('groceryMonth').value:$('monthSelect').value)),year=Number(b.dataset.editYear||(t==='other'?$('otherYear').value:t==='grocery'?$('groceryYear').value:$('yearSelect').value)),row=Number(b.dataset.rowIndex);
 const list=t==='milk'?window.__afvMilkEntries:t==='grocery'?window.__afvGroceryEntries:otherAllEntries,x=(list||[]).find(v=>Number(v.rowIndex)===row);
 if(!x){AFVDialog.alert('Record not found','Refresh the data and try again.',{kind:'error'});return}
 if(t==='milk'){openMilkEditForm(x,year,month,row);return}
 const prior=document.getElementById('afvEditOverlay');if(prior)prior.remove();
 const overlay=document.createElement('div');overlay.id='afvEditOverlay';overlay.className='afv-edit-overlay';
 const options=(arr,value)=>'<option value="">Select</option>'+arr.map(v=>'<option value="'+escapeHtml(v)+'" '+(v===value?'selected':'')+'>'+escapeHtml(v)+'</option>').join('');
 const heads=otherHeads.map(v=>v.name),cats=groceryHeads.map(v=>v.name);if(t==='grocery'&&x.category&&cats.indexOf(x.category)<0)cats.push(x.category);
 overlay.innerHTML='<form class="afv-edit-card" id="afvEditForm"><div class="afv-edit-head"><div><span>EDIT RECORD</span><h3>'+(t==='other'?'Expense category details':'Grocery details')+'</h3></div><button type="button" class="afv-edit-close" aria-label="Close">×</button></div><div class="afv-edit-grid"><label>DATE<input name="date" type="date" required value="'+escapeHtml(x.date)+'"></label>'+(t==='other'?'<label>HEAD<select name="head" required>'+options(heads,x.head)+'</select></label><label>SUB-HEAD<select name="subhead"></select></label><label>SUB-SUB-HEAD<select name="subsubhead"></select></label><div class="afv-deep-host afv-edit-deep"></div><label class="wide">DESCRIPTION<input name="description" maxlength="160" value="'+escapeHtml(x.description||'')+'"></label>':'<label>GROCERY HEAD<select name="category" required>'+options(cats,x.category)+'</select></label><label>SUB-HEAD<select name="subcategory"></select></label><label>SUB-SUB-HEAD<select name="subsubcategory"></select></label><div class="afv-deep-host afv-edit-deep"></div><label class="wide">ITEM / DESCRIPTION (OPTIONAL)<input name="item" maxlength="100" value="'+escapeHtml(x.item||'')+'"></label><label class="wide">NOTES<input name="notes" maxlength="200" value="'+escapeHtml(x.notes||'')+'"></label>')+'<label>AMOUNT (₹)<input name="amount" type="number" min="0.01" step="0.01" required value="'+Number(x.amount).toFixed(2)+'"></label>'+(function(){const m=String(x.paymentMode||'').toUpperCase(),lock=m==='CREDIT'&&Number(x.duePaid)>0;return '<label class="wide">PAYMENT MODE (OPTIONAL)<select name="paymentMode"'+(lock?' disabled':'')+'><option value=""'+(m?'':' selected')+'>Not specified</option><option value="CASH"'+(m==='CASH'?' selected':'')+'>Cash — no due</option><option value="UPI"'+(m==='UPI'?' selected':'')+'>UPI — no due</option><option value="CREDIT"'+(m==='CREDIT'?' selected':'')+'>Credit — pending due</option></select>'+(lock?'<small>Payments already recorded — this stays Credit.</small>':'')+'</label>'+(lock?'':(function(){const sp=x.paymentSplit||{},c=Number(sp.cash)||0,u=Number(sp.upi)||0;return '<label>SPLIT · CASH ₹ (OPTIONAL)<input name="splitCash" type="number" min="0" step="0.01" placeholder="e.g. 700" value="'+(c?c.toFixed(2):'')+'"></label><label>SPLIT · UPI ₹ (OPTIONAL)<input name="splitUpi" type="number" min="0" step="0.01" placeholder="e.g. 300" value="'+(u?u.toFixed(2):'')+'"></label><small class="wide">Fill Cash and/or UPI to split the payment; leave both empty to use the mode above.</small>'})())})()+'</div><p class="afv-edit-error" id="afvEditError"></p><div class="afv-edit-actions"><button type="button" class="outline-btn afv-edit-cancel">CANCEL</button><button type="submit" class="primary-btn">SAVE CHANGES</button></div></form>';
 document.body.appendChild(overlay);
 const form=overlay.querySelector('form'),close=()=>overlay.remove();
 overlay.querySelector('.afv-edit-close').addEventListener('click',close);overlay.querySelector('.afv-edit-cancel').addEventListener('click',close);overlay.addEventListener('click',e=>{if(e.target===overlay)close()});
 if(t==='grocery'){
  const gh=form.elements.category,gs=form.elements.subcategory,gss=form.elements.subsubcategory,deepHost=form.querySelector('.afv-edit-deep');
  const optN=(arr,value)=>'<option value="">None</option>'+arr.map(v=>'<option value="'+escapeHtml(v)+'" '+(v===value?'selected':'')+'>'+escapeHtml(v)+'</option>').join('');
  const fillS=()=>{const h=groceryHeads.find(v=>v.name===gh.value);let arr=h?h.subheads.map(v=>v.name):[];if(gh.value===x.category&&x.subcategory&&arr.indexOf(x.subcategory)<0)arr=arr.concat([x.subcategory]);gs.innerHTML=optN(arr,gh.value===x.category?x.subcategory:'');if(gs.closest('label'))gs.closest('label').classList.toggle('afv-hide',!arr.length);fillSS()};
  const fillSS=()=>{const h=groceryHeads.find(v=>v.name===gh.value),z=h&&h.subheads.find(v=>v.name===gs.value);let arr=z?z.subsubheads:[];if(gh.value===x.category&&gs.value===x.subcategory&&x.subsubcategory&&arr.indexOf(x.subsubcategory)<0)arr=arr.concat([x.subsubcategory]);gss.innerHTML=optN(arr,(gh.value===x.category&&gs.value===x.subcategory)?x.subsubcategory:'');if(gss.closest('label'))gss.closest('label').classList.toggle('afv-hide',!arr.length);fillDeepG()};
  const fillDeepG=()=>{const same=gh.value===x.category&&gs.value===x.subcategory&&gss.value===x.subsubcategory,cur=same?afvPathSplit(x.subsubsubcategory):[];let nodes=gss.value?afvDeepNodes(groceryHeads,gh.value,gs.value,gss.value):[];if(cur.length)nodes=afvDeepEnsure(nodes,cur);afvDeepRender(deepHost,nodes,cur,'edit')};
  gh.addEventListener('change',fillS);gs.addEventListener('change',fillSS);gss.addEventListener('change',fillDeepG);fillS();
 }
 if(t==='other'){
  const head=form.elements.head,sub=form.elements.subhead,ss=form.elements.subsubhead,deepHostO=form.querySelector('.afv-edit-deep');
  const fillSub=()=>{const h=otherHeads.find(v=>v.name===head.value),arr=h?h.subheads.map(v=>v.name):[];sub.innerHTML=options(arr,x.subhead);fillSS()};
  const fillSS=()=>{const h=otherHeads.find(v=>v.name===head.value),z=h&&h.subheads.find(v=>v.name===sub.value),arr=z?z.subsubheads:[];ss.innerHTML=options(arr,x.subsubhead);fillDeepO()};
  const fillDeepO=()=>{const same=head.value===x.head&&sub.value===x.subhead&&ss.value===x.subsubhead,cur=same?afvPathSplit(x.subsubsubhead):[];let nodes=ss.value?afvDeepNodes(otherHeads,head.value,sub.value,ss.value):[];if(cur.length)nodes=afvDeepEnsure(nodes,cur);afvDeepRender(deepHostO,nodes,cur,'edit')};
  head.addEventListener('change',()=>{fillSub();});sub.addEventListener('change',fillSS);ss.addEventListener('change',fillDeepO);fillSub();
 }
 form.addEventListener('submit',async e=>{
  e.preventDefault();const fd=new FormData(form),p={action:t==='grocery'?'updateExpense':'updateOtherExpense',year:String(year),month:String(month),rowIndex:String(row),date:fd.get('date'),amount:fd.get('amount')};if(fd.has('paymentMode'))p.paymentMode=fd.get('paymentMode');if(fd.has('splitCash')){p.splitCash=fd.get('splitCash')||'0';p.splitUpi=fd.get('splitUpi')||'0';}
  if(t==='grocery'){p.category=fd.get('category');p.subcategory=fd.get('subcategory')||'';p.subsubcategory=fd.get('subsubcategory')||'';p.subsubsubcategory=afvDeepValue(deepHost);p.item=fd.get('item')||'';p.notes=fd.get('notes');}
  else{p.head=fd.get('head');p.subhead=fd.get('subhead');p.subsubhead=fd.get('subsubhead');p.subsubsubhead=afvDeepValue(form.querySelector('.afv-edit-deep'));p.description=fd.get('description');}
  const save=form.querySelector('[type=submit]'),err=form.querySelector('#afvEditError');save.disabled=true;save.textContent='SAVING…';err.textContent='';
  try{const z=await api(p);close();if(t==='grocery')await loadGrocery();else await loadOtherExpenses();}
  catch(ex){err.textContent=ex.message;save.disabled=false;save.textContent='SAVE CHANGES';}
 });
}
document.addEventListener('click',e=>{const b=e.target.closest('[data-edit-type]');if(b)editAFVRecord(b)});
$('otherDate').value=localISO();initOtherSpeech();

// Voice entry for grocery purchases: transcript is parsed, then user verifies fields.
let groceryRecognition=null;
function initGrocerySpeech(){
 const SR=window.SpeechRecognition||window.webkitSpeechRecognition;
 if(!SR){$('groceryMicStatus').textContent='VOICE NOT SUPPORTED';return}
 groceryRecognition=new SR();groceryRecognition.continuous=false;groceryRecognition.interimResults=false;
 groceryRecognition.onstart=()=>{$('groceryMicBtn').classList.add('recording');$('groceryMicStatus').textContent='LISTENING…'};
 groceryRecognition.onend=()=>{$('groceryMicBtn').classList.remove('recording');$('groceryMicStatus').textContent='TAP TO SPEAK'};
 groceryRecognition.onerror=()=>{$('groceryMicStatus').textContent='TAP TO SPEAK';setExpenseStatus('Could not recognise purchase. Try again.',true)};
 groceryRecognition.onresult=e=>{
  const t=e.results[0][0].transcript;$('groceryTranscript').textContent='“'+t+'”';
  const m=t.match(/(?:₹|rs\.?|rupees?|ரூபாய்)\s*(\d+(?:[.,]\d{1,2})?)|(?:(\d+(?:[.,]\d{1,2})?)\s*(?:rupees?|rs\.?|ரூபாய்))/i) || (()=>{const all=[...t.matchAll(/\d+(?:[.,]\d{1,2})?/g)];return all.length?{0:all[all.length-1][0],1:all[all.length-1][0]}:null})();
  const val=m?(m[1]||m[2]||m[0]):'';
  if(m)$('expenseAmount').value=Number(val.replace(',','.'));
  let item=t;if(m)item=item.replace(m[0],' ');
  item=item.replace(/\b(rupees?|rs\.?|ரூபாய்|today|இன்று)\b/gi,' ').replace(/[,:-]/g,' ').replace(/\s+/g,' ').trim();
  $('expenseItem').value=item;
  const l=t.toLowerCase();
  if(/tomato|onion|potato|vegetable|காய்கறி|தக்காளி|வெங்காயம்/.test(l))afvSetGroceryHead('Vegetables');
  else if(/apple|banana|fruit|மா|பழம்|வாழைப்பழம்/.test(l))afvSetGroceryHead('Fruits');
  else if(/soap|clean|household|சோப்பு/.test(l))afvSetGroceryHead('Household');
  else afvSetGroceryHead('Groceries');
  setExpenseStatus(m?'Check the item, category and amount, then save.':'Amount not detected. Enter it manually after checking.');
 };
}
$('groceryMicBtn').addEventListener('click',()=>{if(!groceryRecognition)initGrocerySpeech();if(!groceryRecognition)return;groceryRecognition.lang=$('voiceLanguage').value;try{groceryRecognition.start()}catch(e){setExpenseStatus('Microphone is already active. Wait and retry.',true)}});
initGrocerySpeech();


// PDF report centre
$('reportMainCategory')?.addEventListener('change',updateExpenseFilterOptions);$('reportSubcategory')?.addEventListener('change',updateExpenseFilterOptions);
function syncReportTypeControls(){const annual=$('reportType').value==='annual',filtered=$('reportType').value==='filtered';$('reportFilterField').hidden=!filtered;$('reportTreeFilters').hidden=!filtered;const monthWrap=$('reportMonth').closest('.afv-control-wrap')||$('reportMonth');const monthField=monthWrap.closest('.form-field')||monthWrap.parentElement;if(monthField)monthField.hidden=annual;$('reportMonth').disabled=annual;}
$('reportType').addEventListener('change',syncReportTypeControls);syncReportTypeControls();
/* v82 — PDF generation with AFV loading / success / error dialogs and duplicate-download protection */
const AFV_MONTHS=['January','February','March','April','May','June','July','August','September','October','November','December'];
let afvPdfBusy=false,afvPdfLastEnd=0;
function afvPdfUsed(){try{return new Set(JSON.parse(localStorage.getItem('afvPdfNames')||'[]'))}catch(_){return new Set()}}
function afvPdfRemember(n){try{const l=[...afvPdfUsed(),n].slice(-200);localStorage.setItem('afvPdfNames',JSON.stringify(l))}catch(_){}}
function afvPeriodText(month,year,ignoreMonth){const m=ignoreMonth?'':month,mn=m?(AFV_MONTHS[Number(m)-1]||m):'';return year&&m?mn+' '+year:year?'Full year '+year:m?mn+' · every year':'All available data'}
function afvPdfFileName(raw,type,month,year){
 let n=String(raw||'').trim().replace(/[\\\/:*?"<>|\u0000-\u001f]+/g,'_').replace(/\.pdf$/i,'');
 if(!n)n='AFV_AI_'+type+'_'+(type==='annual'||!month?'':(AFV_MONTHS[Number(month)-1]||month)+'_')+(year||'ALL_YEARS');
 let full=n+'.pdf';
 if(afvPdfUsed().has(full)){const t=new Date(),p=x=>String(x).padStart(2,'0');full=n+'_'+t.getFullYear()+p(t.getMonth()+1)+p(t.getDate())+'-'+p(t.getHours())+p(t.getMinutes())+p(t.getSeconds())+'.pdf'}
 afvPdfRemember(full);return full;
}
function afvFileSize(b){return b<1048576?(b/1024).toFixed(1)+' KB':(b/1048576).toFixed(2)+' MB'}
function afvPdfErrorText(e){const m=String(e&&e.message||e||'');
 if(!navigator.onLine)return 'You appear to be offline. Connect to the internet and try again.';
 if(/valid PDF|base64|did not return/i.test(m))return 'The server did not send a valid PDF. Check that the latest Apps Script version is deployed, then retry.';
 if(/timeout|timed out|network|failed to fetch|load/i.test(m))return 'The connection to Google Sheets was interrupted. Check your internet connection and retry.';
 return 'Something went wrong while creating your report.'}
async function runPdfReport(){
 if(afvPdfBusy||Date.now()-afvPdfLastEnd<1200)return;
 const type=$('reportType').value,month=$('reportMonth').value,year=$('reportYear').value,filter=$('reportFilter').value.trim(),mainCategory=$('reportMainCategory')?.value||'',subcategory=$('reportSubcategory')?.value||'',subsubcategory=$('reportSubsubcategory')?.value||'';
 if(type==='filtered'&&!filter&&!mainCategory&&!subcategory&&!subsubcategory){$('reportStatus').textContent='Choose a category filter or enter a keyword.';$('reportStatus').classList.add('error');AFVDialog.alert('Choose a filter','Select a category or enter a keyword before generating a filtered report.',{kind:'error',eyebrow:'FILTER REQUIRED'});return}
 const btn=$('downloadReportBtn'),typeTxt=($('reportType').selectedOptions[0]?.textContent||type).trim(),periodTxt=afvPeriodText(month,year,type==='annual');
 afvPdfBusy=true;btn.disabled=true;btn.setAttribute('aria-busy','true');$('reportStatus').classList.remove('error');$('reportStatus').textContent='Generating your PDF from Google Sheets…';
 const dlg=AFVDialog.show({kind:'loading',icon:'doc',eyebrow:'AFV AI REPORT',title:'GENERATING YOUR REPORT',message:'Collecting your records and building the PDF. Please keep this screen open.',details:[['REPORT',typeTxt],['PERIOD',periodTxt]],progress:4,dismissable:false});
 let pct=4;const timer=setInterval(()=>{pct+=(88-pct)*.06;dlg.update({progress:pct})},250);
 let info=null,failure=null;
 try{
  const d=await api({action:'pdfReport',reportType:type,month,year,filter,mainCategory,subcategory,subsubcategory});
  if(!d||!d.base64)throw new Error(d?.error||'The Apps Script backend did not return PDF data.');
  const encoded=String(d.base64).replace(/^data:application\/pdf;base64,/i,'').replace(/\s/g,'');
  let binary;try{binary=atob(encoded)}catch(_){throw new Error('The PDF response was not valid base64.')}
  if(binary.length<100||binary.slice(0,5)!=='%PDF-')throw new Error('The server response is not a valid PDF. Check the deployed Apps Script version.');
  dlg.update({progress:94,message:'Preparing your download…'});
  const bytes=new Uint8Array(binary.length);for(let i=0;i<binary.length;i++)bytes[i]=binary.charCodeAt(i);
  const blob=new Blob([bytes],{type:'application/pdf'}),url=URL.createObjectURL(blob),fileName=afvPdfFileName(d.filename,type,month,year);
  const a=document.createElement('a');a.href=url;a.download=fileName;a.style.display='none';document.body.appendChild(a);a.click();a.remove();
  setTimeout(()=>URL.revokeObjectURL(url),120000);
  info={fileName,size:blob.size,records:Number(d.recordCount||0),total:Number(d.total||0),hasTotal:d.total!=null&&isFinite(Number(d.total))};
 }catch(e){failure=e}
 clearInterval(timer);
 if(failure){
  $('reportStatus').textContent='PDF generation failed: '+(failure.message||failure);$('reportStatus').classList.add('error');
  dlg.update({kind:'error',icon:'error',eyebrow:'REPORT FAILED',title:'COULD NOT CREATE REPORT',message:afvPdfErrorText(failure),details:[['DETAILS',String(failure.message||failure).slice(0,160)]],progress:null,cancelValue:false,dismissable:true,actions:[{label:'CLOSE',value:false,variant:'ghost'},{label:'RETRY',value:'retry',variant:'primary'}]});
  dlg.result.then(v=>{if(v==='retry')setTimeout(runPdfReport,0)});
 }else{
  $('reportStatus').textContent='PDF downloaded · '+info.records+' record(s) · Total ₹'+info.total.toFixed(2);
  dlg.update({progress:100});await new Promise(r=>setTimeout(r,350));
  const det=[['FILE',info.fileName],['SIZE',afvFileSize(info.size)],['RECORDS',String(info.records)]];if(info.hasTotal)det.push(['TOTAL','₹'+info.total.toFixed(2)]);
  dlg.update({kind:'success',icon:'success',eyebrow:'AFV AI REPORT',title:'REPORT READY',message:'Your PDF report is ready and the download has started.',details:det,progress:null,cancelValue:true,dismissable:true,actions:[{label:'CLOSE',value:true,variant:'primary'}]});
 }
 afvPdfBusy=false;afvPdfLastEnd=Date.now();btn.disabled=false;btn.removeAttribute('aria-busy');
}
$('downloadReportBtn').addEventListener('click',runPdfReport);


/* ADVANCED ANALYTICS V57 */
var afvAnalyticsRows=[],afvAnalyticsLoaded=false;
const afvAnalyticsMoney=n=>'₹'+(Number(n)||0).toLocaleString('en-IN',{minimumFractionDigits:2,maximumFractionDigits:2});
function afvAnalyticsPeriod(){const mode=$('analyticsMode').value,y=$('analyticsYear').value,m=$('analyticsMonth').value,P=n=>String(n).padStart(2,'0'),ALL={start:'0000-01-01',end:'9999-12-31',month:0,label:'ALL AVAILABLE YEARS'};
 if(mode==='range')return{start:$('analyticsStart').value,end:$('analyticsEnd').value,month:0,label:$('analyticsStart').value+' TO '+$('analyticsEnd').value};
 if(mode==='all')return ALL;
 const M=mode==='month'&&m?+m:0;
 if(y&&M)return{start:y+'-'+P(M)+'-01',end:y+'-'+P(M)+'-'+new Date(+y,M,0).getDate(),month:0,label:months[M-1]+' '+y};
 if(y)return{start:y+'-01-01',end:y+'-12-31',month:0,label:'FULL YEAR '+y};
 if(M)return{start:'0000-01-01',end:'9999-12-31',month:M,label:months[M-1]+' · EVERY YEAR'};
 return ALL}
var afvAnalyticsYearsLoaded=[],afvAnalyticsMonthsLoaded=[];
function afvAnalyticsNeed(){const mode=$('analyticsMode').value,y=$('analyticsYear').value,m=+$('analyticsMonth').value,all=availableYears.map(Number);let years;
 if(mode==='all'||((mode==='month'||mode==='year')&&!y))years=all;
 else if(mode==='range'){const a=+$('analyticsStart').value.slice(0,4),b=+$('analyticsEnd').value.slice(0,4);years=all.filter(v=>v>=a&&v<=b)}
 else years=[+y];
 return{years:years.slice().sort((a,b)=>a-b),ms:mode==='month'&&m?[m]:Array.from({length:12},(_,i)=>i+1)}}
function afvAnalyticsRefresh(){const n=afvAnalyticsNeed(),mode=$('analyticsMode').value,rangeOk=mode!=='range'||($('analyticsStart').value&&$('analyticsEnd').value&&$('analyticsStart').value<=$('analyticsEnd').value),covered=n.years.every(y=>afvAnalyticsYearsLoaded.includes(y))&&n.ms.every(x=>afvAnalyticsMonthsLoaded.includes(x));
 if(!covered&&rangeOk&&!$('runAnalyticsBtn').disabled)return runAFVAnalytics();
 afvAnalyticsUpdateCategories();renderAFVAnalytics()}
function afvAnalyticsDays(p,rows){const D=t=>new Date(t+'T00:00:00');
 if(p.start.startsWith('0000')){if(!rows.length)return 1;
  if(p.month){const ys=new Set(afvAnalyticsYearsLoaded.length?afvAnalyticsYearsLoaded:rows.map(r=>+r.date.slice(0,4)));let d=0;ys.forEach(y=>d+=new Date(y,p.month,0).getDate());return Math.max(1,d)}
  const mn=rows.reduce((a,r)=>r.date<a?r.date:a,rows[0].date),mx=rows.reduce((a,r)=>r.date>a?r.date:a,rows[0].date);return Math.max(1,Math.round((D(mx)-D(mn))/86400000)+1)}
 return Math.max(1,Math.round((D(p.end)-D(p.start))/86400000)+1)}

/* v91 — CLEAN HEAD STRUCTURE. Analytics rolls every saved entry (grocery, other) up to one clean Head > Sub-head, and tags Shop / For whom.
   Nothing in Google Sheets is changed: old entries such as "Snacks" or "Rice Mil" saved under Household are grouped under Groceries here. Milk always stays its own head. */
const AFV_CLEAN=[
 ['Entertainment','Movie ticket',/movie|cinema|film|theatre|theater/],
 ['Salary / Staff Pay','',/salary|staff|indhu|vijaya/],
 ['Insurance','Vehicle',/insur[\s\S]*(vehicle|bike|car|two)|(vehicle|bike|car|two)[\s\S]*insur/],['Insurance','Health',/insur[\s\S]*(health|mediclaim)|(health|mediclaim)[\s\S]*insur/],['Insurance','',/insur/],
 ['Vehicle','Petrol',/petrol|fuel|diesel/],['Vehicle','Service',/(vehicle|bike|car)[\s\S]*service|service[\s\S]*(vehicle|bike|car)/],['Vehicle','Repairs',/(vehicle|bike|car)[\s\S]*repair|repair[\s\S]*(vehicle|bike|car)/],['Vehicle','',/^vehicle/],
 ['Bills & Recharges','Mobile',/mobile|recharge/],['Bills & Recharges','DTH',/dth|set\s*top|set\s*up\s*box|setup\s*box|\btv\b/],['Bills & Recharges','Internet',/internet|wifi|wi-fi|broadband/],['Bills & Recharges','Electricity',/electric|eb\s*bill|current\s*bill|tneb/],
 ['Medical','Hospital',/hospital|doctor|clinic/],['Medical','Medicines',/medicine|pharmacy|tablet/],['Medical','',/^medical/],
 ['Personal Care','Haircut',/haircut|salon|barber/],['Personal Care','Toiletries',/toiletr|shampoo|toothpaste|personal care/],
 ['Education','College fees',/college|fees|education|exam/],
 ['Travel','Tickets',/ticket|train|flight|bus fare/],['Travel','Trips',/trip|ooty|tour/],['Travel','',/^travel/],
 ['Pooja','Flower',/pooja|puja|flower/],
 ['Groceries','Snacks',/snack/],['Groceries','Rice Mill',/rice\s*mil/],['Groceries','Fruits',/fruit/],['Groceries','Vegetables',/vegetable|veggie/],['Groceries','Provisions',/provision|^groceries$|^grocery$/],
 ['Household','Cleaning',/clean|soap|detergent/],['Household','Gas',/\bgas\b|cylinder/],['Household','Utensils',/utensil/],['Household','Repairs',/repair/],['Household','',/^household|^home$/]];
const AFV_SHOPS=['Balaji','Raja Mama','Satish','Venkatesan','Market'],AFV_PEOPLE=['Akash','Gokul'];
function afvCanon(r){
 if(r.type==='milk'){r.rawCategory=r.category;r.shop='';r.forWhom='';return r}
 /* v102: Other expenses and salary / set-top-box payments keep EXACTLY the Head > Sub-head > Sub-subhead they were entered under (no keyword re-mapping) */
 if(r.type==='other'){const p=[r.category,r.subcategory,r.subsubcategory,r.details].map(x=>String(x||'').toLowerCase().trim()),h=p.concat([String(r.subsubsubcategory||'').toLowerCase()]).join(' | '),f=(arr,t)=>(arr.find(n=>new RegExp('\\b'+n.toLowerCase()+'\\b').test(t))||'');
  r.rawCategory=[r.category,r.subcategory].filter(Boolean).join(' › ');r.shop=f(AFV_SHOPS,h);r.forWhom=f(AFV_PEOPLE,[p[2],p[3]].join(' | '));return r}
 const parts=[r.category,r.subcategory,r.subsubcategory,r.details].map(x=>String(x||'').toLowerCase().trim());
 const hay=parts.concat([String(r.subsubsubcategory||'').toLowerCase()]).join(' | '),raw=[r.category,r.subcategory,r.subsubcategory].filter(Boolean).join(' › ');
 let head='',sub='';
 /* a Sub-head or Sub-sub-head is the most specific clue, so test those levels first, then the whole text */
 for(const lv of [parts[2],parts[1],parts[0],hay]){if(!lv)continue;const m=AFV_CLEAN.find(a=>a[2].test(lv));if(m){head=m[0];sub=m[1];break}}
 const subTxt=parts[2]||parts[1];
 if(head&&!sub&&head!=='Salary / Staff Pay'){const m=AFV_CLEAN.find(a=>a[0]===head&&a[1]&&a[2].test(hay));if(m)sub=m[1];else if(head==='Insurance')sub=/vehicle|bike|car|two/.test(hay)?'Vehicle':/health|mediclaim/.test(hay)?'Health':''}
 if(head==='Salary / Staff Pay'){const n=/indhu/.test(hay)?'Indhu':/vijaya/.test(hay)?'Vijaya':'';sub=n}
 if(!head&&r.type==='grocery'){head='Groceries';sub=/other/.test(parts[0])?'Other':'Provisions'}
 if(!head){head=r.category;sub=r.subcategory}
 r.rawCategory=raw;r.category=head;r.subcategory=sub;
 const hit=(arr,txt)=>(arr.find(n=>new RegExp('\\b'+n.toLowerCase()+'\\b').test(txt))||'');
 r.shop=hit(AFV_SHOPS,hay);r.forWhom=hit(AFV_PEOPLE,[parts[2],parts[3]].join(' | '));
 return r}

const AFV_HEAD_ORDER=['groceries','household','milk','personal care','medical','insurance','vehicle','bills & recharges','education','travel','entertainment','pooja','salary / staff pay'];
const AFV_SUB_ORDER=['provisions','snacks','rice mill','fruits','vegetables','other','cleaning','gas','utensils','repairs','haircut','toiletries','hospital','medicines','health','vehicle','petrol','service','mobile','dth','internet','electricity','college fees','tickets','trips','movie ticket','flower','indhu','vijaya'];
function afvOrderCmp(list){return (a,b)=>{const i=x=>{const k=list.indexOf(String(x).toLowerCase());return k<0?999:k};return i(a)-i(b)||String(a).localeCompare(String(b))}}
function afvGroceryDetailOn(){return $('analyticsGroceryDetail')&&$('analyticsGroceryDetail').value==='show'}
/* Groceries stay as ONE row per month unless "show all" is chosen */
function afvGroceryCollapse(rows){
 if(afvGroceryDetailOn())return rows;
 const g={},out=[];
 rows.forEach(r=>{if(r.category!=='Groceries'||r.monthly){out.push(r);return}const k=r.date.slice(0,7),x=g[k]||(g[k]={date:r.date,type:'grocery',category:'Groceries',subcategory:'',subsubcategory:'',details:'',quantity:0,amount:0,n:0,monthly:true,rawCategory:'',shop:'',forWhom:''});x.amount+=r.amount;x.n++;if(r.date>x.date)x.date=r.date});
 Object.keys(g).forEach(k=>{const x=g[k];x.amount=Math.round(x.amount*100)/100;x.details='MONTH TOTAL · '+x.n+' ENTRIES · TURN ON GROCERIES DETAIL TO SEE EACH';out.push(x)});
 return out}
/* Milk is shown day by day only in the Milk tab. Everywhere in analytics it is ONE row per month (total litres and cost for the selected period). */
function afvMilkMonthly(rows){
 const g={},out=[];
 rows.forEach(r=>{if(r.type!=='milk'||r.monthly||r.paidBill){out.push(r);return}const k=r.date.slice(0,7),x=g[k]||(g[k]={date:r.date,type:'milk',category:'MILK',subcategory:'',subsubcategory:'',details:'',quantity:0,amount:0,days:0,monthly:true});x.quantity+=r.quantity;x.amount+=r.amount;x.days++;if(r.date>x.date)x.date=r.date});
 Object.keys(g).forEach(k=>{const x=g[k];x.quantity=Math.round(x.quantity*100)/100;x.amount=Math.round(x.amount*100)/100;x.details='MONTH TOTAL · '+x.quantity.toFixed(2)+' LITRES · '+x.days+' DAY'+(x.days===1?'':'S');out.push(x)});
 return out;
}
function afvRowDate(r){return r.monthly?months[+r.date.slice(5,7)-1]+' '+r.date.slice(0,4):formatDate(r.date)}
function afvAnalyticsFiltered(){return afvGroceryCollapse(afvAnalyticsFilteredRaw())}
function afvAnalyticsFilteredRaw(){const p=afvAnalyticsPeriod(),type=$('analyticsType').value,cat=$('analyticsCategory').value,sub=$('analyticsSubcategory').value,subsub=$('analyticsSubsubcategory').value,q=$('analyticsSearch').value.trim().toLowerCase(),min=$('analyticsMin').value,max=$('analyticsMax').value;return afvMilkMonthly(afvAnalyticsRows.filter(r=>r.date>=p.start&&r.date<=p.end&&(!p.month||+r.date.slice(5,7)===p.month)&&(type==='all'||r.type===type)&&(!cat||r.category===cat)&&(!sub||r.subcategory===sub)&&(!subsub||r.subsubcategory===subsub)&&(!q||(r.category+' '+r.subcategory+' '+r.subsubcategory+' '+r.details+' '+r.type).toLowerCase().includes(q)))).filter(r=>(min===''||r.amount>=+min)&&(max===''||r.amount<=+max))}
function afvRank(rows,fn){const m={};rows.forEach(r=>{const k=fn(r);if(k)m[k]=(m[k]||0)+r.amount});return Object.entries(m).sort((a,b)=>b[1]-a[1])}
function afvBars(pairs,limit=10){const a=pairs.slice(0,limit),max=Math.max(1,...a.map(x=>x[1]));return a.length?a.map(([n,v])=>'<div class="analytics-bar-row"><div class="analytics-bar-label"><span>'+escapeHtml(n)+'</span><strong>'+afvAnalyticsMoney(v)+'</strong></div><div class="analytics-bar-track"><i style="width:'+Math.max(1,v/max*100)+'%"></i></div></div>').join(''):'<p class="empty">NO DATA FOR THESE FILTERS.</p>'}
function afvRankText(id,pairs,format=x=>x){$(id).textContent=pairs.length?format(pairs[0][0])+' · '+afvAnalyticsMoney(pairs[0][1]):'—'}
function renderAFVAnalytics(){const raw=afvAnalyticsFilteredRaw(),rows=afvGroceryCollapse(raw),p=afvAnalyticsPeriod(),total=rows.reduce((n,r)=>n+r.amount,0),count=rows.length,days=afvAnalyticsDays(p,rows);$('analyticsTotal').textContent=afvAnalyticsMoney(total);$('analyticsCount').textContent=count;$('analyticsAverage').textContent=afvAnalyticsMoney(count?total/count:0);$('analyticsPerDay').textContent=afvAnalyticsMoney(total/days);$('analyticsResultCount').textContent=count+' RECORDS';$('analyticsPeriod').textContent=p.label;
const dayRows=raw.filter(r=>!r.monthly),day=afvRank(dayRows,r=>r.date),mon=afvRank(rows,r=>r.date.slice(0,7)),cat=afvRank(rows,r=>r.category),sub=afvRank(rows,r=>r.subcategory),subsub=afvRank(rows,r=>r.subsubcategory),tx=rows.map(r=>[afvRowDate(r)+' · '+(r.details||r.category),r.amount]).sort((a,b)=>b[1]-a[1]);
afvRankText('analyticsTopDay',day,x=>formatDate(x));afvRankText('analyticsTopMonth',mon,x=>months[+x.slice(5,7)-1]+' '+x.slice(0,4));afvRankText('analyticsTopCategory',cat);afvRankText('analyticsTopSubcategory',sub);afvRankText('analyticsTopSubsubcategory',subsub);afvRankText('analyticsTopTransaction',tx);
const bd=$('analyticsBreakdown')?$('analyticsBreakdown').value:'';let catPairs=cat,catLimit=12;
if(bd){catPairs=[];cat.forEach(([h,v])=>{catPairs.push([h,v]);if(h==='Groceries'&&!afvGroceryDetailOn())return;const g={};rows.filter(r=>r.category===h).forEach(r=>{const k=bd==='shop'?(r.shop||'No shop noted'):(r.subcategory||'—');g[k]=(g[k]||0)+r.amount});const ks=Object.entries(g).sort((a,b)=>b[1]-a[1]);if(ks.length>1||(ks.length===1&&ks[0][0]!=='—'))ks.forEach(([k,x])=>catPairs.push(['   ↳ '+k,x]))});catLimit=80}
$('analyticsChart').innerHTML=afvBars(catPairs,catLimit);const mm={};rows.forEach(r=>{const k=r.date.slice(0,7);mm[k]=(mm[k]||0)+r.amount});$('analyticsMonthlyChart').innerHTML=afvBars(Object.entries(mm).sort((a,b)=>a[0].localeCompare(b[0])).map(([k,v])=>[months[+k.slice(5,7)-1]+' '+k.slice(0,4),v]),12);const dm={};dayRows.forEach(r=>{dm[r.date]=(dm[r.date]||0)+r.amount});$('analyticsDailyChart').innerHTML=afvBars(Object.entries(dm).sort((a,b)=>b[1]-a[1]),10);
const milk=rows.filter(r=>r.type==='milk');$('analyticsMilkLitres').textContent=milk.reduce((n,r)=>n+r.quantity,0).toFixed(2)+' L';$('analyticsMilkCost').textContent=afvAnalyticsMoney(milk.reduce((n,r)=>n+r.amount,0));
$('analyticsRecords').innerHTML=rows.length?rows.slice().sort((a,b)=>b.date.localeCompare(a.date)).map(r=>'<tr><td>'+afvRowDate(r)+'</td><td>'+escapeHtml(r.type.toUpperCase()+' / '+r.category)+'</td><td>'+escapeHtml([r.subcategory,r.subsubcategory,r.subsubsubcategory,r.details,r.shop?'Shop: '+r.shop:'',r.forWhom?'For: '+r.forWhom:''].filter(Boolean).join(' · ')||'—')+'</td><td>'+afvAnalyticsMoney(r.amount)+'</td></tr>').join(''):'<tr><td colspan="4" class="empty">NO MATCHING RECORDS. CHANGE YOUR FILTERS.</td></tr>'}
function afvAnalyticsUpdateCategories(){const type=$('analyticsType').value,base=afvAnalyticsRows.filter(r=>type==='all'||r.type===type),cat=$('analyticsCategory').value,sub=$('analyticsSubcategory').value;const fill=(id,vals,label)=>{const e=$(id),old=e.value;e.innerHTML='<option value="">'+label+'</option>'+vals.map(v=>'<option value="'+escapeHtml(v)+'">'+escapeHtml(v)+'</option>').join('');if(vals.includes(old))e.value=old};fill('analyticsCategory',[...new Set(base.map(r=>r.category).filter(Boolean))].sort(afvOrderCmp(AFV_HEAD_ORDER)),'ALL MAIN CATEGORIES');fill('analyticsSubcategory',[...new Set(base.filter(r=>!cat||r.category===cat).map(r=>r.subcategory).filter(Boolean))].sort(afvOrderCmp(AFV_SUB_ORDER)),'ALL SUBCATEGORIES');fill('analyticsSubsubcategory',[...new Set(base.filter(r=>(!cat||r.category===cat)&&(!sub||r.subcategory===sub)).map(r=>r.subsubcategory).filter(Boolean))].sort(),'ALL SUB-SUBCATEGORIES')}
async function runAFVAnalytics(){const mode=$('analyticsMode').value,y=$('analyticsYear').value,m=+$('analyticsMonth').value,btn=$('runAnalyticsBtn');btn.disabled=true;$('analyticsStatus').textContent='LOADING SAVED RECORDS…';try{if(mode==='range'&&(!$('analyticsStart').value||!$('analyticsEnd').value||$('analyticsStart').value>$('analyticsEnd').value))throw new Error('CHOOSE A VALID DATE RANGE');const need=afvAnalyticsNeed(),years=need.years,ms=need.ms,jobs=[];years.forEach(yr=>ms.forEach(mo=>jobs.push({year:yr,month:mo})));const paidByYear={};await Promise.all(years.map(async yr=>{const d=await api({action:'paidDues',year:String(yr),month:'0'});if(!d?.ok)throw new Error('COULD NOT LOAD PAYMENTS FOR '+yr);paidByYear[yr]=d.entries||[]}));const batches=await Promise.all(jobs.map(async x=>{const [a,b,c]=await Promise.all([api({action:'month',month:String(x.month),year:String(x.year)}),api({action:'expenses',month:String(x.month),year:String(x.year)}),api({action:'otherExpenses',month:String(x.month),year:String(x.year)})]);if(!a?.ok||!b?.ok||!c?.ok)throw new Error('COULD NOT LOAD '+months[x.month-1]+' '+x.year);const out=[];/* v101: milk, recurring and credit bills count in the month they were PAID */[].forEach(v=>out.push({date:v.date,type:'milk',category:'MILK',subcategory:'',subsubcategory:'',details:Number(v.quantity||0).toFixed(2)+' LITRES',quantity:+v.quantity||0,amount:+v.amount||0}));(b.entries||[]).filter(v=>v.paymentMode!=='CREDIT').forEach(v=>out.push({date:v.date,type:'grocery',category:v.category||'GROCERY',subcategory:v.subcategory||'',subsubcategory:v.subsubcategory||'',subsubsubcategory:v.subsubsubcategory||'',details:[v.item,v.notes].filter(Boolean).join(' · '),quantity:0,amount:+v.amount||0}));(c.entries||[]).filter(v=>v.paymentMode!=='CREDIT').forEach(v=>out.push({date:v.date,type:'other',category:v.head||'OTHER',subcategory:v.subhead||'',subsubcategory:v.subsubhead||'',subsubsubcategory:v.subsubsubhead||'',details:v.description||'',quantity:0,amount:+v.amount||0}));(paidByYear[x.year]||[]).filter(v=>+v.date.slice(5,7)===x.month).forEach(v=>out.push({date:v.date,type:v.type==='MILK'?'milk':(v.type==='GROCERY'?'grocery':'other'),category:v.category||'OTHER',subcategory:v.subcategory||'',subsubcategory:v.subsubcategory||'',subsubsubcategory:v.subsubsubcategory||'',details:v.details||'',quantity:0,amount:+v.amount||0,paidBill:true}));return out}));afvAnalyticsRows=batches.flat().map(afvCanon);afvAnalyticsLoaded=true;afvAnalyticsYearsLoaded=years.slice();afvAnalyticsMonthsLoaded=ms.slice();afvAnalyticsUpdateCategories();renderAFVAnalytics();$('analyticsStatus').textContent='ANALYSIS READY · '+afvAnalyticsRows.length+' RECORDS · CACHE-FIRST SHEETS SYNC'}catch(e){$('analyticsStatus').textContent='ANALYTICS ERROR: '+e.message}finally{btn.disabled=false}}
$('runAnalyticsBtn').addEventListener('click',runAFVAnalytics);
function ensureAFVAnalytics(){if(afvAnalyticsLoaded){renderAFVAnalytics();return Promise.resolve()}if(afvAnalyticsLoadPromise)return afvAnalyticsLoadPromise;$('analyticsStatus').textContent='LOADING ANALYTICS FROM YOUR SAVED RECORDS…';afvAnalyticsLoadPromise=runAFVAnalytics().finally(()=>{afvAnalyticsLoadPromise=null});return afvAnalyticsLoadPromise;}
$('analyticsMode').addEventListener('change',()=>{const m=$('analyticsMode').value;$('analyticsMonthField').hidden=m!=='month';$('analyticsYearField').hidden=m==='all';$('analyticsRangeFields').hidden=m!=='range';$('analyticsRangeEndField').hidden=m!=='range';if(afvAnalyticsLoaded)afvAnalyticsRefresh()});
['analyticsMonth','analyticsYear','analyticsStart','analyticsEnd','analyticsType'].forEach(id=>$(id).addEventListener('change',()=>{if(afvAnalyticsLoaded)afvAnalyticsRefresh()}));
$('analyticsBreakdown')?.addEventListener('change',renderAFVAnalytics);
try{if(localStorage.getItem('afvGroceryDetail')==='show'&&$('analyticsGroceryDetail'))$('analyticsGroceryDetail').value='show'}catch(e){}
$('analyticsGroceryDetail')?.addEventListener('change',()=>{try{localStorage.setItem('afvGroceryDetail',$('analyticsGroceryDetail').value)}catch(e){}renderAFVAnalytics()});
$('analyticsCategory').addEventListener('change',()=>{afvAnalyticsUpdateCategories();renderAFVAnalytics()});$('analyticsSubcategory').addEventListener('change',()=>{afvAnalyticsUpdateCategories();renderAFVAnalytics()});$('analyticsSubsubcategory').addEventListener('change',renderAFVAnalytics);['analyticsSearch','analyticsMin','analyticsMax'].forEach(id=>$(id).addEventListener('input',renderAFVAnalytics));
$('analyticsExportBtn').addEventListener('click',()=>{const q=v=>'"'+String(v??'').replace(/"/g,'""')+'"',rows=afvAnalyticsFiltered(),csv=[['Date','Type','Category','Subcategory','Sub-subcategory','Sub-sub-subcategory','Details','Quantity L','Amount INR','Shop','For whom','Original category'],...rows.map(r=>[r.monthly?r.date.slice(0,7):r.date,r.type,r.category,r.subcategory,r.subsubcategory,r.subsubsubcategory||'',r.details,r.quantity,r.amount,r.shop||'',r.forWhom||'',r.rawCategory||''])].map(r=>r.map(q).join(',')).join('\r\n'),blob=new Blob(['\ufeff'+csv],{type:'text/csv;charset=utf-8'}),url=URL.createObjectURL(blob),a=document.createElement('a');a.href=url;a.download='AFV_Analytics_'+localISO()+'.csv';a.click();setTimeout(()=>URL.revokeObjectURL(url),120000)});

/* AFV AI GLOBAL THEMED CONTROLS — all selects and date fields, desktop + mobile */
function afvBuildSelect(select){
 if(!select||select.dataset.afvControl==='select')return;
 const wrap=document.createElement('div');wrap.className='afv-control-wrap afv-select-wrap';wrap.dataset.for=select.id||'select';
 const trigger=document.createElement('button');trigger.type='button';trigger.className='afv-control-trigger afv-select-trigger';trigger.setAttribute('aria-haspopup','listbox');trigger.setAttribute('aria-expanded','false');
 const menu=document.createElement('div');menu.className='afv-control-menu afv-select-menu';menu.setAttribute('role','listbox');menu.hidden=true;
 const label=select.id?document.querySelector('label[for="'+CSS.escape(select.id)+'"]'):null;
 if(label)trigger.setAttribute('aria-label',label.textContent.trim());
 const sync=()=>{const opt=select.options[select.selectedIndex];trigger.innerHTML='<span></span><i aria-hidden="true"></i>';trigger.querySelector('span').textContent=opt?.textContent||'Choose an option';menu.querySelectorAll('[role=option]').forEach(b=>{const yes=b.dataset.value===select.value;b.classList.toggle('selected',yes);b.setAttribute('aria-selected',String(yes))});trigger.disabled=select.disabled;trigger.classList.toggle('is-disabled',select.disabled)};
 const rebuild=()=>{menu.replaceChildren();[...select.options].forEach(opt=>{const b=document.createElement('button');b.type='button';b.className='afv-control-option afv-select-option';const t=document.createElement('span');t.className='afv-opt-text';t.textContent=opt.textContent;b.appendChild(t);b.dataset.value=opt.value;b.setAttribute('role','option');b.addEventListener('click',()=>{select.value=opt.value;sync();menu.hidden=true;trigger.setAttribute('aria-expanded','false');select.dispatchEvent(new Event('change',{bubbles:true}));menu.style.removeProperty('--afv-menu-left');menu.style.removeProperty('--afv-menu-top');menu.style.removeProperty('--afv-menu-width');menu.style.removeProperty('--afv-menu-max');trigger.focus({preventScroll:true})});menu.appendChild(b)});sync()};
 const placeMenu=()=>{
  /* Keep the whole list inside the visible screen: open downward if it fits, upward if that fits better, and cap the height to the room available. */
  const r=trigger.getBoundingClientRect(),vv=window.visualViewport,vw=document.documentElement.clientWidth||window.innerWidth,vh=vv?vv.height:window.innerHeight,pad=12,gap=6;
  const bar=document.querySelector('.topbar'),topLimit=Math.max(pad,bar?Math.round(bar.getBoundingClientRect().bottom)+6:pad); /* never slide under the sticky header */
  const w=Math.min(Math.max(r.width,Math.min(300,vw-pad*2)),vw-pad*2),left=Math.max(pad,Math.min(r.left,vw-w-pad));
  menu.style.setProperty('--afv-menu-left',left+'px');menu.style.setProperty('--afv-menu-width',w+'px');menu.style.setProperty('--afv-menu-max','none');menu.style.setProperty('--afv-menu-top',(r.bottom+gap)+'px');
  const natural=menu.scrollHeight+2,below=vh-r.bottom-gap-pad,above=r.top-gap-topLimit;let top,max;
  if(natural<=below){top=r.bottom+gap;max=below}
  else if(natural<=above){top=r.top-gap-natural;max=above}
  else if(Math.max(below,above)<140){top=topLimit;max=vh-topLimit-pad}
  else if(below>=above){top=r.bottom+gap;max=below}
  else{max=above;top=r.top-gap-above}
  menu.style.setProperty('--afv-menu-top',Math.max(topLimit,top)+'px');menu.style.setProperty('--afv-menu-max',Math.max(120,Math.floor(max))+'px');
 };
 trigger.addEventListener('click',()=>{if(select.disabled)return;const opening=menu.hidden;document.querySelectorAll('.afv-control-menu').forEach(m=>m.hidden=true);document.querySelectorAll('.afv-control-trigger').forEach(t=>t.setAttribute('aria-expanded','false'));if(opening){menu.hidden=false;placeMenu();const sel=menu.querySelector('.selected');if(sel)sel.scrollIntoView({block:'nearest'})}trigger.setAttribute('aria-expanded',String(opening))});
 select.classList.add('afv-native-control');select.dataset.afvControl='select';select.parentNode.insertBefore(wrap,select);wrap.append(trigger,menu,select);
 select.addEventListener('change',sync);
 new MutationObserver(rebuild).observe(select,{childList:true,subtree:true,characterData:true});
 select._afvRebuild=rebuild;rebuild();
}
function afvBuildDate(input){
 if(!input||input.dataset.afvControl==='date')return;
 const wrap=document.createElement('div');wrap.className='afv-control-wrap afv-date-wrap';
 const trigger=document.createElement('button');trigger.type='button';trigger.className='afv-control-trigger afv-date-trigger';
 const panel=document.createElement('div');panel.className='afv-date-panel';panel.hidden=true;
 const label=input.id?document.querySelector('label[for="'+CSS.escape(input.id)+'"]'):null;
 if(label)trigger.setAttribute('aria-label','Choose '+label.textContent.trim());
 let view=new Date();view.setDate(1);
 const pad=n=>String(n).padStart(2,'0');
 const iso=d=>d.getFullYear()+'-'+pad(d.getMonth()+1)+'-'+pad(d.getDate());
 const fmt=v=>{if(!v)return 'Select date';const [y,m,d]=v.split('-').map(Number);return pad(d)+'-'+pad(m)+'-'+y};
 const sync=()=>{trigger.innerHTML='<span></span><i aria-hidden="true"></i>';trigger.querySelector('span').textContent=fmt(input.value);trigger.disabled=input.disabled;trigger.classList.toggle('is-disabled',input.disabled)};
 const render=()=>{
  const y=view.getFullYear(),m=view.getMonth(),first=new Date(y,m,1),offset=(first.getDay()+6)%7,days=new Date(y,m+1,0).getDate();
  panel.innerHTML='<div class="afv-calendar-head"><button type="button" data-cal="prev" aria-label="Previous month">‹</button><strong>'+months[m]+' '+y+'</strong><button type="button" data-cal="next" aria-label="Next month">›</button></div><div class="afv-calendar-grid afv-calendar-week">'+['Mon','Tue','Wed','Thu','Fri','Sat','Sun'].map(d=>'<span>'+d+'</span>').join('')+'</div><div class="afv-calendar-grid">'+Array.from({length:offset},()=>'<span class="afv-calendar-blank"></span>').join('')+Array.from({length:days},(_,i)=>{const d=new Date(y,m,i+1),v=iso(d),cls=[input.value===v?'selected':'',v===iso(new Date())?'today':''].filter(Boolean).join(' ');return '<button type="button" class="afv-calendar-day '+cls+'" data-date="'+v+'">'+(i+1)+'</button>'}).join('')+'</div><div class="afv-calendar-foot"><button type="button" data-cal="clear">CLEAR</button><button type="button" data-cal="today">TODAY</button></div>';
  bindCalendarButtons();
 };
 const finishDate=()=>{panel.hidden=true;panel.removeAttribute('style');trigger.setAttribute('aria-expanded','false');sync()};
 const bindCalendarButtons=()=>{panel.querySelectorAll('[data-cal="prev"]').forEach(b=>b.addEventListener('click',e=>{e.preventDefault();e.stopPropagation();view=new Date(view.getFullYear(),view.getMonth()-1,1);render()}));panel.querySelectorAll('[data-cal="next"]').forEach(b=>b.addEventListener('click',e=>{e.preventDefault();e.stopPropagation();view=new Date(view.getFullYear(),view.getMonth()+1,1);render()}));panel.querySelectorAll('[data-cal="today"],[data-cal="clear"]').forEach(b=>b.addEventListener('click',e=>{e.preventDefault();e.stopPropagation();input.value=b.dataset.cal==='today'?iso(new Date()):'';input.dispatchEvent(new Event('change',{bubbles:true}));finishDate()}));panel.querySelectorAll('[data-date]').forEach(b=>b.addEventListener('click',e=>{e.preventDefault();e.stopPropagation();input.value=b.dataset.date;input.dispatchEvent(new Event('change',{bubbles:true}));finishDate()}))};
 const toggleDatePanel=()=>{const opening=panel.hidden;document.querySelectorAll('.afv-date-panel,.afv-control-menu').forEach(p=>{p.hidden=true;p.removeAttribute('style')});document.querySelectorAll('.afv-control-trigger').forEach(t=>t.setAttribute('aria-expanded','false'));if(!opening)return;const cur=/^\d{4}-\d{2}/.test(input.value)?new Date(Number(input.value.slice(0,4)),Number(input.value.slice(5,7))-1,1):new Date();view=new Date(cur.getFullYear(),cur.getMonth(),1);render();document.body.appendChild(panel);panel.hidden=false;const r=trigger.getBoundingClientRect(),mobile=window.matchMedia('(max-width: 600px)').matches;panel.style.setProperty('position','fixed','important');panel.style.setProperty('left',mobile?'12px':Math.max(12,Math.min(r.left,window.innerWidth-372))+'px','important');panel.style.setProperty('right',mobile?'12px':'auto','important');panel.style.setProperty('width',mobile?'auto':'360px','important');panel.style.setProperty('max-width','420px','important');panel.style.setProperty('top',Math.max(12,Math.min(r.bottom+8,window.innerHeight-390))+'px','important');panel.style.setProperty('bottom','auto','important');panel.style.setProperty('z-index','2147483647','important');panel.style.setProperty('max-height','calc(100dvh - 24px)','important');panel.style.setProperty('overflow-y','auto','important');trigger.setAttribute('aria-expanded','true')};trigger.style.touchAction='manipulation';trigger.addEventListener('click',e=>{e.preventDefault();e.stopPropagation();toggleDatePanel()});
 input.classList.add('afv-native-control');input.dataset.afvControl='date';input.parentNode.insertBefore(wrap,input);wrap.append(trigger,panel,input);input.addEventListener('change',sync);sync();
}
function afvBuildMonth(input){
 if(!input||input.dataset.afvControl==='month')return;
 const wrap=document.createElement('div');wrap.className='afv-control-wrap afv-date-wrap';
 const trigger=document.createElement('button');trigger.type='button';trigger.className='afv-control-trigger afv-date-trigger';
 const panel=document.createElement('div');panel.className='afv-date-panel afv-month-panel';panel.hidden=true;
 const short=months.map(x=>x.slice(0,3));let year=new Date().getFullYear();
 const fmt=v=>/^\d{4}-\d{2}$/.test(v)?months[Number(v.slice(5,7))-1]+' '+v.slice(0,4):'Select month';
 const sync=()=>{trigger.innerHTML='<span></span><i aria-hidden="true"></i>';trigger.querySelector('span').textContent=fmt(input.value);trigger.disabled=input.disabled};
 const close=()=>{panel.hidden=true;panel.removeAttribute('style');trigger.setAttribute('aria-expanded','false');sync()};
 const render=()=>{
  const nowKey=new Date().getFullYear()+'-'+String(new Date().getMonth()+1).padStart(2,'0');
  panel.innerHTML='<div class="afv-calendar-head"><button type="button" data-y="-1" aria-label="Previous year">‹</button><strong>'+year+'</strong><button type="button" data-y="1" aria-label="Next year">›</button></div><div class="afv-month-grid">'+short.map((m,i)=>{const v=year+'-'+String(i+1).padStart(2,'0');return '<button type="button" class="afv-calendar-day afv-month-cell '+(input.value===v?'selected ':'')+(v===nowKey?'today':'')+'" data-month="'+v+'">'+m+'</button>'}).join('')+'</div><div class="afv-calendar-foot"><button type="button" data-clear="1">CLEAR</button><button type="button" data-thismonth="1">THIS MONTH</button></div>';
  panel.querySelectorAll('[data-y]').forEach(b=>b.addEventListener('click',e=>{e.preventDefault();e.stopPropagation();year+=Number(b.dataset.y);render()}));
  panel.querySelectorAll('[data-month]').forEach(b=>b.addEventListener('click',e=>{e.preventDefault();e.stopPropagation();input.value=b.dataset.month;input.dispatchEvent(new Event('change',{bubbles:true}));close()}));
  panel.querySelector('[data-clear]').addEventListener('click',e=>{e.preventDefault();e.stopPropagation();input.value='';input.dispatchEvent(new Event('change',{bubbles:true}));close()});
  panel.querySelector('[data-thismonth]').addEventListener('click',e=>{e.preventDefault();e.stopPropagation();const n=new Date();input.value=n.getFullYear()+'-'+String(n.getMonth()+1).padStart(2,'0');input.dispatchEvent(new Event('change',{bubbles:true}));close()});
 };
 const toggle=e=>{e.preventDefault();e.stopPropagation();const opening=panel.hidden;document.querySelectorAll('.afv-date-panel,.afv-control-menu').forEach(p=>{p.hidden=true;p.removeAttribute('style')});document.querySelectorAll('.afv-control-trigger').forEach(t=>t.setAttribute('aria-expanded','false'));if(!opening)return;
  year=/^\d{4}-\d{2}$/.test(input.value)?Number(input.value.slice(0,4)):new Date().getFullYear();render();document.body.appendChild(panel);panel.hidden=false;
  const r=trigger.getBoundingClientRect(),mobile=window.matchMedia('(max-width: 600px)').matches,h=330;
  const top=r.bottom+8+h>window.innerHeight?Math.max(12,r.top-8-h):r.bottom+8;
  [['position','fixed'],['left',mobile?'12px':Math.max(12,Math.min(r.left,window.innerWidth-332))+'px'],['right',mobile?'12px':'auto'],['width',mobile?'auto':'320px'],['max-width','420px'],['top',top+'px'],['bottom','auto'],['z-index','2147483647'],['max-height','calc(100dvh - 24px)'],['overflow-y','auto']].forEach(([k,v])=>panel.style.setProperty(k,v,'important'));
  trigger.setAttribute('aria-expanded','true')};
 trigger.addEventListener('click',toggle);
 input.classList.add('afv-native-control');input.dataset.afvControl='month';input.parentNode.insertBefore(wrap,input);wrap.append(trigger,panel,input);input.addEventListener('change',sync);sync();
}
function buildThemedDateFilters(){
 document.querySelectorAll('select').forEach(afvBuildSelect);
 document.querySelectorAll('input[type="date"]').forEach(afvBuildDate);
 document.querySelectorAll('input[type="month"]').forEach(afvBuildMonth);
}
function afvCloseMenus(){document.querySelectorAll('.afv-control-menu').forEach(m=>m.hidden=true);document.querySelectorAll('.afv-control-trigger').forEach(t=>t.setAttribute('aria-expanded','false'))}
function afvInitGlobalControls(){
 window.addEventListener('resize',afvCloseMenus);
 window.addEventListener('scroll',e=>{const t=e.target;if(t&&t.nodeType===1&&t.closest&&t.closest('.afv-control-menu'))return;afvCloseMenus()},true);
 buildThemedDateFilters();
 const observer=new MutationObserver(records=>{for(const rec of records)for(const node of rec.addedNodes){if(node.nodeType!==1)continue;if(node.matches?.('select'))afvBuildSelect(node);node.querySelectorAll?.('select').forEach(afvBuildSelect);if(node.matches?.('input[type="date"]'))afvBuildDate(node);node.querySelectorAll?.('input[type="date"]').forEach(afvBuildDate);if(node.matches?.('input[type="month"]'))afvBuildMonth(node);node.querySelectorAll?.('input[type="month"]').forEach(afvBuildMonth)}});
 observer.observe(document.body,{childList:true,subtree:true});
 document.addEventListener('click',e=>{if(e.target.closest('.afv-control-wrap,.afv-date-panel'))return;document.querySelectorAll('.afv-control-menu,.afv-date-panel').forEach(p=>{p.hidden=true;p.removeAttribute('style')});document.querySelectorAll('.afv-control-trigger').forEach(t=>t.setAttribute('aria-expanded','false'))});
 document.addEventListener('keydown',e=>{if(e.key==='Escape'){document.querySelectorAll('.afv-control-menu,.afv-date-panel').forEach(p=>p.hidden=true);document.querySelectorAll('.afv-control-trigger').forEach(t=>t.setAttribute('aria-expanded','false'))}});
}
afvInitGlobalControls();

/* Compact speech-language preference; default follows device language when possible. */
(function(){
 const lang=document.getElementById('voiceLanguage');
 if(!lang)return;
 let saved=null;try{saved=localStorage.getItem('afvSpeechLanguage')}catch(e){}
 const device=(navigator.language||'').toLowerCase();
 if(saved==='ta-IN'||saved==='en-IN')lang.value=saved;
 else lang.value=device.startsWith('ta')?'ta-IN':'en-IN';
 lang.addEventListener('change',()=>{try{localStorage.setItem('afvSpeechLanguage',lang.value)}catch(e){}});
})();


/* AFV FINANCIAL INTELLIGENCE CENTRE — 12 analytical modules */
(function(){
const money=n=>'₹'+(Number(n)||0).toLocaleString('en-IN',{minimumFractionDigits:2,maximumFractionDigits:2});
const esc=s=>String(s??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const sum=a=>a.reduce((n,x)=>n+(Number(x.amount)||0),0);
const avg=a=>a.length?sum(a)/a.length:0;
const group=(a,fn)=>{const m={};a.forEach(x=>{const k=fn(x)||'UNCLASSIFIED';m[k]=(m[k]||0)+(Number(x.amount)||0)});return Object.entries(m).sort((x,y)=>y[1]-x[1])};
const rows=()=>typeof afvAnalyticsFiltered==='function'?afvAnalyticsFiltered():[];
const panel=(id,html)=>{const e=$(id);if(e)e.innerHTML=html};
const stat=(label,value,sub='')=>'<article class="stat-card"><span>'+label+'</span><strong>'+value+'</strong>'+(sub?'<small>'+sub+'</small>':'')+'</article>';
const table=(heads,body)=>'<div class="table-wrap"><table><thead><tr>'+heads.map(h=>'<th>'+h+'</th>').join('')+'</tr></thead><tbody>'+body+'</tbody></table></div>';
function render(){
 if(!afvAnalyticsLoaded)return;
 const a=rows(),dayA=a.filter(x=>!x.monthly),total=sum(a),milk=a.filter(x=>x.type==='milk'),dates=[...new Set(dayA.map(x=>x.date))].sort(),monthsList=[...new Set(a.map(x=>x.date.slice(0,7)))].sort();
 const cats=group(a,x=>x.category),daily=group(dayA,x=>x.date),monthly=group(a,x=>x.date.slice(0,7));
 panel('intelOverview',[stat('TOTAL EXPENDITURE',money(total)),stat('TRANSACTIONS',a.length),stat('DAILY AVERAGE',money(total/Math.max(1,dates.length))),stat('RECORDED DAYS',dates.length),stat('TOP CATEGORY',esc(cats[0]?.[0]||'—'),money(cats[0]?.[1]||0)),stat('LARGEST DAY',daily[0]?.[0]||'—',money(daily[0]?.[1]||0))].join(''));
 panel('intelMix',afvBars(cats,12));
 const trend=monthly.map(([k,v],i)=>({k,v,ma:monthly.slice(Math.max(0,i-2),i+1).reduce((n,x)=>n+x[1],0)/Math.min(3,i+1)}));
 panel('intelTrends',table(['MONTH','ACTUAL SPEND','3-PERIOD MOVING AVG','CHANGE VS PRIOR'],trend.map((x,i)=>{const prev=trend[i-1]?.v,chg=prev?((x.v-prev)/prev*100):null;return '<tr><td>'+esc(x.k)+'</td><td>'+money(x.v)+'</td><td>'+money(x.ma)+'</td><td>'+(chg===null?'—':(chg>=0?'+':'')+chg.toFixed(1)+'%')+'</td></tr>'}).join('')||'<tr><td colspan="4">NO DATA</td></tr>'));
 let cumulative=0;panel('intelCategories',table(['CATEGORY','SPEND','SHARE','CUMULATIVE','ABC CLASS'],cats.map(([k,v])=>{const share=total?v/total*100:0,prior=cumulative;cumulative+=share;return '<tr><td>'+esc(k)+'</td><td>'+money(v)+'</td><td>'+share.toFixed(1)+'%</td><td>'+cumulative.toFixed(1)+'%</td><td>'+(prior<80?'A':prior<95?'B':'C')+'</td></tr>'}).join('')||'<tr><td colspan="5">NO CATEGORY DATA</td></tr>')+'<p class="modal-note">Pareto and ABC groups use the filtered period: A = first 80% of spend, B = next 15%, C = remainder.</p>');
 const weekdays=['SUNDAY','MONDAY','TUESDAY','WEDNESDAY','THURSDAY','FRIDAY','SATURDAY'],wd=Array(7).fill(0),wknd={weekday:0,weekend:0};dayA.forEach(x=>{const d=new Date(x.date+'T12:00:00').getDay();wd[d]+=x.amount;wknd[d===0||d===6?'weekend':'weekday']+=x.amount});
 panel('intelBehaviour',[stat('WEEKDAY SPEND',money(wknd.weekday)),stat('WEEKEND SPEND',money(wknd.weekend)),stat('WEEKEND SHARE',(wknd.weekday+wknd.weekend)?(wknd.weekend/(wknd.weekday+wknd.weekend)*100).toFixed(1)+'%':'0%'),stat('AVG PER TRANSACTION',money(avg(a)))].join('')+table(['DAY','TOTAL SPEND'],wd.map((v,i)=>'<tr><td>'+weekdays[i]+'</td><td>'+money(v)+'</td></tr>').join('')));
 const med=arr=>{const s=arr.slice().sort((x,y)=>x-y),n=s.length;return n?(n%2?s[(n-1)/2]:(s[n/2-1]+s[n/2])/2):0};
 const vals=daily.map(x=>x[1]),m=med(vals),mad=med(vals.map(x=>Math.abs(x-m))),threshold=m+Math.max(3*1.4826*mad,m*.75,1),outliers=daily.filter(x=>x[1]>threshold).sort((x,y)=>y[1]-x[1]),txMed=med(dayA.map(r=>r.amount)),bigTx=dayA.filter(x=>x.amount>Math.max(txMed*3,1000)).sort((x,y)=>y.amount-x.amount);
 panel('intelAnomalies',stat('MEDIAN DAILY SPEND',money(m))+stat('REVIEW THRESHOLD',money(threshold),'ROBUST SCREENING LEVEL')+table(['DATE / TRANSACTION','AMOUNT','REVIEW REASON'],outliers.map(x=>'<tr><td>'+esc(x[0])+'</td><td>'+money(x[1])+'</td><td>UNUSUALLY HIGH DAILY TOTAL</td></tr>').concat(bigTx.slice(0,10).map(x=>'<tr><td>'+esc(x.date+' · '+(x.details||x.category))+'</td><td>'+money(x.amount)+'</td><td>HIGH-VALUE TRANSACTION FLAG</td></tr>')).join('')||'<tr><td colspan="3">NO STRONG OUTLIERS DETECTED.</td></tr>')+'<p class="modal-note">Flags are review prompts, not proof of errors. Small samples can be unstable.</p>');
 const monthlyVals=monthly.map(x=>x[1]),forecast=monthlyVals.length>=2?monthlyVals.slice(-3).reduce((n,x)=>n+x,0)/Math.min(3,monthlyVals.length):null,now=localISO(),daysInMonth=new Date(new Date().getFullYear(),new Date().getMonth()+1,0).getDate(),today=new Date().getDate(),mtd=sum(a.filter(x=>x.date.slice(0,7)===now.slice(0,7)));
 panel('intelForecasts',[stat('NEXT PERIOD BASELINE',forecast===null?'NOT ENOUGH HISTORY':money(forecast),'AVERAGE OF UP TO 3 LOADED MONTHS'),stat('CURRENT MONTH RUN RATE',mtd?money(mtd/Math.max(1,today)*daysInMonth):'NOT AVAILABLE','LINEAR PROJECTION'),stat('HISTORY AVAILABLE',monthlyVals.length+' MONTHS'),stat('CONFIDENCE','INDICATIVE ONLY','NOT A STATISTICAL GUARANTEE')].join('')+'<p class="modal-note">Simple baseline estimates only. More history improves usefulness; no confidence interval is implied.</p>');
 const litres=milk.reduce((n,x)=>n+x.quantity,0),milkCost=sum(milk),unit=litres?milkCost/litres:0,milkDays=milk.reduce((n,x)=>n+(x.days||1),0),milkMonths=[...new Set(milk.map(x=>x.date.slice(0,7)))].sort();
 panel('intelMilk',[stat('TOTAL LITRES',litres.toFixed(2)+' L'),stat('TOTAL MILK COST',money(milkCost)),stat('AVERAGE COST / LITRE',money(unit)),stat('AVG LITRES / RECORDED DAY',(litres/Math.max(1,milkDays)).toFixed(2)+' L'),stat('HIGHEST CONSUMPTION MONTH',(milk.slice().sort((x,y)=>y.quantity-x.quantity)[0]?.date||'').slice(0,7)||'—'),stat('MILK SPEND SHARE',total?(milkCost/total*100).toFixed(1)+'%':'0%')].join('')+table(['MONTH','LITRES','MILK COST','COST / L'],milkMonths.map(k=>{const z=milk.filter(x=>x.date.slice(0,7)===k),l=z.reduce((n,x)=>n+x.quantity,0),c=sum(z);return '<tr><td>'+k+'</td><td>'+l.toFixed(2)+'</td><td>'+money(c)+'</td><td>'+money(l?c/l:0)+'</td></tr>'}).join('')||'<tr><td colspan="4">NO MILK DATA IN THIS FILTER.</td></tr>'));
 let budget={total:0,categories:{}};try{budget=JSON.parse(localStorage.getItem('afvIntelBudget')||'{"total":0,"categories":{}}')}catch(e){}
 if($('intelBudgetTotal'))$('intelBudgetTotal').value=budget.total||'';if($('intelBudgetCats'))$('intelBudgetCats').value=JSON.stringify(budget.categories||{},null,2);
 const remaining=Number(budget.total||0)-total;
 panel('intelBudgetView',(budget.total?stat('TOTAL BUDGET',money(budget.total))+stat('USED',money(total))+stat('REMAINING',money(remaining),remaining<0?'OVER BUDGET':'AVAILABLE')+stat('UTILISATION',((total/budget.total)*100).toFixed(1)+'%'):'<p class="modal-note">Set a total monthly budget and optional category budgets. Settings are stored in this browser only.</p>')+table(['CATEGORY','BUDGET','ACTUAL','REMAINING'],Object.entries(budget.categories||{}).map(([k,v])=>{const actual=cats.find(x=>x[0].toLowerCase()===k.toLowerCase())?.[1]||0;return '<tr><td>'+esc(k)+'</td><td>'+money(v)+'</td><td>'+money(actual)+'</td><td>'+money(Number(v)-actual)+'</td></tr>'}).join('')||'<tr><td colspan="4">NO CATEGORY BUDGETS SET.</td></tr>'));
 const prevKey=monthsList.length>1?monthsList[monthsList.length-2]:null,lastKey=monthsList[monthsList.length-1],prev=prevKey?(monthly.find(x=>x[0]===prevKey)?.[1]||0):0,last=lastKey?(monthly.find(x=>x[0]===lastKey)?.[1]||0):0;
 panel('intelComparisons',stat('LATEST PERIOD',lastKey||'—',money(last))+stat('PREVIOUS PERIOD',prevKey||'—',money(prev))+stat('CHANGE',prev?((last-prev)/prev*100).toFixed(1)+'%':'NOT AVAILABLE',prev?money(last-prev)+' VARIANCE':'NEEDS PRIOR PERIOD')+table(['CATEGORY','SPEND','SHARE OF TOTAL'],cats.map(([k,v])=>'<tr><td>'+esc(k)+'</td><td>'+money(v)+'</td><td>'+(total?(v/total*100).toFixed(1):'0.0')+'%</td></tr>').join('')));
 const recurring=group(a,x=>x.category+' · '+(x.details||x.subcategory||x.category)).map(([k,v])=>({k,v,items:a.filter(x=>x.category+' · '+(x.details||x.subcategory||x.category)===k)})).filter(x=>x.items.length>=3).sort((x,y)=>y.v-x.v);
 panel('intelRecurring',table(['REPEATED DESCRIPTION','OCCURRENCES','TOTAL','AVG / OCCURRENCE','FIRST → LAST'],recurring.map(x=>'<tr><td>'+esc(x.k)+'</td><td>'+x.items.length+'</td><td>'+money(x.v)+'</td><td>'+money(x.v/x.items.length)+'</td><td>'+esc(x.items.map(z=>z.date).sort()[0])+' → '+esc(x.items.map(z=>z.date).sort().slice(-1)[0])+'</td></tr>').join('')||'<tr><td colspan="5">NO REPEATED DESCRIPTIONS FOUND (3+ OCCURRENCES).</td></tr>')+'<p class="modal-note">Candidates are inferred from repeated category + description, not confirmed subscriptions or future payment dates.</p>');
 renderTxn();panel('intelReportSummary',[stat('FILTERED SPEND',money(total)),stat('RECORDS',a.length),stat('PERIODS',monthsList.length),stat('MILK VOLUME',litres.toFixed(2)+' L')].join(''));
}
function renderTxn(){const a=rows(),q=($('intelTxnSearch')?.value||'').toLowerCase(),sort=$('intelTxnSort')?.value||'date';let z=a.filter(x=>(x.date+' '+x.type+' '+x.category+' '+x.subcategory+' '+x.subsubcategory+' '+(x.subsubsubcategory||'')+' '+x.details).toLowerCase().includes(q));z.sort((x,y)=>sort==='amount'?y.amount-x.amount:sort==='low'?x.amount-y.amount:y.date.localeCompare(x.date));panel('intelTransactions',table(['DATE','TYPE','CATEGORY / DETAILS','AMOUNT'],z.map(x=>'<tr><td>'+esc(x.monthly?x.date.slice(0,7):x.date)+'</td><td>'+esc(x.type)+'</td><td>'+esc([x.category,x.subcategory,x.subsubcategory,x.subsubsubcategory,x.details].filter(Boolean).join(' · '))+'</td><td>'+money(x.amount)+'</td></tr>').join('')||'<tr><td colspan="4">NO MATCHING TRANSACTIONS.</td></tr>'))}
document.querySelectorAll('.afv-intel-tab').forEach(b=>b.addEventListener('click',()=>{document.querySelectorAll('.afv-intel-tab').forEach(x=>x.classList.toggle('active',x===b));document.querySelectorAll('.afv-intel-panel').forEach(x=>x.classList.toggle('active',x.dataset.intelPanel===b.dataset.intel));if(afvAnalyticsLoaded)render();else ensureAFVAnalytics()}));
$('intelBudgetSave').addEventListener('click',()=>{try{const total=Number($('intelBudgetTotal').value||0),categories=JSON.parse($('intelBudgetCats').value||'{}');if(total<0||!categories||Array.isArray(categories)||typeof categories!=='object'||Object.values(categories).some(v=>!Number.isFinite(Number(v))||Number(v)<0))throw new Error('ENTER VALID NON-NEGATIVE BUDGET VALUES');localStorage.setItem('afvIntelBudget',JSON.stringify({total,categories}));showAFVToast('BUDGET SETTINGS SAVED IN THIS BROWSER');render()}catch(e){showAFVToast(e.message,true)}});
$('intelTxnSearch').addEventListener('input',renderTxn);$('intelTxnSort').addEventListener('change',renderTxn);
$('intelCsv').addEventListener('click',()=>$('analyticsExportBtn').click());$('intelPrint').addEventListener('click',()=>window.print());
const baseRender=renderAFVAnalytics;renderAFVAnalytics=function(){baseRender();render()};
})();

/* =====================================================================
   PAYMENT CENTRE (v79)
   ===================================================================== */
const afvMoney=n=>'₹'+(Number(n)||0).toLocaleString('en-IN',{minimumFractionDigits:2,maximumFractionDigits:2});
window.__afvPendingById={};
function afvStatusChip(st){const k=String(st||'').toLowerCase();return '<span class="pay-status '+(k==='partial'?'partial':'pending')+'">'+escapeHtml(String(st||'').toUpperCase())+'</span>'}
function afvPaymentDefaults(){
 const now=new Date(),m=String(now.getMonth()+1),y=String(now.getFullYear());
 const pm=$('paymentMonth'),py=$('paymentYear');
 if(py&&![...py.options].some(o=>o.value===y)){py.insertAdjacentHTML('beforeend','<option value="'+y+'">'+y+'</option>')}
 if(pm&&!window.__afvPayDefaultsSet){pm.value=m;if(py)py.value=y;window.__afvPayDefaultsSet=true}
 const rf=$('recurringForm'),af=$('advanceForm');afvFillCategorySelects();
 if(rf&&rf.elements.startDate&&!rf.elements.startDate.value){rf.elements.startDate.value=localISO();rf.elements.startDate.dispatchEvent(new Event('change',{bubbles:true}))}
 if(af&&af.elements.date&&!af.elements.date.value){af.elements.date.value=localISO();af.elements.date.dispatchEvent(new Event('change',{bubbles:true}))}
 if(af&&af.elements.firstDeductionMonth&&!af.elements.firstDeductionMonth.value){const n=new Date(now.getFullYear(),now.getMonth()+1,1);af.elements.firstDeductionMonth.value=n.getFullYear()+'-'+String(n.getMonth()+1).padStart(2,'0');af.elements.firstDeductionMonth.dispatchEvent(new Event('change',{bubbles:true}))}
}
/* Category selectors for recurring obligations and advances (Head > Subhead > Sub-subhead, from Other → Manage expense heads) */
let afvPayHeads=[];
function afvOpt(list,placeholder){return '<option value="">'+placeholder+'</option>'+list.map(v=>'<option value="'+escapeHtml(v)+'">'+escapeHtml(v)+'</option>').join('')}
function afvShowLevel(sel,show){const f=sel&&sel.closest('.form-field');if(f)f.classList.toggle('afv-hide',!show)}
function afvFillCategorySelects(){
 [['recHead','recSub','recSubsub'],['advHead','advSub','advSubsub']].forEach(([h,s,ss])=>{
  const H=$(h),S=$(s),SS=$(ss);if(!H||!S||!SS)return;
  const fillSub=()=>{const x=afvPayHeads.find(v=>v.name===H.value),arr=(x?.subheads||[]).map(v=>v.name);S.innerHTML=arr.length?afvOpt(arr,'Choose subcategory'):afvOpt([],'');S.value='';afvShowLevel(S,arr.length>0);fillSubsub()};
  const fillSubsub=()=>{const x=afvPayHeads.find(v=>v.name===H.value),y=(x?.subheads||[]).find(v=>v.name===S.value),arr=y?.subsubheads||[];SS.innerHTML=arr.length?afvOpt(arr,'Choose sub-subcategory'):afvOpt([],'');SS.value='';afvShowLevel(SS,arr.length>0);afvGuessPaysFor(H)};
  if(!H.dataset.afvWired){H.dataset.afvWired='1';H.addEventListener('change',fillSub);S.addEventListener('change',fillSubsub);SS.addEventListener('change',()=>afvGuessPaysFor(H))}
  if(!H.options.length||H.dataset.filled!==String(afvPayHeads.length)+'|'+afvPayHeads.map(x=>x.name).join(',')){
   const keep=H.value;H.innerHTML=afvOpt(afvPayHeads.map(x=>x.name),afvPayHeads.length?'Choose main category':'Create categories in Other first');H.dataset.filled=String(afvPayHeads.length)+'|'+afvPayHeads.map(x=>x.name).join(',');
   if(keep&&afvPayHeads.some(x=>x.name===keep))H.value=keep;
   if(H.value)fillSub();else{S.innerHTML=afvOpt([],'');SS.innerHTML=afvOpt([],'');afvShowLevel(S,false);afvShowLevel(SS,false)}
  }
 });
}
/* Salary-type categories are paid for the previous month (like milk): preselect that on the new-recurring form. */
function afvGuessPaysFor(H){
 if(!H||H.id!=='recHead')return;const sel=$('recPaysFor');if(!sel)return;
 const txt=[$('recHead')?.value,$('recSub')?.value,$('recSubsub')?.value].join(' ');
 const want=/salary/i.test(txt)?'PREVIOUS':'SAME';if(sel.value!==want){sel.value=want;sel.dispatchEvent(new Event('change',{bubbles:true}))}
}
async function loadRecurringTab(){
 afvPaymentDefaults();
 try{
  const [sd,rc,ad]=await Promise.all([api({action:'otherSetup'}),api({action:'listRecurring'}),api({action:'listAdvances'})]);
  afvPayHeads=sd.heads||[];afvFillCategorySelects();renderPaymentTools(rc.entries||[],ad.entries||[]);
 }catch(e){showAFVToast(e.message,true)}
}
$('refreshRecurringBtn')?.addEventListener('click',loadRecurringTab);
function afvResetSelects(f){f.querySelectorAll('select').forEach(x=>x.dispatchEvent(new Event('change',{bubbles:true})))}
async function loadPayments(){
 afvPaymentDefaults();
 const m=Number($('paymentMonth').value),y=Number($('paymentYear').value);
 $('pendingPaymentRows').innerHTML='<tr><td colspan="5" class="empty">Loading payments and generating recurring entries…</td></tr>';
 try{
  try{const sd=await api({action:'otherSetup'});afvPayHeads=sd.heads||[];afvFillCategorySelects()}catch(_){}
  const d=await api({action:'paymentData',year:String(y),month:String(m)});
  window.__afvPendingById={};(d.pending||[]).forEach(x=>{window.__afvPendingById[x.paymentId]=x});
  renderPaymentTools(d.recurring||[],d.advances||[]);
  const periodKey=y+'-'+String(m).padStart(2,'0'),all=d.pending||[],inMonth=all.filter(x=>x.period===periodKey),others=all.filter(x=>x.period!==periodKey);
  const showAll=!!window.__afvShowAllPending,list=showAll?all:inMonth,sum=a=>a.reduce((t,x)=>t+(Number(x.balance)||0),0);
  $('pendingPaymentTotal').textContent=afvMoney(sum(inMonth));
  $('paidPaymentTotal').textContent=afvMoney(d.paidTotal);
  $('pendingPaymentCount').textContent=inMonth.length+' pending'+(others.length?' · '+afvMoney(sum(others))+' due in other months ('+others.length+')':'');
  const monthName=$('paymentMonth').selectedOptions[0].textContent.toUpperCase(),hd=$('pendingHeading'),pd=$('paidHeading');
  if(hd)hd.textContent=window.__afvShowAllPending?'ALL PENDING PAYMENTS':monthName+' '+y+' · PENDING PAYMENTS';
  if(pd)pd.textContent='PAYMENTS MADE IN '+monthName+' '+y;
  const sb=$('pendingScopeBtn'),sn=$('pendingScopeNote');
  if(sb){sb.textContent=showAll?'SHOW SELECTED MONTH ONLY':'SHOW ALL MONTHS';sb.hidden=!others.length&&!showAll;sb.onclick=()=>{window.__afvShowAllPending=!window.__afvShowAllPending;loadPayments()}}
  if(sn)sn.textContent=showAll?'Showing every pending item from all months.':'Showing items belonging to '+$('paymentMonth').selectedOptions[0].textContent+' '+y+'. A milk bill is created after its month ends.';
  const nowD=new Date(),isRunning=(y>nowD.getFullYear())||(y===nowD.getFullYear()&&m>=nowD.getMonth()+1);
  $('pendingPaymentRows').innerHTML=list.length?list.map(x=>{
   const partial=Number(x.paidAmount)>0;
   const rec=x.type==='RECURRING',quick=rec&&x.defaultMode&&!partial;
   const act=(quick?'<button class="primary-btn mark-paid-btn" data-payment-id="'+escapeHtml(x.paymentId)+'" data-quick="1">MARK PAID · '+escapeHtml(x.defaultMode)+'</button><button class="mini-btn mark-paid-btn" data-payment-id="'+escapeHtml(x.paymentId)+'">PART / SPLIT</button>':'<button class="primary-btn mark-paid-btn" data-payment-id="'+escapeHtml(x.paymentId)+'">MARK AS PAID</button>')
    +(rec?'<div class="due-tools">'+afvIconBtn('pencil','Edit this month’s amount','data-edit-due="'+escapeHtml(x.paymentId)+'"')+afvIconBtn('skip','Skip this entry','data-skip-due="'+escapeHtml(x.paymentId)+'"')+'</div>':((x.type==='OTHER'||x.type==='GROCERY')&&!partial?'<div class="due-tools">'+afvIconBtn('trash','Remove this entry (entered by mistake)','data-remove-due="'+escapeHtml(x.paymentId)+'" data-danger="1"')+'</div>':''));
   return '<tr><td>'+formatDate(x.date)+'</td><td>'+escapeHtml(x.type)+'</td><td>'+escapeHtml(x.description)+(partial?afvStatusChip(x.status):'')+(partial?'<span class="pay-split">Bill '+afvMoney(x.amount)+' · paid '+afvMoney(x.paidAmount)+'</span>'+afvPaidLines(x.payments):'')+'</td><td><strong>'+afvMoney(x.balance)+'</strong></td><td class="pay-actions">'+act+'</td></tr>';
  }).join(''):'<tr><td colspan="5" class="empty">'+(isRunning&&!showAll?'Nothing outstanding yet — the milk bill for this month is created once the month ends.':'Nothing outstanding for this month.')+'</td></tr>';
  $('paidPaymentRows').innerHTML=(d.paid||[]).length?d.paid.map(x=>'<tr><td>'+formatDate(x.paidDate)+'</td><td>'+escapeHtml(x.type)+'</td><td>'+escapeHtml(x.description)+'<span class="pay-split">Bill '+afvMoney(x.billAmount)+' · balance after '+afvMoney(x.remaining)+'</span></td><td>'+afvModePill(x.mode)+'</td><td>'+afvMoney(x.amount)+'</td></tr>').join(''):'<tr><td colspan="5" class="empty">No payments made in this month.</td></tr>';
  loadPaymentReport();
  if(d.generated)showAFVToast(d.generated+' recurring entr'+(d.generated===1?'y':'ies')+' generated.');
 }catch(e){$('pendingPaymentRows').innerHTML='<tr><td colspan="5" class="empty">'+escapeHtml(e.message)+'</td></tr>'}
}
$('paymentMonth').addEventListener('change',loadPayments);$('paymentYear').addEventListener('change',loadPayments);$('refreshPaymentsBtn').addEventListener('click',loadPayments);

/* =====================================================================
   v83 — PAYMENT MODES · SPLIT PAYMENTS · PAYMENT-MODE REPORT
   Payment mode is always optional. Only CREDIT creates a due.
   ===================================================================== */
function afvModePill(m){m=String(m||'').toUpperCase();return '<span class="pm-chip pm-'+(m?m.toLowerCase():'none')+'">'+(m||'NO MODE')+'</span>'}
/* Chip shown beside an expense row. Uses its own money formatting so it is safe during start-up. */
function afvModeChip(x){
 const m=String(x&&x.paymentMode||'').toUpperCase();if(!m)return '';
 if(m==='SPLIT'){const sp=x.paymentSplit||{},c=Number(sp.cash)||0,u=Number(sp.upi)||0,rest=Math.round(((Number(x.amount)||0)-c-u)*100)/100,f=n=>'₹'+n.toFixed(2).replace(/\.00$/,'');
  return (c?'<span class="pm-chip pm-cash">CASH '+f(c)+'</span>':'')+(u?'<span class="pm-chip pm-upi">UPI '+f(u)+'</span>':'')+(rest>0.004?'<span class="pm-chip pm-none">NOT SPECIFIED '+f(rest)+'</span>':'');}
 if(m!=='CREDIT')return '<span class="pm-chip pm-'+m.toLowerCase()+'">'+m+'</span>';
 const st=String(x.dueStatus||'').toUpperCase(),due='₹'+(Number(x.dueBalance)||0).toFixed(2);
 const extra=st==='PAID'?' · PAID':st==='PARTIAL'?' · PARTIAL · '+due+' DUE':st==='PENDING'?' · '+due+' DUE':'';
 return '<span class="pm-chip pm-credit">CREDIT'+extra+'</span>';
}
function afvPaidLines(list){
 if(!list||!list.length)return '';
 return '<span class="pay-hist">'+list.map(p=>escapeHtml(formatDate(p.date))+' · '+afvMoney(p.amount)+' · '+(p.mode?escapeHtml(p.mode):'no mode')).join('<br>')+'</span>';
}

/* Small reusable dialogs */
function afvChoice(title,msg,opts){return new Promise(res=>{const w=document.createElement('div');w.className='afv-edit-overlay';
 w.innerHTML='<div class="afv-edit-card afv-choice-card" role="dialog" aria-modal="true"><h2>'+escapeHtml(title)+'</h2><p class="afv-edit-note">'+escapeHtml(msg)+'</p><div class="afv-choice-actions">'+opts.map((o,i)=>'<button type="button" class="'+(o.cls||'outline-btn')+'" data-i="'+i+'">'+escapeHtml(o.label)+'</button>').join('')+'</div></div>';
 document.body.appendChild(w);const done=v=>{w.remove();res(v)};
 w.addEventListener('click',e=>{const b=e.target.closest('[data-i]');if(b)return done(opts[Number(b.dataset.i)].value);if(e.target===w)done(null)})})}
function afvAskAmount(title,note,current){return new Promise(res=>{const w=document.createElement('div');w.className='afv-edit-overlay';
 w.innerHTML='<form class="afv-edit-card afv-choice-card" novalidate><h2>'+escapeHtml(title)+'</h2><p class="afv-edit-note">'+escapeHtml(note)+'</p><label class="afv-amount-label">AMOUNT (₹)<input type="number" min="0.01" step="0.01" inputmode="decimal" value="'+escapeHtml(String(current))+'"></label><p class="afv-edit-status" role="alert"></p><div class="afv-choice-actions"><button type="submit" class="primary-btn">SAVE</button><button type="button" class="afv-edit-cancel">CANCEL</button></div></form>';
 document.body.appendChild(w);const f=w.querySelector('form'),inp=f.querySelector('input'),st=f.querySelector('.afv-edit-status');const done=v=>{w.remove();res(v)};
 f.addEventListener('submit',e=>{e.preventDefault();const v=Number(inp.value);if(!(v>0)){st.textContent='Enter an amount above zero.';return}done(v)});
 w.querySelector('.afv-edit-cancel').onclick=()=>done(null);w.addEventListener('click',e=>{if(e.target===w)done(null)});setTimeout(()=>{try{inp.focus();inp.select()}catch(_){}},60)})}
/* Payment dialog — one or several payment lines (split payment). Each line: amount, optional mode (Cash / UPI), date. */
function afvPayDialog(item){return new Promise(resolve=>{
 const old=document.getElementById('afvPayDialog');if(old)old.remove();
 const balance=Number(item.balance),today=localISO(),MAXROWS=6;
 let rows=[{amount:balance.toFixed(2),mode:item.defaultMode||'',date:today}];
 const wrap=document.createElement('div');wrap.className='afv-edit-overlay';wrap.id='afvPayDialog';
 const hist=(item.payments||[]);
 const prior=hist.length?'<details class="pay-prior"'+(hist.length<=3?' open':'')+'><summary>PAYMENT HISTORY ('+hist.length+')</summary>'+hist.map(p=>'<p><b>'+afvMoney(p.amount)+'</b> '+afvModePill(p.mode)+' '+escapeHtml(formatDate(p.date))+' · balance '+afvMoney(p.remaining)+'</p>').join('')+'</details>':'';
 wrap.innerHTML='<form class="afv-edit-card afv-pay-card" novalidate role="dialog" aria-modal="true" aria-label="Record payment"><button type="button" class="afv-edit-close" aria-label="Close">×</button><p class="eyebrow">RECORD PAYMENT</p><h2>'+escapeHtml(item.description)+'</h2>'
  +'<div class="afv-pay-summary">Bill <b>'+afvMoney(item.amount)+'</b> · Paid so far <b>'+afvMoney(item.paidAmount)+'</b><br>Outstanding balance <b class="pay-outstanding">'+afvMoney(item.balance)+'</b></div>'+prior
  +'<div class="pay-rows"></div><button type="button" class="pay-add">+ ADD ANOTHER PAYMENT (SPLIT)</button>'
  +'<p class="afv-edit-note">Payment mode is optional. Add another payment to split one bill — for example ₹300 Cash + ₹700 UPI.</p>'
  +'<div class="pay-foot"><div class="pay-live" aria-live="polite"></div><p class="afv-edit-status" role="alert"></p>'
  +'<div class="afv-edit-actions"><button type="button" class="afv-edit-cancel">CANCEL</button><button type="submit" class="afv-edit-save">RECORD PAYMENT</button></div></div></form>';
 document.body.appendChild(wrap);
 const f=wrap.querySelector('form'),status=wrap.querySelector('.afv-edit-status'),host=wrap.querySelector('.pay-rows'),live=wrap.querySelector('.pay-live'),addBtn=wrap.querySelector('.pay-add'),saveBtn=wrap.querySelector('.afv-edit-save');
 const done=v=>{document.removeEventListener('keydown',onKey,true);wrap.remove();resolve(v)};
 const r2=n=>Math.round((Number(n)||0)*100)/100,total=()=>r2(rows.reduce((t,x)=>t+(Number(x.amount)||0),0));
 function modeBtns(i){return [['','NO MODE'],['CASH','CASH'],['UPI','UPI']].map(m=>'<button type="button" role="radio" aria-checked="'+(rows[i].mode===m[0])+'" class="pay-mode'+(rows[i].mode===m[0]?' is-on':'')+'" data-mode="'+m[0]+'">'+m[1]+'</button>').join('')}
 function renderRows(){
  host.innerHTML=rows.map((x,i)=>'<div class="pay-row" data-i="'+i+'"><div class="pay-row-top"><b>PAYMENT '+(i+1)+'</b>'+(rows.length>1?'<button type="button" class="pay-row-remove" data-act="remove">REMOVE</button>':'')+'</div>'
   +'<label>AMOUNT (₹)<input class="pr-amt" type="number" min="0.01" step="0.01" inputmode="decimal" value="'+escapeHtml(x.amount)+'"></label>'
   +'<div class="pay-fillrow"><button type="button" class="pay-fill" data-act="fill">FILL REMAINDER</button></div>'
   +'<div class="pay-modes-label">PAYMENT MODE (OPTIONAL)</div><div class="pay-modes" role="radiogroup" aria-label="Payment mode (optional)">'+modeBtns(i)+'</div>'
   +'<label>PAYMENT DATE<input class="pr-date" type="date" value="'+escapeHtml(x.date)+'"></label></div>').join('');
  addBtn.hidden=rows.length>=MAXROWS;updateLive();
 }
 function updateLive(){
  const t=total(),after=r2(balance-t),over=after<-0.005;
  live.className='pay-live'+(over?' is-over':after<=0.005?' is-full':'');
  live.innerHTML='<div><span>OUTSTANDING NOW</span><b>'+afvMoney(balance)+'</b></div><div><span>PAYING NOW</span><b>'+afvMoney(t)+'</b></div><div><span>OUTSTANDING AFTER</span><b>'+(over?'—':afvMoney(Math.max(0,after)))+'</b></div>'+(over?'<p>Total is more than the outstanding balance.</p>':after<=0.005?'<p>This will mark the bill fully PAID.</p>':'<p>Bill stays PARTIALLY PAID.</p>');
  saveBtn.textContent=rows.length>1?'RECORD '+rows.length+' PAYMENTS':'RECORD PAYMENT';
 }
 function sync(e){const row=e.target.closest('.pay-row');if(!row)return;const i=Number(row.dataset.i);
  if(e.target.classList.contains('pr-amt'))rows[i].amount=e.target.value;
  if(e.target.classList.contains('pr-date'))rows[i].date=e.target.value;
  updateLive();status.textContent=''}
 f.addEventListener('input',sync);f.addEventListener('change',sync);
 f.addEventListener('click',e=>{
  const mb=e.target.closest('.pay-mode');
  if(mb){const row=mb.closest('.pay-row'),i=Number(row.dataset.i);rows[i].mode=mb.dataset.mode;row.querySelectorAll('.pay-mode').forEach(b=>{const on=b===mb;b.classList.toggle('is-on',on);b.setAttribute('aria-checked',on)});return}
  const act=e.target.closest('[data-act]');if(!act)return;const row=act.closest('.pay-row'),i=Number(row.dataset.i);
  if(act.dataset.act==='remove'){rows.splice(i,1);renderRows();return}
  if(act.dataset.act==='fill'){const others=r2(rows.reduce((t,x,k)=>t+(k===i?0:(Number(x.amount)||0)),0)),rem=Math.max(0,r2(balance-others));rows[i].amount=rem?rem.toFixed(2):'';const inp=row.querySelector('.pr-amt');inp.value=rows[i].amount;updateLive()}
 });
 addBtn.onclick=()=>{if(rows.length>=MAXROWS)return;const rem=Math.max(0,r2(balance-total()));rows.push({amount:rem?rem.toFixed(2):'',mode:'',date:rows[rows.length-1].date||today});renderRows();const last=host.querySelector('.pay-row:last-child .pr-amt');if(last)try{last.focus()}catch(_){}};
 wrap.querySelector('.afv-edit-close').onclick=()=>done(null);wrap.querySelector('.afv-edit-cancel').onclick=()=>done(null);
 wrap.addEventListener('click',e=>{if(e.target===wrap)done(null)});
 function onKey(e){if(e.key==='Escape'){e.stopPropagation();done(null)}}
 document.addEventListener('keydown',onKey,true);
 f.onsubmit=e=>{e.preventDefault();
  for(let i=0;i<rows.length;i++){
   if(!(Number(rows[i].amount)>0)){status.textContent='Enter the amount for payment '+(i+1)+'.';return}
   if(!rows[i].date){status.textContent='Choose the date for payment '+(i+1)+'.';return}
  }
  const t=total();
  if(t>balance+0.005){status.textContent='Total '+afvMoney(t)+' is more than the outstanding '+afvMoney(balance)+'.';return}
  done({lines:rows.map(x=>({amount:Number(x.amount).toFixed(2),mode:x.mode,date:x.date}))});
 };
 renderRows();
 setTimeout(()=>{try{const a=host.querySelector('.pr-amt');a.focus();a.select()}catch(_){}},60);
});}
document.addEventListener('click',async e=>{
 const b=e.target.closest('.mark-paid-btn');if(!b)return;
 const item=window.__afvPendingById[b.dataset.paymentId];if(!item)return;
 b.disabled=true;
 try{
  const v=b.dataset.quick==='1'?{lines:[{amount:Number(item.balance).toFixed(2),mode:item.defaultMode||'',date:localISO()}]}:await afvPayDialog(item);if(!v){b.disabled=false;return}
  b.textContent='SAVING…';
  /* The same payment retried after a failed/timed-out attempt re-uses one request id, so the server can never record it twice. */
  const sig=item.paymentId+'|'+JSON.stringify(v.lines);let rq=window.__afvPayReq;
  if(!rq||rq.sig!==sig||Date.now()-rq.t>600000){rq={sig:sig,t:Date.now(),id:'R'+Date.now().toString(36)+Math.random().toString(36).slice(2,8)};window.__afvPayReq=rq}
  const r=await api({action:'recordPayments',paymentId:item.paymentId,requestId:rq.id,lines:JSON.stringify(v.lines)});
  window.__afvPayReq=null;
  showAFVToast(r.message||'Payment recorded.');await loadPayments();
 }catch(err){b.disabled=false;b.textContent='MARK AS PAID';showAFVToast(err.message,true)}
});
document.addEventListener('click',async e=>{
 const ed=e.target.closest('[data-edit-due]'),sk=e.target.closest('[data-skip-due]'),rm=e.target.closest('[data-remove-due]');if(!ed&&!sk&&!rm)return;
 const btn=ed||sk||rm,id=btn.dataset.editDue||btn.dataset.skipDue||btn.dataset.removeDue,item=window.__afvPendingById[id];if(!item)return;
 if(rm){
  try{
   const c=await afvChoice('Remove this entry?',item.description+' · '+afvMoney(item.amount)+' · dated '+formatDate(item.date)+'. This credit purchase came from the '+(item.type==='GROCERY'?'Grocery':'Other')+' tab. Removing it deletes the pending bill AND that expense record, so it also disappears from reports. Use this only for an entry you did not make or entered by mistake.',[{label:'REMOVE ENTRY',value:'go',cls:'primary-btn'},{label:'CANCEL',value:null,cls:'afv-edit-cancel'}]);
   if(!c)return;btn.disabled=true;const r=await api({action:'removeDue',paymentId:id});showAFVToast(r.message);await loadPayments();
  }catch(x){btn.disabled=false;showAFVToast(x.message,true)}
  return;
 }
 try{
  if(ed){const v=await afvAskAmount('Edit this entry',item.description+' — this changes only this one month. To change every future month, tap the pencil on the item in Recurring.',item.amount);if(!v)return;const r=await api({action:'updateRecurringDue',paymentId:id,amount:String(v)});showAFVToast(r.message)}
  else{const c=await afvChoice('Skip this entry?',item.description+' will be removed from pending and will not be generated again. The recurring item itself keeps running.',[{label:'SKIP ENTRY',value:'go',cls:'primary-btn'},{label:'CANCEL',value:null,cls:'afv-edit-cancel'}]);if(!c)return;const r=await api({action:'skipRecurringDue',paymentId:id});showAFVToast(r.message)}
  await loadPayments();
 }catch(x){showAFVToast(x.message,true)}
});

/* ---------- Payment-mode report + transaction ledger ---------- */
window.__afvReportWhole=false;window.__afvReportSeq=0;
$('paymentReportScopeBtn')?.addEventListener('click',()=>{window.__afvReportWhole=!window.__afvReportWhole;loadPaymentReport()});
async function loadPaymentReport(){
 const host=$('paymentReportBody');if(!host)return;
 const y=Number($('paymentYear').value),whole=!!window.__afvReportWhole,m=whole?0:Number($('paymentMonth').value);
 const label=whole?String(y):$('paymentMonth').selectedOptions[0].textContent+' '+y;
 $('paymentReportHeading').textContent='PAYMENT-MODE REPORT · '+label.toUpperCase();
 const btn=$('paymentReportScopeBtn');if(btn)btn.textContent=whole?'VIEW SELECTED MONTH':'VIEW WHOLE YEAR';
 host.innerHTML='<p class="empty">Loading report…</p>';
 const seq=++window.__afvReportSeq;
 try{const d=await api({action:'paymentReport',year:String(y),month:String(m)});if(seq!==window.__afvReportSeq)return;host.innerHTML=afvReportHtml(d)}
 catch(e){if(seq===window.__afvReportSeq)host.innerHTML='<p class="empty">'+escapeHtml(e.message)+'</p>'}
}
function afvReportHtml(d){
 const e=d.expenses,p=d.duePayments,n=(b,w)=>b.count+' '+w;
 const ent=b=>b.count+' entr'+(b.count===1?'y':'ies'),pay=b=>b.count+' payment'+(b.count===1?'':'s');
 const card=(l,t,s)=>'<article class="stat-card pr-card"><span>'+l+'</span><strong>'+afvMoney(t)+'</strong><small>'+s+'</small></article>';
 let h='<h4 class="pr-sub">EXPENSES · BY EXPENSE DATE</h4><div class="pr-grid">'
  +card('CASH EXPENSES',e.cash.total,ent(e.cash))+card('UPI EXPENSES',e.upi.total,ent(e.upi))+card('CREDIT PURCHASES',e.credit.total,ent(e.credit))+card('NO MODE RECORDED',e.unspecified.total,ent(e.unspecified))+'</div>'
  +'<h4 class="pr-sub">PAYMENTS AGAINST DUES · BY PAYMENT DATE</h4><div class="pr-grid">'
  +card('CASH PAID',p.cash.total,pay(p.cash))+card('UPI PAID',p.upi.total,pay(p.upi))+card('PAID — NO MODE',p.unspecified.total,pay(p.unspecified))+card('TOTAL PAID',p.total,'all modes')+'</div>'
  +'<h4 class="pr-sub">OUTSTANDING · RIGHT NOW</h4><div class="pr-grid">'
  +card('OUTSTANDING CREDIT',d.outstanding.credit.total,d.outstanding.credit.count+' credit bill'+(d.outstanding.credit.count===1?'':'s'))
  +card('PARTIALLY PAID BILLS',d.partial.outstanding,d.partial.count+' bill'+(d.partial.count===1?'':'s')+' · balance left')+'</div>';
 const st=b=>b.status==='PAID'?'<span class="pay-status paid">PAID</span>':'<span class="pay-status partial">PARTIAL · '+afvMoney(b.balance)+' LEFT</span>';
 h+='<h4 class="pr-sub">BILLS PAID IN THIS PERIOD · SPLIT BY MODE</h4><div class="table-wrap grocery-table"><table><thead><tr><th>BILL</th><th>CASH</th><th>UPI</th><th>NO MODE</th><th>PAID</th><th>STATUS</th></tr></thead><tbody>'
  +((d.bills||[]).length?d.bills.map(b=>'<tr><td>'+escapeHtml(b.description)+'<span class="pay-split">Bill '+afvMoney(b.billAmount)+(b.expenseDate?' · dated '+escapeHtml(formatDate(b.expenseDate)):'')+'</span></td><td>'+(b.cash?afvMoney(b.cash):'—')+'</td><td>'+(b.upi?afvMoney(b.upi):'—')+'</td><td>'+(b.unspecified?afvMoney(b.unspecified):'—')+'</td><td><strong>'+afvMoney(b.total)+'</strong></td><td>'+st(b)+'</td></tr>').join(''):'<tr><td colspan="6" class="empty">No payments in this period.</td></tr>')+'</tbody></table></div>';
 if((d.partial.bills||[]).length)h+='<h4 class="pr-sub">PARTIALLY PAID BILLS</h4><div class="table-wrap grocery-table"><table><thead><tr><th>BILL</th><th>BILL AMOUNT</th><th>PAID</th><th>OUTSTANDING</th></tr></thead><tbody>'+d.partial.bills.map(b=>'<tr><td>'+escapeHtml(b.description)+'<span class="pay-split">'+escapeHtml(b.type)+(b.expenseDate?' · '+escapeHtml(formatDate(b.expenseDate)):'')+'</span></td><td>'+afvMoney(b.billAmount)+'</td><td>'+afvMoney(b.paid)+'</td><td><strong>'+afvMoney(b.balance)+'</strong></td></tr>').join('')+'</tbody></table></div>';
 h+='<h4 class="pr-sub">PAYMENT TRANSACTION LEDGER</h4><div class="table-wrap grocery-table"><table><thead><tr><th>PAID ON</th><th>BILL</th><th>MODE</th><th>AMOUNT</th><th>BALANCE AFTER</th><th>STATUS</th></tr></thead><tbody>'
  +((d.transactions||[]).length?d.transactions.map(t=>'<tr><td>'+escapeHtml(formatDate(t.paymentDate))+'</td><td>'+escapeHtml(t.description)+'<span class="pay-split">'+(t.head?escapeHtml(t.head)+(t.sub?' › '+escapeHtml(t.sub):'')+' · ':'')+'Bill '+afvMoney(t.billAmount)+(t.expenseDate?' · dated '+escapeHtml(formatDate(t.expenseDate)):'')+'</span><span class="pay-split pay-id">'+escapeHtml(t.txnId)+' · expense '+escapeHtml(t.expenseId)+'</span></td><td>'+afvModePill(t.mode)+'</td><td>'+afvMoney(t.amount)+'</td><td>'+afvMoney(t.remaining)+'</td><td>'+escapeHtml(t.status)+'</td></tr>').join(''):'<tr><td colspan="6" class="empty">No payment transactions in this period.</td></tr>')+'</tbody></table></div>'
  +'<p class="payment-note">Milk bills and recurring bills are settled through the Payment Centre too, so their payments are included under “payments against dues”.</p>';
 return h;
}

/* Recurring templates + salary advances */
const AFV_ICONS={
 pencil:'<path d="M17 3a2.85 2.83 0 1 1 4 4L7.5 20.5 2 22l1.5-5.5Z"/><path d="m15 5 4 4"/>',
 /* rupee sign inside a counter-clockwise "back in time" arrow = amount change history */
 rupeeHistory:'<path d="M3 12a9 9 0 1 0 2.64-6.36L3 8"/><path d="M3 3v5h5"/><g transform="translate(6.96 6.96) scale(.42)" stroke-width="4.4"><path d="M6 3h12"/><path d="M6 8h12"/><path d="m6 13 8.5 8"/><path d="M6 13h3"/><path d="M9 13c6.667 0 6.667-10 0-10"/></g>',
 skip:'<path d="m5 4 10 8-10 8Z"/><path d="M19 5v14"/>',
 trash:'<path d="M3 6h18"/><path d="M19 6v14a2 2 0 0 1-2 2H7a2 2 0 0 1-2-2V6"/><path d="M8 6V4a2 2 0 0 1 2-2h4a2 2 0 0 1 2 2v2"/><path d="M10 11v6"/><path d="M14 11v6"/>'
};
function afvIcon(n){return '<svg class="afv-ic" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true" focusable="false">'+AFV_ICONS[n]+'</svg>'}
function afvIconBtn(n,label,attrs,extra){return '<button type="button" class="icon-btn" '+(attrs||'')+' aria-label="'+escapeHtml(label)+'" title="'+escapeHtml(label)+'">'+afvIcon(n)+(extra||'')+'</button>'}
function afvModeLabel(m){return m==='CASH'?'Cash':m==='UPI'?'UPI':'Ask every time'}
function renderPaymentTools(recurring,advances){
 const openPanels={};
 document.querySelectorAll('#recurringList .icon-btn[aria-expanded="true"][data-rec-panel]').forEach(b=>{const it=b.closest('.recurring-item');if(it)openPanels[it.dataset.recId]=b.dataset.recPanel});
 $('recurringList').innerHTML=recurring.map(x=>{
  const id=escapeHtml(x.id),opt=(v,l,cur)=>'<option value="'+v+'"'+(v===cur?' selected':'')+'>'+l+'</option>',hist=x.history||[],open=openPanels[x.id]||'';
  return '<div class="recurring-item'+(x.active?'':' is-stopped')+'" data-rec-id="'+id+'">'
   +'<div class="rec-top"><div class="rec-title"><strong>'+escapeHtml(x.name)+'</strong><small>'+afvMoney(x.amount)+' / month · due day '+Number(x.day)+' · from '+(x.startDate?formatDate(x.startDate):'—')+'</small><small>'+(x.paysFor==='PREVIOUS'?'Pays for the previous month':'Pays for the same month')+' · Payment: '+afvModeLabel(x.payMode)+'</small></div>'
   +'<div class="rec-actions"><b class="rec-badge '+(x.active?'on':'off')+'">'+(x.active?'ACTIVE':'STOPPED')+'</b>'
   +afvIconBtn('pencil','Edit settings or change amount','data-rec-panel="edit" aria-expanded="'+(open==='edit')+'"')
   +afvIconBtn('rupeeHistory','Amount change history ('+hist.length+')','data-rec-panel="history" aria-expanded="'+(open==='history')+'"','<span class="icon-count">'+hist.length+'</span>')
   +'<button type="button" class="mini-btn rec-toggle'+(x.active?' danger':'')+'" data-toggle-recurring="'+id+'" data-active="'+(x.active?'1':'0')+'" data-name="'+escapeHtml(x.name)+'">'+(x.active?'STOP':'RESUME')+'</button></div></div>'
   +'<div class="rec-panel" data-panel="edit"'+(open==='edit'?'':' hidden')+'>'
   +'<form class="recurring-settings-form rec-form" data-recurring-id="'+id+'"><label>DUE DAY<input name="day" type="number" min="1" max="31" value="'+Number(x.day)+'"></label>'
   +'<label>PAYS FOR<select name="paysFor">'+opt('SAME','Same month',x.paysFor)+opt('PREVIOUS','Previous month (salary, like milk)',x.paysFor)+'</select></label>'
   +'<label>START DATE<input name="startDate" type="date" value="'+(x.startDate||'')+'"></label>'
   +'<label>PAYMENT MODE<select name="paymentMode">'+opt('','Ask every time',x.payMode)+opt('CASH','Cash',x.payMode)+opt('UPI','UPI',x.payMode)+'</select></label>'
   +'<button class="outline-btn" type="submit">SAVE SETTINGS</button><button class="outline-btn rec-delete" type="button" data-delete-recurring="'+id+'" data-name="'+escapeHtml(x.name)+'" style="color:#a4261a;border-color:#e6b8b3">DELETE ENTRY</button></form>'
   +'<form class="recurring-change-form rec-form" data-recurring-id="'+id+'"><label>NEW MONTHLY AMOUNT<input name="amount" type="number" min="0.01" step="0.01" required placeholder="₹"></label><label>EFFECTIVE FROM<input name="effectiveDate" type="date" required></label><button class="outline-btn" type="submit">CHANGE AMOUNT</button></form></div>'
   +'<div class="rec-panel rec-history" data-panel="history"'+(open==='history'?'':' hidden')+'><h5>AMOUNT CHANGE HISTORY</h5>'+(hist.map(h=>'<p><b>'+afvMoney(h.amount)+'</b> from '+formatDate(h.effectiveDate)+(h.note?' <small>· '+escapeHtml(h.note)+'</small>':'')+'</p>').join('')||'<p>No changes recorded.</p>')+'</div></div>';
 }).join('')||'No recurring templates yet.';
 $('advanceList').innerHTML=advances.map(x=>{
  const active=x.status==='ACTIVE',paidBack=Math.max(0,Number(x.amount)-Number(x.outstanding));
  return '<div class="advance-item"><div class="adv-head"><strong>'+escapeHtml(x.person)+'</strong><b>'+escapeHtml(x.status)+'</b></div><div class="adv-meta">Advance '+afvMoney(x.amount)+(x.date?' on '+formatDate(x.date):'')+' · recovered '+afvMoney(paidBack)+'<br><strong>Outstanding balance '+afvMoney(x.outstanding)+'</strong>'+(active?' · deducts '+afvMoney(x.monthlyDeduction)+' / month · next deduction '+escapeHtml(x.nextDeductionMonth||'—'):'')+'</div>'+(active?'<form class="recurring-change-form adv-deduction-form" data-advance-id="'+escapeHtml(x.id)+'"><label>MONTHLY DEDUCTION (₹)<input name="monthlyDeduction" type="number" min="0.01" step="0.01" required value="'+Number(x.monthlyDeduction).toFixed(2)+'"></label><span></span><button class="outline-btn" type="submit">UPDATE DEDUCTION</button></form>':'')+((x.log||[]).length?'<details class="recurring-history"><summary>DEDUCTIONS MADE ('+x.log.length+')</summary>'+x.log.map(l=>'<p><b>'+afvMoney(l.deducted)+'</b> in '+escapeHtml(l.month)+' · balance '+afvMoney(l.balance)+'</p>').join('')+'</details>':'')+'</div>';
 }).join('')||'No advances yet.';
}
async function refreshPaymentTools(){try{const [r,a]=await Promise.all([api({action:'listRecurring'}),api({action:'listAdvances'})]);renderPaymentTools(r.entries||[],a.entries||[])}catch(e){showAFVToast(e.message,true)}}
$('recurringForm')?.addEventListener('submit',async e=>{e.preventDefault();const f=e.currentTarget,d=Object.fromEntries(new FormData(f));try{const r=await api({action:'saveRecurring',...d});f.reset();afvResetSelects(f);window.__afvPayDefaultsSet=true;afvPaymentDefaults();showAFVToast(r.message||'Recurring obligation saved');await loadRecurringTab()}catch(x){showAFVToast(x.message,true)}});
$('recurringList')?.addEventListener('submit',async e=>{
 const sf=e.target.closest('.recurring-settings-form[data-recurring-id]');
 if(sf){e.preventDefault();const d=Object.fromEntries(new FormData(sf));try{await api({action:'updateRecurring',id:sf.dataset.recurringId,...d});showAFVToast('Recurring settings saved.');await loadRecurringTab();if(!$('paymentsPanel')?.hidden)loadPayments()}catch(x){showAFVToast(x.message,true)}return}
 const f=e.target.closest('.recurring-change-form[data-recurring-id]');if(!f)return;e.preventDefault();const d=Object.fromEntries(new FormData(f));try{await api({action:'changeRecurringAmount',id:f.dataset.recurringId,...d});showAFVToast('New amount and effective date saved.');await loadRecurringTab()}catch(x){showAFVToast(x.message,true)}});
$('recurringList')?.addEventListener('click',e=>{
 const pb=e.target.closest('.icon-btn[data-rec-panel]');if(!pb)return;
 const item=pb.closest('.recurring-item'),want=pb.dataset.recPanel,wasOpen=pb.getAttribute('aria-expanded')==='true';
 item.querySelectorAll('.icon-btn[data-rec-panel]').forEach(x=>x.setAttribute('aria-expanded','false'));
 item.querySelectorAll('.rec-panel').forEach(p=>{p.hidden=true});
 if(!wasOpen){pb.setAttribute('aria-expanded','true');const p=item.querySelector('.rec-panel[data-panel="'+want+'"]');if(p)p.hidden=false}
});
$('recurringList')?.addEventListener('click',async e=>{const d=e.target.closest('[data-delete-recurring]');if(!d)return;
 const c=await afvChoice('Delete '+d.dataset.name+'?','This removes the recurring item and all its unpaid pending entries. If any payment was already made against it, it cannot be deleted — use STOP instead.',[{label:'DELETE',value:'go',cls:'primary-btn'},{label:'CANCEL',value:null,cls:'afv-edit-cancel'}]);
 if(!c)return;d.disabled=true;try{const r=await api({action:'deleteRecurring',id:d.dataset.deleteRecurring});showAFVToast(r.message);await loadRecurringTab();if(!$('paymentsPanel')?.hidden)loadPayments()}catch(x){d.disabled=false;showAFVToast(x.message,true)}});
$('recurringList')?.addEventListener('click',async e=>{const b=e.target.closest('[data-toggle-recurring]');if(!b)return;
 let skip='0';
 if(b.dataset.active==='1'){
  const c=await afvChoice('Stop '+b.dataset.name+'?','Stopping prevents new monthly entries. You can also remove its unpaid pending entries (for example this month’s entry that was generated before you stopped it).',[{label:'STOP AND REMOVE UNPAID',value:'skip',cls:'primary-btn'},{label:'STOP ONLY',value:'stop'},{label:'CANCEL',value:null,cls:'afv-edit-cancel'}]);
  if(!c)return;skip=c==='skip'?'1':'0';
 }
 b.disabled=true;try{const r=await api({action:'toggleRecurring',id:b.dataset.toggleRecurring,skipUnpaid:skip});showAFVToast(r.message);await loadRecurringTab()}catch(x){b.disabled=false;showAFVToast(x.message,true)}});
$('advanceForm')?.addEventListener('submit',async e=>{e.preventDefault();const f=e.currentTarget,d=Object.fromEntries(new FormData(f));try{const r=await api({action:'createAdvance',...d});f.reset();afvResetSelects(f);afvPaymentDefaults();showAFVToast(r.message||'Salary advance saved');await loadRecurringTab()}catch(x){showAFVToast(x.message,true)}});
$('advanceList')?.addEventListener('submit',async e=>{const f=e.target.closest('.adv-deduction-form');if(!f)return;e.preventDefault();try{const r=await api({action:'updateAdvance',id:f.dataset.advanceId,monthlyDeduction:f.elements.monthlyDeduction.value});showAFVToast(r.message);await loadRecurringTab()}catch(x){showAFVToast(x.message,true)}});

/* =====================================================================
   GROCERY HEADS (v84) — Head / Sub-head / Sub-sub-head with add, rename, delete
   ===================================================================== */
let groceryHeads=[{name:'Vegetables',subheads:[]},{name:'Fruits',subheads:[]},{name:'Groceries',subheads:[]},{name:'Household',subheads:[]},{name:'Other',subheads:[]}];
function groceryStatus(msg,error=false){const el=$('groceryHeadStatus');if(el){el.textContent=msg;el.classList.toggle('error',!!error)}}
function afvOptHtml(arr,sel,blank){return (blank!==undefined?'<option value="">'+escapeHtml(blank)+'</option>':'')+arr.map(v=>'<option value="'+escapeHtml(v)+'"'+(v===sel?' selected':'')+'>'+escapeHtml(v)+'</option>').join('')}
function afvSetGroceryHead(name){if(groceryHeads.some(h=>h.name===name)){$('expenseCategory').value=name;groceryFillSub('expense')}}
/* three cascading selects: prefix is "expense" (Grocery tab) or "manual" (voice tab manual entry) */
function groceryIds(prefix){return prefix==='manual'?{h:'manualCategory',s:'manualSubcategory',ss:'manualSubsubcategory',deep:'manualDeepHost'}:{h:'expenseCategory',s:'expenseSubcategory',ss:'expenseSubsubcategory',deep:'expenseDeepHost'}}
function groceryFillSub(prefix,keepSub,keepSubsub,keepSss){
 const id=groceryIds(prefix),H=$(id.h),S=$(id.s);if(!H||!S)return;
 const h=groceryHeads.find(x=>x.name===H.value),arr=h?h.subheads.map(x=>x.name):[];
 S.innerHTML=afvOptHtml(arr,keepSub||'','None');afvShowLevel(S,arr.length>0);groceryFillSubsub(prefix,keepSubsub,keepSss);
}
function groceryFillSubsub(prefix,keep,keepSss){
 const id=groceryIds(prefix),H=$(id.h),S=$(id.s),SS=$(id.ss);if(!H||!S||!SS)return;
 const h=groceryHeads.find(x=>x.name===H.value),sb=h&&h.subheads.find(x=>x.name===S.value),arr=sb?sb.subsubheads:[];
 SS.innerHTML=afvOptHtml(arr,keep||'','None');afvShowLevel(SS,arr.length>0);groceryFillDeep(prefix,keepSss);
}
/* v98 — DYNAMIC LEVELS: after the sub-sub-head, a new dropdown appears for every level that has items (4, 5, 6 …) */
const AFV_DEEP_SEP=' › ';
function afvPathSplit(s){return Array.isArray(s)?s.slice():String(s||'').split('›').map(x=>x.trim()).filter(Boolean)}
function afvDeepLabel(d){return d===4?'SUB-SUB-SUB-HEAD (OPTIONAL)':'LEVEL '+d+' (OPTIONAL)'}
function afvDeepNodes(heads,head,sub,subsub){const h=(heads||[]).find(x=>x.name===head),sb=h&&(h.subheads||[]).find(x=>(typeof x==='string'?x:x.name)===sub);return (sb&&sb.deep&&sb.deep[subsub])||[]}
function afvDeepNodeAt(nodes,names){let level=nodes||[],node=null;for(const n of names){node=level.find(x=>x.name===n);if(!node)return null;level=node.children||[]}return node}
function afvDeepEnsure(nodes,names){const copy=JSON.parse(JSON.stringify(nodes||[]));let level=copy;names.forEach(n=>{let f=level.find(x=>x.name===n);if(!f){f={name:n,children:[]};level.push(f)}level=f.children});return copy}
function afvDeepPath(host){const out=[];if(!host)return out;for(const s of host.querySelectorAll('select[data-deep-depth]')){if(!s.value)break;out.push(s.value)}return out}
function afvDeepValue(host){return afvDeepPath(host).join(AFV_DEEP_SEP)}
function afvDeepRender(host,nodes,selected,mode){
 if(!host)return;host._nodes=nodes||[];host._mode=mode||'form';host.innerHTML='';
 let level=host._nodes,depth=4;const sel=afvPathSplit(selected);
 while(level&&level.length){
  const cur=sel[depth-4]||'',w=document.createElement(host._mode==='edit'?'label':'div');
  w.className=host._mode==='edit'?'':'form-field full';
  const text=host._mode==='edit'?afvDeepLabel(depth).replace(' (OPTIONAL)',''):afvDeepLabel(depth);
  w.innerHTML=(host._mode==='edit'?text:'<label>'+text+'</label>')+'<select data-deep-depth="'+depth+'">'+afvOptHtml(level.map(n=>n.name),cur,'None')+'</select>';
  w.querySelector('select').addEventListener('change',e=>{const d=+e.target.dataset.deepDepth,keep=afvDeepPath(host).slice(0,d-4);if(e.target.value)keep.push(e.target.value);afvDeepRender(host,host._nodes,keep,host._mode);host.dispatchEvent(new CustomEvent('afvdeep',{bubbles:true}))});
  host.appendChild(w);
  const chosen=level.find(n=>n.name===cur);if(!chosen)break;level=chosen.children||[];depth++;
 }
}
function groceryFillDeep(prefix,keep){
 const id=groceryIds(prefix),H=$(id.h),S=$(id.s),SS=$(id.ss),host=$(id.deep);if(!host||!H||!S||!SS)return;
 afvDeepRender(host,SS.value?afvDeepNodes(groceryHeads,H.value,S.value,SS.value):[],keep);groceryDeepTarget();
}
function groceryDeepTarget(){
 const el=$('groceryDeepTarget');if(!el)return;
 const parts=[$('expenseCategory')?.value,$('expenseSubcategory')?.value,$('expenseSubsubcategory')?.value].concat(afvDeepPath($('expenseDeepHost'))).filter(Boolean);
 el.textContent=$('expenseSubsubcategory')?.value?'NEW LEVEL UNDER: '+parts.join(AFV_DEEP_SEP):'NEW LEVEL — FIRST CHOOSE A HEAD, SUB-HEAD AND SUB-SUB-HEAD ABOVE';
}

function populateGrocerySelects(){
 ['expense','manual'].forEach(prefix=>{
  const id=groceryIds(prefix),H=$(id.h),S=$(id.s),SS=$(id.ss);if(!H)return;
  const keepSSS=afvDeepPath($(id.deep)),keepH=H.value,keepS=S?S.value:'',keepSS=SS?SS.value:'',names=groceryHeads.map(x=>x.name);
  H.innerHTML=afvOptHtml(names,keepH);
  if(names.indexOf(keepH)>=0)H.value=keepH;
  groceryFillSub(prefix,keepS,keepSS,keepSSS);
 });
}
async function loadGroceryHeads(freshData=null){
 try{const d=freshData||await api({action:'grocerySetup'});groceryHeads=d.heads||[];populateGrocerySelects()}
 catch(e){groceryStatus(e.message,true)}
}
['expense','manual'].forEach(prefix=>{const id=groceryIds(prefix);$(id.h)?.addEventListener('change',()=>groceryFillSub(prefix));$(id.s)?.addEventListener('change',()=>groceryFillSubsub(prefix));$(id.ss)?.addEventListener('change',()=>groceryFillDeep(prefix))});
$('addGroceryHeadBtn')?.addEventListener('click',async()=>{
 const name=$('newGroceryHeadName').value.trim();if(!name){groceryStatus('Enter a new grocery head, for example Raja Mama Shop.',true);return}
 try{await api({action:'addGroceryHead',name});$('newGroceryHeadName').value='';await loadGroceryHeads();$('expenseCategory').value=name;groceryFillSub('expense');groceryStatus('Grocery head created: '+name)}catch(e){groceryStatus(e.message,true)}
});
$('addGrocerySubheadBtn')?.addEventListener('click',async()=>{
 const head=$('expenseCategory').value,name=$('newGrocerySubheadName').value.trim();if(!head||!name){groceryStatus('Choose a grocery head above, then enter the sub-head.',true);return}
 try{await api({action:'addGrocerySubhead',head,name});$('newGrocerySubheadName').value='';await loadGroceryHeads();$('expenseCategory').value=head;groceryFillSub('expense',name);groceryStatus('Sub-head created under '+head)}catch(e){groceryStatus(e.message,true)}
});
$('addGrocerySubsubheadBtn')?.addEventListener('click',async()=>{
 const head=$('expenseCategory').value,subhead=$('expenseSubcategory').value,name=$('newGrocerySubsubheadName').value.trim();
 if(!head||!subhead||!name){groceryStatus('Choose a grocery head and sub-head above, then enter the sub-sub-head.',true);return}
 try{await api({action:'addGrocerySubsubhead',head,subhead,name});$('newGrocerySubsubheadName').value='';await loadGroceryHeads();$('expenseCategory').value=head;groceryFillSub('expense',subhead,name);groceryStatus('Sub-sub-head created.')}catch(e){groceryStatus(e.message,true)}
});
$('expenseDeepHost')?.addEventListener('afvdeep',groceryDeepTarget);
['expenseCategory','expenseSubcategory','expenseSubsubcategory'].forEach(i=>$(i)?.addEventListener('change',groceryDeepTarget));
$('addGroceryDeepBtn')?.addEventListener('click',async()=>{
 const head=$('expenseCategory').value,subhead=$('expenseSubcategory').value,subsubhead=$('expenseSubsubcategory').value,path=afvDeepPath($('expenseDeepHost')),name=$('newGroceryDeepName').value.trim();
 if(!head||!subhead||!subsubhead||!name){groceryStatus('Choose a grocery head, sub-head and sub-sub-head above, then type the new level.',true);return}
 try{await api({action:'addGroceryDeep',head,subhead,subsubhead,path:path.join(AFV_DEEP_SEP),name});$('newGroceryDeepName').value='';await loadGroceryHeads();$('expenseCategory').value=head;groceryFillSub('expense',subhead,subsubhead,path);groceryStatus('Added “'+name+'”. Pick it in the new dropdown to add another level under it.')}catch(e){groceryStatus(e.message,true)}
});
loadGroceryHeads();

/* =====================================================================
   CATEGORY EDITOR — Head / Sub-head / Sub-sub-head (v79)
   ===================================================================== */
function afvConfirm(title,message,okLabel){return AFVDialog.confirm(title,message,okLabel,{danger:/delet|remov/i.test(title+' '+(okLabel||''))})}
let afvCatEditorEl=null,afvCatScope='other';
const AFV_CAT={other:{setup:'otherSetup',head:'addOtherHead',sub:'addOtherSubhead',subsub:'addOtherSubsubhead',deep:'addOtherDeep',rename:'renameOtherCategory',del:'deleteOtherCategory',noun:'expense'},
 grocery:{setup:'grocerySetup',head:'addGroceryHead',sub:'addGrocerySubhead',subsub:'addGrocerySubsubhead',deep:'addGroceryDeep',rename:'renameGroceryCategory',del:'deleteGroceryCategory',noun:'grocery expense'}};
function afvCatHeads(){return afvCatScope==='grocery'?groceryHeads:otherHeads}
function afvCatStatus(msg,error=false){const el=afvCatEditorEl&&afvCatEditorEl.querySelector('.cat-status');if(el){el.textContent=msg;el.classList.toggle('error',error)}}
async function afvCatReload(){
 const d=await api({action:AFV_CAT[afvCatScope].setup});if(afvCatScope==='grocery'){groceryHeads=d.heads||[];populateGrocerySelects()}else{otherHeads=d.heads||[];populateHeadSelects();fillExpenseFilterOptions()}afvRenderCatTree();
}
function afvCatNode(level,name,attrs){
 const tag=level===1?'MAIN CATEGORY':level===2?'SUBCATEGORY':level===3?'SUB-SUBCATEGORY':level===4?'SUB-SUB-SUBCATEGORY':'LEVEL '+level;
 return '<div class="cat-node cat-level-'+level+'" '+attrs+'><span class="cat-name"><span class="cat-tag">'+tag+'</span><span class="cat-label">'+escapeHtml(name)+'</span></span><span class="cat-actions"><button type="button" class="mini-btn" data-cat-act="rename">RENAME</button><button type="button" class="mini-btn danger" data-cat-act="delete">DELETE</button></span></div>';
}
function afvRenderCatTree(){
 if(!afvCatEditorEl)return;const host=afvCatEditorEl.querySelector('.cat-tree');
 host.innerHTML=afvCatHeads().map(h=>{
  const hAttr='data-level="head" data-head="'+escapeHtml(h.name)+'"';
  let html=afvCatNode(1,h.name,hAttr);
  (h.subheads||[]).map(sb=>typeof sb==='string'?{name:sb,subsubheads:[]}:sb).forEach(sb=>{
   const sAttr='data-level="sub" data-head="'+escapeHtml(h.name)+'" data-sub="'+escapeHtml(sb.name)+'"';
   html+=afvCatNode(2,sb.name,sAttr);
   (sb.subsubheads||[]).forEach(ss=>{const base='data-head="'+escapeHtml(h.name)+'" data-sub="'+escapeHtml(sb.name)+'" data-subsub="'+escapeHtml(ss)+'"';html+=afvCatNode(3,ss,'data-level="subsub" '+base);
    const walk=(arr,pre,lvl)=>{(arr||[]).forEach(nd=>{const pth=pre.concat([nd.name]);html+=afvCatNode(lvl,nd.name,'data-level="deep" '+base+' data-path="'+escapeHtml(pth.join(AFV_DEEP_SEP))+'"');if(lvl<8)walk(nd.children,pth,lvl+1)});if(lvl<=8)html+='<div class="cat-add-row l'+lvl+'"><input placeholder="Add level '+lvl+(pre.length?' under '+escapeHtml(pre[pre.length-1]):' under '+escapeHtml(ss))+'" maxlength="60" data-add-level="deep" '+base+' data-path="'+escapeHtml(pre.join(AFV_DEEP_SEP))+'"><button type="button" class="mini-btn" data-cat-act="add">ADD</button></div>'};
    walk((sb.deep||{})[ss],[],4)});
   html+='<div class="cat-add-row l3"><input placeholder="Add sub-subcategory under '+escapeHtml(sb.name)+'" maxlength="60" data-add-level="subsub" data-head="'+escapeHtml(h.name)+'" data-sub="'+escapeHtml(sb.name)+'"><button type="button" class="mini-btn" data-cat-act="add">ADD</button></div>';
  });
  html+='<div class="cat-add-row l2"><input placeholder="Add subcategory under '+escapeHtml(h.name)+'" maxlength="60" data-add-level="sub" data-head="'+escapeHtml(h.name)+'"><button type="button" class="mini-btn" data-cat-act="add">ADD</button></div>';
  return '<div class="cat-group">'+html+'</div>';
 }).join('')||'<p class="modal-note">No categories yet. Add your first main category below.</p>';
}
function afvOpenCatEditor(scope){
 if(afvCatEditorEl)afvCatEditorEl.remove();afvCatScope=scope==='grocery'?'grocery':'other';
 const o=document.createElement('div');o.className='afv-edit-overlay';
 o.innerHTML='<div class="afv-edit-card cat-editor-card" role="dialog" aria-modal="true" aria-labelledby="catEditTitle"><button type="button" class="afv-edit-close" aria-label="Close">×</button><p class="eyebrow">CATEGORY EDITOR</p><h2 id="catEditTitle">Head · Sub-head · Sub-sub-head · and deeper</h2><p class="afv-edit-note">Renaming updates every saved expense that uses the category. A category that still has saved expenses cannot be deleted.</p><div class="cat-add-row" style="margin:0 0 14px"><input placeholder="Add new main category" maxlength="50" data-add-level="head"><button type="button" class="mini-btn" data-cat-act="add">ADD</button></div><div class="cat-tree"></div><p class="cat-status" role="status"></p><div class="afv-edit-actions"><button type="button" class="afv-edit-save cat-done">DONE</button></div></div>';
 document.body.appendChild(o);afvCatEditorEl=o;
 const close=()=>{o.remove();afvCatEditorEl=null;if(afvCatScope==='grocery'){loadGroceryHeads();loadGrocery()}else{loadOtherHeads();loadOtherExpenses()}};
 o.querySelector('.afv-edit-close').onclick=close;o.querySelector('.cat-done').onclick=close;o.addEventListener('click',e=>{if(e.target===o)close()});
 o.addEventListener('click',afvCatClick);
 o.addEventListener('keydown',e=>{if(e.key==='Enter'&&e.target.matches('input')){e.preventDefault();const row=e.target.closest('.cat-add-row,.cat-node');const btn=row&&row.querySelector('[data-cat-act="add"],[data-cat-act="save"]');if(btn)btn.click()}else if(e.key==='Escape'&&e.target.matches('.cat-rename-input'))afvRenderCatTree()});
 afvRenderCatTree();afvCatReload().catch(e=>afvCatStatus(e.message,true));
}
async function afvCatClick(e){
 const btn=e.target.closest('[data-cat-act]');if(!btn)return;const act=btn.dataset.catAct;
 try{
  if(act==='add'){
   const row=btn.closest('.cat-add-row'),inp=row.querySelector('input'),name=inp.value.trim(),lv=inp.dataset.addLevel;if(!name){afvCatStatus('Type a name first.',true);return}
   btn.disabled=true;
   const A=AFV_CAT[afvCatScope];
   if(lv==='head')await api({action:A.head,name});
   else if(lv==='sub')await api({action:A.sub,head:inp.dataset.head,name});
   else if(lv==='deep')await api({action:A.deep,head:inp.dataset.head,subhead:inp.dataset.sub,subsubhead:inp.dataset.subsub,path:inp.dataset.path||'',name});
   else await api({action:A.subsub,head:inp.dataset.head,subhead:inp.dataset.sub,name});
   afvCatStatus('Added “'+name+'”.');await afvCatReload();return;
  }
  const node=btn.closest('.cat-node');if(!node)return;
  const level=node.dataset.level,head=node.dataset.head||'',sub=node.dataset.sub||'',subsub=node.dataset.subsub||'',path=node.dataset.path||'';
  const current=level==='head'?head:level==='sub'?sub:level==='subsub'?subsub:afvPathSplit(path).pop();
  if(act==='rename'){
   const label=node.querySelector('.cat-label');
   node.querySelector('.cat-name').innerHTML='<input class="cat-rename-input" maxlength="'+(level==='head'?50:60)+'" value="'+escapeHtml(current)+'" aria-label="New name">';
   node.querySelector('.cat-actions').innerHTML='<button type="button" class="mini-btn" data-cat-act="save">SAVE</button><button type="button" class="mini-btn" data-cat-act="cancel">CANCEL</button>';
   const i=node.querySelector('input');i.focus();i.select();return;
  }
  if(act==='cancel'){afvRenderCatTree();return}
  if(act==='save'){
   const newName=node.querySelector('input').value.trim();if(!newName){afvCatStatus('Enter a name.',true);return}
   if(newName===current){afvRenderCatTree();return}
   btn.disabled=true;afvCatStatus('Renaming and updating saved expenses…');
   const r=await api({action:AFV_CAT[afvCatScope].rename,level,head,subhead:sub,subsubhead:subsub,path,newName});
   afvCatStatus(r.message||'Renamed.');await afvCatReload();return;
  }
  if(act==='delete'){
   const what=level==='head'?'the main category “'+head+'” and all its subcategories':level==='sub'?'the subcategory “'+sub+'” and its sub-subcategories':level==='deep'?'the level “'+current+'” and everything under it':'the sub-subcategory “'+subsub+'” and its sub-sub-subcategories';
   if(!(await afvConfirm('Delete category?','This removes '+what+' from your setup list. Saved expenses are never deleted; a category still used by saved expenses will be refused.','DELETE')))return;
   afvCatStatus('Deleting…');await api({action:AFV_CAT[afvCatScope].del,level,head,subhead:sub,subsubhead:subsub,path});
   afvCatStatus('Category deleted.');await afvCatReload();
  }
 }catch(err){afvCatStatus(err.message,true);btn.disabled=false}
}

/* v92 — arrange heads/sub-heads into the clean structure: preview first, then apply */
$('applyCleanStructureBtn')?.addEventListener('click',async()=>{
 const b=$('applyCleanStructureBtn');b.disabled=true;
 try{
  const pv=await api({action:'applyCleanStructure',migrate:'1',dry:'1'});
  const mv=Object.entries(pv.moves||{}).sort((a,c)=>c[1]-a[1]),sk=Object.entries(pv.skipped||{}).reduce((n,[,v])=>n+v,0);
  const details=mv.slice(0,5).map(([k,v])=>[k,String(v)]);if(mv.length>5)details.push(['AND MORE',(mv.length-5)+' other groups']);details.push(['TOTAL RE-FILED',String(pv.moved||0)+' entries']);if(sk)details.push(['LEFT AS THEY ARE',sk+' salary / bills entries']);
  const go=await AFVDialog.show({kind:'confirm',icon:'warn',eyebrow:'CONFIRM ACTION',title:'Arrange heads & sub-heads?',message:'Adds your clean heads and sub-heads, re-files the old entries below and removes emptied old grocery sub-heads. No entry is deleted.',details,cancelValue:false,actions:[{label:'CANCEL',value:false,variant:'ghost'},{label:'APPLY',value:true,variant:'primary'}]}).result;
  if(!go)return;
  const r=await api({action:'applyCleanStructure',migrate:'1',dry:'0'});
  await Promise.all([loadOtherHeads(),loadGroceryHeads()]);if(typeof loadOtherExpenses==='function')loadOtherExpenses();if(typeof loadGrocery==='function')loadGrocery();afvAnalyticsLoaded=false;
  showAFVToast('Done. '+r.added+' added, '+r.moved+' entries re-filed, '+(r.removed||0)+' old grocery heads/sub-heads removed.');
 }catch(e){showAFVToast(e.message,true)}finally{b.disabled=false}
});
$('openCatEditor')?.addEventListener('click',()=>afvOpenCatEditor('other'));
$('openGroceryCatEditor')?.addEventListener('click',()=>afvOpenCatEditor('grocery'));


/* =====================================================================
   v85 — optional Cash + UPI split on every expense form
   ===================================================================== */
const AFV_SPLIT_FORMS={manualPaymentMode:'manualAmount',groceryPaymentMode:'expenseAmount',otherPaymentMode:'otherAmount'};
function afvSplitMoney(n){return '₹'+(Number(n)||0).toLocaleString('en-IN',{minimumFractionDigits:0,maximumFractionDigits:2})}
function afvSplitNums(id){return{cash:Number($(id+'SplitCash')?.value)||0,upi:Number($(id+'SplitUpi')?.value)||0,amount:Number($(AFV_SPLIT_FORMS[id])?.value)||0}}
function afvSplitActive(id){const p=$(id+'SplitPanel');if(!p||p.hidden)return false;const n=afvSplitNums(id);return n.cash>0||n.upi>0}
function afvSplitUpdate(id){const n=afvSplitNums(id),note=$(id+'SplitNote');if(!note)return;const paid=Math.round((n.cash+n.upi)*100)/100,rest=Math.round((n.amount-paid)*100)/100;note.classList.remove('error');
 if(!(n.cash>0||n.upi>0)){note.textContent='Enter the Cash and/or UPI part. Anything not entered stays “not specified”.';return}
 if(n.amount>0&&rest<-0.004){note.textContent='Cash '+afvSplitMoney(n.cash)+' + UPI '+afvSplitMoney(n.upi)+' is more than the amount '+afvSplitMoney(n.amount)+'.';note.classList.add('error');return}
 note.textContent='Cash '+afvSplitMoney(n.cash)+' + UPI '+afvSplitMoney(n.upi)+' = '+afvSplitMoney(paid)+(n.amount>0?(rest>0.004?' · '+afvSplitMoney(rest)+' not specified':' · fully allocated'):'')}
function afvSplitOpen(id,open){const panel=$(id+'SplitPanel'),btn=$(id+'SplitBtn');if(!panel)return;panel.hidden=!open;btn.setAttribute('aria-expanded',String(open));
 btn.textContent=open?'✕ REMOVE SPLIT':'＋ SPLIT BETWEEN CASH & UPI (OPTIONAL)';
 if(open){const sel=$(id);if(sel&&sel.value){sel.value='';sel.dispatchEvent(new Event('change',{bubbles:true}))}afvSplitUpdate(id)}else{$(id+'SplitCash').value='';$(id+'SplitUpi').value=''}}
function afvSplitReset(id){afvSplitOpen(id,false)}
function afvSplitParams(id){if(!afvSplitActive(id))return{};const n=afvSplitNums(id);
 if(n.amount>0&&n.cash+n.upi>n.amount+0.004)throw new Error('Cash + UPI ('+afvSplitMoney(n.cash+n.upi)+') is more than the amount ('+afvSplitMoney(n.amount)+').');
 return{splitCash:String(n.cash),splitUpi:String(n.upi)}}
function afvInitSplit(id){const sel=$(id);if(!sel||$(id+'SplitBtn'))return;const field=sel.closest('.form-field');if(!field)return;field.classList.add('full');
 field.insertAdjacentHTML('beforeend','<button type="button" class="mini-btn split-toggle" id="'+id+'SplitBtn" aria-expanded="false">＋ SPLIT BETWEEN CASH & UPI (OPTIONAL)</button>'
  +'<div class="split-panel" id="'+id+'SplitPanel" hidden><div class="split-grid"><label>CASH (₹)<input type="number" inputmode="decimal" min="0" step="0.01" id="'+id+'SplitCash" placeholder="e.g. 700"></label><label>UPI (₹)<input type="number" inputmode="decimal" min="0" step="0.01" id="'+id+'SplitUpi" placeholder="e.g. 300"></label></div><p class="split-note" id="'+id+'SplitNote"></p></div>');
 $(id+'SplitBtn').addEventListener('click',()=>afvSplitOpen(id,$(id+'SplitPanel').hidden));
 [id+'SplitCash',id+'SplitUpi',AFV_SPLIT_FORMS[id]].forEach(x=>$(x)&&$(x).addEventListener('input',()=>afvSplitUpdate(id)));
 sel.addEventListener('change',()=>{if(sel.value&&!$(id+'SplitPanel').hidden)afvSplitOpen(id,false)})}
Object.keys(AFV_SPLIT_FORMS).forEach(afvInitSplit);

/* =====================================================================
   v85 — PDF straight from Advanced Analytics (same filters as the screen)
   ===================================================================== */
function afvAnalyticsPdfParams(){const g=id=>$(id).value;return{action:'pdfAnalytics',mode:g('analyticsMode'),year:g('analyticsYear'),month:g('analyticsMonth'),start:g('analyticsStart'),end:g('analyticsEnd'),type:g('analyticsType'),category:g('analyticsCategory'),subcategory:g('analyticsSubcategory'),subsubcategory:g('analyticsSubsubcategory'),q:g('analyticsSearch').trim(),min:g('analyticsMin'),max:g('analyticsMax')}}
async function runAnalyticsPdf(){
 if(afvPdfBusy||Date.now()-afvPdfLastEnd<1200)return;
 const st=$('analyticsStatus'),params=afvAnalyticsPdfParams();st.classList.remove('error');
 if(params.mode==='range'&&(!params.start||!params.end||params.start>params.end)){st.textContent='CHOOSE A VALID DATE RANGE';st.classList.add('error');return}
 const btns=['analyticsPdfBtn','intelPdf'].map(i=>$(i)).filter(Boolean),period=afvAnalyticsPeriod().label;
 afvPdfBusy=true;btns.forEach(b=>{b.disabled=true;b.setAttribute('aria-busy','true')});st.textContent='GENERATING PDF FROM GOOGLE SHEETS…';
 const dlg=AFVDialog.show({kind:'loading',icon:'doc',eyebrow:'AFV AI ANALYTICS',title:'GENERATING YOUR REPORT',message:'Applying your analytics filters and building the PDF. Large periods can take a minute — please keep this screen open.',details:[['PERIOD',period]],progress:4,dismissable:false});
 let pct=4;const timer=setInterval(()=>{pct+=(88-pct)*.04;dlg.update({progress:pct})},300);let info=null,failure=null;
 try{
  const d=await api(params);
  if(!d||!d.base64)throw new Error(d?.error||'The Apps Script backend did not return PDF data.');
  const enc=String(d.base64).replace(/^data:application\/pdf;base64,/i,'').replace(/\s/g,'');let bin;try{bin=atob(enc)}catch(_){throw new Error('The PDF response was not valid base64.')}
  if(bin.length<100||bin.slice(0,5)!=='%PDF-')throw new Error('The server response is not a valid PDF. Check the deployed Apps Script version.');
  const bytes=new Uint8Array(bin.length);for(let i=0;i<bin.length;i++)bytes[i]=bin.charCodeAt(i);
  const blob=new Blob([bytes],{type:'application/pdf'}),url=URL.createObjectURL(blob),fileName=afvPdfFileName(d.filename,'Analytics',params.month,params.year),a=document.createElement('a');
  a.href=url;a.download=fileName;a.style.display='none';document.body.appendChild(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(url),120000);
  info={fileName,size:blob.size,records:Number(d.recordCount||0),total:Number(d.total||0)};
 }catch(e){failure=e}
 clearInterval(timer);
 if(failure){st.textContent='PDF FAILED: '+(failure.message||failure);st.classList.add('error');
  dlg.update({kind:'error',icon:'error',eyebrow:'REPORT FAILED',title:'COULD NOT CREATE REPORT',message:afvPdfErrorText(failure),details:[['DETAILS',String(failure.message||failure).slice(0,160)]],progress:null,cancelValue:false,dismissable:true,actions:[{label:'CLOSE',value:false,variant:'ghost'},{label:'RETRY',value:'retry',variant:'primary'}]});
  dlg.result.then(v=>{if(v==='retry')setTimeout(runAnalyticsPdf,0)});
 }else{st.textContent='PDF DOWNLOADED · '+info.records+' RECORD(S) · TOTAL '+afvAnalyticsMoney(info.total);dlg.update({progress:100});await new Promise(r=>setTimeout(r,300));
  dlg.update({kind:'success',icon:'success',eyebrow:'AFV AI ANALYTICS',title:'REPORT READY',message:'Your analytics PDF is ready and the download has started.',details:[['FILE',info.fileName],['SIZE',afvFileSize(info.size)],['RECORDS',String(info.records)],['TOTAL',afvAnalyticsMoney(info.total)]],progress:null,cancelValue:true,dismissable:true,actions:[{label:'CLOSE',value:true,variant:'primary'}]});}
 afvPdfBusy=false;afvPdfLastEnd=Date.now();btns.forEach(b=>{b.disabled=false;b.removeAttribute('aria-busy')});
}
$('analyticsPdfBtn')?.addEventListener('click',runAnalyticsPdf);$('intelPdf')?.addEventListener('click',runAnalyticsPdf);

/* v85b — a loading / empty row must span the full width of its table, whatever colspan it was written with. */
(function(){
 function fix(root){(root.querySelectorAll?root.querySelectorAll('td.empty[colspan]'):[]).forEach(td=>{
  const t=td.closest('table');if(!t)return;const hr=t.tHead&&t.tHead.rows[0];if(!hr)return;
  let n=0;[...hr.cells].forEach(c=>n+=c.colSpan||1);if(n&&Number(td.getAttribute('colspan'))!==n)td.setAttribute('colspan',n)})}
 fix(document);
 new MutationObserver(ms=>{for(const m of ms)for(const n of m.addedNodes){if(n.nodeType!==1)continue;if(n.matches&&n.matches('td.empty[colspan]'))fix(n.closest('table')||document);else fix(n)}}).observe(document.body,{childList:true,subtree:true});
})();

/* ================================================================================================
   v89 — UX layer
   1. Every button answers the instant it is tapped (press effect + spinner + "Saving…" pill + top bar).
   2. No double entry: a button that is busy ignores further taps, and while any save is in flight
      every other action button is held until it finishes.
   3. The Android/phone back button never exits the app: it closes dialogs/menus, then goes back one
      screen, then simply stays. The app is closed only from the recent-apps screen.
   4. Returning from recent apps (or a browser that discarded the page) puts you back exactly where you
      were: same screen, same filters, same half-typed forms, same unsaved voice drafts, same scroll.
   ================================================================================================ */
(function(){
 'use strict';
 const WRITE_RE=/^(save|update|delete|add|remove|record|create|change|toggle|skip|rename|edit|mark)/i;
 const isWrite=a=>a==='rate'||WRITE_RE.test(String(a||''));
 const BTN='button,[role="button"],input[type="button"],input[type="submit"]';
 /* taps that must always work and never show a spinner: navigation, dropdowns, open/close toggles, mic, dialog close */
 const FREE='.tab,#menuToggle,[aria-expanded],.afv-control-trigger,.afv-control-menu button,.afv-date-panel button,.modal-close,.afv-edit-close,.afv-edit-cancel,.afvd-btn,#micBtn,#groceryMicBtn,#otherMicBtn,[data-afv-free]';
 let pending=0,writes=0,lastEnd=0,lastClick=null,lastWarn=0,fromBack=false;
 const busy=new Map(),locks=new WeakMap();
 window.__afvTouched=false;
 const touched=()=>{window.__afvTouched=true};
 ['pointerdown','keydown','touchstart','wheel'].forEach(t=>window.addEventListener(t,e=>{if(e.isTrusted)touched()},{passive:true,capture:true}));

 /* ---------- indicators ---------- */
 let bar=null,pill=null,pillTimer=null;
 function ensureUI(){
  if(bar||!document.body)return;
  bar=document.createElement('div');bar.className='afv-topbar';bar.setAttribute('aria-hidden','true');bar.innerHTML='<i></i>';
  pill=document.createElement('div');pill.className='afv-busy-pill';pill.setAttribute('role','status');pill.setAttribute('aria-live','polite');pill.innerHTML='<span class="afv-spin-sm"></span><b></b>';
  document.body.appendChild(bar);document.body.appendChild(pill);
 }
 function showPill(text,mode){ensureUI();clearTimeout(pillTimer);pill.querySelector('b').textContent=text;pill.className='afv-busy-pill is-on'+(mode?' '+mode:'')}
 function hidePill(){if(pill)pill.classList.remove('is-on')}
 function flash(text,mode){showPill(text,mode);pillTimer=setTimeout(()=>{if(!writes)hidePill()},mode==='is-bad'?2600:1100)}
 function render(){
  ensureUI();if(!bar)return;
  const root=document.documentElement;
  bar.classList.toggle('is-on',pending>0);
  root.classList.toggle('afv-working',pending>0);root.classList.toggle('afv-saving',writes>0);
  if(writes>0)showPill('Saving… please wait');
 }

 /* ---------- busy buttons ---------- */
 function markBusy(btn,write){
  if(!btn||busy.has(btn)||btn.matches(FREE))return;
  busy.set(btn,{t:Date.now(),write});
  btn.classList.add('afv-busy');btn.setAttribute('aria-busy','true');
 }
 function release(btn){
  if(!busy.delete(btn))return;
  btn.classList.remove('afv-busy');if(btn.isConnected)btn.removeAttribute('aria-busy');
 }
 setInterval(()=>{
  if(!busy.size)return;
  const now=Date.now();
  busy.forEach((rec,btn)=>{
   const idle=pending===0&&now-lastEnd>(rec.write?450:200)&&now-rec.t>500;
   if(idle||now-rec.t>90000||!btn.isConnected)release(btn);
  });
 },120);

 /* ---------- called by apiNetwork() for every real request ---------- */
 window.afvBusyTrack=function(action,promise){
  const w=isWrite(action);pending++;if(w)writes++;
  const lc=lastClick;
  if(lc&&Date.now()-lc.t<1500&&lc.btn.isConnected)markBusy(lc.btn,w);
  render();
  const end=ok=>{
   pending=Math.max(0,pending-1);if(w)writes=Math.max(0,writes-1);lastEnd=Date.now();render();
   if(w&&!writes){ok?flash('Done ✓','is-ok'):flash('Not saved — read the message','is-bad')}
   else if(!pending&&!writes)hidePill();
   saveSoon();
  };
  promise.then(()=>end(true),()=>end(false));
 };

 /* ---------- press feedback (instant) ---------- */
 const closestBtn=t=>t&&t.closest?t.closest(BTN):null;
 window.addEventListener('pointerdown',e=>{
  const b=closestBtn(e.target);if(!b||b.disabled)return;
  b.classList.add('afv-pressed');
  const off=()=>b.classList.remove('afv-pressed');
  ['pointerup','pointercancel','pointerleave'].forEach(t=>b.addEventListener(t,off,{once:true,passive:true}));
  setTimeout(off,700);
 },{passive:true,capture:true});

 /* ---------- one tap = one action ---------- */
 function block(e,why){
  e.preventDefault();e.stopPropagation();e.stopImmediatePropagation();
  const now=Date.now();
  if(why==='save'&&now-lastWarn>1500){lastWarn=now;try{showAFVToast('Saving… please wait, then tap again if needed.')}catch(_){}}
 }
 let gestureGuard=false;
 window.addEventListener('click',e=>{
  if(!e.isTrusted)return;                      /* the app's own .click() calls are never blocked */
  const btn=closestBtn(e.target);
  if(history.state&&history.state.afvBase)pushGuard();
  else if(!gestureGuard){gestureGuard=true;pushGuard()}
  if(!btn)return;
  if(btn.matches(FREE)){lastClick=null;return}
  const now=Date.now();
  if(busy.has(btn)||(locks.get(btn)||0)>now)return block(e,'same');
  if(writes>0)return block(e,'save');
  locks.set(btn,now+450);lastClick={btn,t:now};
  /* handlers that do not reach the network still get a short, visible "got it" */
  btn.classList.add('afv-tapped');setTimeout(()=>btn.classList.remove('afv-tapped'),380);
 },true);
 window.addEventListener('submit',e=>{if(writes>0){e.preventDefault();e.stopImmediatePropagation()}},true);

 /* ---------- back button: never leaves the app ---------- */
 const tabStack=[];let curTab='voice';
 function tabEl(t){return document.querySelector('.tab[data-tab="'+t+'"]')}
 function goTab(t){const b=tabEl(t);if(!b)return false;fromBack=true;try{b.click()}finally{fromBack=false}curTab=t;return true}
 document.addEventListener('click',e=>{
  const b=e.target.closest&&e.target.closest('.tab');if(!b||fromBack)return;
  const t=b.dataset.tab;if(t&&t!==curTab){tabStack.push(curTab);curTab=t;saveSoon()}
 });
 function pushGuard(){try{history.pushState({afvGuard:1},'',location.href)}catch(_){}}
 try{history.replaceState({afvBase:1},'',location.href);pushGuard()}catch(_){}
 const vis=el=>el&&!el.hidden&&el.getClientRects().length>0;
 function handleBack(){
  const nav=$('navigationDrawer');
  const menus=[...document.querySelectorAll('.afv-control-menu,.afv-date-panel')].filter(vis);
  if(menus.length){menus.forEach(p=>{p.hidden=true;p.removeAttribute('style')});document.querySelectorAll('.afv-control-trigger').forEach(t=>t.setAttribute('aria-expanded','false'));return}
  const dlgs=[...document.querySelectorAll('.afvd-overlay,.afv-edit-overlay,.modal')].filter(vis);
  if(dlgs.length){
   const top=dlgs[dlgs.length-1];
   const closer=top.querySelector('.modal-close,.afv-edit-close,.afv-edit-cancel,[data-afv-cancel],#cancelDeleteBtn');
   if(closer&&!closer.disabled){closer.click();return}
   const card=top.querySelector('.afvd-card')||top;
   card.dispatchEvent(new KeyboardEvent('keydown',{key:'Escape',bubbles:true,cancelable:true}));
   if(top.isConnected&&vis(top))top.click();
   return;
  }
  if(nav&&nav.classList.contains('is-open')){try{closeNavigation(true)}catch(_){}return}
  if(curTab!=='voice'){goTab(tabStack.pop()||'voice');saveSoon();return}
  /* already on the home screen: stay. Close the app from the recent-apps screen. */
 }
 window.addEventListener('popstate',()=>{handleBack();pushGuard()});

 /* ---------- come back exactly where you were ---------- */
 const KEY='afvUiState.v89',MAX_AGE=4*3600*1000;
 const skipEl=el=>el.closest('.afv-edit-overlay,.afvd-overlay,.modal,.afv-date-panel,.afv-control-menu')||/^(file|password|button|submit|reset|image)$/.test(el.type);
 function snapshot(){
  const f={};
  document.querySelectorAll('input[id],select[id],textarea[id]').forEach(el=>{
   if(skipEl(el))return;
   if(el.type==='checkbox'||el.type==='radio')f[el.id]={c:el.checked};
   else if(String(el.value).length<2000)f[el.id]={v:el.value,d:el.type==='date'||el.type==='month'};
  });
  let drafts=[];try{drafts=JSON.parse(JSON.stringify(commonDrafts||[]))}catch(_){}
  const tr=$('transcript');
  return {t:Date.now(),day:localISO(),tab:curTab,stack:tabStack.slice(-12),y:Math.round(window.scrollY||0),f,drafts,transcript:tr?tr.textContent:''};
 }
 let restored=false;
 function save(){if(!restored)return;try{localStorage.setItem(KEY,JSON.stringify(snapshot()))}catch(_){}}
 let saveT=null;function saveSoon(){clearTimeout(saveT);saveT=setTimeout(save,350)}
 window.saveSoon=saveSoon;
 document.addEventListener('input',saveSoon,true);document.addEventListener('change',saveSoon,true);
 window.addEventListener('scroll',saveSoon,{passive:true});
 document.addEventListener('visibilitychange',()=>{if(document.visibilityState==='hidden')save()});
 window.addEventListener('pagehide',save);document.addEventListener('freeze',save);
 setInterval(()=>{if(document.visibilityState==='visible')save()},3000);

 const fire=(el,t)=>el.dispatchEvent(new Event(t,{bubbles:true}));
 function restore(){
  let s=null;try{s=JSON.parse(localStorage.getItem(KEY)||'null')}catch(_){}
  if(!s||!s.t||Date.now()-s.t>MAX_AGE)return;
  const sameDay=s.day===localISO();
  if(s.tab&&s.tab!=='voice'&&goTab(s.tab)){tabStack.splice(0,tabStack.length,...(Array.isArray(s.stack)?s.stack:[]))}
  if(Array.isArray(s.drafts)&&s.drafts.length){try{commonDrafts=s.drafts;renderCommonDrafts();const tr=$('transcript');if(tr&&s.transcript)tr.textContent=s.transcript}catch(_){}}
  const entries=Object.entries(s.f||{});
  let tries=0;
  const apply=first=>{
   let waiting=0;
   entries.forEach(([id,o])=>{
    const el=$(id);if(!el)return;
    if('c' in o){if(first&&el.checked!==o.c){el.checked=o.c;fire(el,'change')}return}
    if(o.d&&!sameDay)return;
    if(el.value===o.v)return;
    if(el.tagName==='SELECT'){
     if(![...el.options].some(op=>op.value===o.v)){waiting++;return}
     el.value=o.v;fire(el,'change');
    }else if(first){el.value=o.v;fire(el,'input')}
   });
   if(waiting&&++tries<30&&!window.__afvTouched)setTimeout(()=>apply(false),300);
  };
  apply(true);
  if(s.y>40){
   let n=0;const t=setInterval(()=>{
    if(window.__afvTouched||++n>24){clearInterval(t);return}
    if(document.documentElement.scrollHeight>s.y+window.innerHeight*0.6){window.scrollTo(0,s.y);clearInterval(t)}
   },250);
  }
 }
 function whenReady(){
  const t0=Date.now();
  const go=()=>{
   const y=$('yearSelect');
   if((y&&y.options.length>0)||Date.now()-t0>10000){try{restore()}finally{const arm=()=>{if(!restored){restored=true;save()}};setTimeout(arm,9000);window.addEventListener('pointerdown',arm,{once:true,capture:true,passive:true})}return}
   setTimeout(go,200);
  };
  go();
 }
 if(document.readyState==='complete')whenReady();else window.addEventListener('load',whenReady);
})();
