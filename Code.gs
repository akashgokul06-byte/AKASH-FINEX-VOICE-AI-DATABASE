/** AKASH FINEX VOICE AI — Google Apps Script backend
 * Bound to the target Google Spreadsheet.
 * Deploy as Web app: Execute as Me; Who has access: Anyone.
 *
 * Safe upgrades:
 * - Repairs missing month blocks in existing YYYY milk sheets without clearing data.
 * - Keeps existing grocery and other-expense ledgers.
 * - Adds a Sub-subcategory column to OTHER_EXPENSES_YYYY only when missing.
 * - Delete actions remove individual transaction rows only.
 */
const CONFIG = {
  spreadsheetId: '',
  settingsSheet: 'SETTINGS',
  defaultRate: 60
};

const READ_ONLY_ACTIONS_ = ['init','month','rateHistory','expenses','otherSetup','otherExpenses','paymentData','paymentReport','verifyPayments','listRecurring','listAdvances','grocerySetup','pdfReport','pdfAnalytics'];
const SHEET_MEMO_ = {}; // v88: sheet handles are looked up once per request instead of 10+ times
function memoSheet_(k,fn){return SHEET_MEMO_[k]||(SHEET_MEMO_[k]=fn());}
const MONTHS_ = ['January','February','March','April','May','June','July','August','September','October','November','December'];

function doGet(e) {
  const p = (e && e.parameter) || {};
  const callback = String(p.callback || '');
  let result;
  try {
    const action = String(p.action || 'init');
    // v88: any write (anything not read-only) lets the next Payment Centre open re-run the maintenance pass.
    if (READ_ONLY_ACTIONS_.indexOf(action) < 0) { try { CacheService.getScriptCache().remove('AFV_MAINT'); } catch (_) {} }
    switch (action) {
      case 'init': result = getInitData_(); break;
      case 'month': result = getMonthData_(Number(p.year), Number(p.month)); break;
      case 'save': result = saveEntry_(p); break;
      case 'rate': result = updateRate_(p); break;
      case 'rateHistory': result = getRateHistory_(); break;
      case 'editRateHistory': result = editRateHistory_(p); break;
      case 'pdfReport': result = generatePdfReport_(p); break;
      case 'pdfAnalytics': result = pdfAnalytics_(p); break;
      case 'saveExpense': result = saveExpense_(p); break;
      case 'expenses': result = getExpenses_(Number(p.year), Number(p.month)); break;
      case 'deleteMilk': result = deleteMilk_(p); break;
      case 'updateMilk': result = updateMilk_(p); break;
      case 'deleteExpense': result = deleteLedgerRow_('grocery', p); break;
      case 'otherSetup': result = getOtherSetup_(); break;
      case 'addOtherHead': result = addOtherHead_(p); break;
      case 'addOtherSubhead': result = addOtherSubhead_(p); break;
      case 'addOtherSubsubhead': result = addOtherSubsubhead_(p); break;
      case 'saveOtherExpense': result = saveOtherExpense_(p); break;
      case 'otherExpenses': result = getOtherExpenses_(Number(p.year), Number(p.month)); break;
      case 'deleteOtherExpense': result = deleteLedgerRow_('other', p); break;
      case 'updateExpense': result = updateLedgerRow_('grocery', p); break;
      case 'updateOtherExpense': result = updateLedgerRow_('other', p); break;
      case 'paymentData': result = getPaymentData_(Number(p.year),Number(p.month)); break;
      case 'markPaid': result = recordPayments_(p); break;
      case 'recordPayments': result = recordPayments_(p); break;
      case 'paymentReport': result = paymentReport_(Number(p.year),Number(p.month)); break;
      case 'paidDues': result = paidDues_(Number(p.year),Number(p.month)||0); break;
      case 'verifyPayments': result = verifyPayments_(); break;
      case 'saveRecurring': result = saveRecurring_(p); break;
      case 'changeRecurringAmount': result = changeRecurringAmount_(p); break;
      case 'listRecurring': result = listRecurring_(); break;
      case 'createAdvance': result = createAdvance_(p); break;
      case 'listAdvances': result = listAdvances_(); break;
      case 'updateAdvance': result = updateAdvance_(p); break;
      case 'toggleRecurring': result = toggleRecurring_(p); break;
      case 'updateRecurring': result = updateRecurring_(p); break;
      case 'deleteRecurring': result = deleteRecurring_(p); break;
      case 'updateRecurringDue': result = updateRecurringDue_(p); break;
      case 'skipRecurringDue': result = skipRecurringDue_(p); break;
      case 'removeDue': result = removeDue_(p); break;
      case 'grocerySetup': result = getGrocerySetup_(); break;
      case 'addGroceryHead': result = addGroceryNode_(p,'head'); break;
      case 'addGrocerySubhead': result = addGroceryNode_(p,'sub'); break;
      case 'addGrocerySubsubhead': result = addGroceryNode_(p,'subsub'); break;
      case 'addGroceryDeep': result = addDeepNode_('grocery',p); break;
      case 'addOtherDeep': result = addDeepNode_('other',p); break;
      case 'renameGroceryCategory': result = renameGroceryCategory_(p); break;
      case 'deleteGroceryCategory': result = deleteGroceryCategory_(p); break;
      case 'renameOtherCategory': result = renameOtherCategory_(p); break;
      case 'deleteOtherCategory': result = deleteOtherCategory_(p); break;
      case 'applyCleanStructure': result = applyCleanStructure_(p); break;
      default: result = {ok:false, error:'Unknown action: ' + action};
    }
  } catch (err) {
    result = {ok:false, error:err && err.message ? err.message : String(err)};
  }
  const json = JSON.stringify(result).replace(/</g, '\\u003c');
  if (callback && /^[\w.$]+$/.test(callback)) {
    return ContentService.createTextOutput(callback + '(' + json + ');')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
}

function ss_() {
  return CONFIG.spreadsheetId
    ? SpreadsheetApp.openById(CONFIG.spreadsheetId)
    : SpreadsheetApp.getActiveSpreadsheet();
}
function settings_() {
  const ss = ss_();
  let sh = ss.getSheetByName(CONFIG.settingsSheet);
  if (!sh) {
    sh = ss.insertSheet(CONFIG.settingsSheet);
    sh.getRange('A1:B2').setValues([['Setting','Value'],['Current rate per litre',CONFIG.defaultRate]]);
    sh.getRange('A4:B4').setValues([['Effective date','Rate per litre']]);
    sh.getRange('A5:B5').setValues([[new Date(new Date().getFullYear(),0,1),CONFIG.defaultRate]]);
    sh.getRange('A5:A').setNumberFormat('dd-MM-yyyy');
  }
  return sh;
}
function currentRate_() {
  const v = Number(settings_().getRange('B2').getValue());
  return v > 0 ? v : CONFIG.defaultRate;
}
function dateFromISO_(s) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(s || ''))) throw new Error('Date must be YYYY-MM-DD.');
  const a = String(s).split('-').map(Number);
  const d = new Date(a[0],a[1]-1,a[2]);
  if (d.getFullYear() !== a[0] || d.getMonth() !== a[1]-1 || d.getDate() !== a[2]) throw new Error('Invalid date.');
  return d;
}
function iso_(d) {
  return Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd');
}
function dateKey_(v) {
  const d = v instanceof Date ? v : new Date(v);
  return isNaN(d.getTime()) ? null : new Date(d.getFullYear(),d.getMonth(),d.getDate()).getTime();
}
function getRateForDate_(date) {
  const sh = settings_(), last = sh.getLastRow(), target = dateKey_(date);
  if (last < 5) return currentRate_();
  const rows = sh.getRange(5,1,last-4,2).getValues()
    .filter(r => r[0] instanceof Date && Number(r[1]) > 0)
    .sort((a,b) => dateKey_(a[0]) - dateKey_(b[0]));
  let rate = Number(rows.length ? rows[0][1] : currentRate_());
  rows.forEach(r => { if (dateKey_(r[0]) <= target) rate = Number(r[1]); });
  return rate;
}
function updateRate_(p) {
  const rate = Number(p.rate);
  if (!(rate > 0) || rate > 100000) throw new Error('Enter a valid milk rate.');
  const effective = p.effectiveDate ? dateFromISO_(p.effectiveDate) : new Date();
  const lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    const sh = settings_();
    const last = sh.getLastRow();
    let replaced = false;
    if (last >= 5) {
      const vals = sh.getRange(5,1,last-4,2).getValues();
      for (let i=0;i<vals.length;i++) {
        if (vals[i][0] instanceof Date && dateKey_(vals[i][0]) === dateKey_(effective)) {
          sh.getRange(i+5,2).setValue(rate); replaced = true;
        }
      }
    }
    if (!replaced) sh.appendRow([effective,rate]);
    syncCurrentRateFromHistory_();
    // A rate correction is retroactive: recalculate every saved milk amount
    // using the rate interval that applies to that entry's date.
    recalculateAllMilkAmounts_();
    SpreadsheetApp.flush();
  } finally { lock.releaseLock(); }
  return {ok:true,rate:currentRate_(),message:'Milk rate saved. Existing milk entries have been recalculated using their effective-date rates.'};
}

function syncCurrentRateFromHistory_() {
  const sh=settings_(), last=sh.getLastRow();
  if(last<5) return;
  const rows=sh.getRange(5,1,last-4,2).getValues()
    .filter(r=>r[0] instanceof Date && Number(r[1])>0)
    .sort((a,b)=>dateKey_(a[0])-dateKey_(b[0]));
  if(rows.length) sh.getRange('B2').setValue(Number(rows[rows.length-1][1])).setNumberFormat('0.00');
}

function editRateHistory_(p) {
  const oldDate=dateFromISO_(p.oldEffectiveDate), newDate=dateFromISO_(p.effectiveDate), rate=Number(p.rate);
  if(!(rate>0)||rate>100000) throw new Error('Enter a valid milk rate.');
  const lock=LockService.getScriptLock(); lock.waitLock(15000);
  try {
    const sh=settings_(), last=sh.getLastRow();
    if(last<5) throw new Error('No rate history exists to edit.');
    const vals=sh.getRange(5,1,last-4,2).getValues();
    let target=-1;
    for(let i=0;i<vals.length;i++) if(vals[i][0] instanceof Date && dateKey_(vals[i][0])===dateKey_(oldDate)){target=i+5;break;}
    if(target<0) throw new Error('Rate history entry not found. Refresh and try again.');
    for(let i=0;i<vals.length;i++) if(i+5!==target && vals[i][0] instanceof Date && dateKey_(vals[i][0])===dateKey_(newDate)) throw new Error('A rate already exists for that effective date. Edit that entry instead.');
    sh.getRange(target,1,1,2).setValues([[newDate,rate]]);
    syncCurrentRateFromHistory_();
    recalculateAllMilkAmounts_();
    SpreadsheetApp.flush();
  } finally { lock.releaseLock(); }
  return {ok:true,rate:currentRate_(),message:'Rate history updated. All existing milk entries have been recalculated.'};
}

function recalculateAllMilkAmounts_() {
  const ss=ss_(), settings=settings_(), last=settings.getLastRow();
  const rateRows=(last>=5?settings.getRange(5,1,last-4,2).getValues():[])
    .filter(r=>r[0] instanceof Date && Number(r[1])>0)
    .sort((a,b)=>dateKey_(a[0])-dateKey_(b[0]));
  ss.getSheets().forEach(sh=>{
    if(!/^(20\d{2})$/.test(sh.getName())) return;
    for(let month=0;month<12;month++) {
      const c=1+month*4, vals=sh.getRange(3,c,31,3).getValues();
      let changed=false;
      vals.forEach((r,i)=>{
        if(!(r[0] instanceof Date) || !(Number(r[1])>0)) return;
        const target=dateKey_(r[0]); let rate=Number(rateRows.length?rateRows[0][1]:currentRate_());
        for(let j=0;j<rateRows.length;j++){if(dateKey_(rateRows[j][0])<=target) rate=Number(rateRows[j][1]); else break;}
        const amount=Math.round(Number(r[1])*rate*100)/100;
        if(Number(r[2])!==amount){vals[i][2]=amount;changed=true;}
      });
      if(changed) sh.getRange(3,c,31,3).setValues(vals);
    }
  });
}

function getRateHistory_() {
  const sh=settings_(), last=sh.getLastRow();
  if(last<5) return {ok:true,entries:[]};
  const byDate={};
  sh.getRange(5,1,last-4,2).getValues().forEach((r,i)=>{
    if(!(r[0] instanceof Date)||!(Number(r[1])>0)) return;
    const key=iso_(r[0]);
    byDate[key]={date:new Date(r[0].getFullYear(),r[0].getMonth(),r[0].getDate()),rate:Number(r[1]),order:i};
  });
  const rows=Object.keys(byDate).map(k=>byDate[k]).sort((a,b)=>a.date-b.date);
  const today=new Date(); today.setHours(0,0,0,0);
  const entries=rows.map((r,i)=>{
    const end=i<rows.length-1?new Date(rows[i+1].date.getTime()-86400000):today;
    return {effectiveDate:iso_(r.date),rate:r.rate,endDate:i<rows.length-1?iso_(end):'',days:Math.max(1,Math.floor((end-r.date)/86400000)+1)};
  }).reverse();
  return {ok:true,entries:entries};
}

/* =====================================================================
 * v85 — period handling shared by the PDF report and the analytics PDF
 *   year + month         -> that month
 *   year, month blank    -> the whole year
 *   year blank, month    -> that month in EVERY year that has data
 *   both blank           -> everything that has data
 * ===================================================================== */
function availableYears_(){
  const ys={};
  ss_().getSheets().forEach(sh=>{const m=sh.getName().match(/^(?:(?:EXPENSES|OTHER_EXPENSES)_)?(20\d{2})$/);if(m)ys[m[1]]=1;});
  return Object.keys(ys).map(Number).sort((a,b)=>a-b);
}
function periodSpec_(p,ignoreMonth){
  const y=String(p.year===undefined?'':p.year).trim(),m=ignoreMonth?'':String(p.month===undefined?'':p.month).trim();
  const year=y?Number(y):0,month=m?Number(m):0;
  if(y&&!(year>=2000&&year<=2100))throw new Error('Select a valid year.');
  if(m&&!(month>=1&&month<=12))throw new Error('Select a valid month.');
  const years=year?[year]:availableYears_();
  const months=month?[month]:[1,2,3,4,5,6,7,8,9,10,11,12];
  const span=years.length?(years.length>1?years[0]+'–'+years[years.length-1]:String(years[0])):'no data';
  const label=year&&month?MONTHS_[month-1]+' '+year:year?'Full Year '+year:month?MONTHS_[month-1]+' · every year ('+span+')':'All available data ('+span+')';
  const slug=year&&month?year+'_'+String(month).padStart(2,'0'):year?String(year):month?'ALL_YEARS_'+MONTHS_[month-1]:'ALL_DATA';
  return {year:year,month:month,years:years,months:months,label:label,slug:slug};
}
/** One pass over the sheets. Returns plain records; milk is read only for years whose milk sheet exists (never creates sheets). */
function collectRows_(years,months,want){
  const out=[],ss=ss_(),mset={};months.forEach(m=>mset[m]=1);
  years.forEach(y=>{
    if(want.milk&&ss.getSheetByName(String(y))){
      months.forEach(m=>getMonthData_(y,m).entries.forEach(x=>out.push({date:x.date,type:'milk',category:'MILK',subcategory:'',subsubcategory:'',details:Number(x.quantity||0).toFixed(2)+' LITRES',item:'',notes:'',quantity:Number(x.quantity)||0,amount:Number(x.amount)||0})));
    }
    if(want.grocery){
      const sh=ss.getSheetByName('EXPENSES_'+y);
      if(sh&&sh.getLastRow()>1){prepareExpenseSheet_(sh,'grocery');
        sh.getRange(2,1,sh.getLastRow()-1,12).getValues().forEach(r=>{
          if(!(r[0] instanceof Date)||r[0].getFullYear()!==y||!mset[r[0].getMonth()+1])return;
          out.push({date:iso_(r[0]),type:'grocery',category:String(r[1]||'GROCERY'),subcategory:String(r[8]||''),subsubcategory:String(r[9]||''),subsubsubcategory:String(r[11]||''),details:[r[2],r[4]].map(v=>String(v||'').trim()).filter(Boolean).join(' · '),item:String(r[2]||''),notes:String(r[4]||''),quantity:0,amount:Number(r[3])||0});
        });}
    }
    if(want.other){
      const sh=ss.getSheetByName('OTHER_EXPENSES_'+y);
      if(sh&&sh.getLastRow()>1){prepareExpenseSheet_(sh,'other');
        sh.getRange(2,1,sh.getLastRow()-1,12).getValues().forEach(r=>{
          if(!(r[0] instanceof Date)||r[0].getFullYear()!==y||!mset[r[0].getMonth()+1])return;
          out.push({date:iso_(r[0]),type:'other',category:String(r[1]||'OTHER'),subcategory:String(r[2]||''),subsubcategory:String(r[7]||''),subsubsubcategory:String(r[11]||''),details:String(r[3]||''),item:'',notes:'',quantity:0,amount:Number(r[4])||0});
        });}
    }
  });
  return out;
}
const AFV_TYPE_NAME_={milk:'Milk',grocery:'Grocery',other:'Other'};
/** Milk is shown day by day only in the Milk tab/report. Analytics and filtered reports get ONE row per month. */
function milkMonthly_(rows){
  const g={},out=[];
  rows.forEach(r=>{
    if(r.type!=='milk'||r.monthly){out.push(r);return;}
    const k=String(r.date).slice(0,7),x=g[k]||(g[k]={date:k,type:'milk',category:'MILK',subcategory:'',subsubcategory:'',details:'',item:'',notes:'',quantity:0,amount:0,days:0,monthly:true});
    x.quantity+=Number(r.quantity)||0;x.amount+=Number(r.amount)||0;x.days++;
  });
  Object.keys(g).forEach(k=>{const x=g[k];x.quantity=r2_(x.quantity);x.amount=r2_(x.amount);x.details='MONTH TOTAL · '+x.quantity.toFixed(2)+' LITRES · '+x.days+' DAY'+(x.days===1?'':'S');out.push(x);});
  return out;
}
function pdfRow_(r){
  const cat=[r.category,r.subcategory,r.subsubcategory,r.subsubsubcategory].filter(Boolean).join(' / ');
  if(r.type==='milk'&&r.monthly)return [r.date,'Milk','Month total · '+r.days+' day'+(r.days===1?'':'s'),r.quantity.toFixed(2)+' L','₹'+(r.quantity?r.amount/r.quantity:0).toFixed(2)+'/L',r.amount];
  if(r.type==='milk')return [r.date,'Milk','Milk purchase',r.quantity.toFixed(2)+' L','₹'+(r.quantity?r.amount/r.quantity:0).toFixed(2)+'/L',r.amount];
  return [r.date,AFV_TYPE_NAME_[r.type]+' · '+cat,r.details,'','',r.amount];
}
function finishPdf_(title,fileBase,o){
  let doc;
  try {
    doc=DocumentApp.create(title);
    buildThemedReport_(doc,o);
    doc.saveAndClose();
    const pdf=DriveApp.getFileById(doc.getId()).getAs(MimeType.PDF).setName(fileBase+'.pdf');
    const encoded=Utilities.base64Encode(pdf.getBytes());
    DriveApp.getFileById(doc.getId()).setTrashed(true);
    return {ok:true,filename:pdf.getName(),mimeType:'application/pdf',base64:encoded,recordCount:o.rows.length,total:o.total};
  } catch(err) {
    if(doc) { try { DriveApp.getFileById(doc.getId()).setTrashed(true); } catch(cleanErr) {} }
    throw new Error('PDF creation failed: '+(err&&err.message?err.message:String(err)));
  }
}
function generatePdfReport_(p) {
  const type=String(p.reportType||'combined');
  const per=periodSpec_(p,type==='annual');
  const main=String(p.mainCategory||'').trim().toLowerCase();
  const sub=String(p.subcategory||'').trim().toLowerCase();
  const subsub=String(p.subsubcategory||'').trim().toLowerCase();
  const keyword=String(p.filter||'').trim().toLowerCase();
  if(type==='filtered'&&!main&&!sub&&!subsub&&!keyword) throw new Error('Choose a category, place or keyword filter.');
  const milkOn=type==='milk'||type==='combined'||type==='annual'||(type==='filtered'&&keyword&&('milk'.includes(keyword)||keyword.includes('milk')));
  const groceryOn=type==='grocery'||type==='combined'||type==='annual'||type==='filtered';
  const otherOn=type==='other'||type==='combined'||type==='annual'||type==='filtered';
  const src0=collectRows_(per.years,per.months,{milk:milkOn,grocery:groceryOn,other:otherOn});
  const src=type==='filtered'?milkMonthly_(src0):src0;
  const rows=[];
  src.forEach(x=>{
    if(x.type==='milk'){rows.push(pdfRow_(x));return;}
    if(x.type==='grocery'){
      const hay=[x.category,x.item,x.notes].join(' ').toLowerCase();
      if(type!=='filtered'||(!main&&!sub&&!subsub&&keyword&&hay.includes(keyword)))
        rows.push([x.date,'Grocery · '+x.category,x.item+(x.notes?' — '+x.notes:''),'','',x.amount]);
      return;
    }
    const cat=[x.category,x.subcategory,x.subsubcategory].filter(Boolean).join(' / ');
    const hierarchyMatch=(!main||x.category.toLowerCase()===main)&&(!sub||x.subcategory.toLowerCase()===sub)&&(!subsub||x.subsubcategory.toLowerCase()===subsub);
    const keywordMatch=!keyword||[cat,x.details].join(' ').toLowerCase().includes(keyword);
    if(type!=='filtered'||(hierarchyMatch&&keywordMatch))rows.push([x.date,'Other · '+cat,x.details,'','',x.amount]);
  });
  rows.sort((a,b)=>a[0].localeCompare(b[0]));
  const total=rows.reduce((s,r)=>s+r[5],0);
  const filterLabel=[p.mainCategory,p.subcategory,p.subsubcategory,p.filter].filter(Boolean).join(' / ');
  const names={milk:'MILK REPORT',grocery:'GROCERY REPORT',other:'OTHER EXPENSES REPORT',combined:per.month&&per.year?'COMPLETE MONTHLY REPORT':'COMPLETE EXPENSE REPORT',filtered:'FILTERED REPORT',annual:per.year?'FULL YEAR REPORT':'ALL YEARS REPORT'};
  return finishPdf_('AFV AI Report - '+type+' - '+per.slug,'AFV_AI_'+type+'_'+per.slug,{type:type,title:names[type],monthLabel:per.label,filterLabel:filterLabel,rows:rows,total:total});
}

/** Analytics → PDF. Applies exactly the filters the Advanced Analytics screen uses, on the server. */
function pdfAnalytics_(p){
  const mode=String(p.mode||'month');
  let years,months,per,start='0000-01-01',end='9999-12-31',label;
  if(mode==='range'){
    start=String(p.start||'');end=String(p.end||'');
    if(!/^\d{4}-\d{2}-\d{2}$/.test(start)||!/^\d{4}-\d{2}-\d{2}$/.test(end)||start>end)throw new Error('Choose a valid date range.');
    const y1=Number(start.slice(0,4)),y2=Number(end.slice(0,4));
    years=availableYears_().filter(y=>y>=y1&&y<=y2);months=[1,2,3,4,5,6,7,8,9,10,11,12];per={slug:start+'_to_'+end};label=start.split('-').reverse().join('-')+' to '+end.split('-').reverse().join('-');
  }else{
    per=periodSpec_(mode==='all'?{}:{year:p.year,month:mode==='year'?'':p.month});years=per.years;months=per.months;label=per.label;
  }
  const type=String(p.type||'all'),cat=String(p.category||''),sub=String(p.subcategory||''),subsub=String(p.subsubcategory||''),q=String(p.q||'').trim().toLowerCase();
  const min=p.min===undefined||p.min===''?null:Number(p.min),max=p.max===undefined||p.max===''?null:Number(p.max);
  const src=milkMonthly_(collectRows_(years,months,{milk:type==='all'||type==='milk',grocery:type==='all'||type==='grocery',other:type==='all'||type==='other'})
    .filter(r=>r.date>=start&&r.date<=end&&(!cat||r.category===cat)&&(!sub||r.subcategory===sub)&&(!subsub||r.subsubcategory===subsub)
      &&(!q||(r.category+' '+r.subcategory+' '+r.subsubcategory+' '+r.details+' '+r.type).toLowerCase().includes(q)))
  ).filter(r=>(min===null||r.amount>=min)&&(max===null||r.amount<=max));
  const rows=src.map(pdfRow_).sort((a,b)=>a[0].localeCompare(b[0]));
  const total=rows.reduce((s,r)=>s+r[5],0);
  const f=[];
  if(type!=='all')f.push('Type: '+type);if(cat)f.push(cat);if(sub)f.push(sub);if(subsub)f.push(subsub);if(q)f.push('"'+q+'"');
  if(min!==null)f.push('min ₹'+min);if(max!==null)f.push('max ₹'+max);
  return finishPdf_('AFV AI Analytics - '+per.slug,'AFV_AI_Analytics_'+per.slug,{type:'analytics',title:'ANALYTICS REPORT',monthLabel:label,filterLabel:f.join(' / '),rows:rows,total:total});
}

/* ---------- Themed PDF (black / radium-green, with the AFV logo) ---------- */
const AFV_LOGO_B64='iVBORw0KGgoAAAANSUhEUgAAAIAAAACACAYAAADDPmHLAAAdMklEQVR42u2de5Ad9XXnP+fXfW/fx8xoRjOS0AsJgQ1CBok3AoF5WhgIYBzixHHwa9ext1y79lY2G8d2arMuO9naWmOnkmzWtQl+xHYZb7DBgA0YCwxYMgjxEJKweRgBAmlG89DM3Eff7t/v7B/ddzSS5iUBmpHUp+pXUt3p2933d76/8/qd3znCmyMDCGCbH5SO75qfC3W5gbNBVoJbDjpPVTpFJCCjSUlVQxHtBdkFZhvo0w42RoFsq76y+41Rl3qAAu5QnyVv4nseEAPMnj27jby3Vm18HZ53NqonIpJr3lzR5DUzOqgZlpQ9mqAiQuRFrN0onn8nDXtvX1/fYHq1ny5CPRwA8Jorvv249iUG/yPq3IfFMyc0H6+qml4j+42MDkIQ7Dc8EZEm19S634kx33LE3xzYObB9f968HQCQVOTbjo6OWfjms/jyYUGWqjpQXCqKTMbwtxUQyRwLRsSg6MvE+i1id0t/f/+eFARuqtJgqkwyzRdon9t5nQh/I0ZORUFVo1QEZQw//ICIRSSHgDrdqsrnBrp77xy1ACe1Dbwpinx3EicFbh7/wxj5uojMVdV4lP7JmD8tVkK62hUrIvNE+MOgXGxdVFn4UB998Sgj8ZAlgAfYzsWdCzSSbyNcrk7tKHVwcG8sTeMmo/GWdCJVD+nrDlAx4qE8IDm9uffV3tcnswsm4oUPxO1z208X8X8ghlPUaZx+PmWGGy+VRQ6sBWcVdZnMGIv7YsB4gueBManCtwcNiFiM+Op4TjX+wED3wDNNXh4MAHwgnn3c7FMVuTsx9NROUWUkTBeIGlCvOuIIfF8olKHYYgiKkoFgDOaHNaU27KhXII4VPweFkiGXT0Dgpm7fWxHxFH1Z0Gv6dvZtHQ8EMo7B5zoWdCxGzb2CLJ/Sylfw/AS1lUEljpXOuR7Lz8yzYnXAsnflmDffo7XVUChKguoMAHsBIFCvKUNDjl1vWF56NmLL+pBtmxr0dlt8Xyi3JZEBG09p7hJJgG5D3Nr+1/tfbfJ2IgAIIEuWLMkP1ir3iCeXqnOTrnwR8DwYHnRYB6suDHjPjWXOvarIwiUeOQQH2FG+YkZjrzwDeAgGiFB2bLc89rMa991e4alHQzwDLW0GOzXVYMUYT62uayuWr96+fXtjlDs5JgA8wHbM67zFGPMZ51wE5MYFbrrqbQzDexynrw7448+0sea9RUp5oYrS0FTn614jMKOJpUFTOoqBvAglhGpDeeSnNb77tUGeWR/SMsuMzL1MPKeRMSbnnPta/67ez+5vFMr+zG+f23mdMXJHqvPNRCzzc4m4zxeFj//lLG76ZCulvDCkjtgpnpHJXi6jyfCgYJ3iG6FVDNWG8sN/GuKfv7KHRk0ptwlxNKlz4UTEc06vT+MEIyCQ0aK/o6Ojlbx5DOEdSQB/fFfPz8GeXscJK/J88X/PZtXZAQPqsDZRBxnj3wYgpHPbLoanNoZ86VN9/G5Lg1mdZjIQOARBeZ6GO7e/v3+oqQq80cGe4qzy58TI+1Em1Pt+DgZ6HGdfXuCrt83l+Hfk6I8dxmTMf9uiPpK4hgDDVlm8KMflN5TZ9kyDl56NKLUKzk0Y77FiZA5Gwnqltq4ZJGoGdLTQ0bGomDfrBRake3djrn4vXflnX17gf35vDkGrUI0V38+YdDgpjqHkC+GQ8l8+2MPGB+rM6jTY8SWBExCF12sNt7re3/8aiZmRAiDnfVSMLNREN4zNfB+qg8qyFTm+/C9dBK1CzWbMnw7yfahZJWgVvvwvXSxbkaM6qHjj88JoIgUWFnLeR1MVYASQOXPmlGPcZjyWjKf7xYCLFYzw93fPZcVZAXtiRy5j/rRSFMMs37DliZBPX9MNTjF+GmgbzxawbPcxp/X09FQMoNazV4knSycy/IyBoT3Kx78wi1UZ82cM5XzYEztWnRXw8S/MYmiPjtgKY4YaFBVPllrPXgWoAbCW65kgtch4ibu3ck3AH3yihQHryHnZ5M8YEHgwYB1/8IkWVq4JqAwqxpvAIwBNeY4pdZXmG2POYbwdvtSit1b50GdbKeYNLgvjzjAXAZxCMW/40GdbsVbHDvM1pQCIMeacUldpvhGvuBzRZWkal4wl+iuDjlUXBVxwZZFB6zCZ6J9xZHwYtI4Lriyy6qKAyqAbTxWIqiqiy8QrLjd53Fkk4V47FgBEEkPjPTeVKQcGq9nin6FCAKtQDgzvualMNH6IuJnFncvjzjKCnJFmn5qxmB83oGuex7lrC1RRvEz3z1jyPKiinLu2QNc8j7gxLgiMIAhyhlE4eVyx4kGt4lh+Zp6Fi3xCp1mUbyZLAYHQKQsX+Sw/M0+t4iYyBlE42QDHjWsySBJxWrE6IMk8zCZ5xpNCDmHF6oB4/LwBSVl5nFGlM91YPuBSZyHnCyeelsv28I8gcsCJp+XI+TJeFpGgiiqdZrzjWiIJAIKyMHeehyMT/0eKGnAoc+d5BOUEAOPxTUQCM6FvaZViq9Daag7uuElG00oWaG01FFsFN4nbZiZyK9RBUBAKJclUwBGmAgolISgkewITCW4zmXOph56nntF02oKjUss4ZABkdNRTBoAMABllAMgoA0BGGQAyygCQUQaAjDIAZJQBIKMMABllAMgoA0BGRzfN2ATvMU+6prV0DiYxRZU3X49o1HNdswSjHPo7jfn7DvE+RycAFApGRqpTNkmARnp2XaZ2G3Ii+N6bS2cUkupKEUrRJDnUOupvERCjB4WxA+8jRDhiDm/a/YwEgBF47cWI+nCSmdxccc7Cccs8Ci2Ck8mZ7wF93Zb+HQ4vx6GhQMBGMGueYfYCw++ei4jD9Kx++rfOhYa2uemZiSlyb/tvIqJwb9kcG0HnUkNbx8Hd56gCgCr4IvR3W/7jtd0M9ip+PhHhnp+cUPrEf+vg459poz+2eP74s+QstHmG731niP/73wdoafew0cEjwPOhssfxvk+18td/28VXvtrHA7dVKLclhfwqg461f1Tmr/6pi2F1EzLOuWTlv/xCxKeu3EUcJQBXl7zXLT+Zy5yzAipOkcN0/mJGGYHOQglh/T11drwY43tgG8nnNlJcDA/dUWUoTOoPTSVTSR2EteT7NgYba5Ipq1MfcSM5eyfApTcUcTHEDSWOwPOEx9eFdPfF5MzE2VNOIUB4/L46vW9YjIBaZXhAeecZActPD6g6Tao2HGtegCalB4ic8tBdVXJ5g/HTopMm0QulNsPzzzTYtimkZMxEJVH2+YXN0jWelxSsVIV6RalXpzYadcXFSg3HGRcUOOG0PFGYSIegLPTsiHnmoZAiBuvG/32eQKjKr9fVyQcG8cDLCQpc+nslijnBusNrCPozCQBFT3hha8SzvwoplpJDKSLgGyGKlFweasPKQz+pcu7qwpQtwdF5jXGszJptmLs4N6XJNh5UBx3zl/rUUWa3Gy5cW+DWTQ0K5eSwjLOw4ed13vO+8rivpKlh+9qLMdsebxAUQS3EEcye67H62gK1aTh6N6MAkEd49N4aA72OrnkeQwOWE07Ls/LCPLf/4zB+zlAsCet/Wqf385Z8WRLRPMUVY3wY7Fcu//0if/31TvZYh2em9m74UFWlLMLFN5S47R+GRnLug4Lw1KMhPb2Wlk5D5A4s0qCp+H9yfZ2+nZZZXQYBBocdq68usXhRjiE3tfc5KlWAZ6ASO3754yr5ICkpHtbh5FV5rv/TVownuDhJd37lhZhN60LKE4jccV2D5n9zoH767ySDfOJSeAI1VZavzHPq2QHVoURfBwVhxwsxW54IKTCOt2ESV3LDPfWkCGR6pt8YuPTGcsKIaci9nxEAsBaKYtjyeIPnn4kolgVrkyoXZ1wQcMqJAcefnCOsJ/VvXKw8eGd14kKGkxmcykjZ2ikN3WvJF0R49/tKxFHi+xsfokjZcF8dgyS11/Zf/SLs7I7Z/FiDUktiv4RVZdE7cpx5YUCNiQ9yHt0SQBUfePDHVeq1pNJVI4S5i3xWXRaQA86/qkC9lnChWBKeWFdnx6sxeW/cgkgTu/dy8KP5vRrKBVcU6Fzo0ahrYr8UhU3rQvrrFt/sKwScgyLCU78I6XkjIhekJ3lryvlXFpjb5RHa6amvOO0AcAp537C7z7Lh/jrFgiBGqA07Vq4JWDA/RxXHmquKFEpC1FCCoqH7VctjD9UoIiOr87BMmIHQKsefkOPMiwOqlaSqYlASXn0xYtuGBkX29VCS3i3K+l/UaEawnINcUbjkhlISRZymc5fTLwEsFBA2/Srk1d/EFEYdaLzo94p4QC1WTlmZ58TTc4TDSZBEPHjw32o0OHi/WTWppmHt1Mdo/96hGIHLri8lAZs0jt+oKevvryclVt3eOETeE3a9YXnm0ZCgmIiTWkV5x+l5VpwXJNa/OUYBoOkbPPSjKs4pxhPCquO4JT6rzg8IUawqs8qG8y8vEDYU55RSi2HzhpCXfhtRlKmpAUmPuuXzQrsYZuUNs7zJR7tn8EVGxLrvCVUcZ15RYPGyxDYREfIFYdNDdfYMO3wviTc0gz/PPhmyc3tMUEiK9jZqyruvL9LqS1L/f5poWt1AVQiM8NobMRvX1Sm1pEGamrLqooD5C3yGYocxQkOVC68u8v2/G8ZFSb3i/t2OR+6ssfzP8lTU4U8SGHAWimVh84Y6n/9Pu4mmWPFEHXzwz1pZvNSn3gxYWZjT6nHB1QW+d8sQhRYIisLvtkb89tkGZ5wfUEl3IQXY8NM6NgbPFxp1pX2OYc17i4TTfOx+WgFgHbR5woZ7avS8YWnvNDinYJQ1a4uIJrrS86DqlHeszHPSihzPPRnS2u6RzwmP/LTKH/6HVnJFg1OdNBafD4RXno/5zVNDU9t1kyR8fPWflDhhaQ5VHWFqjPLu60vc/n+GiSMllxMG+x2P/aLOOecXcE4JfOirWDb9MqRYFFSTtjCrrymy7J05ak6nxfqfESrAEwhj5cG7qiNVxsMqLHlnnguuLeIESnmh4Al5T+jKeVx2U4lGmFjehRbht09GbH26QUGYkhpQTVbqnPkenVMYc+Z7zD7OGwnZjtTXN1BXWLEqz8ln5agPJ8DIB8Jj99WpWId4UMDw7KMNdrwcky/uVQuXXFsi7wlumo9eT5sEaO6MPb+1wZYNDYplg7NJ6LVRU/7qT3qxunePXTUtU7/b0dLmEUdJU6WhPuWXdyWhYZ3Cfq8INOrKngE3UihnsuutU2ys++7fC0TW0VH0uPi9JZ5+eADnlEJJeHFrxAvPRpy8Mo+ibPh5nThUTJshrDnmLvY4/+o09Gvk2ARAMzT6yE9rDPY6OuYabJw2ouhzPHJPFbOfkG62qCmWk9r4No0Mrr+nTt9fJqHhic7EJ3F95axLCtx4cws1m1jzU3FVF5yYI4R9rveMEKKsuaHId24ZJI4gl4ehbseGe2ucuTJgV7/lyYfr5ANBDFSHlStuKjJ/jp+Eoqe57N60AcAzMBQ7Hr6ztreNXMpkAVpazfguXJyIYE3971eej9i0LuTya0sMuPHrGBsDjYay8ESf993UQj9uSn3wBKigB/jrIlBXZdmJOVZeGPDIXTU6ujz8nPDEQyH657D9+YhXfhsRlAQbK34uiSIqTEkCHZU2gHVQEuHZ9Q1eeDYaWdFNi9sL0vw478Bh/OTfpupsFrN68M7qyA/SceLxmm4cNUKlzzn2NBx77OSj37p91NE+97RJl6/L3l9GXfLbgiK88EyDXa9btj7RoDKo5PKJ7790hc+q8wJqeviSPmaeBNBk0h68o0qjppTKgicwuEf5d/+1jWtvamFPNPbOmBEIQ+ULN/eye0eM50sSGn6wzmuvxcxZ5BFOEhpMtpj35gi82chgDeWciwPmL/Pp32kplgz9PZZnng7Z+ngDY/aGfi9cW2T2LEN/7CZq7nD0AkA1iYx191g2/Lw20kTSxtDWIVz1kTKLFvvMGSfJ0gKzMJx3ZYH/949DFMqGfAF2vWL59UM1fv+PW6nr4StoLAYaVpl/nM95lxf40TeGKbUk/v7Pvl9h+9aIQlGIG0qp1XDJDSUa6IzZhz3sr+FssjGyaX3IjudjgmLSWq467Djt/ICFi336YkfdKbUxRj1Sqs6x5toiuVyya4gkqVkP3V4jaoaGD6d+laQp5qU3lMgFQhwphRbh8fvr7HrVUigL1SHl1LPynLwqR02nL/Q7/TaAScLkD95ewbk0u1YTXXrR9UVyCCbtkDXW8HwIBU47K2DJqT5hNd2NaxE2rw958fmYohxe/9qkeQIr1wScuMKnVk0ye0YaQApEDeXdN5YoyBRT2Y5GALg0Ler1XTFPPxLS2m4Qk4j/roUe51xUoD5JaDTxv5WOWYbzLisQNZJ4QFBMupeuv7tGgb1eRRM0o8dbnXQpArGDtrzhoutKRGHyTp6fuIXOQucCjwuuKEx76Hd6AZCK//u+XWHHixHVYcdgn6O/O+Zd5wcsWpJLKpKbyfWuVbjo2jJRpPTtcgzsdjSqyk++PUx/uhkDSdJFo+rY05uMsOKoDetbbiKIQAhcfE0J3xd6Xk9+22Cfo2+n5bTVAUtPzFE/zFm/M8oI9NN69qeszvPFb3WNSv1SVpwTjPjZkzEnsbwd7zwvx1d+OIewqml+fRqijR1l31BLgzRzFnsEhfRZoXL8SUmCp3kLGWEMhDiOX+7zpR90MdRn8XOjft+5QWKfyMxquHF4vQBJjledt6ZIbs2+x6tq6EGJRyURsVffcGAmbgWHI3nWKe/Ks+pdwT7PaqDU3i5R7MMVV5f2Ea3N31dnapHHo9oNFKDi3L4HNtOEikNZkXv2zwpNw8XNZ4Wq1EYXTH4Tz5oqDY7xTm/3M4+oQJAxb531MVkgR4TDHnA5ktrqZPUBjnE6pgDQjDhaO/k17hipj3/MdABUwBco+waLUhknVNi8JgTquKO+RZ45VlZ+ToXenZbbvjPE/XdXD8geUk3qCfT3Or7/zSG2PB2SR476XgnHBACcTbaf7/rnCl+6eTdf/MBuXt4cEyAjR8vUJWcTd75k+cpHe3jgB1VKpC1XMgAc2avf92Cw5lh3R5VL3l/muKU+939/mMIYrfA8H7ycoVCSY6JL3lEPAOfSc4ebGjz3eMhNn27ljAsDHvhRlcGqI7dfoYmmEajHiBF49KsAAR/hvh9UmLfEZ+0lJa77cAuvvxzz9MZwytnEmRdwpBp/RugZjPn1vXWKZcP/+mI/g3WHiLDu36pccHERFZ0R+XmZBHgbjL8ywsYH6ux6Naa1w/DLdTW2PB6yYInHr35WZ/eQJW9G6XsZVZYmkwBHtt9v0pz+n3yzQlAUbrltLrMXGAoY7vzxMH/xvm4evaPODR8qU7MOPEEtuNgR1RXJJMARDID0VO7ObsuefssNf9pC1wLDUOQYVMfZawqceVmB5zaHxOnWsAPyJeGdZwV0LvSSgpRHOQqkY17nmNrPmCR9umOexzfun0fHQo+G0xm5ozWhGogVrQm5ErhRhRuMAGFSNMqUZe9qd+CqIAFI7sj0evJG6N9h+cSVu+jfZckHMm5o+6gPBRtfMK1pjqDssyuM5CEX7NcW14DXsveazAY4Csimjv7+0tylXN5fzLtmMmcGgKNEz8lb83lmBGaUASCjDAAZZQDIKANARhkAMsoAkNFRDQDdt05uRkcOjfBNDxEASrIlGtaTrhmZqDiyVnW9qkkFUzMxBsxEq994Qm1IGRqaWjGljGYGecDQkKM2lJTenQgBRlXDMfmvSWJEWFG6d9mkDr5mkzvTSRUMQvcuS1hJT03reNdqaEToTZX8AZcZD6JYeXFzlKmAI0wFvLg5IorHLUOriCBCrwF2yl61f4Aa8H3Ysj4kQo+N7bEj3vpLjsVvWR/i++Magc2mJjuNwG/Gu1dSXduwbVODHa/FBCZTAzNd/AdG2PFazLZNe8vvToCV3xhFn0xr7LqxbujnYfcuy2P31ikhEx6szGh6yaaNNx+7t87uXTbpujr2gnWKouiTpoF5gqT/sTeWwFCFnA/3/bBCJXRMYlRmNF2rn6T6eiV03PfDCjl/XOY32ypHDcwTRm1tGyoviYwdNnAOym2Gpx4O+dX9Ndo8g4uzCZ9p5OKkV/Kv7q/x1MMh5bZxy9GpiAgqL6mtbTPV3dU3nHOPp8x3Y+KFpBDjv94yRK3hkoTKTAzMqOVvBGoNx7/eMoTnjWvWN1W9Oucer+6uvmES5nJHYhOM7e05C+U24elHQm77xjDtniHKbIEZQ5GFds9w2zeGefqRkHKbTGT8GUBSniOAzJkzpxzjNuOxJO26cAAQxCQp1hjh7++ey4qzAvbEjpyfMWBamR/DLN+w5YmQT1/TDS5prjnOeUeHIFi2+5jTenp6Kgbwenp6hlXk1tQOGPOr6sDPC42a8qVP9tLfYyn7mVcw3VZ/2Rf6eyxf+mQvjZri5yfsoOZERFTk1p6enmGStg04QOqRvVWd7pDEQhzzFjaGUpvw0paIz39sN+GQUvSEODMKDzvFcdJtPRxSPv+x3by0JaLUNmELOifgqdMd9cjemkp/13T9vLheHyi2lNrEyCUodjx7QB2UWoSXNkdsebLBmitKtLcaqnFSBDHbOn77gz2xTcT+nm7lL27uYePP67R3GWw0scAQIx7KLcO7++5MXUE3OlJsivnCJozciNCVAmNMdjoHpdakR96j99dZfmaeZYty1FGszXII3i7GW5sc2ZvtGTZvDPnzD+5m62Mh7V2GeGLmOwSD8jwN9/F6vR41fYR9AFCv12uFcukVI/JHTdUwIQhahN2vW+79YRXJC6edGdCWMzRQYpd008yA8BYw3imeCLO8ZJV/9x+G+PKn+ujfZWntmJT5mvr+RpWPDfT2PZNKd7c/ABTw6pXac4Vysd0Yc4Gqxvtdc4ARki8kRsfDd9XY+GCdcodh6bIcbTmDE4jT5o/qkido+qOyMc5w6Xyl8jcvQptJGP/gXTX+9tN93HnrMPkgaVUbR5NK29gY46vq1wa6e/8u5eeI6b7/VwWQJUuW5AdrlXvEk0vVOTsRCCAtx+rB8KDDOlh1YcB7bixz7lVFFi7xyJEcwLQobjwLMyOaFXQ9BEOyq7dju+Wxn9W47/YKTz0a4hloaTMHNLQeX+8bT62uayuWr96+fXujKRHGA0DzPVzHgo7FqLlXkOXqNGayc4RpkWYFKoNKHCudcz2Wn5lnxeqAZe/KMW++R2urGekTlG0v7507kaRn8tCQY9cblpeejdiyPmTbpga93RbfF8ptyTF2G09p7mIx4iu6DXFr+1/vf3W06J8IAKTMjmcfN/tURe4WZKmqTioJRhDkNdukQL3qiCPwfaFQhmKL2dsnMAPAXgCYpKtYbdhRryR1C/wcFEqGXLqr56Yec7Ei4in6sqDX9O3s29rkKWOIfCYCQfvc9tNF/B+I4ZQpSYL9VIPxUofTJTaDs5oxfwIQGE/wvMTaVxKmH2QORrLyHc+pxh8Y6B54ZjzmMwU2eIDtXNy5QCP5NsLl6tQywb7BZIA4Vs7dHyIGEkP50DbaHKCpr/+A5PTm3ld7X9/f6DtYAIyA4CROCnbP6/uyEfnPIJJ6CG9h5f+MDpFcGuL1QdWpfrVr1+zPv8AL4WTMnyoAmoahAto+t/M6Ef5GjJyaoFWjVMRkC/vwC4xYRHIIqNOtqnxuoLv3zlHxGzeV1T3Vh0kzTlDMF74LEuLJUhHTmeYYuv3QlgHirWe4jsyxYMQYT4WXifXrRO7fp0Eeb39X762QAAeoBID249qXGPyPqHMfFs+c0HykqjZfVPYbGR08w5vDS3drQUCt+50Y8y1H/M2BnQPb9+fNlO2yQ3w5SR8WA8yePbuNvLdWbXwdnnc2qicikttbkUuzDKJDmOFm8brEONQIkRexdqN4/p007L19fX2Dozw2yyHM8ptdlSa9xwjqSsd3zc+FutzA2SArwS0HnacqnSISZJydwtJXDUW0F2QXmG2gTzvYGAWyrfrK7jf2k8bKmwiu/n+y6Dq2NrkKxgAAAABJRU5ErkJggg==';
function buildThemedReport_(doc,o){
  const INK='#111713',LIME='#C5FF2E',MUTED='#6B7266',LINE='#E1E4DA',ZEBRA='#F6F8F1',FONT='Roboto';
  const body=doc.getBody();body.clear();
  body.setMarginTop(30).setMarginBottom(34).setMarginLeft(34).setMarginRight(34);
  const W=527; // usable width in points
  const paint=(cell,bg,fg,size,bold,align)=>{
    cell.setBackgroundColor(bg).setPaddingTop(6).setPaddingBottom(6).setPaddingLeft(8).setPaddingRight(8);
    const t=cell.editAsText();t.setFontFamily(FONT).setForegroundColor(fg).setFontSize(size).setBold(!!bold);
    const par=cell.getChild(0).asParagraph();par.setSpacingBefore(0).setSpacingAfter(0).setLineSpacing(1.1);
    if(align)par.setAlignment(align);
  };
  const L=DocumentApp.HorizontalAlignment.LEFT,R=DocumentApp.HorizontalAlignment.RIGHT,C=DocumentApp.HorizontalAlignment.CENTER;
  const money=n=>'₹'+Number(n).toLocaleString('en-IN',{minimumFractionDigits:2,maximumFractionDigits:2});

  // ---- Banner: logo + brand on black ----
  const banner=body.appendTable([['','']]);banner.setBorderWidth(0);
  banner.setColumnWidth(0,86).setColumnWidth(1,W-86);
  const bl=banner.getCell(0,0),br=banner.getCell(0,1);
  paint(bl,INK,LIME,10,true,L);paint(br,INK,'#FFFFFF',10,false,L);
  bl.setPaddingTop(14).setPaddingBottom(14).setPaddingLeft(16);br.setPaddingTop(16).setPaddingLeft(4);
  try{
    const img=bl.getChild(0).asParagraph().appendInlineImage(Utilities.newBlob(Utilities.base64Decode(AFV_LOGO_B64),'image/png','afv-logo.png'));
    img.setWidth(60).setHeight(60);
  }catch(e){bl.editAsText().setText('AFV');}
  const p1=br.appendParagraph('AKASH FINEX');p1.editAsText().setFontFamily(FONT).setFontSize(8.5).setBold(true).setForegroundColor('#9AA394');p1.setSpacingAfter(0);
  const p2=br.appendParagraph('VOICE AI');p2.editAsText().setFontFamily(FONT).setFontSize(24).setBold(true).setForegroundColor('#FFFFFF');p2.setSpacingAfter(0).setSpacingBefore(0);
  p2.editAsText().setForegroundColor(6,7,LIME);
  const p3=br.appendParagraph('PERSONAL EXPENSE INTELLIGENCE');p3.editAsText().setFontFamily(FONT).setFontSize(7.5).setBold(true).setForegroundColor('#9AA394');p3.setSpacingAfter(0);
  try{br.removeChild(br.getChild(0));}catch(e){}
  // lime rule under the banner
  const rule=body.appendTable([['']]);rule.setBorderWidth(0);rule.setColumnWidth(0,W);
  const rc=rule.getCell(0,0);rc.setBackgroundColor(LIME).setPaddingTop(2).setPaddingBottom(2);rc.editAsText().setFontSize(2);

  // ---- Title + period ----
  const reportName=o.title||{milk:'MILK REPORT',grocery:'GROCERY REPORT',other:'OTHER EXPENSES REPORT',combined:'COMPLETE MONTHLY REPORT',filtered:'FILTERED REPORT',annual:'FULL YEAR REPORT'}[o.type]||'EXPENSE REPORT';
  const t1=body.appendParagraph(reportName);t1.editAsText().setFontFamily(FONT).setFontSize(17).setBold(true).setForegroundColor(INK);t1.setSpacingBefore(16).setSpacingAfter(2);
  const gen=Utilities.formatDate(new Date(),Session.getScriptTimeZone(),'dd-MM-yyyy HH:mm');
  const t2=body.appendParagraph(o.monthLabel.toUpperCase()+'   ·   GENERATED '+gen);t2.editAsText().setFontFamily(FONT).setFontSize(8.5).setBold(true).setForegroundColor(MUTED);t2.setSpacingAfter(o.filterLabel?2:10);
  if(o.filterLabel){const t3=body.appendParagraph('FILTERS: '+o.filterLabel);t3.editAsText().setFontFamily(FONT).setFontSize(8.5).setForegroundColor(MUTED);t3.setSpacingAfter(10);}

  // ---- KPI cards ----
  const sums={};o.rows.forEach(r=>{const k=String(r[1]).split(' · ')[0];sums[k]=(sums[k]||0)+r[5];});
  const kpi=body.appendTable([['TOTAL EXPENSE','RECORDS','AVERAGE / RECORD'],[money(o.total),String(o.rows.length),money(o.rows.length?o.total/o.rows.length:0)]]);
  kpi.setBorderWidth(0);[0,1,2].forEach(c=>kpi.setColumnWidth(c,Math.floor(W/3)));
  [0,1,2].forEach(c=>{
    paint(kpi.getCell(0,c),INK,'#9AA394',7.5,true,L);paint(kpi.getCell(1,c),INK,c===0?LIME:'#FFFFFF',c===0?18:15,true,L);
    kpi.getCell(0,c).setPaddingBottom(0).setPaddingTop(9);kpi.getCell(1,c).setPaddingTop(1).setPaddingBottom(10);
  });

  // ---- Spending by type ----
  const keys=Object.keys(sums);
  if(keys.length>1){
    const sp=body.appendParagraph('SPENDING BY TYPE');sp.editAsText().setFontFamily(FONT).setFontSize(9).setBold(true).setForegroundColor(INK);sp.setSpacingBefore(14).setSpacingAfter(4);
    const st=body.appendTable(keys.map(k=>[k.toUpperCase(),money(sums[k]),(o.total?Math.round(sums[k]/o.total*1000)/10:0)+'%']));
    st.setBorderColor(LINE).setBorderWidth(0.5);st.setColumnWidth(0,W-190).setColumnWidth(1,120).setColumnWidth(2,70);
    for(let i=0;i<keys.length;i++){
      const bg=i%2?ZEBRA:'#FFFFFF';
      paint(st.getCell(i,0),bg,INK,9,true,L);paint(st.getCell(i,1),bg,INK,9,false,R);paint(st.getCell(i,2),bg,MUTED,9,false,R);
    }
  }

  // ---- Detail table (or, for very large reports, month and category summaries) ----
  const BIG=600;
  if(o.rows.length>BIG){
    const note=body.appendParagraph('This report covers '+o.rows.length+' records, so the transactions are shown as summaries. Narrow the period or the filters to get a full transaction list.');
    note.editAsText().setFontFamily(FONT).setFontSize(8.5).setForegroundColor(MUTED);note.setSpacingBefore(12).setSpacingAfter(2);
    const group=(title,keyFn,limit)=>{
      const m={},c={};o.rows.forEach(r=>{const k=keyFn(r);m[k]=(m[k]||0)+r[5];c[k]=(c[k]||0)+1;});
      let ks=Object.keys(m).sort(title==='BY MONTH'?undefined:(a,b)=>m[b]-m[a]);if(limit)ks=ks.slice(0,limit);
      const hp=body.appendParagraph('SPENDING '+title);hp.editAsText().setFontFamily(FONT).setFontSize(9).setBold(true).setForegroundColor(INK);hp.setSpacingBefore(14).setSpacingAfter(4);
      const t=body.appendTable([[title==='BY MONTH'?'MONTH':'CATEGORY','RECORDS','AMOUNT']].concat(ks.map(k=>[title==='BY MONTH'?MONTHS_[Number(k.slice(5,7))-1]+' '+k.slice(0,4):k,String(c[k]),money(m[k])])));
      t.setBorderColor(LINE).setBorderWidth(0.5);t.setColumnWidth(0,W-230).setColumnWidth(1,70).setColumnWidth(2,160);
      for(let c2=0;c2<3;c2++)paint(t.getCell(0,c2),INK,LIME,8,true,c2===0?L:R);
      for(let r=1;r<=ks.length;r++)for(let c2=0;c2<3;c2++)paint(t.getCell(r,c2),r%2?'#FFFFFF':ZEBRA,INK,8.5,c2===2,c2===0?L:R);
    };
    group('BY MONTH',r=>String(r[0]).slice(0,7));group('BY CATEGORY',r=>String(r[1]),40);
  }else{
  const dp=body.appendParagraph('TRANSACTIONS');dp.editAsText().setFontFamily(FONT).setFontSize(9).setBold(true).setForegroundColor(INK);dp.setSpacingBefore(14).setSpacingAfter(4);
  const data=[['DATE','CATEGORY','DESCRIPTION','QTY','RATE','AMOUNT']];
  const dmy=s=>/^\d{4}-\d{2}-\d{2}$/.test(s)?s.slice(8,10)+'-'+s.slice(5,7)+'-'+s.slice(0,4):s;
  o.rows.forEach(r=>data.push([dmy(String(r[0])),String(r[1]),String(r[2]),String(r[3]),String(r[4]),money(r[5])]));
  if(!o.rows.length)data.push(['—','No records found','','','',money(0)]);
  const tb=body.appendTable(data);
  tb.setBorderColor(LINE).setBorderWidth(0.5);
  [64,112,150,48,52,101].forEach((w,i)=>tb.setColumnWidth(i,w));
  for(let c=0;c<6;c++)paint(tb.getCell(0,c),INK,LIME,8,true,c===5?R:L);
  for(let r=1;r<data.length;r++)for(let c=0;c<6;c++)paint(tb.getCell(r,c),r%2?'#FFFFFF':ZEBRA,c===5?INK:'#2A3128',8.5,c===5,c===5?R:L);

  }

  // ---- Grand total bar + footer ----
  const tt=body.appendTable([['GRAND TOTAL  ·  '+o.rows.length+' RECORD'+(o.rows.length===1?'':'S'),money(o.total)]]);
  tt.setBorderWidth(0);tt.setColumnWidth(0,W-170).setColumnWidth(1,170);
  paint(tt.getCell(0,0),LIME,INK,9,true,L);paint(tt.getCell(0,1),LIME,INK,13,true,R);
  const ft=body.appendParagraph('AKASH FINEX VOICE AI  ·  SPEAK YOUR EXPENSES. LET INTELLIGENCE TRACK THEM.');
  ft.editAsText().setFontFamily(FONT).setFontSize(7).setBold(true).setForegroundColor(MUTED);ft.setAlignment(C).setSpacingBefore(14);
  // remove the empty paragraph Docs leaves at the top
  try{const f=body.getChild(0);if(f.getType()===DocumentApp.ElementType.PARAGRAPH&&f.asParagraph().getText()==='')body.removeChild(f);}catch(e){}
}

/** Run manually once from the Apps Script editor to grant PDF service permissions. */
function authorizePdfServices() {
  const doc=DocumentApp.create('AFV AI PDF permission check');
  doc.getBody().appendParagraph('PDF services authorised.');
  doc.saveAndClose();
  const file=DriveApp.getFileById(doc.getId());
  const pdf=file.getAs(MimeType.PDF);
  file.setTrashed(true);
  return 'PDF services authorised. Test PDF export from the app.';
}

function col_(n) {
  let s=''; while(n){const r=(n-1)%26;s=String.fromCharCode(65+r)+s;n=Math.floor((n-1)/26);} return s;
}

/** Ensure all 12 month blocks exist. Existing cell contents are never cleared. */
function yearSheet_(year) {
  if (!(year >= 2000 && year <= 2100)) throw new Error('Invalid year.');
  const ss=ss_(); let sh=ss.getSheetByName(String(year));
  if (!sh) sh=ss.insertSheet(String(year));
  // Twelve month blocks use columns A:AU (47 columns). New Google Sheets
  // tabs often start with only 26 columns, so expand before accessing month 7-12.
  if (sh.getMaxColumns() < 47) {
    sh.insertColumnsAfter(sh.getMaxColumns(), 47 - sh.getMaxColumns());
  }
  if (sh.getMaxRows() < 35) {
    sh.insertRowsAfter(sh.getMaxRows(), 35 - sh.getMaxRows());
  }
  for (let i=0;i<12;i++) {
    const c=1+i*4, title=String(sh.getRange(1,c).getDisplayValue()||'').trim();
    if (!title) sh.getRange(1,c,1,3).merge().setValue(MONTHS_[i].toUpperCase());
    if (!sh.getRange(2,c).getValue()) sh.getRange(2,c,1,3).setValues([['Date','Litres','Amount (₹)']]);
    sh.getRange(1,c,2,3).setFontWeight('bold').setBackground('#111713').setFontColor('#c5ff2e');
    sh.setColumnWidths(c,3,105);
    sh.getRange(3,c,31,1).setNumberFormat('dd-MM-yyyy');
    sh.getRange(3,c+1,31,1).setNumberFormat('0.00');
    sh.getRange(3,c+2,31,1).setNumberFormat('₹#,##0.00');
    if (!sh.getRange(35,c).getValue()) sh.getRange(35,c).setValue('MONTH TOTAL').setFontWeight('bold');
    if (!sh.getRange(35,c+1).getFormula()) sh.getRange(35,c+1).setFormula('=SUM('+col_(c+1)+'3:'+col_(c+1)+'33)');
    if (!sh.getRange(35,c+2).getFormula()) sh.getRange(35,c+2).setFormula('=SUM('+col_(c+2)+'3:'+col_(c+2)+'33)');
  }
  sh.setFrozenRows(2);
  return sh;
}
function saveEntry_(p) {
  const date=dateFromISO_(p.date), quantity=Number(p.quantity);
  if (!(quantity>0) || quantity>100) throw new Error('Enter a quantity greater than 0 and no more than 100 litres.');
  const year=date.getFullYear(), month=date.getMonth(), rate=getRateForDate_(date);
  const amount=Math.round(quantity*rate*100)/100, sh=yearSheet_(year), c=1+month*4;
  const vals=sh.getRange(3,c,31,1).getValues(); let row=0;
  for(let i=0;i<vals.length;i++){
    const v=vals[i][0];
    if(v instanceof Date && v.getFullYear()===year && v.getMonth()===month && v.getDate()===date.getDate()){row=i+3;break;}
  }
  if(!row) for(let i=0;i<vals.length;i++) if(!vals[i][0]){row=i+3;break;}
  if(!row) throw new Error('No free daily row remains for this month.');
  sh.getRange(row,c,1,3).setValues([[date,quantity,amount]]);
  return {ok:true,message:'Milk entry saved.',date:iso_(date),quantity:quantity,rate:rate,amount:amount,rowIndex:row};
}
function normaliseMilkSheetDate_(value, displayValue, year, month) {
  // Sheets normally returns a Date object. Older/imported records may be text.
  if (value instanceof Date && !isNaN(value.getTime())) {
    return new Date(value.getFullYear(), value.getMonth(), value.getDate());
  }
  const raw=String(displayValue || value || '').trim();
  if (!raw) return null;
  let m=raw.match(/^(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})$/);
  if (m) {
    const d=new Date(Number(m[3]),Number(m[2])-1,Number(m[1]));
    if(d.getFullYear()===Number(m[3])&&d.getMonth()===Number(m[2])-1&&d.getDate()===Number(m[1]))return d;
    return null;
  }
  m=raw.match(/^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})$/);
  if (m) {
    const d=new Date(Number(m[1]),Number(m[2])-1,Number(m[3]));
    if(d.getFullYear()===Number(m[1])&&d.getMonth()===Number(m[2])-1&&d.getDate()===Number(m[3]))return d;
    return null;
  }
  // Handle numeric Sheets serial dates without interpreting arbitrary numbers as dates.
  if (typeof value==='number' && value>20000 && value<80000) {
    const d=new Date(Date.UTC(1899,11,30)+value*86400000);
    return new Date(d.getUTCFullYear(),d.getUTCMonth(),d.getUTCDate());
  }
  return null;
}
function getMonthData_(year,month) {
  validatePeriod_(year,month);
  const sh=yearSheet_(year), c=1+(month-1)*4;
  const range=sh.getRange(3,c,31,3), rows=range.getValues(), shown=range.getDisplayValues();
  const entries=[];
  rows.forEach((r,i)=>{
    const date=normaliseMilkSheetDate_(r[0],shown[i][0],year,month);
    if(!date || date.getFullYear()!==year || date.getMonth()+1!==month) return;
    entries.push({date:iso_(date),quantity:Number(r[1])||Number(shown[i][1])||0,amount:Number(r[2])||Number(String(shown[i][2]).replace(/[^0-9.-]/g,''))||0,rowIndex:i+3});
  });
  entries.sort((a,b)=>a.date.localeCompare(b.date));
  return {ok:true,year:year,month:month,entries:entries,totalLitres:entries.reduce((s,x)=>s+x.quantity,0),
    totalExpense:entries.reduce((s,x)=>s+x.amount,0),rate:currentRate_()};
}
function validatePeriod_(year,month) {
  if (!(year>=2000 && year<=2100) || !(month>=1 && month<=12)) throw new Error('Invalid month or year.');
}
function getInitData_() {
  const ss=ss_(); settings_();
  const now=new Date(); yearSheet_(now.getFullYear());
  const years=ss.getSheets().map(s=>s.getName()).map(n=>n.match(/^(?:(?:EXPENSES|OTHER_EXPENSES)_)?(20\d{2})$/))
    .filter(Boolean).map(m=>m[1]).filter((v,i,a)=>a.indexOf(v)===i).sort().reverse();
  return {ok:true,years:years,currentYear:now.getFullYear(),currentMonth:now.getMonth()+1,rate:currentRate_()};
}

/** Grocery ledger: Date, Category, Item, Amount, Notes, Created At. */
function expenseYearSheet_(year) {
  const ss=ss_(), name='EXPENSES_'+year; let sh=ss.getSheetByName(name);
  if(!sh){sh=ss.insertSheet(name);sh.getRange(1,1,1,8).setValues([['Date','Category','Item','Amount (₹)','Notes','Created At','Expense ID','Payment Mode']]);
    sh.getRange(1,1,1,8).setFontWeight('bold').setBackground('#111713').setFontColor('#c5ff2e');sh.setFrozenRows(1);
    sh.setColumnWidths(1,8,125);sh.setColumnWidth(3,180);sh.setColumnWidth(5,220);sh.getRange('A:A').setNumberFormat('dd-MM-yyyy');sh.getRange('D:D').setNumberFormat('₹#,##0.00');}
  prepareExpenseSheet_(sh,'grocery');
  return sh;
}
function groceryDesc_(head,sub,subsub,item,sss){return [head,sub,subsub,sss,item].map(x=>String(x||'').trim()).filter(Boolean).join(' · ');}
function grocerySubLabel_(sub,subsub,sss){return [sub,subsub,sss].map(x=>String(x||'').trim()).filter(Boolean).join(' / ');}
function saveExpense_(p) {
  const date=dateFromISO_(p.date), category=String(p.category||'').trim(), sub=String(p.subcategory||'').trim(), subsub=String(p.subsubcategory||'').trim(), sss=String(p.subsubsubcategory||'').trim(), item=String(p.item||'').trim();
  const amount=Number(p.amount), notes=String(p.notes||'').trim();
  if(!category||category.length>50) throw new Error('Choose a grocery head (maximum 50 characters).');
  if(sub.length>60||subsub.length>60||sss.length>400) throw new Error('Sub-head names can be at most 60 characters.');
  if(subsub&&!sub) throw new Error('Choose a sub-head before a sub-sub-head.');
  if(sss&&!subsub) throw new Error('Choose a sub-sub-head before a sub-sub-sub-head.');
  if(item.length>100) throw new Error('The item / description can be at most 100 characters.');
  if(!(amount>0)||amount>10000000) throw new Error('Enter a valid expense amount.');
  const mode0=modeOf_(p.paymentMode,PAY_MODES_),rm=resolveMode_(mode0,splitOf_(p,r2_(amount)),r2_(amount)),mode=rm.mode;
  return withLock_(25000,()=>{
    const path=ensureGroceryPath_(category,sub,subsub,sss);
    const sh=expenseYearSheet_(date.getFullYear()),created=new Date(),value=r2_(amount),id='GROCERY-'+Utilities.getUuid();
    sh.appendRow([date,path.head,item,value,notes,created,id,mode,path.sub,path.subsub,rm.cell,path.subsubsub]);
    // Only a genuine credit purchase creates a due. Cash, UPI and "not specified" never do.
    if(mode==='CREDIT')createDue_('GROCERY',date,groceryDesc_(path.head,path.sub,path.subsub,item,path.subsubsub),value,id,path.head,grocerySubLabel_(path.sub,path.subsub,path.subsubsub));
    return {ok:true,message:mode==='CREDIT'?'Expense saved as a credit purchase — pending due created.':'Expense saved.',date:iso_(date),category:path.head,subcategory:path.sub,subsubcategory:path.subsub,subsubsubcategory:path.subsubsub,item:item,amount:value,paymentMode:mode,paymentSplit:rm.cell?parseSplit_(rm.cell):null,expenseId:id};
  });
}
function getExpenses_(year,month) {
  validatePeriod_(year,month);const sh=ss_().getSheetByName('EXPENSES_'+year);
  if(!sh||sh.getLastRow()<2)return {ok:true,year:year,month:month,entries:[],totalExpense:0,entryCount:0};
  prepareExpenseSheet_(sh,'grocery');
  const rows=sh.getRange(2,1,sh.getLastRow()-1,12).getValues(),dues=dueMap_();
  const entries=rows.map((r,i)=>({r:r,rowIndex:i+2})).filter(x=>x.r[0] instanceof Date&&x.r[0].getFullYear()===year&&x.r[0].getMonth()+1===month)
    .map(x=>{const mode=String(x.r[7]||'').toUpperCase(),d=mode==='CREDIT'?dues[String(x.r[6])]:null;
      return {date:iso_(x.r[0]),category:String(x.r[1]),subcategory:String(x.r[8]||''),subsubcategory:String(x.r[9]||''),subsubsubcategory:String(x.r[11]||''),item:String(x.r[2]||''),amount:Number(x.r[3])||0,notes:String(x.r[4]||''),rowIndex:x.rowIndex,expenseId:String(x.r[6]||''),paymentMode:mode,paymentSplit:mode==='SPLIT'?parseSplit_(x.r[10]):null,
        dueStatus:d?d.status:'',dueBalance:d?d.balance:0,duePaid:d?d.paid:0};})
    .sort((a,b)=>b.date.localeCompare(a.date));
  return {ok:true,year:year,month:month,entries:entries,totalExpense:entries.reduce((s,x)=>s+x.amount,0),entryCount:entries.length};
}

/** Custom category tree. Existing setup sheet rows remain valid. */
function otherSetupSheet_() {
  const ss=ss_();let sh=ss.getSheetByName('OTHER_EXPENSE_SETUP');
  if(!sh){sh=ss.insertSheet('OTHER_EXPENSE_SETUP');sh.getRange(1,1,1,4).setValues([['Expense Head','Subhead','Sub-subhead','Created At']]);
    sh.getRange(1,1,1,4).setFontWeight('bold').setBackground('#111713').setFontColor('#c5ff2e');sh.setFrozenRows(1);sh.setColumnWidths(1,4,180);
    sh.getRange(2,1,6,4).setValues([['Travel','Ooty Trip','',''],['Travel','Kodaikanal Trip','',''],['Education','College Fees','',''],['Home','Repairs','',''],['Medical','','',''],['Shopping','','','']]);}
  // Upgrade legacy 3-column setup in place by inserting a new column before Created At.
  const headers=sh.getRange(1,1,1,Math.max(3,sh.getLastColumn())).getDisplayValues()[0];
  if(headers[2] !== 'Sub-subhead') { sh.insertColumnBefore(3); sh.getRange(1,3).setValue('Sub-subhead'); }
  ensureDeepSetupCol_(sh);
  return sh;
}
function getOtherSetup_() {
  const sh=otherSetupSheet_(),last=sh.getLastRow(),rows=last>1?sh.getRange(2,1,last-1,5).getDisplayValues():[];
  return treeFromRows_(rows,CLEAN_OTHER_);
}
function addOtherHead_(p) {
  const name=String(p.name||'').trim();if(!name||name.length>50)throw new Error('Enter a head name up to 50 characters.');
  const setup=getOtherSetup_();if(setup.heads.some(x=>x.name.toLowerCase()===name.toLowerCase()))throw new Error('That expense head already exists.');
  otherSetupSheet_().appendRow([name,'','',new Date()]);return {ok:true,message:'Expense head added.',name:name};
}
function addOtherSubhead_(p) {
  const head=String(p.head||'').trim(),name=String(p.name||'').trim();if(!head||!name||name.length>60)throw new Error('Select a head and enter a subcategory up to 60 characters.');
  const setup=getOtherSetup_(),h=setup.heads.find(x=>x.name.toLowerCase()===head.toLowerCase());if(!h)throw new Error('Unknown main category.');
  if(h.subheads.some(x=>x.name.toLowerCase()===name.toLowerCase()))throw new Error('That subcategory already exists.');
  otherSetupSheet_().appendRow([h.name,name,'',new Date()]);return {ok:true,message:'Subcategory added.',head:h.name,name:name};
}
function addOtherSubsubhead_(p) {
  const head=String(p.head||'').trim(),sub=String(p.subhead||'').trim(),name=String(p.name||'').trim();
  if(!head||!sub||!name||name.length>60)throw new Error('Main category, subcategory and sub-subcategory are required.');
  const setup=getOtherSetup_(),h=setup.heads.find(x=>x.name.toLowerCase()===head.toLowerCase());if(!h)throw new Error('Unknown main category.');
  const s=h.subheads.find(x=>x.name.toLowerCase()===sub.toLowerCase());if(!s)throw new Error('Unknown subcategory.');
  if(s.subsubheads.some(x=>x.toLowerCase()===name.toLowerCase()))throw new Error('That sub-subcategory already exists.');
  otherSetupSheet_().appendRow([h.name,s.name,name,new Date()]);return {ok:true,message:'Sub-subcategory added.',name:name};
}
function otherExpenseSheet_(year) {
  const ss=ss_(),name='OTHER_EXPENSES_'+year;let sh=ss.getSheetByName(name);
  if(!sh){sh=ss.insertSheet(name);sh.getRange(1,1,1,10).setValues([['Date','Expense Head','Subcategory','Caption','Amount (₹)','Created At','Year-Month','Sub-subcategory','Expense ID','Payment Mode']]);
    sh.getRange(1,1,1,10).setFontWeight('bold').setBackground('#111713').setFontColor('#c5ff2e');sh.setFrozenRows(1);sh.setColumnWidths(1,10,135);sh.setColumnWidth(4,230);sh.getRange('A:A').setNumberFormat('dd-MM-yyyy');sh.getRange('E:E').setNumberFormat('₹#,##0.00');}
  const lastCol=sh.getLastColumn();
  if(lastCol<8){sh.getRange(1,8).setValue('Sub-subcategory');sh.getRange(1,8).setFontWeight('bold').setBackground('#111713').setFontColor('#c5ff2e');}
  prepareExpenseSheet_(sh,'other');
  return sh;
}
function saveOtherExpense_(p) {
  const date=dateFromISO_(p.date),head=String(p.head||'').trim(),sub=String(p.subhead||'').trim(),subsub=String(p.subsubhead||'').trim(),deepIn=String(p.subsubsubhead||'').trim();
  const caption=String(p.description||p.caption||'').trim(),amount=Number(p.amount);
  if(!head)throw new Error('Choose a main category.');if(!(amount>0)||amount>100000000)throw new Error('Enter a valid amount.');
  const setup=getOtherSetup_(),h=setup.heads.find(x=>x.name.toLowerCase()===head.toLowerCase());if(!h)throw new Error('Main category not found.');
  if(sub&&!h.subheads.some(x=>x.name.toLowerCase()===sub.toLowerCase()))throw new Error('Subcategory does not belong to this main category.');
  if(subsub){const s=h.subheads.find(x=>x.name.toLowerCase()===sub.toLowerCase());if(!s||!s.subsubheads.some(x=>x.toLowerCase()===subsub.toLowerCase()))throw new Error('Sub-subcategory does not belong to this subcategory.');}
  if(deepIn&&!subsub)throw new Error('Choose a sub-subcategory before the deeper levels.');
  if(deepIn.length>400)throw new Error('The deeper levels are too long.');
  const mode0=modeOf_(p.paymentMode,PAY_MODES_),rm=resolveMode_(mode0,splitOf_(p,r2_(amount)),r2_(amount)),mode=rm.mode;
  return withLock_(25000,()=>{
    const sh=otherExpenseSheet_(date.getFullYear()),value=r2_(amount),created=new Date(),id='OTHER-'+Utilities.getUuid();
    let deep='';if(deepIn){const sbN=h.subheads.find(x=>x.name.toLowerCase()===sub.toLowerCase()),ssN=sbN.subsubheads.find(x=>x.toLowerCase()===subsub.toLowerCase());deep=ensureDeepPath_(otherSetupSheet_(),h.name,sbN.name,ssN,(sbN.deep||{})[ssN]||[],deepIn);}
    sh.appendRow([date,h.name,sub,caption,value,created,Utilities.formatDate(date,Session.getScriptTimeZone(),'yyyy-MM'),subsub,id,mode,rm.cell,deep]);
    if(mode==='CREDIT')createDue_('OTHER',date,[h.name,sub,subsub,deep,caption].filter(Boolean).join(' · '),value,id,h.name,[sub,subsub,deep].filter(Boolean).join(' / '));
    return {ok:true,message:mode==='CREDIT'?'Other expense saved as credit — pending due created.':'Other expense saved.',date:iso_(date),head:h.name,subhead:sub,subsubhead:subsub,subsubsubhead:deep,description:caption,amount:value,paymentMode:mode,paymentSplit:rm.cell?parseSplit_(rm.cell):null,expenseId:id};
  });
}
function getOtherExpenses_(year,month) {
  validatePeriod_(year,month);const sh=ss_().getSheetByName('OTHER_EXPENSES_'+year);
  if(!sh||sh.getLastRow()<2)return {ok:true,year:year,month:month,entries:[],totalExpense:0,entryCount:0};
  prepareExpenseSheet_(sh,'other');
  const rows=sh.getRange(2,1,sh.getLastRow()-1,12).getValues(),dues=dueMap_();
  const entries=rows.map((r,i)=>({r:r,rowIndex:i+2})).filter(x=>x.r[0] instanceof Date&&x.r[0].getFullYear()===year&&x.r[0].getMonth()+1===month)
    .map(x=>{const mode=String(x.r[9]||'').toUpperCase(),d=mode==='CREDIT'?dues[String(x.r[8])]:null;
      return {date:iso_(x.r[0]),head:String(x.r[1]),subhead:String(x.r[2]||''),description:String(x.r[3]||''),amount:Number(x.r[4])||0,rowIndex:x.rowIndex,subsubhead:String(x.r[7]||''),subsubsubhead:String(x.r[11]||''),
        expenseId:String(x.r[8]||''),paymentMode:mode,paymentSplit:mode==='SPLIT'?parseSplit_(x.r[10]):null,dueStatus:d?d.status:'',dueBalance:d?d.balance:0,duePaid:d?d.paid:0};})
    .sort((a,b)=>b.date.localeCompare(a.date));
  return {ok:true,year:year,month:month,entries:entries,totalExpense:entries.reduce((s,x)=>s+x.amount,0),entryCount:entries.length};
}

/** Update a milk record. The amount is recalculated using the rate effective
 * on the edited date, not today's current rate. Supports moving a record to
 * another month/year while preserving the original row until the new row saves.
 */
function updateMilk_(p) {
  const oldYear=Number(p.year), oldMonth=Number(p.month), row=Number(p.rowIndex);
  validatePeriod_(oldYear,oldMonth);
  if (!(row>=3 && row<=33)) throw new Error('Milk record not found.');
  const oldSh=ss_().getSheetByName(String(oldYear));
  if (!oldSh) throw new Error('Milk record not found.');
  const oldCol=1+(oldMonth-1)*4;
  const oldDate=oldSh.getRange(row,oldCol).getValue();
  if (!(oldDate instanceof Date) || oldDate.getFullYear()!==oldYear || oldDate.getMonth()+1!==oldMonth)
    throw new Error('Milk record not found at that date. Refresh and retry.');

  const date=dateFromISO_(p.date), quantity=Number(p.quantity);
  if (!(quantity>0) || quantity>100) throw new Error('Enter a quantity greater than 0 and no more than 100 litres.');
  const newYear=date.getFullYear(), newMonth=date.getMonth()+1, newCol=1+(newMonth-1)*4;
  const rate=getRateForDate_(date); // historical rate for this exact date
  const amount=Math.round(quantity*rate*100)/100;
  const targetSh=yearSheet_(newYear);
  let targetRow=row;
  if (newYear!==oldYear || newMonth!==oldMonth) {
    const vals=targetSh.getRange(3,newCol,31,3).getValues();
    if (vals.some(r=>r[0] instanceof Date && dateKey_(r[0])===dateKey_(date)))
      throw new Error('A milk entry already exists for the selected date. Choose another date.');
    targetRow=0;
    for(let i=0;i<vals.length;i++) if(!vals[i][0]) { targetRow=i+3; break; }
    if(!targetRow) throw new Error('No free daily row remains in the selected month.');
  }
  targetSh.getRange(targetRow,newCol,1,3).setValues([[date,quantity,amount]]);
  if (targetSh.getSheetId()!==oldSh.getSheetId() || targetRow!==row || newCol!==oldCol)
    oldSh.getRange(row,oldCol,1,3).clearContent();
  SpreadsheetApp.flush();
  return {ok:true,message:'Milk record updated using the rate effective on '+iso_(date)+'.',date:iso_(date),quantity:quantity,rate:rate,amount:amount,rowIndex:targetRow};
}

/** Delete only the selected transaction row. Category/setup records are never deleted. */
function deleteMilk_(p) {
  const year=Number(p.year),month=Number(p.month),row=Number(p.rowIndex);validatePeriod_(year,month);
  const sh=ss_().getSheetByName(String(year));const c=1+(month-1)*4;
  if(!sh||!(row>=3&&row<=33))throw new Error('Milk record not found.');
  const date=sh.getRange(row,c).getValue();if(!(date instanceof Date)||date.getFullYear()!==year||date.getMonth()+1!==month)throw new Error('Milk record not found at that date.');
  sh.getRange(row,c,1,3).clearContent();return {ok:true,message:'Milk record deleted.'};
}
function deleteLedgerRow_(type,p) {
  const year=Number(p.year),month=Number(p.month),row=Number(p.rowIndex);validatePeriod_(year,month);
  const name=type==='grocery'?'EXPENSES_'+year:'OTHER_EXPENSES_'+year,sh=ss_().getSheetByName(name);
  if(!sh||!(row>=2&&row<=sh.getLastRow()))throw new Error('Expense record not found.');
  return withLock_(25000,()=>{
    prepareExpenseSheet_(sh,type);
    const d=sh.getRange(row,1).getValue();if(!(d instanceof Date)||d.getFullYear()!==year||d.getMonth()+1!==month)throw new Error('Expense record does not match the selected month.');
    // A credit purchase that already has payments needs explicit confirmation; its due and payment rows are then removed with it (no orphans).
    removeDueForRow_(type,sh,row,String(p.confirmCascade||'')==='1');
    sh.deleteRow(row);return {ok:true,message:'Expense record deleted.'};
  });
}


/** Run once manually and authorize. Creates/repairs the current YYYY milk sheet daily. */
function installYearlySheetTrigger_() {
  const exists=ScriptApp.getProjectTriggers().some(t=>t.getHandlerFunction()==='ensureCurrentYearSheet_');
  if(!exists) ScriptApp.newTrigger('ensureCurrentYearSheet_').timeBased().everyDays(1).atHour(1).create();
}
function ensureCurrentYearSheet_() {
  yearSheet_(new Date().getFullYear());
}

/* =====================================================================
 * PAYMENT CENTRE
 * Ledger sheet AFV_PAYMENT_LEDGER — one row per obligation:
 *   ID | TYPE | ORIGINAL DATE | DESCRIPTION | AMOUNT | PAID AMOUNT | STATUS | LAST PAID DATE | SOURCE KEY | HISTORY(JSON)
 * MILK      one row per month (key MILK-YYYY-MM), rebuilt from the daily entries
 * GROCERY / OTHER   one row per CREDIT purchase (key GROCERY-<createdMs>)
 * RECURRING one row per template per month (key REC-<templateId>-YYYY-MM)
 * ===================================================================== */

/* =====================================================================
 * v84 — PAYMENT MODES, SPLIT PAYMENTS AND THE PAYMENT TRANSACTION LEDGER
 *
 * Expense rows gain two trailing columns (existing columns never move):
 *   EXPENSES_YYYY        … F Created At | G Expense ID | H Payment Mode
 *   OTHER_EXPENSES_YYYY  … H Sub-subcategory | I Expense ID | J Payment Mode
 * Payment mode is optional: '' (not specified), CASH, UPI or CREDIT.
 * Only CREDIT creates a pending due in AFV_PAYMENT_LEDGER.
 * Every payment against a due is one row in AFV_PAYMENT_TXNS (never overwritten).
 * ===================================================================== */
const PAY_MODES_=['CASH','UPI','CREDIT'];
const SETTLE_MODES_=['CASH','UPI'];
let LOCK_DEPTH_=0;
function withLock_(ms,fn){
  if(LOCK_DEPTH_>0)return fn();
  const l=LockService.getScriptLock();l.waitLock(ms);LOCK_DEPTH_++;
  try{return fn();}finally{LOCK_DEPTH_--;l.releaseLock();}
}
function modeOf_(v,allowed){
  const m=String(v===undefined||v===null?'':v).trim().toUpperCase();
  if(!m)return '';
  if(allowed.indexOf(m)<0)throw new Error(allowed.indexOf('CREDIT')<0&&m==='CREDIT'?'Credit cannot be used to settle a due. Choose Cash or UPI, or leave the mode empty.':'Invalid payment mode. Use Cash, UPI'+(allowed.indexOf('CREDIT')>=0?', Credit':'')+' or leave it empty.');
  return m;
}
function exCols_(type){return type==='grocery'?{width:6,id:7,mode:8,split:11,prefix:'GROCERY',amt:3}:{width:8,id:9,mode:10,split:11,prefix:'OTHER',amt:4};}
/** v85 — optional multi-mode payment, e.g. ₹700 Cash + ₹300 UPI. Stored as mode 'SPLIT' + JSON in column K. */
function splitOf_(p,amount){
  if(p.splitCash===undefined&&p.splitUpi===undefined)return null;           // not supplied -> caller keeps what is stored
  const cash=r2_(Number(p.splitCash)||0),upi=r2_(Number(p.splitUpi)||0);
  if(cash<0||upi<0)throw new Error('Split amounts cannot be negative.');
  if(cash+upi>amount+0.004)throw new Error('Cash ₹'+cash.toFixed(2)+' + UPI ₹'+upi.toFixed(2)+' is more than the expense amount ₹'+r2_(amount).toFixed(2)+'.');
  return {cash:cash,upi:upi};
}
function splitJson_(sp){return (sp&&sp.cash>0&&sp.upi>0)||(sp&&(sp.cash>0||sp.upi>0))?JSON.stringify({CASH:sp.cash||0,UPI:sp.upi||0}):'';}
function parseSplit_(v){try{const o=JSON.parse(String(v||''));return {cash:Number(o.CASH)||0,upi:Number(o.UPI)||0};}catch(e){return {cash:0,upi:0};}}
/** Turns the chosen mode + optional split into the {mode, splitCell} pair to store. Credit can never be combined with a split. */
function resolveMode_(mode,sp,amount){
  if(!sp||(sp.cash<=0&&sp.upi<=0))return {mode:mode,cell:''};
  if(mode==='CREDIT')throw new Error('Credit cannot be combined with a Cash/UPI split. Choose either Credit or a Cash/UPI split.');
  if(sp.cash>0&&sp.upi<=0&&Math.abs(sp.cash-amount)<0.005)return {mode:'CASH',cell:''};
  if(sp.upi>0&&sp.cash<=0&&Math.abs(sp.upi-amount)<0.005)return {mode:'UPI',cell:''};
  return {mode:'SPLIT',cell:splitJson_(sp)};
}
/** Adds Expense ID + Payment Mode columns to an expense sheet and back-fills them once.
 *  Old rows keep the key their credit due already uses, so no due is orphaned or duplicated.
 *  A back-filled row is marked CREDIT only when a due exists for it; otherwise its mode stays blank (unknown). */
function prepareExpenseSheet_(sh,type){
  if(type==='grocery'){ // v84: Sub-category (I) and Sub-subcategory (J) for the grocery head tree
    if(sh.getMaxColumns()<10)sh.insertColumnsAfter(sh.getMaxColumns(),10-sh.getMaxColumns());
    const g=sh.getRange(1,9,1,2).getDisplayValues()[0];
    if(g[0]!=='Sub-category'||g[1]!=='Sub-subcategory')ensureHeaders_(sh,9,['Sub-category','Sub-subcategory']);
  }
  if(sh.getMaxColumns()<11)sh.insertColumnsAfter(sh.getMaxColumns(),11-sh.getMaxColumns());
  if(String(sh.getRange(1,11).getDisplayValue()||'')!=='Payment Split')ensureHeaders_(sh,11,['Payment Split']);
  // v98: levels 4+ (e.g. Groceries › Provisions › Shop name › Balaji Anna Shop › Counter 2) live as one path in column L of both ledgers
  if(sh.getMaxColumns()<12)sh.insertColumnsAfter(sh.getMaxColumns(),12-sh.getMaxColumns());
  if(String(sh.getRange(1,12).getDisplayValue()||'')!==DEEP_HDR_)ensureHeaders_(sh,12,[DEEP_HDR_]);
  const c=exCols_(type),n=sh.getLastRow();
  const h=sh.getRange(1,c.id,1,2).getDisplayValues()[0],needHdr=h[0]!=='Expense ID'||h[1]!=='Payment Mode';
  if(type==='other'&&String(sh.getRange(1,8).getValue()||'')==='')ensureHeaders_(sh,8,['Sub-subcategory']);
  if(needHdr)ensureHeaders_(sh,c.id,['Expense ID','Payment Mode']);
  if(n<2)return;
  const vals=sh.getRange(2,c.id,n-1,2).getValues();
  let blank=false;vals.forEach(r=>{if(!r[0])blank=true;});
  if(!blank&&!needHdr)return;
  withLock_(25000,()=>{
    const cur=sh.getRange(2,c.id,n-1,2).getValues(),created=sh.getRange(2,6,n-1,1).getValues(),idx=ledgerKeyIndex_(paymentSheet_()),used={};
    cur.forEach(r=>{if(r[0])used[String(r[0])]=1;});
    let changed=false;
    cur.forEach((r,i)=>{
      if(!r[0]){
        const ts=created[i][0] instanceof Date?created[i][0].getTime():0,legacy=ts?c.prefix+'-'+ts:'';
        r[0]=(legacy&&!used[legacy])?legacy:c.prefix+'-'+Utilities.getUuid();used[r[0]]=1;changed=true;
      }
      if(!String(r[1]||'').trim()&&idx[String(r[0])]){r[1]='CREDIT';changed=true;}
    });
    if(changed)sh.getRange(2,c.id,n-1,2).setValues(cur);
  });
}
/** Ledger lookups: key -> {row,id,amount,paid,status} */
function dueMap_(){
  const s=paymentSheet_(),n=s.getLastRow(),m={};
  if(n>1)s.getRange(2,1,n-1,10).getValues().forEach((r,i)=>{if(r[8]){const a=Number(r[4])||0,p=Number(r[5])||0;m[String(r[8])]={row:i+2,id:String(r[0]),amount:a,paid:p,balance:r2_(Math.max(0,a-p)),status:statusOf_(a,p)};}});
  return m;
}

/* ---------- Payment transactions (one row per payment, never overwritten) ---------- */
const TXN_HEADERS_=['TXN ID','DUE ID','EXPENSE ID','TYPE','EXPENSE HEAD','SUB-HEAD','DESCRIPTION','ORIGINAL EXPENSE DATE','ORIGINAL BILL AMOUNT','PAYMENT DATE','PAYMENT AMOUNT','PAYMENT MODE','REMAINING BALANCE','PAYMENT STATUS','RECORDED AT','REQUEST KEY','SOURCE'];
function txnSheet_(){return memoSheet_('txn',txnSheetRaw_);}
function txnSheetRaw_(){
  const ss=ss_();let s=ss.getSheetByName('AFV_PAYMENT_TXNS');
  if(!s){
    s=afvSheet_('AFV_PAYMENT_TXNS',TXN_HEADERS_);
    s.getRange('H:H').setNumberFormat('dd-MM-yyyy');s.getRange('J:J').setNumberFormat('dd-MM-yyyy');
    s.getRange('I:I').setNumberFormat('₹#,##0.00');s.getRange('K:K').setNumberFormat('₹#,##0.00');s.getRange('M:M').setNumberFormat('₹#,##0.00');
    s.setColumnWidths(1,17,130);s.setColumnWidth(7,260);
  }
  const props=PropertiesService.getScriptProperties();
  if(!props.getProperty('AFV_TXN_MIGRATED_V1')){withLock_(25000,()=>{migrateTxns_(s);props.setProperty('AFV_TXN_MIGRATED_V1','1');});}
  return s;
}
function headSubFallback_(type,desc){
  type=String(type||'').toUpperCase();
  if(type==='MILK')return ['Milk',''];
  if(type==='RECURRING')return ['Recurring',''];
  if(type==='GROCERY'||type==='OTHER')return [String(desc||'').split(' · ')[0]||type,''];
  return [type,''];
}
/** One-time: turns the old per-due HISTORY JSON into individual transaction rows. Safe to re-run (request keys are unique). */
function migrateTxns_(t){
  const L=paymentSheet_(),n=L.getLastRow();if(n<2)return;
  const have={},tn=t.getLastRow();
  if(tn>1)t.getRange(2,16,tn-1,1).getDisplayValues().forEach(r=>{have[r[0]]=1;});
  const out=[],now=new Date();
  L.getRange(2,1,n-1,12).getValues().forEach(r=>{
    const total=Number(r[4])||0,paid=Number(r[5])||0;if(paid<=0.004)return;
    let hist=[];try{hist=JSON.parse(String(r[9]||'[]'));}catch(e){}
    const hs=String(r[10]||'')?[String(r[10]),String(r[11]||'')]:headSubFallback_(r[1],r[3]);
    let run=0,sum=0;
    const push=(key,date,amt)=>{
      run=r2_(run+amt);sum=r2_(sum+amt);const rem=r2_(Math.max(0,total-run));
      if(have[key])return;have[key]=1;
      out.push([id_('TXN'),String(r[0]),String(r[8]),String(r[1]),hs[0],hs[1],String(r[3]),r[2] instanceof Date?r[2]:'',total,date,amt,'',rem,rem<=0.004?'PAID':'PARTIAL',now,key,'MIGRATED']);
    };
    hist.forEach((h,i)=>{
      const amt=r2_(h&&h.amount);if(!(amt>0))return;
      let d;try{d=dateFromISO_(String(h.date));}catch(e){d=(r[7] instanceof Date)?r[7]:r[2];}
      push('MIG-'+r[0]+'-'+i,d,amt);
    });
    if(paid-sum>0.004)push('MIG-'+r[0]+'-adj',(r[7] instanceof Date)?r[7]:r[2],r2_(paid-sum));
  });
  if(out.length)t.getRange(t.getLastRow()+1,1,out.length,17).setValues(out);
}
function allTxns_(){
  const t=txnSheet_(),n=t.getLastRow();
  if(n<2)return [];
  return t.getRange(2,1,n-1,17).getValues().map((r,i)=>({row:i+2,txnId:String(r[0]),dueId:String(r[1]),expenseId:String(r[2]),type:String(r[3]),head:String(r[4]||''),sub:String(r[5]||''),
    description:String(r[6]||''),expenseDate:r[7] instanceof Date?iso_(r[7]):'',billAmount:Number(r[8])||0,paymentDate:r[9] instanceof Date?iso_(r[9]):'',amount:Number(r[10])||0,
    mode:String(r[11]||'').toUpperCase(),remaining:Number(r[12])||0,status:String(r[13]||''),recordedAt:r[14] instanceof Date?r[14].getTime():0,requestKey:String(r[15]||''),source:String(r[16]||'')}));
}
/** Resolves Head / Sub-head of a due; expense-backed dues are looked up by Expense ID. Result is cached on the due row. */
function dueHeadSub_(L,row,r){
  const h=String(r[10]||''),s=String(r[11]||'');if(h)return [h,s];
  const type=String(r[1]||'').toUpperCase();let res=headSubFallback_(type,r[3]);
  if((type==='GROCERY'||type==='OTHER')&&r[2] instanceof Date){
    const sh=ss_().getSheetByName((type==='GROCERY'?'EXPENSES_':'OTHER_EXPENSES_')+r[2].getFullYear());
    if(sh&&sh.getLastRow()>1){
      const c=exCols_(type.toLowerCase()==='grocery'?'grocery':'other'),rows=sh.getRange(2,1,sh.getLastRow()-1,Math.max(c.id,8)).getValues();
      const hit=rows.find(x=>String(x[c.id-1])===String(r[8]));
      if(hit)res=type==='GROCERY'?[String(hit[1]),'']:[String(hit[1]),[hit[2],hit[7]].filter(Boolean).join(' / ')];
    }
  }
  L.getRange(row,11,1,2).setValues([res]);return res;
}
/** Records one or more payments (split payments) against one due in a single atomic step.
 *  lines = JSON [{amount,mode,date}] (mode optional: CASH|UPI). requestId makes a retry safe: the same
 *  request can never be recorded twice. */
function recordPayments_(p){
  return withLock_(25000,()=>{
    const L=paymentSheet_(),T=txnSheet_(),id=String(p.paymentId||''),n=L.getLastRow();
    const ids=n>1?L.getRange(2,1,n-1,1).getDisplayValues().flat():[],i=ids.indexOf(id);
    if(i<0)throw new Error('Payment not found.');
    const row=i+2,r=L.getRange(row,1,1,12).getValues()[0],total=Number(r[4])||0,paid=Number(r[5])||0,balance=r2_(total-paid);
    const reqId=String(p.requestId||'').replace(/[^\w.-]/g,'').slice(0,60);
    const tn=T.getLastRow(),keys={};
    if(tn>1)T.getRange(2,16,tn-1,1).getDisplayValues().forEach(x=>{if(x[0])keys[x[0]]=1;});
    if(reqId&&keys[reqId+'#0']){
      return {ok:true,duplicate:true,message:'This payment was already recorded — nothing was added twice.',paidAmount:paid,balance:balance,status:statusOf_(total,paid)};
    }
    if(balance<=0.004)throw new Error('This obligation is already fully paid.');
    let lines;
    if(p.lines){try{lines=JSON.parse(String(p.lines));}catch(e){throw new Error('Payment lines could not be read.');}}
    else{const raw=String(p.amount===undefined||p.amount===null?'':p.amount).trim();lines=[{amount:raw===''?balance:raw,mode:p.paymentMode,date:p.paidDate}];}
    if(!Array.isArray(lines)||!lines.length)throw new Error('Enter at least one payment.');
    if(lines.length>10)throw new Error('A maximum of 10 payment lines can be recorded at once.');
    const clean=lines.map((x,k)=>{
      const amt=r2_(Number(x&&x.amount));
      if(!(amt>0))throw new Error('Enter the amount for payment '+(k+1)+'.');
      const mode=modeOf_(x&&x.mode,SETTLE_MODES_),date=x&&x.date?dateFromISO_(String(x.date)):new Date();
      if(date.getFullYear()<2000||date.getFullYear()>2100)throw new Error('Payment date is out of range.');
      return {amt:amt,mode:mode,date:date};
    });
    const sum=r2_(clean.reduce((t,x)=>t+x.amt,0));
    if(sum>balance+0.005)throw new Error('Total payment ₹'+sum.toFixed(2)+' cannot exceed the outstanding balance of ₹'+balance.toFixed(2)+'.');
    const hs=dueHeadSub_(L,row,r),now=new Date(),rows=[],made=[];
    let run=paid,lastDate=r[7] instanceof Date?r[7]:null;
    clean.forEach((x,k)=>{
      run=r2_(Math.min(total,run+x.amt));const rem=r2_(Math.max(0,total-run)),st=rem<=0.004?'PAID':'PARTIAL',tid=id_('TXN');
      rows.push([tid,id,String(r[8]),String(r[1]),hs[0],hs[1],String(r[3]),r[2] instanceof Date?r[2]:'',total,x.date,x.amt,x.mode,rem,st,now,(reqId||tid)+(reqId?'#'+k:''),'APP']);
      made.push({txnId:tid,date:iso_(x.date),amount:x.amt,mode:x.mode,remaining:rem,status:st});
      if(!lastDate||x.date>lastDate)lastDate=x.date;
    });
    T.getRange(T.getLastRow()+1,1,rows.length,17).setValues(rows);
    L.getRange(row,6,1,2).setValues([[run,statusOf_(total,run)]]);
    if(lastDate)L.getRange(row,8).setValue(lastDate);
    const bal=r2_(total-run),label=m=>m==='CASH'?'Cash':m==='UPI'?'UPI':'no mode';
    return {ok:true,duplicate:false,message:(bal<=0.004?'Paid in full. ':'Part payment recorded. ')+made.map(x=>'₹'+x.amount.toFixed(2)+' ('+label(x.mode)+')').join(' + ')+(bal<=0.004?'':' · balance ₹'+bal.toFixed(2)),
      paidAmount:run,balance:bal,status:statusOf_(total,run),transactions:made};
  });
}
/** Keeps stored payment rows in step when the original expense is edited. History amounts/balances stay as recorded. */
function refreshTxnMeta_(dueId,head,sub,desc,date,amount){
  const t=txnSheet_(),n=t.getLastRow();if(n<2)return;
  const ids=t.getRange(2,2,n-1,1).getDisplayValues();
  ids.forEach((r,i)=>{if(r[0]===dueId){t.getRange(i+2,5,1,5).setValues([[head,sub,desc,date,amount]]);}});
}
function deleteTxnsForDue_(dueId){
  const t=txnSheet_(),n=t.getLastRow();if(n<2)return 0;
  const ids=t.getRange(2,2,n-1,1).getDisplayValues(),rows=[];
  ids.forEach((r,i)=>{if(r[0]===dueId)rows.push(i+2);});
  rows.sort((a,b)=>b-a).forEach(x=>t.deleteRow(x));return rows.length;
}
/** Read-only consistency check: due paid amounts vs. transactions, duplicate request keys and orphan payments. */
function verifyPayments_(){
  const L=paymentSheet_(),n=L.getLastRow(),tx=allTxns_(),byDue={},problems=[];
  tx.forEach(x=>{byDue[x.dueId]=r2_((byDue[x.dueId]||0)+x.amount);});
  const dueIds={},seen={};
  if(n>1)L.getRange(2,1,n-1,10).getValues().forEach(r=>{
    const id=String(r[0]);dueIds[id]=1;const paid=Number(r[5])||0,s=byDue[id]||0;
    if(Math.abs(paid-s)>0.01)problems.push('Due '+id+' ('+r[3]+'): paid '+paid+' but payment rows add up to '+s);
    if((Number(r[5])||0)>(Number(r[4])||0)+0.01)problems.push('Due '+id+': paid exceeds bill.');
  });
  tx.forEach(x=>{if(!dueIds[x.dueId])problems.push('Orphan payment '+x.txnId+' (due '+x.dueId+' missing).');if(seen[x.requestKey])problems.push('Duplicate request key '+x.requestKey);seen[x.requestKey]=1;});
  return {ok:true,dues:n>1?n-1:0,transactions:tx.length,problems:problems,message:problems.length?problems.length+' problem(s) found.':'All payments are consistent.'};
}
/** v100: CASH-BASIS rows for analytics. Everything settled through the Payment Centre (milk bills, recurring salary / set-top box,
 *  credit grocery / other purchases such as an EB bill) counts in the month it was PAID, under its own description
 *  (e.g. "Milk bill · November 2026", "Oct Nov EB bill"). month 0 = whole year. */
function paidDues_(y,m){
  if(!(y>=2000&&y<=2100)||!(m>=0&&m<=12))throw new Error('Choose a valid month and year.');
  const all=allTxns_(),tx=all.filter(x=>x.paymentDate&&Number(x.paymentDate.slice(0,4))===y&&(m===0||Number(x.paymentDate.slice(5,7))===m));
  const sheets={},look=(type,year,id)=>{
    const kind=type==='GROCERY'?'grocery':'other',k=kind+year;
    if(!sheets[k]){const sh=ss_().getSheetByName((kind==='grocery'?'EXPENSES_':'OTHER_EXPENSES_')+year);
      if(sh&&sh.getLastRow()>1){prepareExpenseSheet_(sh,kind);const c=exCols_(kind);sheets[k]={c:c,rows:sh.getRange(2,1,sh.getLastRow()-1,12).getValues()};}else sheets[k]={c:exCols_(kind),rows:[]};}
    const S=sheets[k];return S.rows.find(r=>String(r[S.c.id-1])===String(id))||null;
  };
  const entries=[];
  tx.forEach(x=>{
    const type=String(x.type).toUpperCase(),base={date:x.paymentDate,amount:x.amount,mode:x.mode,type:type,dueId:x.dueId};
    if(type==='MILK'){entries.push(Object.assign(base,{category:'MILK',subcategory:'',subsubcategory:'',subsubsubcategory:'',details:x.description||'Milk bill'}));return;}
    if(type==='RECURRING'){const sp=String(x.sub||'').split(' / ');entries.push(Object.assign(base,{category:x.head||'Recurring',subcategory:sp[0]||'',subsubcategory:sp.slice(1).join(' / '),subsubsubcategory:'',details:x.description}));return;}
    const yr=x.expenseDate?Number(x.expenseDate.slice(0,4)):y,r=(type==='GROCERY'||type==='OTHER')?look(type,yr,x.expenseId):null;
    if(r&&type==='GROCERY'){entries.push(Object.assign(base,{category:String(r[1]),subcategory:String(r[8]||''),subsubcategory:String(r[9]||''),subsubsubcategory:String(r[11]||''),details:[String(r[2]||''),String(r[4]||'')].filter(Boolean).join(' · ')||x.description}));return;}
    if(r&&type==='OTHER'){entries.push(Object.assign(base,{category:String(r[1]),subcategory:String(r[2]||''),subsubcategory:String(r[7]||''),subsubsubcategory:String(r[11]||''),details:String(r[3]||'')||x.description}));return;}
    const sp=String(x.sub||'').split(' / ');entries.push(Object.assign(base,{category:x.head||type,subcategory:sp[0]||'',subsubcategory:sp.slice(1).join(' / '),subsubsubcategory:'',details:x.description}));
  });
  // safety net: a due marked paid whose payment rows are missing or short (older versions) still counts, on its last paid date
  const sums={};all.forEach(x=>{sums[x.dueId]=r2_((sums[x.dueId]||0)+x.amount);});
  const L=paymentSheet_(),ln=L.getLastRow();
  if(ln>1)L.getRange(2,1,ln-1,12).getValues().forEach(r=>{
    const paid=Number(r[5])||0,gap=r2_(paid-(sums[String(r[0])]||0)),pd=r[7] instanceof Date?r[7]:(r[2] instanceof Date?r[2]:null);
    if(gap<=0.004||!pd||pd.getFullYear()!==y||(m!==0&&pd.getMonth()+1!==m))return;
    const type=String(r[1]).toUpperCase(),sp=String(r[11]||'').split(' / ');
    entries.push({date:iso_(pd),amount:gap,mode:'',type:type,dueId:String(r[0]),category:type==='MILK'?'MILK':String(r[10]||type),subcategory:type==='MILK'?'':(sp[0]||''),subsubcategory:sp.slice(1).join(' / '),subsubsubcategory:'',details:String(r[3]||'')});
  });
  return {ok:true,year:y,month:m,entries:entries,total:r2_(entries.reduce((t,x)=>t+x.amount,0))};
}
/** Payment-mode report. Expenses use the expense date; payments against dues use the actual payment date. month 0 = whole year. */
function paymentReport_(y,m){
  if(!(y>=2000&&y<=2100)||!(m>=0&&m<=12))throw new Error('Choose a valid month and year.');
  const inP=d=>d instanceof Date&&d.getFullYear()===y&&(m===0||d.getMonth()+1===m),inS=s=>{const a=String(s||'');return a.slice(0,4)===String(y)&&(m===0||Number(a.slice(5,7))===m);};
  const bucket=()=>({total:0,count:0}),ex={CASH:bucket(),UPI:bucket(),CREDIT:bucket(),'':bucket()};
  [['grocery','EXPENSES_'],['other','OTHER_EXPENSES_']].forEach(a=>{
    const sh=ss_().getSheetByName(a[1]+y);if(!sh||sh.getLastRow()<2)return;
    prepareExpenseSheet_(sh,a[0]);const c=exCols_(a[0]);
    sh.getRange(2,1,sh.getLastRow()-1,c.split).getValues().forEach(r=>{
      if(!inP(r[0]))return;const amt=Number(r[c.amt])||0,mo=String(r[c.mode-1]||'').toUpperCase();
      if(mo==='SPLIT'){const sp=parseSplit_(r[c.split-1]),rest=r2_(amt-sp.cash-sp.upi);
        if(sp.cash>0){ex.CASH.total=r2_(ex.CASH.total+sp.cash);ex.CASH.count++;}
        if(sp.upi>0){ex.UPI.total=r2_(ex.UPI.total+sp.upi);ex.UPI.count++;}
        if(rest>0.004){ex[''].total=r2_(ex[''].total+rest);ex[''].count++;}return;}
      const b=ex[mo]||ex[''];b.total=r2_(b.total+amt);b.count++;
    });
  });
  const pay={CASH:bucket(),UPI:bucket(),'':bucket()},tx=allTxns_().filter(x=>inS(x.paymentDate)),bills={};
  tx.forEach(x=>{
    const b=pay[x.mode]||pay[''];b.total=r2_(b.total+x.amount);b.count++;
    const g=bills[x.dueId]||(bills[x.dueId]={dueId:x.dueId,expenseId:x.expenseId,type:x.type,head:x.head,sub:x.sub,description:x.description,expenseDate:x.expenseDate,billAmount:x.billAmount,cash:0,upi:0,unspecified:0,total:0,lastDate:''});
    if(x.mode==='CASH')g.cash=r2_(g.cash+x.amount);else if(x.mode==='UPI')g.upi=r2_(g.upi+x.amount);else g.unspecified=r2_(g.unspecified+x.amount);
    g.total=r2_(g.total+x.amount);if(x.paymentDate>g.lastDate)g.lastDate=x.paymentDate;
  });
  const L=paymentSheet_(),n=L.getLastRow(),out={credit:bucket(),all:bucket()},partial=[];
  const dueById={};
  if(n>1)L.getRange(2,1,n-1,10).getValues().forEach(r=>{
    const a=Number(r[4])||0,p=Number(r[5])||0,bal=r2_(Math.max(0,a-p)),type=String(r[1]).toUpperCase();
    dueById[String(r[0])]={paid:p,balance:bal,status:statusOf_(a,p)};
    if(bal>0.004){out.all.total=r2_(out.all.total+bal);out.all.count++;if(type==='GROCERY'||type==='OTHER'){out.credit.total=r2_(out.credit.total+bal);out.credit.count++;}
      if(p>0.004)partial.push({dueId:String(r[0]),type:type,description:String(r[3]),expenseDate:r[2] instanceof Date?iso_(r[2]):'',billAmount:a,paid:p,balance:bal});}
  });
  const billList=Object.keys(bills).map(k=>{const g=bills[k],d=dueById[k]||{};g.paidToDate=d.paid||0;g.balance=d.balance||0;g.status=d.status||'';return g;}).sort((a,b)=>b.lastDate.localeCompare(a.lastDate));
  const txList=tx.sort((a,b)=>b.paymentDate.localeCompare(a.paymentDate)||b.recordedAt-a.recordedAt).slice(0,500).map(x=>({txnId:x.txnId,dueId:x.dueId,expenseId:x.expenseId,head:x.head,sub:x.sub,description:x.description,expenseDate:x.expenseDate,billAmount:x.billAmount,paymentDate:x.paymentDate,amount:x.amount,mode:x.mode,remaining:x.remaining,status:x.status}));
  return {ok:true,year:y,month:m,
    expenses:{cash:ex.CASH,upi:ex.UPI,credit:ex.CREDIT,unspecified:ex['']},
    duePayments:{cash:pay.CASH,upi:pay.UPI,unspecified:pay[''],total:r2_(pay.CASH.total+pay.UPI.total+pay[''].total)},
    outstanding:{credit:out.credit,allDues:out.all},
    partial:{count:partial.length,outstanding:r2_(partial.reduce((t,x)=>t+x.balance,0)),bills:partial.slice(0,100)},
    bills:billList.slice(0,200),transactions:txList};
}

function afvSheet_(n,h){let s=ss_().getSheetByName(n);if(!s){s=ss_().insertSheet(n);s.getRange(1,1,1,h.length).setValues([h]);s.getRange(1,1,1,h.length).setFontWeight('bold').setBackground('#111713').setFontColor('#c5ff2e');s.setFrozenRows(1);}return s}
function id_(p){return p+'-'+Utilities.getUuid()}
function mk_(y,m){return y+'-'+String(m).padStart(2,'0')}
function r2_(n){return Math.round((Number(n)||0)*100)/100}
function statusOf_(total,paid){return total<=0.004||paid>=total-0.004?'PAID':paid>0.004?'PARTIAL':'PENDING'}
/** Accepts a Date or a "YYYY-MM" string (Sheets may auto-convert the latter into a date). */
function monthKeyOf_(v){
  if(v instanceof Date&&!isNaN(v.getTime()))return mk_(v.getFullYear(),v.getMonth()+1);
  const t=String(v||'').trim(),m=t.match(/^(\d{4})-(\d{1,2})/);
  return m?mk_(Number(m[1]),Number(m[2])):'';
}
function nextMonthKey_(y,m){const d=new Date(y,m,1);return mk_(d.getFullYear(),d.getMonth()+1)}
function nameKey_(v){return String(v||'').toLowerCase().replace(/\s+/g,' ').trim()}

function paymentSheet_(){return memoSheet_('pay',paymentSheetRaw_);}
function paymentSheetRaw_(){
  const s=afvSheet_('AFV_PAYMENT_LEDGER',['ID','TYPE','ORIGINAL DATE','DESCRIPTION','AMOUNT','PAID AMOUNT','STATUS','LAST PAID DATE','SOURCE KEY','HISTORY']);
  ensureHeaders_(s,11,['HEAD','SUBHEAD']);
  const props=PropertiesService.getScriptProperties();
  if(!props.getProperty('AFV_PAYMENT_MIGRATED')){migrateOldPayments_(s);props.setProperty('AFV_PAYMENT_MIGRATED','1');}
  return s;
}
/** One-time, idempotent migration of the legacy PAYMENT_LEDGER (one row per milk day) into monthly milk obligations. */
function migrateOldPayments_(s){
  const old=ss_().getSheetByName('PAYMENT_LEDGER');
  if(!old||old.getLastRow()<2)return;
  const n=s.getLastRow(),have=n>1?s.getRange(2,9,n-1,1).getDisplayValues().flat():[];
  const rows=old.getRange(2,1,old.getLastRow()-1,Math.max(7,old.getLastColumn())).getValues(),out=[],groups={};
  rows.forEach(r=>{
    const type=String(r[1]||'').toUpperCase();
    if(!(r[2] instanceof Date))return;
    const amount=r2_(r[4]),isPaid=String(r[5]||'').toUpperCase()==='PAID';
    const payDate=r[6] instanceof Date?r[6]:r[2];
    if(type==='MILK'){
      const key=mk_(r[2].getFullYear(),r[2].getMonth()+1);
      const g=groups[key]||(groups[key]={total:0,paid:0,history:{},last:null});
      g.total+=amount;
      if(isPaid){g.paid+=amount;const d=iso_(payDate);g.history[d]=r2_((g.history[d]||0)+amount);if(!g.last||payDate>g.last)g.last=payDate;}
    }else{
      const key='MIGRATED-'+String(r[0]);
      if(have.includes(key))return;
      out.push([String(r[0]||id_('MIG')),type,r[2],String(r[3]||''),amount,isPaid?amount:0,statusOf_(amount,isPaid?amount:0),isPaid?payDate:'',key,isPaid?JSON.stringify([{date:iso_(payDate),amount:amount}]):'[]']);
    }
  });
  Object.keys(groups).forEach(key=>{
    const g=groups[key],k='MILK-'+key;
    if(have.includes(k))return;
    const hist=Object.keys(g.history).sort().map(d=>({date:d,amount:g.history[d]}));
    out.push([id_('MILK'),'MILK',dateFromISO_(key+'-01'),'Milk bill · '+key,r2_(g.total),r2_(g.paid),statusOf_(g.total,g.paid),g.last||'',k,JSON.stringify(hist)]);
  });
  if(out.length)s.getRange(s.getLastRow()+1,1,out.length,10).setValues(out);
}
function ledgerKeyIndex_(s){
  const n=s.getLastRow(),idx={};
  if(n>1)s.getRange(2,9,n-1,1).getDisplayValues().forEach((r,i)=>{if(r[0])idx[r[0]]=i+2});
  return idx;
}
/** Create one pending due (credit purchase). Safe to call twice: the source key must be unique. */
function createDue_(type,date,desc,amount,key,head,sub){
  const s=paymentSheet_(),idx=ledgerKeyIndex_(s);
  if(idx[key])return;
  s.getRange(s.getLastRow()+1,1,1,12).setValues([[id_('DUE'),type,date,desc,r2_(amount),0,'PENDING','',key,'[]',head||'',sub||'']]);
}
function dueKeyForRow_(type,sh,row){
  const c=exCols_(type),id=String(sh.getRange(row,c.id).getValue()||'');
  if(id)return id;
  const created=sh.getRange(row,6).getValue();
  return created instanceof Date?c.prefix+'-'+created.getTime():'';
}
/** Deleting a credit purchase removes its due when nothing has been paid; otherwise the paid record is kept. */
function removeDueForRow_(type,sh,row,confirmed){
  const key=dueKeyForRow_(type,sh,row);if(!key)return;
  const s=ss_().getSheetByName('AFV_PAYMENT_LEDGER');if(!s)return;
  const r=ledgerKeyIndex_(s)[key];if(!r)return;
  const dueId=String(s.getRange(r,1).getValue()),tx=allTxns_().filter(x=>x.dueId===dueId);
  if(tx.length&&!confirmed)throw new Error('HAS_PAYMENTS|'+tx.length+'|'+r2_(tx.reduce((t,x)=>t+x.amount,0)).toFixed(2));
  if(tx.length)deleteTxnsForDue_(dueId);
  s.deleteRow(r);
}
/** Editing a credit purchase updates its due (the amount can never drop below what is already paid). */
function updateDueForRow_(type,sh,row,date,desc,amount,head,sub){
  const key=dueKeyForRow_(type,sh,row);if(!key)return;
  const s=ss_().getSheetByName('AFV_PAYMENT_LEDGER');if(!s)return;
  const r=ledgerKeyIndex_(s)[key];if(!r)return;
  const paid=Number(s.getRange(r,6).getValue())||0,total=Math.max(r2_(amount),paid);
  s.getRange(r,3,1,5).setValues([[date,desc,total,paid,statusOf_(total,paid)]]);
  s.getRange(r,11,1,2).setValues([[head||'',sub||'']]);
  refreshTxnMeta_(String(s.getRange(r,1).getValue()),head||'',sub||'',desc,date,total);
}

/* ---------- Monthly milk obligations ---------- */
/** Groups every daily milk entry into one obligation per month and keeps the amount current. Paid amounts are preserved. */
function syncMilkDues_(){
  const totals={};
  ss_().getSheets().forEach(sh=>{
    const m=sh.getName().match(/^(20\d{2})$/);if(!m||sh.getMaxColumns()<47)return;
    const year=Number(m[1]),vals=sh.getRange(3,1,31,47).getValues();
    for(let mo=0;mo<12;mo++){
      const c=mo*4;let sum=0;
      vals.forEach(r=>{if(r[c] instanceof Date&&Number(r[c+1])>0)sum+=Number(r[c+2])||0;});
      if(sum>0)totals[mk_(year,mo+1)]=r2_(sum);
    }
  });
  const s=paymentSheet_(),n=s.getLastRow(),rows=n>1?s.getRange(2,1,n-1,10).getValues():[],idx={};
  rows.forEach((r,i)=>{if(r[8])idx[String(r[8])]=i;});            // 0-based position in rows
  const append=[],remove=[];
  const now=new Date(),currentKey=mk_(now.getFullYear(),now.getMonth()+1);
  const same=(r,date,desc,total,status)=>r[2] instanceof Date&&r[2].getTime()===date.getTime()&&String(r[3])===desc&&Math.abs((Number(r[4])||0)-total)<0.004&&String(r[6])===status;
  /* A monthly milk bill exists only once the month is over. The running month is never billed;
     the bill is dated the 1st of the following month (the day the month closed). */
  Object.keys(totals).forEach(k=>{
    const key='MILK-'+k,y=Number(k.slice(0,4)),mo=Number(k.slice(5,7)),total=totals[k],date=new Date(y,mo,1),desc='Milk bill · '+MONTHS_[mo-1]+' '+y;
    if(k>=currentKey)return; // month not finished yet: handled below
    if(idx[key]===undefined){append.push([id_('MILK'),'MILK',date,desc,total,0,'PENDING','',key,'[]']);return;}
    const r=rows[idx[key]],paid=Number(r[5])||0,st=statusOf_(total,paid);
    if(!same(r,date,desc,total,st))s.getRange(idx[key]+2,3,1,5).setValues([[date,desc,total,paid,st]]);
  });
  Object.keys(idx).forEach(key=>{
    if(key.indexOf('MILK-')!==0)return;
    const k=key.slice(5),r=rows[idx[key]],paid=Number(r[5])||0;
    // a bill for the running month (created by an older version), or a month without milk entries, is removed when nothing was paid
    if((k>=currentKey||!totals[k])&&paid<=0)remove.push(idx[key]+2);
    else if(k>=currentKey&&totals[k]){ // already part-paid: keep, but keep the amount current
      const y=Number(k.slice(0,4)),mo=Number(k.slice(5,7)),total=Math.max(totals[k],paid),date=new Date(y,mo,1),desc='Milk bill · '+MONTHS_[mo-1]+' '+y,st=statusOf_(total,paid);
      if(!same(r,date,desc,total,st))s.getRange(idx[key]+2,3,1,5).setValues([[date,desc,total,paid,st]]);
    }
  });
  remove.sort((a,b)=>b-a).forEach(r=>s.deleteRow(r));
  if(append.length)s.getRange(s.getLastRow()+1,1,append.length,10).setValues(append);
}

/* ---------- Recurring obligations + salary advances ---------- */
function ensureHeaders_(s,startCol,names){
  names.forEach((h,i)=>{const c=s.getRange(1,startCol+i);if(String(c.getValue()||'')!==h)c.setValue(h).setFontWeight('bold').setBackground('#111713').setFontColor('#c5ff2e');});
}
function catPath_(h,s,ss){return [h,s,ss].map(x=>String(x||'').trim()).filter(Boolean).join(' / ')}
function catKey_(h,s,ss){return [h,s,ss].map(nameKey_).join('|')}
/** Validates Head > Subhead > optional Sub-subhead against OTHER_EXPENSE_SETUP and returns the canonical names. */
function resolveCategory_(p){
  const head=String(p.head||'').trim(),sub=String(p.subhead||'').trim(),subsub=String(p.subsubhead||'').trim();
  if(!head)throw new Error('Choose the main category (create it in Other → Manage expense heads).');
  const setup=getOtherSetup_(),h=setup.heads.find(x=>nameKey_(x.name)===nameKey_(head));
  if(!h)throw new Error('Unknown main category. Refresh and try again.');
  let sb=null,ss='';
  if(sub){sb=h.subheads.find(x=>nameKey_(x.name)===nameKey_(sub));if(!sb)throw new Error('Unknown subcategory. Refresh and try again.');}
  else if(h.subheads.length)throw new Error('Choose the subcategory.');
  if(subsub){if(!sb)throw new Error('Choose a subcategory before a sub-subcategory.');const f=sb.subsubheads.find(x=>nameKey_(x)===nameKey_(subsub));if(!f)throw new Error('Unknown sub-subcategory. Refresh and try again.');ss=f;}
  else if(sb&&sb.subsubheads.length)throw new Error('Choose the sub-subcategory.');
  return {head:h.name,sub:sb?sb.name:'',subsub:ss,path:catPath_(h.name,sb?sb.name:'',ss)};
}
function recurringSheet_(){return memoSheet_('rec',recurringSheetRaw_);}
function recurringSheetRaw_(){const s=afvSheet_('AFV_RECURRING',['ID','NAME','AMOUNT','DUE DAY','START DATE','END DATE','ACTIVE','CREATED AT','KIND','HEAD','SUBHEAD','SUBSUBHEAD']);ensureHeaders_(s,10,['HEAD','SUBHEAD','SUBSUBHEAD','PAY MODE','PAYS FOR']);return s}
function recurringHistorySheet_(){return memoSheet_('rech',()=>afvSheet_('AFV_RECURRING_HISTORY',['TEMPLATE ID','EFFECTIVE DATE','MONTHLY AMOUNT','RECORDED AT','NOTE']));}
function advanceSheet_(){return memoSheet_('adv',advanceSheetRaw_);}
function advanceSheetRaw_(){
  const s=afvSheet_('AFV_ADVANCES',['ID','PERSON','DATE','ADVANCE','OUTSTANDING','MONTHLY DEDUCTION','NEXT MONTH','NOTES','STATUS','DEDUCTION LOG','HEAD','SUBHEAD','SUBSUBHEAD']);
  if(!String(s.getRange(1,10).getValue()||''))s.getRange(1,10).setValue('DEDUCTION LOG').setFontWeight('bold').setBackground('#111713').setFontColor('#c5ff2e');
  ensureHeaders_(s,11,['HEAD','SUBHEAD','SUBSUBHEAD']);
  s.getRange('G:G').setNumberFormat('@'); // keep YYYY-MM as text so Sheets does not turn it into a date
  return s;
}
let HIST_ROWS_=null;
function histRows_(){if(!HIST_ROWS_){const s=recurringHistorySheet_(),n=s.getLastRow();HIST_ROWS_=n>1?s.getRange(2,1,n-1,5).getValues():[];}return HIST_ROWS_;}
function recurringAmountAt_(templateId,baseAmount,dueDate){
  let chosen={date:null,amount:Number(baseAmount)||0};
  histRows_().forEach(r=>{
    if(String(r[0])!==String(templateId))return;
    const d=r[1] instanceof Date?r[1]:new Date(r[1]),a=Number(r[2]);
    if(!isNaN(d)&&d<=dueDate&&a>0&&(!chosen.date||d>chosen.date))chosen={date:d,amount:a};
  });
  return chosen.amount;
}
/** Which month a recurring entry is FOR. PREVIOUS = paid in arrears like milk (November work is paid in December).
 *  Blank = automatic: anything whose category contains "salary" is paid in arrears. */
function paysForOf_(r){
  const v=String(r[13]||'').toUpperCase();
  if(v==='PREVIOUS'||v==='SAME')return v;
  return /salary/i.test([r[1],r[9],r[10],r[11]].join(' '))?'PREVIOUS':'SAME';
}
function periodLabel_(y,m,paysFor){if(paysFor==='PREVIOUS'){m--;if(m<1){m=12;y--;}}return MONTHS_[m-1]+' '+y;}
/** Re-labels existing recurring entries (and their payment history) so "Salary · December 2026" becomes "November 2026" when the template pays in arrears. */
function relabelRecurring_(){
  const t=recurringSheet_(),tn=t.getLastRow();if(tn<2)return 0;
  const pf={};t.getRange(2,1,tn-1,14).getValues().forEach(r=>{pf[String(r[0])]=paysForOf_(r);});
  const L=paymentSheet_(),ln=L.getLastRow();if(ln<2)return 0;
  const rows=L.getRange(2,1,ln-1,10).getValues(),re=new RegExp('^(.*? · )('+MONTHS_.join('|')+') (\\d{4})'),changed={};let n=0;
  rows.forEach((r,i)=>{
    const key=String(r[8]||'');if(key.indexOf('REC-')!==0)return;
    const mm=key.match(/^REC-(.*)-(\d{4})-(\d{2})$/);if(!mm)return;
    const want=periodLabel_(Number(mm[2]),Number(mm[3]),pf[mm[1]]||'SAME'),d=String(r[3]),x=d.match(re);
    if(!x||(x[2]+' '+x[3])===want)return;
    const nd=d.replace(re,function(_,a){return a+want});
    L.getRange(i+2,4).setValue(nd);changed[String(r[0])]=nd;n++;
  });
  if(n){const T=txnSheet_(),tn2=T.getLastRow();if(tn2>1)T.getRange(2,2,tn2-1,1).getDisplayValues().forEach((r,i)=>{if(changed[r[0]])T.getRange(i+2,7).setValue(changed[r[0]]);});}
  return n;
}
/**
 * Generates every missing monthly entry for every active template, from its START DATE up to the current month,
 * so months missed while the app was not opened are caught up. Runs each time the Payment Centre is opened.
 * Salary templates deduct the employee's advance: the advance PERSON name must appear in the template NAME
 * (advance "Servant" matches the recurring obligation "Servant Salary"). The deduction is the configured
 * monthly amount, capped at the remaining advance (and at the salary itself).
 */
function generateRecurring_(){
  const t=recurringSheet_(),tn=t.getLastRow();if(tn<2)return 0;
  const templates=t.getRange(2,1,tn-1,14).getValues().filter(r=>(r[6]===true||String(r[6]).toUpperCase()==='TRUE')&&Number(r[2])>0&&(r[4] instanceof Date));
  if(!templates.length)return 0;
  const s=paymentSheet_(),idx=ledgerKeyIndex_(s);
  const a=advanceSheet_(),an=a.getLastRow(),advRows=an>1?a.getRange(2,1,an-1,13).getValues():[];
  const now=new Date(),endKey=mk_(now.getFullYear(),now.getMonth()+1);
  let firstY=9999,firstM=12;
  templates.forEach(r=>{const y=r[4].getFullYear(),m=r[4].getMonth()+1;if(y<firstY||(y===firstY&&m<firstM)){firstY=y;firstM=m;}});
  const out=[];let advChanged=false;
  for(let y=firstY,m=firstM,guard=0;mk_(y,m)<=endKey&&guard<600;guard++){
    const key_=mk_(y,m);
    templates.forEach(r=>{
      const start=r[4];if(key_<mk_(start.getFullYear(),start.getMonth()+1))return;
      if(r[5] instanceof Date&&key_>mk_(r[5].getFullYear(),r[5].getMonth()+1))return;
      const key='REC-'+r[0]+'-'+key_;if(idx[key])return;
      const due=new Date(y,m-1,Math.min(Number(r[3])||1,new Date(y,m,0).getDate()));
      let amount=r2_(recurringAmountAt_(String(r[0]),Number(r[2]),due)),desc=String(r[1])+' · '+periodLabel_(y,m,paysForOf_(r));
      {
        const nm=nameKey_(r[1]),tk=catKey_(r[9],r[10],r[11]),hasCat=!!String(r[9]||'').trim();
        advRows.forEach(x=>{
          const person=nameKey_(x[1]),bal=Number(x[4])||0,cut=Number(x[5])||0,advHasCat=!!String(x[10]||'').trim();
          // advances match a recurring entry by its category (Head / Subhead / Sub-subhead); old advances without categories still match a SALARY entry by name
          const same=advHasCat?(hasCat&&catKey_(x[10],x[11],x[12])===tk):(String(r[8]).toUpperCase()==='SALARY'&&person&&nm.indexOf(person)>=0);
          if(String(x[8])!=='ACTIVE'||bal<=0||cut<=0||amount<=0||!same||monthKeyOf_(x[6])>key_)return;
          const take=r2_(Math.min(bal,cut,amount));
          amount=r2_(amount-take);x[4]=r2_(bal-take);x[6]=nextMonthKey_(y,m);
          if(x[4]<=0.004){x[4]=0;x[8]='SETTLED';}
          let log=[];try{log=JSON.parse(String(x[9]||'[]'))}catch(e){}
          log.push({month:key_,deducted:take,balance:x[4]});x[9]=JSON.stringify(log);advChanged=true;
          desc+=' · advance deduction ₹'+take.toFixed(2)+' ('+x[1]+')';
        });
      }
      idx[key]=-1;
      out.push([id_('REC'),'RECURRING',due,desc,amount,0,amount>0?'PENDING':'PAID','',key,'[]',String(r[9]||'Recurring'),[r[10],r[11]].filter(Boolean).join(' / ')]);
    });
    m++;if(m>12){m=1;y++;}
  }
  if(out.length)s.getRange(s.getLastRow()+1,1,out.length,12).setValues(out);
  if(advChanged){a.getRange(2,7,advRows.length,1).setNumberFormat('@');a.getRange(2,1,advRows.length,13).setValues(advRows);}
  return out.length;
}

/** v88: the Payment Centre used to take the script lock and rewrite the ledger on EVERY open, so two quick opens (or an open
 *  during a save) made one of them fail with "Lock timeout". Now the pass runs at most every 30 s, is skipped for 30 s after
 *  it ran, and is skipped (not failed) when another request is saving. Every write clears the 30 s gate, so new data is
 *  always picked up on the next open. */
function maintainPayments_(){
  const cache=CacheService.getScriptCache();
  try{if(cache.get('AFV_MAINT'))return 0;}catch(_){}
  const l=LockService.getScriptLock();
  if(!l.tryLock(8000))return 0;
  LOCK_DEPTH_++;
  try{
    syncMilkDues_();const g=generateRecurring_();relabelRecurring_();SpreadsheetApp.flush();
    try{cache.put('AFV_MAINT','1',30);}catch(_){}
    return g;
  }finally{LOCK_DEPTH_--;l.releaseLock();}
}
function getPaymentData_(y,m){
  validatePeriod_(y,m);
  const generated=maintainPayments_();
  const s=paymentSheet_(),n=s.getLastRow(),pending=[],paid=[],tx=allTxns_(),byDue={};
  const tplMode={},tplPays={},rt=recurringSheet_(),rtn=rt.getLastRow();
  if(rtn>1)rt.getRange(2,1,rtn-1,14).getValues().forEach(r=>{tplMode[String(r[0])]=String(r[12]||'').toUpperCase();tplPays[String(r[0])]=paysForOf_(r);});
  tx.forEach(x=>{(byDue[x.dueId]||(byDue[x.dueId]=[])).push(x);});
  Object.keys(byDue).forEach(k=>byDue[k].sort((a,b)=>a.paymentDate.localeCompare(b.paymentDate)||a.recordedAt-b.recordedAt));
  if(n>1)s.getRange(2,1,n-1,10).getValues().forEach(r=>{
    const amount=Number(r[4])||0,paidAmount=Number(r[5])||0,balance=r2_(Math.max(0,amount-paidAmount));
    const pm=String(r[8]||'').match(/^(?:MILK|REC-.*)-(\d{4}-\d{2})$/),x={paymentId:String(r[0]),type:String(r[1]),date:r[2] instanceof Date?iso_(r[2]):'',period:pm?pm[1]:(r[2] instanceof Date?iso_(r[2]).slice(0,7):''),description:String(r[3]),amount:amount,paidAmount:paidAmount,balance:balance,status:statusOf_(amount,paidAmount),paidDate:r[7] instanceof Date?iso_(r[7]):'',source:String(r[8]||'')};
    const km=x.source.match(/^REC-(.*)-\d{4}-\d{2}$/);if(km){x.templateId=km[1];x.defaultMode=tplMode[km[1]]||'';
      // v88: an entry that pays for the PREVIOUS month (salary) belongs to that month in the month filter, like a milk bill; its due date is unchanged
      if((tplPays[km[1]]||'SAME')==='PREVIOUS'&&/^\d{4}-\d{2}$/.test(x.period)){let py=Number(x.period.slice(0,4)),pmn=Number(x.period.slice(5,7))-1;if(pmn<1){pmn=12;py--;}x.period=mk_(py,pmn);}
      x.hasAdvance=x.description.indexOf('advance deduction')>=0;}
    x.payments=(byDue[x.paymentId]||[]).map(t=>({txnId:t.txnId,date:t.paymentDate,amount:t.amount,mode:t.mode,remaining:t.remaining}));
    if(balance>0.004)pending.push(x);
  });
  const dueInfo={};
  if(n>1)s.getRange(2,1,n-1,10).getValues().forEach(r=>{dueInfo[String(r[0])]={type:String(r[1]),amount:Number(r[4])||0};});
  tx.forEach(t=>{if(t.paymentDate.slice(0,7)===mk_(y,m))paid.push({txnId:t.txnId,paymentId:t.dueId,type:t.type,description:t.description,paidDate:t.paymentDate,amount:t.amount,mode:t.mode,billAmount:t.billAmount,remaining:t.remaining,status:t.status,expenseId:t.expenseId});});
  pending.sort((a,b)=>a.date.localeCompare(b.date));paid.sort((a,b)=>b.paidDate.localeCompare(a.paidDate));
  return {ok:true,pending:pending,paid:paid,pendingTotal:r2_(pending.reduce((t,x)=>t+x.balance,0)),paidTotal:r2_(paid.reduce((t,x)=>t+x.amount,0)),year:y,month:m,generated:generated,
    recurring:listRecurring_().entries,advances:listAdvances_().entries};
}
/** Records a payment (full or partial) on the actual date it was made. */
function markPaid_(p){return recordPayments_(p);}

function saveRecurring_(p){return withLock_(25000,()=>saveRecurringLocked_(p));}
function saveRecurringLocked_(p){
  const cat=resolveCategory_(p),name=cat.path,amount=Number(p.amount),day=Number(p.day)||1,start=dateFromISO_(p.startDate),payMode=modeOf_(p.paymentMode,SETTLE_MODES_),paysFor=['SAME','PREVIOUS'].indexOf(String(p.paysFor||'').toUpperCase())>=0?String(p.paysFor).toUpperCase():'';
  if(!(amount>0)||day<1||day>31||isNaN(start))throw new Error('Enter the amount, due day and start date.');
  const dup=listRecurring_().entries.some(x=>nameKey_(x.name)===nameKey_(name)&&x.active);
  if(dup)throw new Error('An active recurring entry already exists for '+name+'. Stop it first or change its amount instead.');
  const id=id_('TEMPLATE');
  recurringSheet_().appendRow([id,name,amount,day,start,'',true,new Date(),'GENERAL',cat.head,cat.sub,cat.subsub,payMode,paysFor]);
  recurringHistorySheet_().appendRow([id,start,amount,new Date(),'Initial amount']);HIST_ROWS_=null;
  const made=generateRecurring_(); // catch up from the start date straight away
  return {ok:true,generated:made,message:made?made+' monthly entr'+(made===1?'y':'ies')+' generated from the start date.':'Recurring obligation saved.'};
}
function toggleRecurring_(p){return withLock_(25000,()=>toggleRecurringLocked_(p));}
function toggleRecurringLocked_(p){
  const s=recurringSheet_(),n=s.getLastRow(),id=String(p.id||''),ids=n>1?s.getRange(2,1,n-1,1).getDisplayValues().flat():[],i=ids.indexOf(id);
  if(i<0)throw new Error('Recurring expense not found.');
  const cell=s.getRange(i+2,7),on=!(cell.getValue()===true||String(cell.getValue()).toUpperCase()==='TRUE');
  cell.setValue(on);
  let skipped=0;
  if(!on&&String(p.skipUnpaid||'')==='1'){
    const L=paymentSheet_(),ln=L.getLastRow();
    if(ln>1)L.getRange(2,1,ln-1,10).getValues().forEach((r,k)=>{
      if(String(r[8]).indexOf('REC-'+id+'-')!==0||(Number(r[5])||0)>0||(Number(r[4])||0)<=0||String(r[3]).indexOf('advance deduction')>=0)return;
      L.getRange(k+2,4).setValue(String(r[3])+' · SKIPPED');L.getRange(k+2,5).setValue(0);L.getRange(k+2,7).setValue('SKIPPED');skipped++;
    });
  }
  return {ok:true,active:on,skipped:skipped,message:on?'Recurring obligation resumed.':'Recurring obligation stopped.'+(skipped?' '+skipped+' unpaid entr'+(skipped===1?'y was':'ies were')+' removed from pending.':' Existing entries are unchanged.')};
}
/** Edit a template: due day, fixed payment mode and which month it pays for. */
function updateRecurring_(p){
  return withLock_(25000,()=>{
    const s=recurringSheet_(),n=s.getLastRow(),id=String(p.id||''),ids=n>1?s.getRange(2,1,n-1,1).getDisplayValues().flat():[],i=ids.indexOf(id);
    if(i<0)throw new Error('Recurring expense not found.');
    const row=i+2,day=Number(p.day),mode=modeOf_(p.paymentMode,SETTLE_MODES_),pf=String(p.paysFor||'').toUpperCase();
    if(p.day!==undefined&&p.day!==''){if(!(day>=1&&day<=31))throw new Error('Due day must be between 1 and 31.');s.getRange(row,4).setValue(day);}
    if(p.paymentMode!==undefined)s.getRange(row,13).setValue(mode);
    if(pf==='SAME'||pf==='PREVIOUS'||pf==='')s.getRange(row,14).setValue(pf);
    let note='';
    if(p.startDate!==undefined&&String(p.startDate)!==''){
      const start=dateFromISO_(p.startDate);if(isNaN(start))throw new Error('Enter a valid start date.');
      const old=s.getRange(row,5).getValue();
      if(!(old instanceof Date)||iso_(old)!==iso_(start)){
        s.getRange(row,5).setValue(start);
        // keep the "Initial amount" history line in step with the start date
        const H=recurringHistorySheet_(),hn=H.getLastRow();
        if(hn>1)H.getRange(2,1,hn-1,5).getValues().some((h,k)=>{if(String(h[0])===id&&String(h[4])==='Initial amount'){H.getRange(k+2,2).setValue(start);return true;}return false;});
        HIST_ROWS_=null;
        // entries that now fall before the start month: unpaid ones are removed from pending (skipped); paid ones are left alone
        const L=paymentSheet_(),ln=L.getLastRow(),startKey=mk_(start.getFullYear(),start.getMonth()+1);let sk=0;
        if(ln>1)L.getRange(2,1,ln-1,10).getValues().forEach((r,k)=>{
          const m=String(r[8]||'').match(/^REC-(.*)-(\d{4}-\d{2})$/);
          if(!m||m[1]!==id||m[2]>=startKey||(Number(r[5])||0)>0||(Number(r[4])||0)<=0||String(r[3]).indexOf('advance deduction')>=0)return;
          L.getRange(k+2,4).setValue(String(r[3])+' · SKIPPED');L.getRange(k+2,5).setValue(0);L.getRange(k+2,7).setValue('SKIPPED');sk++;
        });
        const made=generateRecurring_();
        note=' Start date changed.'+(made?' '+made+' entr'+(made===1?'y':'ies')+' generated.':'')+(sk?' '+sk+' unpaid entr'+(sk===1?'y':'ies')+' before the new start removed.':'');
      }
    }
    relabelRecurring_();
    try{CacheService.getScriptCache().remove('AFV_MAINT');}catch(_){}
    return {ok:true,message:'Recurring entry updated.'+note};
  });
}
/** Deletes a recurring template with all its UNPAID entries. Refused when any payment was made against it or an advance was deducted
 *  (stop it instead, so the history stays intact). Use this for an entry created by mistake. */
function deleteRecurring_(p){
  return withLock_(25000,()=>{
    const s=recurringSheet_(),n=s.getLastRow(),id=String(p.id||''),ids=n>1?s.getRange(2,1,n-1,1).getDisplayValues().flat():[],i=ids.indexOf(id);
    if(i<0)throw new Error('Recurring expense not found.');
    const L=paymentSheet_(),ln=L.getLastRow(),rows=ln>1?L.getRange(2,1,ln-1,10).getValues():[],mine=[];
    rows.forEach((r,k)=>{if(String(r[8]||'').indexOf('REC-'+id+'-')!==0)return;
      if((Number(r[5])||0)>0.004)throw new Error('A payment is already recorded against this entry, so it cannot be deleted. Use STOP instead.');
      if(String(r[3]).indexOf('advance deduction')>=0&&String(r[3]).indexOf('SKIPPED')<0)throw new Error('An advance was deducted through this entry, so it cannot be deleted. Use STOP instead.');
      mine.push(k+2);});
    mine.reverse().forEach(rw=>L.deleteRow(rw));
    const H=recurringHistorySheet_(),hn=H.getLastRow();
    if(hn>1)H.getRange(2,1,hn-1,1).getDisplayValues().flat().map((v,k)=>v===id?k+2:0).filter(Boolean).reverse().forEach(rw=>H.deleteRow(rw));
    HIST_ROWS_=null;
    s.deleteRow(i+2);
    try{CacheService.getScriptCache().remove('AFV_MAINT');}catch(_){}
    return {ok:true,removed:mine.length,message:'Recurring entry deleted'+(mine.length?' with '+mine.length+' unpaid pending entr'+(mine.length===1?'y':'ies')+'.':'.')};
  });
}
function recurringDueRow_(L,id){
  const n=L.getLastRow(),ids=n>1?L.getRange(2,1,n-1,1).getDisplayValues().flat():[],i=ids.indexOf(String(id||''));
  if(i<0)throw new Error('Pending entry not found.');
  const row=i+2,r=L.getRange(row,1,1,10).getValues()[0];
  if(String(r[8]).indexOf('REC-')!==0)throw new Error('Only recurring entries can be edited or skipped here. Edit or delete other expenses from their own records list.');
  return {row:row,r:r};
}
/** Change the amount of ONE generated recurring entry (e.g. a part month). */
function updateRecurringDue_(p){
  return withLock_(25000,()=>{
    const L=paymentSheet_(),x=recurringDueRow_(L,p.paymentId),amount=r2_(Number(p.amount)),paid=Number(x.r[5])||0;
    if(!(amount>0))throw new Error('Enter an amount above zero. To remove this entry use SKIP.');
    if(amount<paid-0.004)throw new Error('This entry already has ₹'+paid.toFixed(2)+' paid, so the amount cannot be lower than that.');
    L.getRange(x.row,5).setValue(amount);L.getRange(x.row,7).setValue(statusOf_(amount,paid));
    return {ok:true,message:'Amount for this entry changed to ₹'+amount.toFixed(2)+'.'};
  });
}
/** Remove ONE unpaid recurring entry from pending without stopping the template (it is not regenerated). */
function skipRecurringDue_(p){
  return withLock_(25000,()=>{
    const L=paymentSheet_(),x=recurringDueRow_(L,p.paymentId),d=String(x.r[3]);
    if((Number(x.r[5])||0)>0)throw new Error('Part of this entry is already paid, so it cannot be skipped.');
    if(d.indexOf('advance deduction')>=0)throw new Error('This entry carries a salary-advance deduction. Change its amount instead of skipping it.');
    L.getRange(x.row,4).setValue(d.indexOf('SKIPPED')<0?d+' · SKIPPED':d);L.getRange(x.row,5).setValue(0);L.getRange(x.row,7).setValue('SKIPPED');
    return {ok:true,message:'Entry skipped and removed from pending.'};
  });
}
/** v88: removes ONE unpaid credit purchase (Grocery / Other) from Pending together with the expense row it came from.
 *  If the expense row no longer exists, only the orphan pending bill is removed. Part-paid bills are refused. */
function removeDue_(p){
  return withLock_(25000,()=>{
    const L=paymentSheet_(),n=L.getLastRow(),id=String(p.paymentId||''),ids=n>1?L.getRange(2,1,n-1,1).getDisplayValues().flat():[],i=ids.indexOf(id);
    if(i<0)throw new Error('Pending entry not found. Refresh and try again.');
    const row=i+2,r=L.getRange(row,1,1,10).getValues()[0],type=String(r[1]).toUpperCase();
    if(type!=='GROCERY'&&type!=='OTHER')throw new Error('Only credit purchases from Grocery or Other can be removed here. Recurring entries use SKIP; milk bills follow the milk records.');
    if((Number(r[5])||0)>0.004||allTxns_().some(x=>x.dueId===id))throw new Error('Part of this bill is already paid, so it cannot be removed here. Delete the expense from its records list instead.');
    const key=String(r[8]||''),kind=type==='GROCERY'?'grocery':'other',c=exCols_(kind);
    let removedExpense=false;
    if(r[2] instanceof Date&&key){
      const sh=ss_().getSheetByName((kind==='grocery'?'EXPENSES_':'OTHER_EXPENSES_')+r[2].getFullYear());
      if(sh&&sh.getLastRow()>1){
        prepareExpenseSheet_(sh,kind);
        const k=sh.getRange(2,c.id,sh.getLastRow()-1,1).getDisplayValues().flat().indexOf(key);
        if(k>=0){sh.deleteRow(k+2);removedExpense=true;}
      }
    }
    L.deleteRow(row);
    return {ok:true,removedExpense:removedExpense,message:'Removed '+String(r[3])+' ₹'+r2_(r[4]).toFixed(2)+(removedExpense?' and its expense record.':' from pending (no matching expense record was found).')};
  });
}
function changeRecurringAmount_(p){return withLock_(25000,()=>changeRecurringAmountLocked_(p));}
function changeRecurringAmountLocked_(p){
  const id=String(p.id||''),amount=Number(p.amount),effective=dateFromISO_(p.effectiveDate),s=recurringSheet_(),n=s.getLastRow();
  if(!id||!(amount>0)||isNaN(effective))throw new Error('Choose a recurring expense, amount and effective date.');
  const rows=n>1?s.getRange(2,1,n-1,9).getValues():[],i=rows.findIndex(r=>String(r[0])===id);
  if(i<0)throw new Error('Recurring expense not found.');
  const old=Number(rows[i][2])||0;
  if(effective<new Date(rows[i][4].getFullYear(),rows[i][4].getMonth(),1))throw new Error('Effective date cannot be before the recurring expense start date.');
  recurringHistorySheet_().appendRow([id,effective,amount,new Date(),'Amount changed from '+old+' to '+amount]);HIST_ROWS_=null;
  const ledger=paymentSheet_(),ln=ledger.getLastRow();
  if(ln>1){ // unpaid entries from the effective date onward take the new amount (salary advance deductions are kept)
    ledger.getRange(2,1,ln-1,10).getValues().forEach((r,k)=>{
      if(String(r[8]).indexOf('REC-'+id+'-')!==0||(Number(r[5])||0)>0||!(r[2] instanceof Date)||r[2]<effective)return;
      if(String(r[3]).indexOf('advance deduction')>=0)return;
      ledger.getRange(k+2,5).setValue(recurringAmountAt_(id,old,r[2]));
    });
  }
  return {ok:true,message:'New recurring amount saved with effective date.'};
}
function recurringHistory_(id){
  const out=[];
  histRows_().forEach(r=>{if(String(r[0])===String(id))out.push({effectiveDate:r[1] instanceof Date?iso_(r[1]):'',amount:Number(r[2])||0,recordedAt:r[3] instanceof Date?iso_(r[3]):'',note:String(r[4]||'')})});
  return out;
}
function listRecurring_(){
  const s=recurringSheet_(),n=s.getLastRow();
  return {ok:true,entries:n>1?s.getRange(2,1,n-1,14).getValues().map(r=>({payMode:String(r[12]||'').toUpperCase(),paysFor:paysForOf_(r),id:String(r[0]),name:String(r[1]),head:String(r[9]||''),subhead:String(r[10]||''),subsubhead:String(r[11]||''),amount:recurringAmountAt_(String(r[0]),Number(r[2]),new Date()),day:Number(r[3]),startDate:r[4] instanceof Date?iso_(r[4]):'',active:r[6]===true||String(r[6]).toUpperCase()==='TRUE',kind:String(r[8]||'GENERAL'),history:recurringHistory_(String(r[0]))})):[]};
}
function createAdvance_(p){return withLock_(25000,()=>createAdvanceLocked_(p));}
function createAdvanceLocked_(p){
  const cat=resolveCategory_(p),person=cat.path,amount=Number(p.amount),date=dateFromISO_(p.date);
  let cut=Number(p.monthlyDeduction);
  const next=String(p.firstDeductionMonth||mk_(date.getFullYear(),date.getMonth()+2));
  if(!person||!(amount>0)||!(cut>0)||!/^20\d{2}-(0[1-9]|1[0-2])$/.test(next))throw new Error('Enter the person, advance amount, monthly deduction and first deduction month.');
  cut=Math.min(cut,amount); // a deduction can never exceed the advance
  const a=advanceSheet_(),row=a.getLastRow()+1;
  a.getRange(row,7).setNumberFormat('@');
  a.getRange(row,1,1,13).setValues([[id_('ADV'),person,date,r2_(amount),r2_(amount),r2_(cut),next,String(p.notes||''),'ACTIVE','[]',cat.head,cat.sub,cat.subsub]]);
  // Salary entries that were generated before this advance existed are not rewritten; warn if any fall in the deduction window.
  let warn='';
  const L=paymentSheet_(),ln=L.getLastRow();
  if(ln>1){
    const pk=nameKey_(person),hits=L.getRange(2,1,ln-1,10).getValues().filter(r=>String(r[8]).indexOf('REC-')===0&&nameKey_(r[3]).indexOf(pk+' · ')===0&&(Number(r[5])||0)===0&&String(r[8]).slice(-7)>=next&&String(r[3]).indexOf('advance deduction')<0).length;
    if(hits)warn=' Note: '+hits+' recurring entr'+(hits===1?'y':'ies')+' from '+next+' onward already exist and were not reduced; choose a later first-deduction month to avoid this.';
  }
  return {ok:true,message:'Advance of ₹'+r2_(amount).toFixed(2)+' recorded for '+person+'. Monthly deduction ₹'+r2_(cut).toFixed(2)+', first applied in '+next+'.'+warn};
}
function updateAdvance_(p){return withLock_(25000,()=>updateAdvanceLocked_(p));}
function updateAdvanceLocked_(p){
  const a=advanceSheet_(),n=a.getLastRow(),id=String(p.id||''),ids=n>1?a.getRange(2,1,n-1,1).getDisplayValues().flat():[],i=ids.indexOf(id);
  if(i<0)throw new Error('Advance not found.');
  const row=i+2,bal=Number(a.getRange(row,5).getValue())||0,cut=Number(p.monthlyDeduction);
  if(!(cut>0))throw new Error('Enter a monthly deduction above zero.');
  const capped=r2_(Math.min(cut,bal>0?bal:cut));
  a.getRange(row,6).setValue(capped);
  return {ok:true,monthlyDeduction:capped,message:'Monthly deduction set to ₹'+capped.toFixed(2)+(capped<cut?' (capped at the remaining advance).':'.')};
}
function listAdvances_(){
  const s=advanceSheet_(),n=s.getLastRow();
  return {ok:true,entries:n>1?s.getRange(2,1,n-1,13).getValues().map(r=>{let log=[];try{log=JSON.parse(String(r[9]||'[]'))}catch(e){}
    return {id:String(r[0]),person:String(r[1]),head:String(r[10]||''),subhead:String(r[11]||''),subsubhead:String(r[12]||''),date:r[2] instanceof Date?iso_(r[2]):'',amount:Number(r[3])||0,outstanding:Number(r[4])||0,monthlyDeduction:Number(r[5])||0,nextDeductionMonth:monthKeyOf_(r[6]),status:String(r[8]),log:log}}):[]};
}

function updateLedgerRow_(type,p){
  const y=Number(p.year),m=Number(p.month),row=Number(p.rowIndex);validatePeriod_(y,m);
  const s=ss_().getSheetByName((type==='grocery'?'EXPENSES_':'OTHER_EXPENSES_')+y);
  if(!s||row<2||row>s.getLastRow())throw new Error('Expense not found.');
  const date=dateFromISO_(p.date),amount=Number(p.amount),old=s.getRange(row,1).getValue();
  if(!(amount>0)||!(old instanceof Date)||old.getMonth()+1!==m)throw new Error('Invalid expense update.');
  return withLock_(25000,()=>{
    const c=exCols_(type),value=r2_(amount);prepareExpenseSheet_(s,type);
    const key=dueKeyForRow_(type,s,row),oldMode=String(s.getRange(row,c.mode).getValue()||'').toUpperCase();
    const spIn=splitOf_(p,value);
    let mode=oldMode,splitCell='';
    if(p.paymentMode!==undefined)mode=modeOf_(p.paymentMode,PAY_MODES_);
    if(spIn){const rm=resolveMode_(mode,spIn,value);mode=rm.mode;splitCell=rm.cell;}
    else if(mode==='SPLIT'){ // amount/other fields edited, split left as stored
      const old=parseSplit_(s.getRange(row,c.split).getValue());
      if(old.cash+old.upi>value+0.004)throw new Error('This expense has a Cash/UPI split of ₹'+r2_(old.cash+old.upi).toFixed(2)+'. Lower the split before reducing the amount below it.');
      splitCell=s.getRange(row,c.split).getValue();
    }
    const due=key?dueMap_()[key]:null,paid=due?due.paid:0;
    if(paid>0.004&&mode!=='CREDIT')throw new Error('This credit purchase already has ₹'+paid.toFixed(2)+' of payments recorded, so it must stay as Credit. Delete the expense to remove it together with its payments.');
    if(paid>0.004&&value<paid-0.004)throw new Error('The amount cannot be lower than the ₹'+paid.toFixed(2)+' already paid against this credit purchase.');
    let desc,head,sub;
    if(type==='grocery'){
      const gsub=String(p.subcategory||'').trim(),gss=String(p.subsubcategory||'').trim(),gs3=String(p.subsubsubcategory||'').trim();
      if(!String(p.category||'').trim())throw new Error('Choose a grocery head.');
      if(gss&&!gsub)throw new Error('Choose a sub-head before a sub-sub-head.');
      if(gs3&&!gss)throw new Error('Choose a sub-sub-head before a sub-sub-sub-head.');
      const gp=ensureGroceryPath_(String(p.category).trim(),gsub,gss,gs3);
      s.getRange(row,1,1,5).setValues([[date,gp.head,String(p.item||'').trim(),value,p.notes||'']]);
      s.getRange(row,9,1,2).setValues([[gp.sub,gp.subsub]]);
      s.getRange(row,12).setValue(gp.subsubsub);
      desc=groceryDesc_(gp.head,gp.sub,gp.subsub,p.item,gp.subsubsub);head=gp.head;sub=grocerySubLabel_(gp.sub,gp.subsub,gp.subsubsub);
    }else{
      s.getRange(row,1,1,8).setValues([[date,p.head,p.subhead,p.description,value,s.getRange(row,6).getValue(),Utilities.formatDate(date,Session.getScriptTimeZone(),'yyyy-MM'),p.subsubhead||'']]);
      let od=String(p.subsubsubhead||'').trim();
      if(od){if(!String(p.subsubhead||'').trim())throw new Error('Choose a sub-subcategory before the deeper levels.');
        const tr=getOtherSetup_(),hh=tr.heads.find(x=>nameKey_(x.name)===nameKey_(p.head)),sbN=hh&&hh.subheads.find(x=>nameKey_(x.name)===nameKey_(p.subhead)),ssN=sbN&&sbN.subsubheads.find(x=>nameKey_(x)===nameKey_(p.subsubhead));
        if(!ssN)throw new Error('Unknown category. Refresh and try again.');od=ensureDeepPath_(otherSetupSheet_(),hh.name,sbN.name,ssN,(sbN.deep||{})[ssN]||[],od);}
      s.getRange(row,12).setValue(od);
      desc=[p.head,p.subhead,p.subsubhead,od,p.description].filter(Boolean).join(' · ');head=String(p.head||'');sub=[p.subhead,p.subsubhead,od].filter(Boolean).join(' / ');
    }
    s.getRange(row,c.mode).setValue(mode);s.getRange(row,c.split).setValue(splitCell||'');
    if(mode==='CREDIT'){
      if(due)updateDueForRow_(type,s,row,date,desc,value,head,sub);
      else createDue_(type==='grocery'?'GROCERY':'OTHER',date,desc,value,key,head,sub);
    }else if(due){removeDueForRow_(type,s,row,false);}
    return {ok:true,message:'Expense updated.',paymentMode:mode};
  });
}

/* =====================================================================
 * GROCERY CATEGORY TREE (v84) — Head / Sub-head / Sub-sub-head
 * Stored in the GROCERY_SETUP sheet. Saved expenses keep their text in
 * EXPENSES_YYYY: B = head, I = sub-head, J = sub-sub-head.
 * Existing expenses (Vegetables, Fruits, Groceries, Household, Other) stay valid:
 * their categories are seeded as heads the first time the setup sheet is created.
 * ===================================================================== */
const GROCERY_SEED_=['Vegetables','Fruits','Groceries','Household','Other'];


/* =====================================================================
 * v98 — DYNAMIC LEVELS (Grocery and Other)
 * Levels 1-3 (Head / Sub-head / Sub-sub-head) keep their own columns. Level 4, 5, 6 … are stored as ONE text path "A › B › C":
 *   setup sheets  column E : a row defines Head + Sub + Sub-sub + that deeper path (its ancestors are implied)
 *   ledger sheets column L : the deeper path of the entry (v97 stored just the level-4 name here — the same thing)
 * ===================================================================== */
const DEEP_SEP_=' › ',DEEP_MAX_SEGS_=5,DEEP_HDR_='Levels 4+ (path)';
function deepSplit_(s){return String(s||'').split('›').map(x=>x.trim()).filter(Boolean);}
function deepJoin_(a){return (a||[]).map(x=>String(x||'').trim()).filter(Boolean).join(DEEP_SEP_);}
function deepStarts_(path,prefix){const a=deepSplit_(path).map(nameKey_),b=(Array.isArray(prefix)?prefix:deepSplit_(prefix)).map(nameKey_);return b.length>0&&a.length>=b.length&&b.every((x,i)=>a[i]===x);}
function deepReplaceSeg_(path,idx,name){const a=deepSplit_(path);a[idx]=name;return deepJoin_(a);}
function deepCheckName_(n){n=String(n||'').trim();if(!n||n.length>60)throw new Error('Enter a name up to 60 characters.');if(n.indexOf('›')>=0)throw new Error('The character › cannot be used in a name.');return n;}
function deepBuild_(paths){
  const root=[];
  paths.forEach(pt=>{let level=root;deepSplit_(pt).forEach(n=>{let f=level.find(x=>nameKey_(x.name)===nameKey_(n));if(!f){f={name:n,children:[]};level.push(f);}level=f.children;});});
  const sortAll=a=>{a.sort((x,y)=>x.name.localeCompare(y.name));a.forEach(x=>sortAll(x.children));};sortAll(root);return root;
}
function deepFind_(nodes,segs){let level=nodes||[],node=null;for(let i=0;i<segs.length;i++){node=level.find(x=>nameKey_(x.name)===nameKey_(segs[i]));if(!node)return null;level=node.children;}return node;}
function deepCanon_(nodes,segs){let level=nodes||[];const out=[];for(let i=0;i<segs.length;i++){const f=level.find(x=>nameKey_(x.name)===nameKey_(segs[i]));if(!f)return null;out.push(f.name);level=f.children;}return out;}
/** rows are [head, sub, sub-sub, createdAt, deeperPath] → {ok, heads:[{name, subheads:[{name, subsubheads:[...], deep:{<sub-sub>:[{name,children}]}}]}]} */
function treeFromRows_(rows,order){
  const map={},dp={};
  rows.forEach(r=>{const h=String(r[0]||'').trim(),s1=String(r[1]||'').trim(),s2=String(r[2]||'').trim(),d=deepJoin_(deepSplit_(r[4]));if(!h)return;
    if(!map[h]){map[h]={};dp[h]={};}
    if(s1&&!map[h][s1]){map[h][s1]=[];dp[h][s1]={};}
    if(s1&&s2&&!map[h][s1].includes(s2))map[h][s1].push(s2);
    if(s1&&s2&&d){(dp[h][s1][s2]||(dp[h][s1][s2]=[])).push(d);}});
  return {ok:true,heads:cleanOrderSort_(Object.keys(map).map(name=>({name:name,subheads:Object.keys(map[name]).map(sub=>{const ss=map[name][sub].sort(),o={};ss.forEach(z=>{if(dp[name][sub][z])o[z]=deepBuild_(dp[name][sub][z]);});return {name:sub,subsubheads:ss,deep:o};})})),order)};
}
function ensureDeepSetupCol_(sh){
  if(sh.getMaxColumns()<5)sh.insertColumnsAfter(sh.getMaxColumns(),5-sh.getMaxColumns());
  if(String(sh.getRange(1,5).getDisplayValue()||'')!==DEEP_HDR_)ensureHeaders_(sh,5,[DEEP_HDR_]);
}
/** Returns the canonical deeper path for an entry, creating any missing level in the setup sheet. */
function ensureDeepPath_(sh,h,sb,ss,nodes,pathStr){
  const segs=deepSplit_(pathStr);if(!segs.length)return '';
  if(segs.length>DEEP_MAX_SEGS_)throw new Error('You can go at most '+(DEEP_MAX_SEGS_+3)+' levels deep.');
  let level=nodes||[],created=false;const canon=[];
  segs.forEach(seg=>{deepCheckName_(seg);const f=created?null:level.find(x=>nameKey_(x.name)===nameKey_(seg));
    if(f){canon.push(f.name);level=f.children;}else{canon.push(seg);created=true;level=[];}});
  const full=deepJoin_(canon);if(created)sh.appendRow([h,sb,ss,new Date(),full]);return full;
}
const DEEP_SCOPES_={
  grocery:{type:'grocery',sheet:()=>grocerySetupSheet_(),tree:()=>getGrocerySetup_(),ledgers:()=>groceryLedgerSheets_(),prep:sh=>prepareExpenseSheet_(sh,'grocery'),subIdx:8,subsubIdx:9,amtIdx:3,modeIdx:7,
    desc:(r,d)=>groceryDesc_(r[1],r[8],r[9],r[2],d),label:(r,d)=>grocerySubLabel_(r[8],r[9],d)},
  other:{type:'other',sheet:()=>otherSetupSheet_(),tree:()=>getOtherSetup_(),ledgers:()=>otherLedgerSheets_(),prep:sh=>prepareExpenseSheet_(sh,'other'),subIdx:2,subsubIdx:7,amtIdx:4,modeIdx:9,
    desc:(r,d)=>[r[1],r[2],r[7],d,r[3]].map(x=>String(x||'').trim()).filter(Boolean).join(' · '),label:(r,d)=>[r[2],r[7],d].map(x=>String(x||'').trim()).filter(Boolean).join(' / ')}
};
function deepNodeCtx_(sc,p){
  const head=String(p.head||'').trim(),sub=String(p.subhead||'').trim(),subsub=String(p.subsubhead||'').trim();
  const h=sc.tree().heads.find(x=>nameKey_(x.name)===nameKey_(head));if(!h)throw new Error('Main category not found. Refresh and try again.');
  const sb=h.subheads.find(x=>nameKey_(x.name)===nameKey_(sub));if(!sb)throw new Error('Subcategory not found. Refresh and try again.');
  const ss=sb.subsubheads.find(x=>nameKey_(x)===nameKey_(subsub));if(!ss)throw new Error('Choose the sub-sub level first.');
  return {h:h.name,s:sb.name,ss:ss,nodes:(sb.deep&&sb.deep[ss])||[]};
}
function deepLedgerMatch_(sc,r,c,segs){return nameKey_(r[1])===nameKey_(c.h)&&nameKey_(r[sc.subIdx])===nameKey_(c.s)&&nameKey_(r[sc.subsubIdx])===nameKey_(c.ss)&&deepStarts_(r[11],segs);}
function deepUseCount_(sc,c,segs){
  let n=0;sc.ledgers().forEach(sh=>{sc.prep(sh);sh.getRange(2,1,sh.getLastRow()-1,12).getValues().forEach(r=>{if(deepLedgerMatch_(sc,r,c,segs))n++;});});return n;
}
function addDeepNode_(scopeKey,p){
  const sc=DEEP_SCOPES_[scopeKey],name=deepCheckName_(p.name),parent=deepSplit_(p.path);
  if(parent.length+1>DEEP_MAX_SEGS_)throw new Error('You can go at most '+(DEEP_MAX_SEGS_+3)+' levels deep.');
  return withLock_(20000,()=>{
    const c=deepNodeCtx_(sc,p);let level=c.nodes,canon=[];
    if(parent.length){canon=deepCanon_(c.nodes,parent);if(!canon)throw new Error('The parent level was not found. Refresh and try again.');level=deepFind_(c.nodes,canon).children;}
    if(level.some(x=>nameKey_(x.name)===nameKey_(name)))throw new Error('“'+name+'” already exists here.');
    sc.sheet().appendRow([c.h,c.s,c.ss,new Date(),deepJoin_(canon.concat([name]))]);
    return {ok:true,message:'Level added.',name:name,path:deepJoin_(canon.concat([name]))};
  });
}
function renameDeep_(scopeKey,p){
  const sc=DEEP_SCOPES_[scopeKey],name=deepCheckName_(p.newName),segs=deepSplit_(p.path);
  if(!segs.length)throw new Error('Unknown category level.');
  return withLock_(30000,()=>{
    const c=deepNodeCtx_(sc,p),canon=deepCanon_(c.nodes,segs);if(!canon)throw new Error('Level not found. Refresh and try again.');
    const sibs=canon.length>1?deepFind_(c.nodes,canon.slice(0,-1)).children:c.nodes,idx=canon.length-1;
    if(sibs.some(x=>nameKey_(x.name)===nameKey_(name)&&nameKey_(x.name)!==nameKey_(canon[idx])))throw new Error('“'+name+'” already exists here.');
    const sh=sc.sheet(),last=sh.getLastRow();
    if(last>1){const rng=sh.getRange(2,5,last-1,1),col=rng.getValues(),meta=sh.getRange(2,1,last-1,3).getValues();let ch=false;
      col.forEach((v,i)=>{const m=meta[i];if(nameKey_(m[0])===nameKey_(c.h)&&nameKey_(m[1])===nameKey_(c.s)&&nameKey_(m[2])===nameKey_(c.ss)&&deepStarts_(v[0],canon)){v[0]=deepReplaceSeg_(v[0],idx,name);ch=true;}});
      if(ch)rng.setValues(col);}
    sc.ledgers().forEach(sh2=>{sc.prep(sh2);const n=sh2.getLastRow()-1,vals=sh2.getRange(2,1,n,12).getValues(),col=[],hit=[];
      vals.forEach((r,i)=>{let v=r[11];if(deepLedgerMatch_(sc,r,c,canon)){v=deepReplaceSeg_(v,idx,name);hit.push(i);}col.push([v]);});
      if(!hit.length)return;sh2.getRange(2,12,n,1).setValues(col);
      hit.forEach(i=>{const r=vals[i];if(String(r[sc.modeIdx]).toUpperCase()==='CREDIT'){const d=col[i][0];updateDueForRow_(sc.type,sh2,i+2,r[0],sc.desc(r,d),Number(r[sc.amtIdx])||0,String(r[1]),sc.label(r,d));}});});
    SpreadsheetApp.flush();
    return {ok:true,message:'Renamed to “'+name+'”. All saved expenses were updated to match.'};
  });
}
function deleteDeep_(scopeKey,p){
  const sc=DEEP_SCOPES_[scopeKey],segs=deepSplit_(p.path);
  if(!segs.length)throw new Error('Unknown category level.');
  return withLock_(20000,()=>{
    const c=deepNodeCtx_(sc,p),canon=deepCanon_(c.nodes,segs);if(!canon)throw new Error('Level not found. Refresh and try again.');
    const used=deepUseCount_(sc,c,canon);
    if(used>0)throw new Error('This level is used by '+used+' saved expense'+(used===1?'':'s')+'. Rename it instead, or edit those expenses first.');
    const sh=sc.sheet(),last=sh.getLastRow();if(last<2)throw new Error('Nothing to delete.');
    const rows=sh.getRange(2,1,last-1,5).getValues(),del=[];
    rows.forEach((r,i)=>{if(nameKey_(r[0])===nameKey_(c.h)&&nameKey_(r[1])===nameKey_(c.s)&&nameKey_(r[2])===nameKey_(c.ss)&&deepStarts_(r[4],canon))del.push(i+2);});
    if(!del.length)throw new Error('Level not found. Refresh and try again.');
    del.sort((a,b)=>b-a).forEach(r=>sh.deleteRow(r));
    // keep every parent alive when its last child was removed
    const after=sc.tree(),hh=after.heads.find(x=>nameKey_(x.name)===nameKey_(c.h)),sbb=hh&&hh.subheads.find(x=>nameKey_(x.name)===nameKey_(c.s));
    if(!hh)sh.appendRow([c.h,'','',new Date(),'']);
    if(!sbb)sh.appendRow([c.h,c.s,'',new Date(),'']);
    const hasSS=sbb&&sbb.subsubheads.some(x=>nameKey_(x)===nameKey_(c.ss));
    if(!hasSS)sh.appendRow([c.h,c.s,c.ss,new Date(),'']);
    if(canon.length>1){const par=canon.slice(0,-1),pn=deepFind_(((sbb&&sbb.deep)||{})[c.ss]||[],par);if(!pn)sh.appendRow([c.h,c.s,c.ss,new Date(),deepJoin_(par)]);}
    SpreadsheetApp.flush();
    return {ok:true,message:'Level deleted.'};
  });
}

/* =====================================================================
 * v92 — CLEAN HEAD STRUCTURE (add-only setup + optional entry re-filing)
 * Groceries tree lives in GROCERY_SETUP; every other head lives in OTHER_EXPENSE_SETUP. Milk is its own module.
 * ===================================================================== */
const CLEAN_GROCERY_={'Groceries':['Provisions','Snacks','Rice Mill','Fruits','Vegetables','Other']};
const CLEAN_OTHER_={'Household':['Cleaning','Gas','Utensils','Repairs'],'Personal Care':['Haircut','Toiletries'],'Medical':['Hospital','Medicines'],'Insurance':['Health','Vehicle'],'Vehicle':['Petrol','Service','Repairs'],'Bills & Recharges':['Mobile','DTH','Internet','Electricity'],'Education':['College fees'],'Travel':['Tickets','Trips'],'Entertainment':['Movie ticket'],'Pooja':['Flower'],'Salary / Staff Pay':['Indhu','Vijaya']};
const CLEAN_RULES_=[
 ['Entertainment','Movie ticket',/movie|cinema|film|theatre|theater/],
 ['Salary / Staff Pay','',/salary|staff|indhu|vijaya/],
 ['Insurance','',/insur/],
 ['Vehicle','Petrol',/petrol|fuel|diesel/],['Vehicle','Service',/(vehicle|bike|car)[\s\S]*service|service[\s\S]*(vehicle|bike|car)/],['Vehicle','Repairs',/(vehicle|bike|car)[\s\S]*repair|repair[\s\S]*(vehicle|bike|car)/],
 ['Bills & Recharges','Mobile',/mobile|recharge/],['Bills & Recharges','DTH',/dth|set\s*top|set\s*up\s*box|setup\s*box|\btv\b/],['Bills & Recharges','Internet',/internet|wifi|wi-fi|broadband/],['Bills & Recharges','Electricity',/electric|eb\s*bill|current\s*bill|tneb/],
 ['Medical','Hospital',/hospital|doctor|clinic/],['Medical','Medicines',/medicine|pharmacy|tablet/],
 ['Personal Care','Haircut',/haircut|salon|barber/],['Personal Care','Toiletries',/toiletr|shampoo|toothpaste/],
 ['Education','College fees',/college|fees|education|exam/],
 ['Travel','Tickets',/ticket|train|flight|bus fare/],['Travel','Trips',/trip|ooty|tour/],
 ['Pooja','Flower',/pooja|puja|flower/],
 ['Groceries','Snacks',/snack/],['Groceries','Rice Mill',/rice\s*mil/],['Groceries','Fruits',/fruit/],['Groceries','Vegetables',/vegetable|veggie/],['Groceries','Provisions',/provision|^groceries$|^grocery$/],
 ['Household','Cleaning',/clean|soap|detergent/],['Household','Gas',/\bgas\b|cylinder/],['Household','Utensils',/utensil/],['Household','Repairs',/repair/]];
/** Where should an entry with this old path live? Returns [head,sub] or null when no rule is confident. */
function cleanTarget_(head,sub,subsub,text){
  const parts=[subsub,sub,head].map(x=>String(x||'').toLowerCase().trim()),hay=[head,sub,subsub,text].map(x=>String(x||'').toLowerCase()).join(' | ');
  for(const lv of parts.concat([hay])){if(!lv)continue;const m=CLEAN_RULES_.find(a=>a[2].test(lv));if(m){let h=m[0],s=m[1];
    if(!s&&h==='Insurance')s=/vehicle|bike|car|two/.test(hay)?'Vehicle':/health|mediclaim/.test(hay)?'Health':'';
    if(h==='Salary / Staff Pay')s=/indhu/.test(hay)?'Indhu':/vijaya/.test(hay)?'Vijaya':'';
    return [h,s];}}
  return null;
}
function cleanOrderSort_(heads,order){ // clean heads first in the order of the table, the rest A–Z after them
  const keys=Object.keys(order),ix=n=>{const i=keys.findIndex(k=>nameKey_(k)===nameKey_(n));return i<0?999:i};
  heads.sort((a,b)=>ix(a.name)-ix(b.name)||a.name.localeCompare(b.name));
  heads.forEach(h=>{const subs=order[keys.find(k=>nameKey_(k)===nameKey_(h.name))]||[],sx=n=>{const i=subs.findIndex(k=>nameKey_(k)===nameKey_(n));return i<0?999:i};
    h.subheads.sort((a,b)=>sx(a.name)-sx(b.name)||a.name.localeCompare(b.name));});
  return heads;
}
/** p.migrate='1' also re-files saved entries; p.dry!=='0' (default) only reports what would change. Nothing is ever deleted. */
function applyCleanStructure_(p){
  const migrate=String(p.migrate||'')==='1',dry=String(p.dry||'1')!=='0';
  return withLock_(60000,()=>{
    const report={ok:true,dry:dry&&migrate,added:0,moved:0,removed:0,left:0,skipped:{},moves:{}};
    const addTree=(sh,getter,tree)=>{Object.keys(tree).forEach(h=>{let cur=getter().heads.find(x=>nameKey_(x.name)===nameKey_(h));
      if(!cur){if(!(migrate&&dry))sh.appendRow([h,'','',new Date()]);report.added++;cur={name:h,subheads:[]};}
      tree[h].forEach(s=>{if(!cur.subheads.some(x=>nameKey_(x.name)===nameKey_(s))){if(!(migrate&&dry))sh.appendRow([cur.name,s,'',new Date()]);report.added++;}});});};
    addTree(grocerySetupSheet_(),getGrocerySetup_,CLEAN_GROCERY_);
    addTree(otherSetupSheet_(),getOtherSetup_,CLEAN_OTHER_);
    if(!migrate){SpreadsheetApp.flush();return report;}
    const note=(a,b)=>{const k=a+' → '+b;report.moves[k]=(report.moves[k]||0)+1;};
    // Grocery ledger: B head, I sub, J subsub, C item, notes — only moves into the Groceries tree
    groceryLedgerSheets_().forEach(sh=>{prepareExpenseSheet_(sh,'grocery');const n=sh.getLastRow()-1,rng=sh.getRange(2,1,n,12),vals=rng.getValues(),ch=[];
      vals.forEach((r,i)=>{const t=cleanTarget_(r[1],r[8],r[9],r[2]);
        if(!t||t[0]!=='Groceries'){report.left++;return;}
        const sub=t[1]||'Provisions';if(nameKey_(r[1])===nameKey_('Groceries')&&nameKey_(r[8])===nameKey_(sub))return; // v97: already filed correctly — keep its Shop name / Sub-sub-sub-head
        note([r[1],r[8]].filter(Boolean).join(' › '),'Groceries › '+sub);r[1]='Groceries';r[8]=sub;r[9]='';r[11]='';ch.push(i);report.moved++;});
      if(!dry&&ch.length){rng.setValues(vals);ch.forEach(i=>{const r=vals[i];if(String(r[7]).toUpperCase()==='CREDIT')updateDueForRow_('grocery',sh,i+2,r[0],groceryDesc_(r[1],r[8],r[9],r[2],r[11]),Number(r[3])||0,String(r[1]),grocerySubLabel_(r[8],r[9],r[11]));});}});
    // Other ledger: B head, C sub, H subsub. Salary and Bills & Recharges are left for the category editor because recurring items and advances point at them.
    otherLedgerSheets_().forEach(sh=>{const n=sh.getLastRow()-1,w=Math.max(8,sh.getLastColumn()),rng=sh.getRange(2,1,n,w),vals=rng.getValues();let ch=false;
      vals.forEach(r=>{const t=cleanTarget_(r[1],r[2],r[7],r[3]);
        if(!t||t[0]==='Groceries'){report.left++;return;}
        if(t[0]==='Salary / Staff Pay'||t[0]==='Bills & Recharges'){report.skipped[t[0]]=(report.skipped[t[0]]||0)+1;return;}
        if(nameKey_(r[1])===nameKey_(t[0])&&nameKey_(r[2])===nameKey_(t[1]))return; // v98: already filed correctly — keep its deeper levels
        note([r[1],r[2]].filter(Boolean).join(' › '),t[0]+(t[1]?' › '+t[1]:''));r[1]=t[0];r[2]=t[1];r[7]='';if(r.length>11)r[11]='';ch=true;report.moved++;});
      if(!dry&&ch)rng.setValues(vals);});
    // Tidy the Grocery dropdown: remove OLD sub-heads/heads (e.g. Household › Rice Mil, Household › Snacks, Vegetables, Fruits) once nothing uses them.
    if(!dry){
      const gs=grocerySetupSheet_(),last=gs.getLastRow(),legacy=['vegetables','fruits','household','other'],del=[];
      if(last>1)gs.getRange(2,1,last-1,3).getValues().forEach((r,i)=>{
        const h=String(r[0]||'').trim(),s=String(r[1]||'').trim(),ss=String(r[2]||'').trim();if(!h||nameKey_(h)==='groceries')return;
        const t=cleanTarget_(h,s,ss,''),isOld=legacy.indexOf(nameKey_(h))>=0||(t&&t[0]==='Groceries');if(!isOld)return;
        if(groceryUseCount_(h,s,ss)===0)del.push(i+2);});
      del.sort((a,b)=>b-a).forEach(r=>gs.deleteRow(r));report.removed=del.length;
    }
    SpreadsheetApp.flush();return report;
  });
}
function groceryLedgerSheets_(){return ss_().getSheets().filter(sh=>/^EXPENSES_20\d{2}$/.test(sh.getName())&&sh.getLastRow()>1)}
function grocerySetupSheet_(){
  const ss=ss_();let sh=ss.getSheetByName('GROCERY_SETUP');
  if(!sh){
    sh=ss.insertSheet('GROCERY_SETUP');
    sh.getRange(1,1,1,4).setValues([['Grocery Head','Subhead','Sub-subhead','Created At']]);
    sh.getRange(1,1,1,4).setFontWeight('bold').setBackground('#111713').setFontColor('#c5ff2e');sh.setFrozenRows(1);sh.setColumnWidths(1,4,180);
    const seen={},rows=[];
    const add=h=>{h=String(h||'').trim();if(!h||seen[nameKey_(h)])return;seen[nameKey_(h)]=1;rows.push([h,'','','']);};
    GROCERY_SEED_.forEach(add);
    groceryLedgerSheets_().forEach(x=>x.getRange(2,2,x.getLastRow()-1,1).getValues().forEach(r=>add(r[0])));
    sh.getRange(2,1,rows.length,4).setValues(rows);
  }
  ensureDeepSetupCol_(sh); // v98: column E holds levels 4+ (Created At stays in column D so older data is untouched)
  return sh;
}
function getGrocerySetup_(){
  const sh=grocerySetupSheet_(),last=sh.getLastRow(),rows=last>1?sh.getRange(2,1,last-1,5).getDisplayValues():[];
  return treeFromRows_(rows,CLEAN_GROCERY_);
}
/** Returns the canonical (existing) spelling of a head/sub/sub-sub, creating whichever part is missing. */
function ensureGroceryPath_(head,sub,subsub,sss){
  const sh=grocerySetupSheet_();let setup=getGrocerySetup_();
  let h=setup.heads.find(x=>nameKey_(x.name)===nameKey_(head));
  if(!h){sh.appendRow([head,'','',new Date()]);h={name:head,subheads:[]};}
  let sb=null;
  if(sub){
    sb=h.subheads.find(x=>nameKey_(x.name)===nameKey_(sub));
    if(!sb){sh.appendRow([h.name,sub,'',new Date()]);sb={name:sub,subsubheads:[],deep:{}};}
  }
  let ss='',deep='';
  if(sb&&subsub){
    const f=sb.subsubheads.find(x=>nameKey_(x)===nameKey_(subsub));
    if(f)ss=f;else{sh.appendRow([h.name,sb.name,subsub,new Date()]);ss=subsub;}
    if(sss)deep=ensureDeepPath_(sh,h.name,sb.name,ss,(sb.deep||{})[ss]||[],sss);
  }
  return {head:h.name,sub:sb?sb.name:'',subsub:ss,subsubsub:deep};
}
function addGroceryNode_(p,level){
  const name=String(p.name||'').trim(),head=String(p.head||'').trim(),sub=String(p.subhead||'').trim(),max=level==='head'?50:60;
  if(!name||name.length>max)throw new Error('Enter a name up to '+max+' characters.');
  return withLock_(20000,()=>{
    const sh=grocerySetupSheet_(),setup=getGrocerySetup_();
    if(level==='head'){
      if(setup.heads.some(x=>nameKey_(x.name)===nameKey_(name)))throw new Error('That grocery head already exists.');
      sh.appendRow([name,'','',new Date()]);return {ok:true,message:'Grocery head added.',name:name};
    }
    const h=setup.heads.find(x=>nameKey_(x.name)===nameKey_(head));if(!h)throw new Error('Choose a grocery head first.');
    if(level==='sub'){
      if(h.subheads.some(x=>nameKey_(x.name)===nameKey_(name)))throw new Error('That sub-head already exists under '+h.name+'.');
      sh.appendRow([h.name,name,'',new Date()]);return {ok:true,message:'Sub-head added.',head:h.name,name:name};
    }
    const sb=h.subheads.find(x=>nameKey_(x.name)===nameKey_(sub));if(!sb)throw new Error('Choose a sub-head first.');
    if(sb.subsubheads.some(x=>nameKey_(x)===nameKey_(name)))throw new Error('That sub-sub-head already exists under '+sb.name+'.');
    sh.appendRow([h.name,sb.name,name,new Date()]);return {ok:true,message:'Sub-sub-head added.',head:h.name,subhead:sb.name,name:name};
  });
}
function groceryUseCount_(head,sub,subsub,sss){
  let n=0;
  groceryLedgerSheets_().forEach(sh=>{
    prepareExpenseSheet_(sh,'grocery');
    sh.getRange(2,1,sh.getLastRow()-1,12).getValues().forEach(r=>{
      if(nameKey_(r[1])!==nameKey_(head))return;
      if(sub&&nameKey_(r[8])!==nameKey_(sub))return;
      if(subsub&&nameKey_(r[9])!==nameKey_(subsub))return;
      if(sss&&!deepStarts_(r[11],sss))return;
      n++;
    });
  });
  return n;
}
function renameGroceryCategory_(p){
  if(String(p.level||'')==='deep')return renameDeep_('grocery',p);
  const level=String(p.level||''),head=String(p.head||'').trim(),sub=String(p.subhead||'').trim(),subsub=String(p.subsubhead||'').trim(),name=String(p.newName||'').trim();
  if(['head','sub','subsub'].indexOf(level)<0)throw new Error('Unknown category level.');
  if(!name||name.length>(level==='head'?50:60))throw new Error('Enter a name up to '+(level==='head'?50:60)+' characters.');
  return withLock_(30000,()=>{
    const setup=getGrocerySetup_(),h=setup.heads.find(x=>nameKey_(x.name)===nameKey_(head));
    if(!h)throw new Error('Grocery head not found. Refresh and try again.');
    const s=grocerySetupSheet_(),last=s.getLastRow(),rng=s.getRange(2,1,Math.max(1,last-1),5),rows=last>1?rng.getValues():[];
    if(level==='head'){
      if(setup.heads.some(x=>nameKey_(x.name)===nameKey_(name)&&nameKey_(x.name)!==nameKey_(head)))throw new Error('Another grocery head already uses that name.');
      rows.forEach(r=>{if(nameKey_(r[0])===nameKey_(head))r[0]=name;});
    }else{
      const sb=h.subheads.find(x=>nameKey_(x.name)===nameKey_(sub));if(!sb)throw new Error('Sub-head not found. Refresh and try again.');
      if(level==='sub'){
        if(h.subheads.some(x=>nameKey_(x.name)===nameKey_(name)&&nameKey_(x.name)!==nameKey_(sub)))throw new Error('That sub-head already exists under '+h.name+'.');
        rows.forEach(r=>{if(nameKey_(r[0])===nameKey_(head)&&nameKey_(r[1])===nameKey_(sub))r[1]=name;});
      }else if(level==='subsub'){
        if(!sb.subsubheads.some(x=>nameKey_(x)===nameKey_(subsub)))throw new Error('Sub-sub-head not found. Refresh and try again.');
        if(sb.subsubheads.some(x=>nameKey_(x)===nameKey_(name)&&nameKey_(x)!==nameKey_(subsub)))throw new Error('That sub-sub-head already exists under '+sb.name+'.');
        rows.forEach(r=>{if(nameKey_(r[0])===nameKey_(head)&&nameKey_(r[1])===nameKey_(sub)&&nameKey_(r[2])===nameKey_(subsub))r[2]=name;});
      }
    }
    if(rows.length)rng.setValues(rows);
    // cascade to every saved grocery expense; credit dues keep their wording in step
    groceryLedgerSheets_().forEach(sh=>{
      prepareExpenseSheet_(sh,'grocery');
      const n=sh.getLastRow()-1,vals=sh.getRange(2,1,n,12).getValues(),changed=[];
      vals.forEach((r,i)=>{
        if(nameKey_(r[1])!==nameKey_(head))return;
        if(level==='head'){r[1]=name;changed.push(i);return;}
        if(nameKey_(r[8])!==nameKey_(sub))return;
        if(level==='sub'){r[8]=name;changed.push(i);return;}
        if(nameKey_(r[9])===nameKey_(subsub)){r[9]=name;changed.push(i);}
      });
      if(!changed.length)return;
      sh.getRange(2,1,n,12).setValues(vals);
      changed.forEach(i=>{const r=vals[i];if(String(r[7]).toUpperCase()==='CREDIT')updateDueForRow_('grocery',sh,i+2,r[0],groceryDesc_(r[1],r[8],r[9],r[2],r[11]),Number(r[3])||0,String(r[1]),grocerySubLabel_(r[8],r[9],r[11]));});
    });
    SpreadsheetApp.flush();
    return {ok:true,message:'Renamed to “'+name+'”. All saved grocery expenses were updated to match.'};
  });
}
function deleteGroceryCategory_(p){
  if(String(p.level||'')==='deep')return deleteDeep_('grocery',p);
  const level=String(p.level||''),head=String(p.head||'').trim(),sub=String(p.subhead||'').trim(),subsub=String(p.subsubhead||'').trim();
  if(['head','sub','subsub'].indexOf(level)<0)throw new Error('Unknown category level.');
  return withLock_(20000,()=>{
    const used=groceryUseCount_(head,level==='head'?'':sub,level==='subsub'?subsub:'');
    if(used>0)throw new Error('This category is used by '+used+' saved grocery expense'+(used===1?'':'s')+'. Rename it instead, or edit those expenses first.');
    const s=grocerySetupSheet_(),last=s.getLastRow();if(last<2)throw new Error('Nothing to delete.');
    const rows=s.getRange(2,1,last-1,5).getValues(),del=[];
    rows.forEach((r,i)=>{
      if(nameKey_(r[0])!==nameKey_(head))return;
      if(level==='head'){del.push(i+2);return;}
      if(nameKey_(r[1])!==nameKey_(sub))return;
      if(level==='sub'){del.push(i+2);return;}
      if(nameKey_(r[2])===nameKey_(subsub))del.push(i+2);
    });
    if(!del.length)throw new Error('Category not found. Refresh and try again.');
    del.sort((a,b)=>b-a).forEach(r=>s.deleteRow(r));
    if(level!=='head'){ // keep every parent alive when its last child was removed
      const after=getGrocerySetup_(),hh=after.heads.find(x=>nameKey_(x.name)===nameKey_(head)),sbb=hh&&hh.subheads.find(x=>nameKey_(x.name)===nameKey_(sub));
      if(!hh)s.appendRow([head,'','',new Date()]);
      if(level!=='sub'&&!sbb)s.appendRow([head,sub,'',new Date()]);
    }
    SpreadsheetApp.flush();
    return {ok:true,message:'Category deleted.'};
  });
}

/* =====================================================================
 * CATEGORY EDITOR — rename / delete Head, Sub-head and Sub-sub-head
 * Renames cascade to every saved expense so history stays consistent.
 * Deleting is blocked while saved expenses still use the category.
 * ===================================================================== */
function otherLedgerSheets_(){return ss_().getSheets().filter(sh=>/^OTHER_EXPENSES_20\d{2}$/.test(sh.getName())&&sh.getLastRow()>1)}
function countCategoryUse_(head,sub,subsub){
  let n=0;
  otherLedgerSheets_().forEach(sh=>{
    sh.getRange(2,1,sh.getLastRow()-1,Math.max(8,sh.getLastColumn())).getValues().forEach(r=>{
      if(nameKey_(r[1])!==nameKey_(head))return;
      if(sub!==undefined&&sub!==null&&sub!==''&&nameKey_(r[2])!==nameKey_(sub))return;
      if(subsub&&nameKey_(r[7])!==nameKey_(subsub))return;
      n++;
    });
  });
  return n;
}
function cascadeCategoryRename_(head,sub,subsub,level,newName){
  otherLedgerSheets_().forEach(sh=>{
    const rng=sh.getRange(2,1,sh.getLastRow()-1,Math.max(8,sh.getLastColumn())),vals=rng.getValues();let changed=false;
    vals.forEach(r=>{
      if(nameKey_(r[1])!==nameKey_(head))return;
      if(level==='head'){r[1]=newName;changed=true;return;}
      if(nameKey_(r[2])!==nameKey_(sub))return;
      if(level==='sub'){r[2]=newName;changed=true;return;}
      if(nameKey_(r[7])===nameKey_(subsub)){r[7]=newName;changed=true;}
    });
    if(changed)rng.setValues(vals);
  });
}
/** Keeps recurring templates, their pending entries and advances in step when a category is renamed. */
function cascadeRecurringRename_(head,sub,subsub,level,newName){
  const ren=(s,hc,cols)=>{ // hc = first category column (1-based); cols = total columns
    const n=s.getLastRow();if(n<2||s.getLastColumn()<hc+2)return;
    const rng=s.getRange(2,1,n-1,cols),vals=rng.getValues();let ch=false;
    vals.forEach(r=>{
      const h=r[hc-1],sb=r[hc],ss=r[hc+1];if(nameKey_(h)!==nameKey_(head))return;
      if(level==='head'){r[hc-1]=newName;ch=true;}
      else if(nameKey_(sb)===nameKey_(sub)){if(level==='sub'){r[hc]=newName;ch=true;}else if(nameKey_(ss)===nameKey_(subsub)){r[hc+1]=newName;ch=true;}}
    });
    if(ch){rng.setValues(vals);}
    return vals;
  };
  const rs=recurringSheet_();ren(rs,10,12);
  const rn=rs.getLastRow();
  if(rn>1)rs.getRange(2,1,rn-1,12).getValues().forEach((r,i)=>{if(r[9])rs.getRange(i+2,2).setValue(catPath_(r[9],r[10],r[11]));});
  const as=advanceSheet_();ren(as,11,13);
  const an=as.getLastRow();
  if(an>1)as.getRange(2,1,an-1,13).getValues().forEach((r,i)=>{if(r[10])as.getRange(i+2,2).setValue(catPath_(r[10],r[11],r[12]));});
}
function renameOtherCategory_(p){
  if(String(p.level||'')==='deep')return renameDeep_('other',p);
  const level=String(p.level||''),head=String(p.head||'').trim(),sub=String(p.subhead||'').trim(),subsub=String(p.subsubhead||'').trim(),name=String(p.newName||'').trim();
  if(['head','sub','subsub'].indexOf(level)<0)throw new Error('Unknown category level.');
  if(!name||name.length>(level==='head'?50:60))throw new Error('Enter a name up to '+(level==='head'?50:60)+' characters.');
  const lock=LockService.getScriptLock();lock.waitLock(20000);
  try{
    const setup=getOtherSetup_(),h=setup.heads.find(x=>nameKey_(x.name)===nameKey_(head));
    if(!h)throw new Error('Main category not found. Refresh and try again.');
    const s=otherSetupSheet_(),last=s.getLastRow(),rng=s.getRange(2,1,Math.max(1,last-1),3),rows=last>1?rng.getValues():[];
    let target='';
    if(level==='head'){
      if(setup.heads.some(x=>nameKey_(x.name)===nameKey_(name)&&nameKey_(x.name)!==nameKey_(head)))throw new Error('Another main category already uses that name.');
      rows.forEach(r=>{if(nameKey_(r[0])===nameKey_(head))r[0]=name;});
    }else{
      const sb=h.subheads.find(x=>nameKey_(x.name)===nameKey_(sub));
      if(!sb)throw new Error('Subcategory not found. Refresh and try again.');
      if(level==='sub'){
        if(h.subheads.some(x=>nameKey_(x.name)===nameKey_(name)&&nameKey_(x.name)!==nameKey_(sub)))throw new Error('That subcategory already exists under '+h.name+'.');
        rows.forEach(r=>{if(nameKey_(r[0])===nameKey_(head)&&nameKey_(r[1])===nameKey_(sub))r[1]=name;});
      }else{
        if(!sb.subsubheads.some(x=>nameKey_(x)===nameKey_(subsub)))throw new Error('Sub-subcategory not found. Refresh and try again.');
        if(sb.subsubheads.some(x=>nameKey_(x)===nameKey_(name)&&nameKey_(x)!==nameKey_(subsub)))throw new Error('That sub-subcategory already exists under '+sb.name+'.');
        rows.forEach(r=>{if(nameKey_(r[0])===nameKey_(head)&&nameKey_(r[1])===nameKey_(sub)&&nameKey_(r[2])===nameKey_(subsub))r[2]=name;});
      }
    }
    if(rows.length)rng.setValues(rows);
    cascadeCategoryRename_(head,sub,subsub,level,name);
    cascadeRecurringRename_(head,sub,subsub,level,name);
    SpreadsheetApp.flush();
  }finally{lock.releaseLock();}
  return {ok:true,message:'Renamed to “'+name+'”. All saved expenses were updated to match.'};
}
function deleteOtherCategory_(p){
  if(String(p.level||'')==='deep')return deleteDeep_('other',p);
  const level=String(p.level||''),head=String(p.head||'').trim(),sub=String(p.subhead||'').trim(),subsub=String(p.subsubhead||'').trim();
  if(['head','sub','subsub'].indexOf(level)<0)throw new Error('Unknown category level.');
  const lock=LockService.getScriptLock();lock.waitLock(20000);
  try{
    const used=countCategoryUse_(head,level==='head'?'':sub,level==='subsub'?subsub:'');
    if(used>0)throw new Error('This category is used by '+used+' saved expense'+(used===1?'':'s')+'. Rename it instead, or edit those expenses first.');
    const s=otherSetupSheet_(),last=s.getLastRow();if(last<2)throw new Error('Nothing to delete.');
    const rows=s.getRange(2,1,last-1,3).getValues(),del=[];
    rows.forEach((r,i)=>{
      if(nameKey_(r[0])!==nameKey_(head))return;
      if(level==='head'){del.push(i+2);return;}
      if(nameKey_(r[1])!==nameKey_(sub))return;
      if(level==='sub'){del.push(i+2);return;}
      if(nameKey_(r[2])===nameKey_(subsub))del.push(i+2);
    });
    if(!del.length)throw new Error('Category not found. Refresh and try again.');
    del.sort((a,b)=>b-a).forEach(r=>s.deleteRow(r));
    // keep the parent alive if its last child was removed
    const after=getOtherSetup_();
    if(level!=='head'&&!after.heads.some(x=>nameKey_(x.name)===nameKey_(head)))s.appendRow([head,'','',new Date()]);
    if(level==='subsub'){const hh=getOtherSetup_().heads.find(x=>nameKey_(x.name)===nameKey_(head));if(hh&&!hh.subheads.some(x=>nameKey_(x.name)===nameKey_(sub)))s.appendRow([head,sub,'',new Date()]);}
    SpreadsheetApp.flush();
  }finally{lock.releaseLock();}
  return {ok:true,message:'Category deleted.'};
}
