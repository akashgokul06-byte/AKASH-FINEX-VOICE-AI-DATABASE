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

const MONTHS_ = ['January','February','March','April','May','June','July','August','September','October','November','December'];

function doGet(e) {
  const p = (e && e.parameter) || {};
  const callback = String(p.callback || '');
  let result;
  try {
    const action = String(p.action || 'init');
    switch (action) {
      case 'init': result = getInitData_(); break;
      case 'month': result = getMonthData_(Number(p.year), Number(p.month)); break;
      case 'save': result = saveEntry_(p); break;
      case 'rate': result = updateRate_(p); break;
      case 'rateHistory': result = getRateHistory_(); break;
      case 'editRateHistory': result = editRateHistory_(p); break;
      case 'pdfReport': result = generatePdfReport_(p); break;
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
      case 'markPaid': result = markPaid_(p); break;
      case 'saveRecurring': result = saveRecurring_(p); break;
      case 'changeRecurringAmount': result = changeRecurringAmount_(p); break;
      case 'listRecurring': result = listRecurring_(); break;
      case 'createAdvance': result = createAdvance_(p); break;
      case 'listAdvances': result = listAdvances_(); break;
      case 'updateAdvance': result = updateAdvance_(p); break;
      case 'toggleRecurring': result = toggleRecurring_(p); break;
      case 'renameOtherCategory': result = renameOtherCategory_(p); break;
      case 'deleteOtherCategory': result = deleteOtherCategory_(p); break;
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

function generatePdfReport_(p) {
  const type=String(p.reportType||'combined');
  const year=Number(p.year), month=Number(p.month);
  if(!(year>=2000&&year<=2100)) throw new Error('Select a valid report year.');
  if(type!=='annual') validatePeriod_(year,month);
  const main=String(p.mainCategory||'').trim().toLowerCase();
  const sub=String(p.subcategory||'').trim().toLowerCase();
  const subsub=String(p.subsubcategory||'').trim().toLowerCase();
  const keyword=String(p.filter||'').trim().toLowerCase();
  if(type==='filtered'&&!main&&!sub&&!subsub&&!keyword) throw new Error('Choose a category, place or keyword filter.');
  const rows=[];
  const add=(date,category,description,qty,rate,amount)=>rows.push([date,category,description,qty||'',rate||'',Number(amount)||0]);
  const monthLabel=type==='annual'?'Full Year '+year:MONTHS_[month-1]+' '+year;
  const months=type==='annual'?Array.from({length:12},(_,i)=>i+1):[month];
  if(type==='milk'||type==='combined'||type==='annual'||(type==='filtered'&&keyword&&('milk'.includes(keyword)||keyword.includes('milk')))){
    months.forEach(m=>getMonthData_(year,m).entries.forEach(x=>{
      if(type!=='filtered'||keyword.includes('milk')||'milk'.includes(keyword)) add(x.date,'Milk','Milk purchase',x.quantity.toFixed(2)+' L','₹'+(x.quantity?x.amount/x.quantity:0).toFixed(2)+'/L',x.amount);
    }));
  }
  if(type==='grocery'||type==='combined'||type==='annual'||type==='filtered'){
    months.forEach(m=>getExpenses_(year,m).entries.forEach(x=>{
      const hay=[x.category,x.item,x.notes].join(' ').toLowerCase();
      if(type!=='filtered'||(!main&&!sub&&!subsub&&keyword&&hay.includes(keyword)))
        add(x.date,'Grocery · '+x.category,x.item+(x.notes?' — '+x.notes:''),'','',x.amount);
    }));
  }
  if(type==='other'||type==='combined'||type==='annual'||type==='filtered'){
    months.forEach(m=>getOtherExpenses_(year,m).entries.forEach(x=>{
      const cat=[x.head,x.subhead,x.subsubhead].filter(Boolean).join(' / ');
      const hierarchyMatch=(!main||x.head.toLowerCase()===main)&&(!sub||x.subhead.toLowerCase()===sub)&&(!subsub||x.subsubhead.toLowerCase()===subsub);
      const keywordMatch=!keyword||[cat,x.description].join(' ').toLowerCase().includes(keyword);
      if(type!=='filtered'||(hierarchyMatch&&keywordMatch))
        add(x.date,'Other · '+cat,x.description,'','',x.amount);
    }));
  }
  rows.sort((a,b)=>a[0].localeCompare(b[0]));
  const total=rows.reduce((s,r)=>s+r[5],0);
  const filterLabel=[p.mainCategory,p.subcategory,p.subsubcategory,p.filter].filter(Boolean).join(' / ');
  const title='AFV AI Report - '+type+' - '+(type==='annual'?year:year+'-'+String(month).padStart(2,'0'));
  let doc;
  try {
    doc=DocumentApp.create(title);
    const body=doc.getBody();
    body.appendParagraph('AKASH FINEX VOICE AI').setHeading(DocumentApp.ParagraphHeading.TITLE);
    body.appendParagraph('PERSONAL EXPENSE REPORT').setHeading(DocumentApp.ParagraphHeading.HEADING1);
    body.appendParagraph(monthLabel+'  |  Generated: '+Utilities.formatDate(new Date(),Session.getScriptTimeZone(),'dd-MM-yyyy HH:mm'));
    if(type==='filtered') body.appendParagraph('Applied filters: '+filterLabel);
    body.appendParagraph('TOTAL EXPENSE: ₹'+total.toFixed(2)).setHeading(DocumentApp.ParagraphHeading.HEADING2);
    const tableData=[['DATE','CATEGORY','DESCRIPTION','QUANTITY','RATE','AMOUNT']];
    rows.forEach(r=>tableData.push([r[0],String(r[1]),String(r[2]),String(r[3]),String(r[4]),'₹'+r[5].toFixed(2)]));
    if(!rows.length)tableData.push(['—','No records found for selected filters','','','','₹0.00']);
    body.appendTable(tableData);
    body.appendParagraph('Records: '+rows.length+'    |    Grand Total: ₹'+total.toFixed(2));
    doc.saveAndClose();
    const pdf=DriveApp.getFileById(doc.getId()).getAs(MimeType.PDF).setName('AFV_AI_'+type+'_'+(type==='annual'?year:year+'_'+String(month).padStart(2,'0'))+'.pdf');
    const encoded=Utilities.base64Encode(pdf.getBytes());
    DriveApp.getFileById(doc.getId()).setTrashed(true);
    return {ok:true,filename:pdf.getName(),mimeType:'application/pdf',base64:encoded,recordCount:rows.length,total:total};
  } catch(err) {
    if(doc) { try { DriveApp.getFileById(doc.getId()).setTrashed(true); } catch(cleanErr) {} }
    throw new Error('PDF creation failed: '+(err&&err.message?err.message:String(err)));
  }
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
  if(!sh){sh=ss.insertSheet(name);sh.getRange(1,1,1,6).setValues([['Date','Category','Item','Amount (₹)','Notes','Created At']]);
    sh.getRange(1,1,1,6).setFontWeight('bold').setBackground('#111713').setFontColor('#c5ff2e');sh.setFrozenRows(1);
    sh.setColumnWidths(1,6,125);sh.setColumnWidth(3,180);sh.setColumnWidth(5,220);sh.getRange('A:A').setNumberFormat('dd-MM-yyyy');sh.getRange('D:D').setNumberFormat('₹#,##0.00');}
  return sh;
}
function saveExpense_(p) {
  const date=dateFromISO_(p.date), category=String(p.category||'').trim(), item=String(p.item||'').trim();
  const amount=Number(p.amount), notes=String(p.notes||'').trim();
  if(!['Vegetables','Fruits','Groceries','Household','Other'].includes(category)) throw new Error('Choose a valid expense category.');
  if(!item||item.length>100) throw new Error('Enter an item name (maximum 100 characters).');
  if(!(amount>0)||amount>10000000) throw new Error('Enter a valid expense amount.');
  const sh=expenseYearSheet_(date.getFullYear()),created=new Date(),value=Math.round(amount*100)/100,credit=String(p.paymentMode||'CASH').toUpperCase()==='CREDIT';
  sh.appendRow([date,category,item,value,notes,created]);
  // Cash purchases are settled on the spot and never create a pending due. Credit purchases do.
  if(credit)createDue_('GROCERY',date,category+' · '+item,value,'GROCERY-'+created.getTime());
  return {ok:true,message:credit?'Expense saved as a credit purchase — pending due created.':'Expense saved.',date:iso_(date),category:category,item:item,amount:value,paymentMode:credit?'CREDIT':'CASH'};
}
function getExpenses_(year,month) {
  validatePeriod_(year,month);const sh=ss_().getSheetByName('EXPENSES_'+year);
  if(!sh||sh.getLastRow()<2)return {ok:true,year:year,month:month,entries:[],totalExpense:0,entryCount:0};
  const rows=sh.getRange(2,1,sh.getLastRow()-1,6).getValues();
  const entries=rows.map((r,i)=>({r:r,rowIndex:i+2})).filter(x=>x.r[0] instanceof Date&&x.r[0].getFullYear()===year&&x.r[0].getMonth()+1===month)
    .map(x=>({date:iso_(x.r[0]),category:String(x.r[1]),item:String(x.r[2]),amount:Number(x.r[3])||0,notes:String(x.r[4]||''),rowIndex:x.rowIndex}))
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
  return sh;
}
function getOtherSetup_() {
  const sh=otherSetupSheet_(),last=sh.getLastRow(),rows=last>1?sh.getRange(2,1,last-1,3).getDisplayValues():[],map={};
  rows.forEach(r=>{const h=String(r[0]||'').trim(),s=String(r[1]||'').trim(),ss=String(r[2]||'').trim();if(!h)return;
    if(!map[h])map[h]={};if(s&&!map[h][s])map[h][s]=[];if(s&&ss&&!map[h][s].includes(ss))map[h][s].push(ss);});
  return {ok:true,heads:Object.keys(map).sort().map(name=>({name:name,subheads:Object.keys(map[name]).sort().map(sub=>({name:sub,subsubheads:map[name][sub].sort()}))}))};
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
  if(!sh){sh=ss.insertSheet(name);sh.getRange(1,1,1,8).setValues([['Date','Expense Head','Subcategory','Caption','Amount (₹)','Created At','Year-Month','Sub-subcategory']]);
    sh.getRange(1,1,1,8).setFontWeight('bold').setBackground('#111713').setFontColor('#c5ff2e');sh.setFrozenRows(1);sh.setColumnWidths(1,8,135);sh.setColumnWidth(4,230);sh.getRange('A:A').setNumberFormat('dd-MM-yyyy');sh.getRange('E:E').setNumberFormat('₹#,##0.00');}
  const lastCol=sh.getLastColumn();
  if(lastCol<8){sh.getRange(1,8).setValue('Sub-subcategory');sh.getRange(1,8).setFontWeight('bold').setBackground('#111713').setFontColor('#c5ff2e');}
  return sh;
}
function saveOtherExpense_(p) {
  const date=dateFromISO_(p.date),head=String(p.head||'').trim(),sub=String(p.subhead||'').trim(),subsub=String(p.subsubhead||'').trim();
  const caption=String(p.description||p.caption||'').trim(),amount=Number(p.amount);
  if(!head)throw new Error('Choose a main category.');if(!(amount>0)||amount>100000000)throw new Error('Enter a valid amount.');
  const setup=getOtherSetup_(),h=setup.heads.find(x=>x.name.toLowerCase()===head.toLowerCase());if(!h)throw new Error('Main category not found.');
  if(sub&&!h.subheads.some(x=>x.name.toLowerCase()===sub.toLowerCase()))throw new Error('Subcategory does not belong to this main category.');
  if(subsub){const s=h.subheads.find(x=>x.name.toLowerCase()===sub.toLowerCase());if(!s||!s.subsubheads.some(x=>x.toLowerCase()===subsub.toLowerCase()))throw new Error('Sub-subcategory does not belong to this subcategory.');}
  const sh=otherExpenseSheet_(date.getFullYear()),value=Math.round(amount*100)/100,created=new Date(),credit=String(p.paymentMode||'CASH').toUpperCase()==='CREDIT';
  sh.appendRow([date,h.name,sub,caption,value,created,Utilities.formatDate(date,Session.getScriptTimeZone(),'yyyy-MM'),subsub]);
  if(credit)createDue_('OTHER',date,[h.name,sub,subsub,caption].filter(Boolean).join(' · '),value,'OTHER-'+created.getTime());
  return {ok:true,message:credit?'Other expense saved as credit — pending due created.':'Other expense saved.',date:iso_(date),head:h.name,subhead:sub,subsubhead:subsub,description:caption,amount:value,paymentMode:credit?'CREDIT':'CASH'};
}
function getOtherExpenses_(year,month) {
  validatePeriod_(year,month);const sh=ss_().getSheetByName('OTHER_EXPENSES_'+year);
  if(!sh||sh.getLastRow()<2)return {ok:true,year:year,month:month,entries:[],totalExpense:0,entryCount:0};
  const lastCol=Math.max(8,sh.getLastColumn()),rows=sh.getRange(2,1,sh.getLastRow()-1,lastCol).getValues();
  const entries=rows.map((r,i)=>({r:r,rowIndex:i+2})).filter(x=>x.r[0] instanceof Date&&x.r[0].getFullYear()===year&&x.r[0].getMonth()+1===month)
    .map(x=>({date:iso_(x.r[0]),head:String(x.r[1]),subhead:String(x.r[2]||''),description:String(x.r[3]||''),amount:Number(x.r[4])||0,rowIndex:x.rowIndex,subsubhead:String(x.r[7]||'')}))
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
  const d=sh.getRange(row,1).getValue();if(!(d instanceof Date)||d.getFullYear()!==year||d.getMonth()+1!==month)throw new Error('Expense record does not match the selected month.');
  removeDueForRow_(type,sh,row);sh.deleteRow(row);return {ok:true,message:'Expense record deleted.'};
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

function paymentSheet_(){
  const s=afvSheet_('AFV_PAYMENT_LEDGER',['ID','TYPE','ORIGINAL DATE','DESCRIPTION','AMOUNT','PAID AMOUNT','STATUS','LAST PAID DATE','SOURCE KEY','HISTORY']);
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
function createDue_(type,date,desc,amount,key){
  const s=paymentSheet_(),idx=ledgerKeyIndex_(s);
  if(idx[key])return;
  s.appendRow([id_('DUE'),type,date,desc,r2_(amount),0,'PENDING','',key,'[]']);
}
function dueKeyForRow_(type,sh,row){
  const created=sh.getRange(row,6).getValue();
  return created instanceof Date?(type==='grocery'?'GROCERY-':'OTHER-')+created.getTime():'';
}
/** Deleting a credit purchase removes its due when nothing has been paid; otherwise the paid record is kept. */
function removeDueForRow_(type,sh,row){
  const key=dueKeyForRow_(type,sh,row);if(!key)return;
  const s=ss_().getSheetByName('AFV_PAYMENT_LEDGER');if(!s)return;
  const idx=ledgerKeyIndex_(s),r=idx[key];if(!r)return;
  if((Number(s.getRange(r,6).getValue())||0)<=0)s.deleteRow(r);
  else s.getRange(r,4).setValue(String(s.getRange(r,4).getValue())+' · expense deleted');
}
/** Editing a credit purchase updates its due (the amount can never drop below what is already paid). */
function updateDueForRow_(type,sh,row,date,desc,amount){
  const key=dueKeyForRow_(type,sh,row);if(!key)return;
  const s=ss_().getSheetByName('AFV_PAYMENT_LEDGER');if(!s)return;
  const r=ledgerKeyIndex_(s)[key];if(!r)return;
  const paid=Number(s.getRange(r,6).getValue())||0,total=Math.max(r2_(amount),paid);
  s.getRange(r,3,1,5).setValues([[date,desc,total,paid,statusOf_(total,paid)]]);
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
  const s=paymentSheet_(),idx=ledgerKeyIndex_(s),append=[],remove=[];
  const now=new Date(),currentKey=mk_(now.getFullYear(),now.getMonth()+1);
  /* A monthly milk bill exists only once the month is over. The running month is never billed;
     the bill is dated the 1st of the following month (the day the month closed). */
  Object.keys(totals).forEach(k=>{
    const key='MILK-'+k,y=Number(k.slice(0,4)),mo=Number(k.slice(5,7)),total=totals[k],date=new Date(y,mo,1),desc='Milk bill · '+MONTHS_[mo-1]+' '+y;
    if(k>=currentKey)return; // month not finished yet: handled below
    if(!idx[key]){append.push([id_('MILK'),'MILK',date,desc,total,0,'PENDING','',key,'[]']);return;}
    const row=idx[key],paid=Number(s.getRange(row,6).getValue())||0;
    s.getRange(row,3,1,5).setValues([[date,desc,total,paid,statusOf_(total,paid)]]);
  });
  Object.keys(idx).forEach(key=>{
    if(key.indexOf('MILK-')!==0)return;
    const k=key.slice(5),paid=Number(s.getRange(idx[key],6).getValue())||0;
    // a bill for the running month (created by an older version), or a month without milk entries, is removed when nothing was paid
    if((k>=currentKey||!totals[k])&&paid<=0)remove.push(idx[key]);
    else if(k>=currentKey&&totals[k]){ // already part-paid: keep, but keep the amount current
      const y=Number(k.slice(0,4)),mo=Number(k.slice(5,7)),total=Math.max(totals[k],paid);
      s.getRange(idx[key],3,1,5).setValues([[new Date(y,mo,1),'Milk bill · '+MONTHS_[mo-1]+' '+y,total,paid,statusOf_(total,paid)]]);
    }
  });
  remove.sort((a,b)=>b-a).forEach(r=>s.deleteRow(r));
  if(append.length)s.getRange(s.getLastRow()+1,1,append.length,10).setValues(append);
}

/* ---------- Recurring obligations + salary advances ---------- */
function recurringSheet_(){return afvSheet_('AFV_RECURRING',['ID','NAME','AMOUNT','DUE DAY','START DATE','END DATE','ACTIVE','CREATED AT','KIND'])}
function recurringHistorySheet_(){return afvSheet_('AFV_RECURRING_HISTORY',['TEMPLATE ID','EFFECTIVE DATE','MONTHLY AMOUNT','RECORDED AT','NOTE'])}
function advanceSheet_(){
  const s=afvSheet_('AFV_ADVANCES',['ID','PERSON','DATE','ADVANCE','OUTSTANDING','MONTHLY DEDUCTION','NEXT MONTH','NOTES','STATUS','DEDUCTION LOG']);
  if(!String(s.getRange(1,10).getValue()||''))s.getRange(1,10).setValue('DEDUCTION LOG').setFontWeight('bold').setBackground('#111713').setFontColor('#c5ff2e');
  s.getRange('G:G').setNumberFormat('@'); // keep YYYY-MM as text so Sheets does not turn it into a date
  return s;
}
function recurringAmountAt_(templateId,baseAmount,dueDate){
  const s=recurringHistorySheet_(),n=s.getLastRow();let chosen={date:null,amount:Number(baseAmount)||0};
  if(n>1)s.getRange(2,1,n-1,5).getValues().forEach(r=>{
    if(String(r[0])!==String(templateId))return;
    const d=r[1] instanceof Date?r[1]:new Date(r[1]),a=Number(r[2]);
    if(!isNaN(d)&&d<=dueDate&&a>0&&(!chosen.date||d>chosen.date))chosen={date:d,amount:a};
  });
  return chosen.amount;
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
  const templates=t.getRange(2,1,tn-1,9).getValues().filter(r=>(r[6]===true||String(r[6]).toUpperCase()==='TRUE')&&Number(r[2])>0&&(r[4] instanceof Date));
  if(!templates.length)return 0;
  const s=paymentSheet_(),idx=ledgerKeyIndex_(s);
  const a=advanceSheet_(),an=a.getLastRow(),advRows=an>1?a.getRange(2,1,an-1,10).getValues():[];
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
      let amount=r2_(recurringAmountAt_(String(r[0]),Number(r[2]),due)),desc=String(r[1])+' · '+MONTHS_[m-1]+' '+y;
      if(String(r[8]).toUpperCase()==='SALARY'){
        const nm=nameKey_(r[1]);
        advRows.forEach(x=>{
          const person=nameKey_(x[1]),bal=Number(x[4])||0,cut=Number(x[5])||0;
          if(String(x[8])!=='ACTIVE'||bal<=0||cut<=0||amount<=0||!person||nm.indexOf(person)<0||monthKeyOf_(x[6])>key_)return;
          const take=r2_(Math.min(bal,cut,amount));
          amount=r2_(amount-take);x[4]=r2_(bal-take);x[6]=nextMonthKey_(y,m);
          if(x[4]<=0.004){x[4]=0;x[8]='SETTLED';}
          let log=[];try{log=JSON.parse(String(x[9]||'[]'))}catch(e){}
          log.push({month:key_,deducted:take,balance:x[4]});x[9]=JSON.stringify(log);advChanged=true;
          desc+=' · advance deduction ₹'+take.toFixed(2)+' ('+x[1]+')';
        });
      }
      idx[key]=-1;
      out.push([id_('REC'),'RECURRING',due,desc,amount,0,amount>0?'PENDING':'PAID','',key,'[]']);
    });
    m++;if(m>12){m=1;y++;}
  }
  if(out.length)s.getRange(s.getLastRow()+1,1,out.length,10).setValues(out);
  if(advChanged){a.getRange(2,7,advRows.length,1).setNumberFormat('@');a.getRange(2,1,advRows.length,10).setValues(advRows);}
  return out.length;
}

function getPaymentData_(y,m){
  validatePeriod_(y,m);
  const lock=LockService.getScriptLock();lock.waitLock(25000);
  let generated=0;
  try{syncMilkDues_();generated=generateRecurring_();SpreadsheetApp.flush();}finally{lock.releaseLock();}
  const s=paymentSheet_(),n=s.getLastRow(),pending=[],paid=[];
  if(n>1)s.getRange(2,1,n-1,10).getValues().forEach(r=>{
    const amount=Number(r[4])||0,paidAmount=Number(r[5])||0,balance=r2_(Math.max(0,amount-paidAmount));
    const pm=String(r[8]||'').match(/^(?:MILK|REC-.*)-(\d{4}-\d{2})$/),x={paymentId:String(r[0]),type:String(r[1]),date:r[2] instanceof Date?iso_(r[2]):'',period:pm?pm[1]:(r[2] instanceof Date?iso_(r[2]).slice(0,7):''),description:String(r[3]),amount:amount,paidAmount:paidAmount,balance:balance,status:statusOf_(amount,paidAmount),paidDate:r[7] instanceof Date?iso_(r[7]):''};
    if(balance>0.004)pending.push(x);
    let hist=[];try{hist=JSON.parse(String(r[9]||'[]'))}catch(e){}
    hist.forEach(h=>{if(h.date&&String(h.date).slice(0,7)===mk_(y,m))paid.push(Object.assign({},x,{paidDate:h.date,amount:Number(h.amount)||0}))});
  });
  pending.sort((a,b)=>a.date.localeCompare(b.date));paid.sort((a,b)=>b.paidDate.localeCompare(a.paidDate));
  return {ok:true,pending:pending,paid:paid,pendingTotal:r2_(pending.reduce((t,x)=>t+x.balance,0)),paidTotal:r2_(paid.reduce((t,x)=>t+x.amount,0)),year:y,month:m,generated:generated,
    recurring:listRecurring_().entries,advances:listAdvances_().entries};
}
/** Records a payment (full or partial) on the actual date it was made. */
function markPaid_(p){
  const lock=LockService.getScriptLock();lock.waitLock(15000);
  try{
    const s=paymentSheet_(),id=String(p.paymentId||''),n=s.getLastRow(),ids=n>1?s.getRange(2,1,n-1,1).getDisplayValues().flat():[],i=ids.indexOf(id);
    if(i<0)throw new Error('Payment not found.');
    const row=i+2,total=Number(s.getRange(row,5).getValue())||0,paid=Number(s.getRange(row,6).getValue())||0,balance=r2_(total-paid);
    if(balance<=0.004)throw new Error('This obligation is already fully paid.');
    const raw=String(p.amount===undefined||p.amount===null?'':p.amount).trim(),pay=raw===''?balance:r2_(Number(raw));
    if(!(pay>0))throw new Error('Enter the amount paid.');
    if(pay>balance+.005)throw new Error('Payment cannot exceed the outstanding balance of ₹'+balance.toFixed(2)+'.');
    const date=p.paidDate?dateFromISO_(p.paidDate):new Date(),history=JSON.parse(String(s.getRange(row,10).getValue()||'[]'));
    history.push({date:iso_(date),amount:pay});
    const now=Math.min(total,r2_(paid+pay)),last=history.reduce((a,h)=>h.date>a?h.date:a,'');
    s.getRange(row,6,1,2).setValues([[now,statusOf_(total,now)]]);
    s.getRange(row,8).setValue(dateFromISO_(last));s.getRange(row,10).setValue(JSON.stringify(history));
    return {ok:true,message:now>=total-.004?'Paid in full on '+iso_(date)+'.':'Part payment of ₹'+pay.toFixed(2)+' recorded on '+iso_(date)+'.',paidDate:iso_(date),paidAmount:now,balance:r2_(total-now)};
  }finally{lock.releaseLock();}
}

function saveRecurring_(p){
  const name=String(p.name||'').trim(),amount=Number(p.amount),day=Number(p.day)||1,start=dateFromISO_(p.startDate);
  if(!name||!(amount>0)||day<1||day>31)throw new Error('Enter name, amount and due day.');
  const id=id_('TEMPLATE');
  recurringSheet_().appendRow([id,name,amount,day,start,'',true,new Date(),String(p.kind||'GENERAL').toUpperCase()==='SALARY'?'SALARY':'GENERAL']);
  recurringHistorySheet_().appendRow([id,start,amount,new Date(),'Initial amount']);
  const made=generateRecurring_(); // catch up from the start date straight away
  return {ok:true,generated:made,message:made?made+' monthly entr'+(made===1?'y':'ies')+' generated from the start date.':'Recurring obligation saved.'};
}
function toggleRecurring_(p){
  const s=recurringSheet_(),n=s.getLastRow(),id=String(p.id||''),ids=n>1?s.getRange(2,1,n-1,1).getDisplayValues().flat():[],i=ids.indexOf(id);
  if(i<0)throw new Error('Recurring expense not found.');
  const cell=s.getRange(i+2,7),on=!(cell.getValue()===true||String(cell.getValue()).toUpperCase()==='TRUE');
  cell.setValue(on);return {ok:true,active:on,message:on?'Recurring obligation resumed.':'Recurring obligation stopped. Existing entries are unchanged.'};
}
function changeRecurringAmount_(p){
  const id=String(p.id||''),amount=Number(p.amount),effective=dateFromISO_(p.effectiveDate),s=recurringSheet_(),n=s.getLastRow();
  if(!id||!(amount>0)||isNaN(effective))throw new Error('Choose a recurring expense, amount and effective date.');
  const rows=n>1?s.getRange(2,1,n-1,9).getValues():[],i=rows.findIndex(r=>String(r[0])===id);
  if(i<0)throw new Error('Recurring expense not found.');
  const old=Number(rows[i][2])||0;
  if(effective<new Date(rows[i][4].getFullYear(),rows[i][4].getMonth(),1))throw new Error('Effective date cannot be before the recurring expense start date.');
  recurringHistorySheet_().appendRow([id,effective,amount,new Date(),'Amount changed from '+old+' to '+amount]);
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
  const s=recurringHistorySheet_(),n=s.getLastRow(),out=[];
  if(n>1)s.getRange(2,1,n-1,5).getValues().forEach(r=>{if(String(r[0])===String(id))out.push({effectiveDate:r[1] instanceof Date?iso_(r[1]):'',amount:Number(r[2])||0,recordedAt:r[3] instanceof Date?iso_(r[3]):'',note:String(r[4]||'')})});
  return out;
}
function listRecurring_(){
  const s=recurringSheet_(),n=s.getLastRow();
  return {ok:true,entries:n>1?s.getRange(2,1,n-1,9).getValues().map(r=>({id:String(r[0]),name:String(r[1]),amount:recurringAmountAt_(String(r[0]),Number(r[2]),new Date()),day:Number(r[3]),startDate:r[4] instanceof Date?iso_(r[4]):'',active:r[6]===true||String(r[6]).toUpperCase()==='TRUE',kind:String(r[8]||'GENERAL'),history:recurringHistory_(String(r[0]))})):[]};
}
function createAdvance_(p){
  const person=String(p.person||'').trim(),amount=Number(p.amount),date=dateFromISO_(p.date);
  let cut=Number(p.monthlyDeduction);
  const next=String(p.firstDeductionMonth||mk_(date.getFullYear(),date.getMonth()+2));
  if(!person||!(amount>0)||!(cut>0)||!/^20\d{2}-(0[1-9]|1[0-2])$/.test(next))throw new Error('Enter the person, advance amount, monthly deduction and first deduction month.');
  cut=Math.min(cut,amount); // a deduction can never exceed the advance
  const a=advanceSheet_(),row=a.getLastRow()+1;
  a.getRange(row,7).setNumberFormat('@');
  a.getRange(row,1,1,10).setValues([[id_('ADV'),person,date,r2_(amount),r2_(amount),r2_(cut),next,String(p.notes||''),'ACTIVE','[]']]);
  // Salary entries that were generated before this advance existed are not rewritten; warn if any fall in the deduction window.
  let warn='';
  const L=paymentSheet_(),ln=L.getLastRow();
  if(ln>1){
    const pk=nameKey_(person),hits=L.getRange(2,1,ln-1,10).getValues().filter(r=>String(r[8]).indexOf('REC-')===0&&nameKey_(r[3]).indexOf(pk)>=0&&(Number(r[5])||0)===0&&String(r[8]).slice(-7)>=next&&String(r[3]).indexOf('advance deduction')<0).length;
    if(hits)warn=' Note: '+hits+' salary entr'+(hits===1?'y':'ies')+' from '+next+' onward already exist and were not reduced; choose a later first-deduction month to avoid this.';
  }
  return {ok:true,message:'Advance of ₹'+r2_(amount).toFixed(2)+' recorded for '+person+'. Monthly deduction ₹'+r2_(cut).toFixed(2)+', first applied in '+next+'.'+warn};
}
function updateAdvance_(p){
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
  return {ok:true,entries:n>1?s.getRange(2,1,n-1,10).getValues().map(r=>{let log=[];try{log=JSON.parse(String(r[9]||'[]'))}catch(e){}
    return {id:String(r[0]),person:String(r[1]),date:r[2] instanceof Date?iso_(r[2]):'',amount:Number(r[3])||0,outstanding:Number(r[4])||0,monthlyDeduction:Number(r[5])||0,nextDeductionMonth:monthKeyOf_(r[6]),status:String(r[8]),log:log}}):[]};
}

function updateLedgerRow_(type,p){
  const y=Number(p.year),m=Number(p.month),row=Number(p.rowIndex);validatePeriod_(y,m);
  const s=ss_().getSheetByName((type==='grocery'?'EXPENSES_':'OTHER_EXPENSES_')+y);
  if(!s||row<2||row>s.getLastRow())throw new Error('Expense not found.');
  const date=dateFromISO_(p.date),amount=Number(p.amount),old=s.getRange(row,1).getValue();
  if(!(amount>0)||!(old instanceof Date)||old.getMonth()+1!==m)throw new Error('Invalid expense update.');
  const value=r2_(amount);
  if(type==='grocery'){
    s.getRange(row,1,1,5).setValues([[date,p.category,p.item,value,p.notes||'']]);
    updateDueForRow_(type,s,row,date,p.category+' · '+p.item,value);
  }else{
    s.getRange(row,1,1,8).setValues([[date,p.head,p.subhead,p.description,value,s.getRange(row,6).getValue(),Utilities.formatDate(date,Session.getScriptTimeZone(),'yyyy-MM'),p.subsubhead||'']]);
    updateDueForRow_(type,s,row,date,[p.head,p.subhead,p.subsubhead,p.description].filter(Boolean).join(' · '),value);
  }
  return {ok:true,message:'Expense updated.'};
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
function renameOtherCategory_(p){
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
    SpreadsheetApp.flush();
  }finally{lock.releaseLock();}
  return {ok:true,message:'Renamed to “'+name+'”. All saved expenses were updated to match.'};
}
function deleteOtherCategory_(p){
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
