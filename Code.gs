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
  const sh=expenseYearSheet_(date.getFullYear());sh.appendRow([date,category,item,Math.round(amount*100)/100,notes,new Date()]);if(String(p.paymentMode||'CASH').toUpperCase()==='CREDIT')createDue_('GROCERY',date,category+' · '+item,Math.round(amount*100)/100,'GROCERY-'+date.getFullYear()+'-'+sh.getLastRow());
  return {ok:true,message:'Expense saved.',date:iso_(date),category:category,item:item,amount:Math.round(amount*100)/100};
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
  const sh=otherExpenseSheet_(date.getFullYear()),value=Math.round(amount*100)/100;
  sh.appendRow([date,h.name,sub,caption,value,new Date(),Utilities.formatDate(date,Session.getScriptTimeZone(),'yyyy-MM'),subsub]);if(String(p.paymentMode||'CASH').toUpperCase()==='CREDIT')createDue_('OTHER',date,[h.name,sub,subsub,caption].filter(Boolean).join(' · '),value,'OTHER-'+date.getFullYear()+'-'+sh.getLastRow());
  return {ok:true,message:'Other expense saved.',date:iso_(date),head:h.name,subhead:sub,subsubhead:subsub,description:caption,amount:value};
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
  sh.deleteRow(row);return {ok:true,message:'Expense record deleted.'};
}


/** Run once manually and authorize. Creates/repairs the current YYYY milk sheet daily. */
function installYearlySheetTrigger_() {
  const exists=ScriptApp.getProjectTriggers().some(t=>t.getHandlerFunction()==='ensureCurrentYearSheet_');
  if(!exists) ScriptApp.newTrigger('ensureCurrentYearSheet_').timeBased().everyDays(1).atHour(1).create();
}
function ensureCurrentYearSheet_() {
  yearSheet_(new Date().getFullYear());
}

function afvSheet_(n,h){let s=ss_().getSheetByName(n);if(!s){s=ss_().insertSheet(n);s.getRange(1,1,1,h.length).setValues([h]);s.setFrozenRows(1);}return s}
function paymentSheet_(){let s=ss_().getSheetByName('AFV_PAYMENT_LEDGER');if(s)return s;s=afvSheet_('AFV_PAYMENT_LEDGER',['ID','TYPE','ORIGINAL DATE','DESCRIPTION','AMOUNT','PAID AMOUNT','STATUS','LAST PAID DATE','SOURCE KEY','HISTORY']);const old=ss_().getSheetByName('PAYMENT_LEDGER');if(old&&old.getLastRow()>1){const rows=old.getRange(2,1,old.getLastRow()-1,Math.max(7,old.getLastColumn())).getValues();rows.forEach(r=>{const type=String(r[1]||'').toUpperCase();if(type==='MILK'||!(r[2] instanceof Date))return;const amount=Number(r[4])||0,status=String(r[5]||'PENDING').toUpperCase(),paid=status==='PAID'?amount:0,date=r[6] instanceof Date?r[6]:'';s.appendRow([String(r[0]||id_('MIG')),type,r[2],String(r[3]||''),amount,paid,paid>=amount&&amount>0?'PAID':'PENDING',date,'MIGRATED-'+String(r[0]),date?JSON.stringify([{date:iso_(date),amount:paid}]):'[]']);});const mg={};rows.forEach(r=>{if(String(r[1]||'').toUpperCase()!=='MILK'||!(r[2] instanceof Date))return;const key=Utilities.formatDate(r[2],Session.getScriptTimeZone(),'yyyy-MM');if(!mg[key])mg[key]={total:0,paid:0,history:[],last:''};const g=mg[key],amount=Number(r[4])||0;g.total+=amount;if(String(r[5]).toUpperCase()==='PAID'){g.paid+=amount;const dt=r[6] instanceof Date?iso_(r[6]):iso_(r[2]);g.history.push({date:dt,amount});if(!g.last||dt>g.last)g.last=dt;}});Object.keys(mg).forEach(key=>{const g=mg[key];s.appendRow([id_('MILK-MIG'),'MILK',dateFromISO_(key+'-01'),'Milk bill · '+key,g.total,g.paid,g.paid>=g.total?'PAID':g.paid?'PARTIAL':'PENDING',g.last?dateFromISO_(g.last):'','MILK-'+key,JSON.stringify(g.history)]);});}return s}
function recurringSheet_(){return afvSheet_('AFV_RECURRING',['ID','NAME','AMOUNT','DUE DAY','START DATE','END DATE','ACTIVE','CREATED AT','KIND'])}
function advanceSheet_(){return afvSheet_('AFV_ADVANCES',['ID','PERSON','DATE','ADVANCE','OUTSTANDING','MONTHLY DEDUCTION','NEXT MONTH','NOTES','STATUS'])}
function id_(p){return p+'-'+Utilities.getUuid()}
function mk_(y,m){return y+'-'+String(m).padStart(2,'0')}
function due_(type,date,desc,amount,key){const s=paymentSheet_(),n=s.getLastRow(),a=n>1?s.getRange(2,9,n-1,1).getDisplayValues().flat():[];if(!a.includes(key))s.appendRow([id_('DUE'),type,date,desc,amount,0,'PENDING','',key,'[]'])}
function milkDue_(y,m){const d=getMonthData_(y,m),key='MILK-'+mk_(y,m),s=paymentSheet_(),n=s.getLastRow(),a=n>1?s.getRange(2,1,n-1,10).getValues():[];let row=0;for(let i=0;i<a.length;i++)if(a[i][8]===key)row=i+2;if(d.totalExpense<=0)return;if(!row)s.appendRow([id_('MILK'),'MILK',new Date(y,m-1,1),'Milk bill · '+mk_(y,m),d.totalExpense,0,'PENDING','',key,'[]']);else{const paid=Number(s.getRange(row,6).getValue())||0;s.getRange(row,3,1,3).setValues([[new Date(y,m-1,1),'Milk bill · '+mk_(y,m),d.totalExpense]]);s.getRange(row,7).setValue(paid>=d.totalExpense?'PAID':paid?'PARTIAL':'PENDING')}}
function recurringFor_(y,m){const t=recurringSheet_(),n=t.getLastRow();if(n<2)return;const s=paymentSheet_(),ln=s.getLastRow(),keys=ln>1?s.getRange(2,9,ln-1,1).getDisplayValues().flat():[];t.getRange(2,1,n-1,9).getValues().forEach(r=>{if(!(r[6]===true||String(r[6]).toUpperCase()==='TRUE'))return;const start=r[4] instanceof Date?r[4]:new Date(r[4]),end=r[5] instanceof Date?r[5]:null,due=new Date(y,m-1,Math.min(Number(r[3])||1,new Date(y,m,0).getDate())),key='REC-'+r[0]+'-'+mk_(y,m);if(!Number(r[2])||isNaN(start)||due<new Date(start.getFullYear(),start.getMonth(),1)||(end&&due>end)||keys.includes(key))return;let amount=recurringAmountAt_(String(r[0]),Number(r[2]),due),desc=String(r[1]);if(String(r[8]).toUpperCase()==='SALARY'){const a=advanceSheet_(),al=a.getLastRow();if(al>1){const rows=a.getRange(2,1,al-1,9).getValues();rows.forEach(x=>{const person=String(x[1]).toLowerCase(),bal=Number(x[4])||0,cut=Number(x[5])||0;if(x[8]!=='ACTIVE'||!bal||!cut||!desc.toLowerCase().includes(person)||String(x[6])>mk_(y,m))return;const take=Math.min(bal,cut,amount);amount-=take;x[4]=Math.round((bal-take)*100)/100;const next=new Date(y,m,1);x[6]=mk_(next.getFullYear(),next.getMonth()+1);if(x[4]<=0)x[8]='SETTLED';desc+=' · advance deduction ₹'+take.toFixed(2)});a.getRange(2,1,rows.length,9).setValues(rows)}}s.appendRow([id_('REC'),'RECURRING',due,desc,amount,0,'PENDING','',key,'[]'])})}
function getPaymentData_(y,m){validatePeriod_(y,m);ss_().getSheets().forEach(sh=>{const z=sh.getName().match(/^(20\\d{2})$/);if(z)for(let mo=1;mo<=12;mo++)milkDue_(Number(z[1]),mo)});const ts=recurringSheet_(),tn=ts.getLastRow(),end=new Date(y,m-1,1);if(tn>1)ts.getRange(2,1,tn-1,9).getValues().forEach(r=>{const st=r[4] instanceof Date?new Date(r[4].getFullYear(),r[4].getMonth(),1):new Date(r[4]);if(isNaN(st)||st>end)return;let cur=new Date(st),guard=0;while(cur<=end&&guard++<240){recurringFor_(cur.getFullYear(),cur.getMonth()+1);cur.setMonth(cur.getMonth()+1)}});const s=paymentSheet_(),n=s.getLastRow(),pending=[],paid=[];if(n>1)s.getRange(2,1,n-1,10).getValues().forEach(r=>{const amount=Number(r[4])||0,paidAmount=Number(r[5])||0,balance=Math.max(0,amount-paidAmount),date=r[2] instanceof Date?iso_(r[2]):'',paidDate=r[7] instanceof Date?iso_(r[7]):'',x={paymentId:String(r[0]),type:String(r[1]),date,description:String(r[3]),amount,balance,paidAmount,status:String(r[6]),paidDate};if(balance>0)pending.push(x);let hist=[];try{hist=JSON.parse(String(r[9]||'[]'))}catch(e){}hist.forEach(h=>{if(h.date&&h.date.slice(0,7)===mk_(y,m))paid.push({...x,paidDate:h.date,amount:Number(h.amount)||0})})});return {ok:true,pending,paid,pendingTotal:pending.reduce((a,x)=>a+x.balance,0),paidTotal:paid.reduce((a,x)=>a+x.amount,0),year:y,month:m,recurring:listRecurring_().entries,advances:listAdvances_().entries}}
function markPaid_(p){const s=paymentSheet_(),n=s.getLastRow(),id=String(p.paymentId||''),ids=n>1?s.getRange(2,1,n-1,1).getDisplayValues().flat():[],i=ids.indexOf(id);if(i<0)throw new Error('Payment not found.');const row=i+2,total=Number(s.getRange(row,5).getValue())||0,paid=Number(s.getRange(row,6).getValue())||0,balance=total-paid,pay=p.amount?Number(p.amount):balance;if(!(pay>0)||pay>balance+.005)throw new Error('Payment must be within outstanding balance ₹'+balance.toFixed(2));const date=p.paidDate?dateFromISO_(p.paidDate):new Date(),history=JSON.parse(String(s.getRange(row,10).getValue()||'[]'));history.push({date:iso_(date),amount:pay});const now=Math.min(total,Math.round((paid+pay)*100)/100);s.getRange(row,6,1,5).setValues([[now,now>=total?'PAID':'PARTIAL',date,String(s.getRange(row,9).getValue()),JSON.stringify(history)]]);return {ok:true,message:'Payment recorded',paidDate:iso_(date),balance:total-now}}
function recurringHistorySheet_(){return afvSheet_('AFV_RECURRING_HISTORY',['TEMPLATE ID','EFFECTIVE DATE','MONTHLY AMOUNT','RECORDED AT','NOTE'])}
function recurringAmountAt_(templateId,baseAmount,dueDate){const s=recurringHistorySheet_(),n=s.getLastRow();let chosen={date:null,amount:Number(baseAmount)||0};if(n>1)s.getRange(2,1,n-1,5).getValues().forEach(r=>{if(String(r[0])!==String(templateId))return;const d=r[1] instanceof Date?r[1]:new Date(r[1]),a=Number(r[2]);if(!isNaN(d)&&d<=dueDate&&a>0&&(!chosen.date||d>chosen.date))chosen={date:d,amount:a}});return chosen.amount}
function saveRecurring_(p){const name=String(p.name||'').trim(),amount=Number(p.amount),day=Number(p.day)||1,start=dateFromISO_(p.startDate);if(!name||!(amount>0)||day<1||day>31)throw new Error('Enter name, amount and due day.');const id=id_('TEMPLATE');recurringSheet_().appendRow([id,name,amount,day,start,'',true,new Date(),String(p.kind||'GENERAL')]);recurringHistorySheet_().appendRow([id,start,amount,new Date(),'Initial amount']);return {ok:true}}
function changeRecurringAmount_(p){const id=String(p.id||''),amount=Number(p.amount),effective=dateFromISO_(p.effectiveDate),s=recurringSheet_(),n=s.getLastRow();if(!id||!(amount>0)||isNaN(effective))throw new Error('Choose a recurring expense, amount and effective date.');const rows=n>1?s.getRange(2,1,n-1,9).getValues():[],i=rows.findIndex(r=>String(r[0])===id);if(i<0)throw new Error('Recurring expense not found.');const row=i+2,old=Number(rows[i][2])||0;if(effective<new Date(rows[i][4]))throw new Error('Effective date cannot be before the recurring expense start date.');recurringHistorySheet_().appendRow([id,effective,amount,new Date(),'Amount changed from '+old+' to '+amount]);const ledger=paymentSheet_(),ln=ledger.getLastRow();if(ln>1){const vals=ledger.getRange(2,1,ln-1,10).getValues();vals.forEach((r,k)=>{if(String(r[8])!==''&&String(r[8]).startsWith('REC-'+id+'-')&&(Number(r[5])||0)===0&&r[2] instanceof Date&&r[2]>=effective){const updated=recurringAmountAt_(id,old,r[2]);ledger.getRange(k+2,5).setValue(updated);ledger.getRange(k+2,4).setValue(String(rows[i][1])+' · revised amount');}})}return {ok:true,message:'New recurring amount saved with effective date.'}}
function recurringHistory_(id){const s=recurringHistorySheet_(),n=s.getLastRow(),out=[];if(n>1)s.getRange(2,1,n-1,5).getValues().forEach(r=>{if(String(r[0])===String(id))out.push({effectiveDate:r[1] instanceof Date?iso_(r[1]):'',amount:Number(r[2])||0,recordedAt:r[3] instanceof Date?iso_(r[3]):'',note:String(r[4]||'')})});return out}
function listRecurring_(){const s=recurringSheet_(),n=s.getLastRow();return {ok:true,entries:n>1?s.getRange(2,1,n-1,9).getValues().map(r=>({id:String(r[0]),name:String(r[1]),amount:recurringAmountAt_(String(r[0]),Number(r[2]),new Date()),day:Number(r[3]),startDate:r[4] instanceof Date?iso_(r[4]):'',active:r[6]===true,kind:String(r[8]||'GENERAL'),history:recurringHistory_(String(r[0]))})):[]}}
function createAdvance_(p){const person=String(p.person||'').trim(),amount=Number(p.amount),cut=Number(p.monthlyDeduction),date=dateFromISO_(p.date),next=String(p.firstDeductionMonth||mk_(date.getFullYear(),date.getMonth()+2));if(!person||!(amount>0)||!(cut>0)||!/^20\\d{2}-(0[1-9]|1[0-2])$/.test(next))throw new Error('Enter valid advance details.');advanceSheet_().appendRow([id_('ADV'),person,date,amount,amount,cut,next,String(p.notes||''),'ACTIVE']);return {ok:true}}
function listAdvances_(){const s=advanceSheet_(),n=s.getLastRow();return {ok:true,entries:n>1?s.getRange(2,1,n-1,9).getValues().map(r=>({id:String(r[0]),person:String(r[1]),amount:Number(r[3]),outstanding:Number(r[4]),monthlyDeduction:Number(r[5]),nextDeductionMonth:String(r[6]),status:String(r[8])})):[]}}
function updateLedgerRow_(type,p){const y=Number(p.year),m=Number(p.month),row=Number(p.rowIndex);validatePeriod_(y,m);const s=ss_().getSheetByName((type==='grocery'?'EXPENSES_':'OTHER_EXPENSES_')+y);if(!s||row<2||row>s.getLastRow())throw new Error('Expense not found.');const date=dateFromISO_(p.date),amount=Number(p.amount),old=s.getRange(row,1).getValue();if(!(amount>0)||!(old instanceof Date)||old.getMonth()+1!==m)throw new Error('Invalid expense update.');if(type==='grocery'){s.getRange(row,1,1,5).setValues([[date,p.category,p.item,amount,p.notes||'']])}else{s.getRange(row,1,1,8).setValues([[date,p.head,p.subhead,p.description,amount,s.getRange(row,6).getValue(),Utilities.formatDate(date,Session.getScriptTimeZone(),'yyyy-MM'),p.subsubhead||'']])}return {ok:true,message:'Expense updated.'}}
