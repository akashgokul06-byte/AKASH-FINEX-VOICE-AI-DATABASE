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
      case 'pdfReport': result = generatePdfReport_(p); break;
      case 'saveExpense': result = saveExpense_(p); break;
      case 'expenses': result = getExpenses_(Number(p.year), Number(p.month)); break;
      case 'deleteMilk': result = deleteMilk_(p); break;
      case 'updateMilk': result = updateMilk_(p); break;
      case 'updateExpense': result = updateLedgerRow_('grocery', p); break;
      case 'deleteExpense': result = deleteLedgerRow_('grocery', p); break;
      case 'otherSetup': result = getOtherSetup_(); break;
      case 'addOtherHead': result = addOtherHead_(p); break;
      case 'addOtherSubhead': result = addOtherSubhead_(p); break;
      case 'addOtherSubsubhead': result = addOtherSubsubhead_(p); break;
      case 'saveOtherExpense': result = saveOtherExpense_(p); break;
      case 'otherExpenses': result = getOtherExpenses_(Number(p.year), Number(p.month)); break;
      case 'paymentData': result = getPaymentData_(Number(p.year), Number(p.month)); break;
      case 'markPaid': result = markPaid_(p); break;
      case 'deleteOtherExpense': result = deleteLedgerRow_('other', p); break;
      case 'updateOtherExpense': result = updateLedgerRow_('other', p); break;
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
    sh.getRange('B2').setValue(rate).setNumberFormat('0.00');
    // Replace an existing history entry for the same effective date, not duplicate it.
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
    SpreadsheetApp.flush();
  } finally { lock.releaseLock(); }
  return {ok:true,rate:rate,message:'Milk rate updated.'};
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
  const paymentId='MILK-'+iso_(date);sh.getRange(row,c,1,4).setValues([[date,quantity,amount,paymentId]]);ensurePaymentMeta_('MILK',paymentId,date,amount,'Milk');
  return {ok:true,paymentId:paymentId,message:'Milk entry saved.',date:iso_(date),quantity:quantity,rate:rate,amount:amount,rowIndex:row};
}
function getMonthData_(year,month) {
  validatePeriod_(year,month);
  const sh=yearSheet_(year), c=1+(month-1)*4;
  const rows=sh.getRange(3,c,31,4).getValues();
  const entries=rows.map((r,i)=>({r:r,rowIndex:i+3})).filter(x=>x.r[0] instanceof Date)
    .map(x=>{const id=String(x.r[3]||('MILK-'+iso_(x.r[0])));if(!x.r[3])sh.getRange(x.rowIndex,c+3).setValue(id);const a=Number(x.r[2])||0,m=ensurePaymentMeta_('MILK',id,x.r[0],a,'Milk');return {date:iso_(x.r[0]),quantity:Number(x.r[1])||0,amount:a,rowIndex:x.rowIndex,paymentId:id,paymentStatus:m.status,paidDate:m.paidDate||''};})
    .sort((a,b)=>a.date.localeCompare(b.date));
  return {ok:true,year:year,month:month,entries:entries,totalLitres:entries.reduce((s,x)=>s+x.quantity,0),
    totalExpense:entries.reduce((s,x)=>s+x.amount,0),paidExpense:entries.filter(x=>x.paymentStatus==='PAID').reduce((s,x)=>s+x.amount,0),pendingExpense:entries.filter(x=>x.paymentStatus!=='PAID').reduce((s,x)=>s+x.amount,0),rate:currentRate_()};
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
  if(!sh){sh=ss.insertSheet(name);sh.getRange(1,1,1,7).setValues([['Date','Category','Item','Amount (₹)','Notes','Created At','Payment ID']]);
    sh.getRange(1,1,1,6).setFontWeight('bold').setBackground('#111713').setFontColor('#c5ff2e');sh.setFrozenRows(1);
    sh.setColumnWidths(1,6,125);sh.setColumnWidth(3,180);sh.setColumnWidth(5,220);sh.getRange('A:A').setNumberFormat('dd-MM-yyyy');sh.getRange('D:D').setNumberFormat('₹#,##0.00');}
  if(sh.getLastColumn()<7)sh.getRange(1,7).setValue('Payment ID');
  return sh;
}
function saveExpense_(p) {
  const date=dateFromISO_(p.date), category=String(p.category||'').trim(), item=String(p.item||'').trim();
  const amount=Number(p.amount), notes=String(p.notes||'').trim();
  if(!['Vegetables','Fruits','Groceries','Household','Other'].includes(category)) throw new Error('Choose a valid expense category.');
  if(!item||item.length>100) throw new Error('Enter an item name (maximum 100 characters).');
  if(!(amount>0)||amount>10000000) throw new Error('Enter a valid expense amount.');
  const sh=expenseYearSheet_(date.getFullYear()),id='GROCERY-'+Utilities.getUuid(),value=Math.round(amount*100)/100;sh.appendRow([date,category,item,value,notes,new Date(),id]);ensurePaymentMeta_('GROCERY',id,date,value,category+' · '+item);
  return {ok:true,message:'Expense saved.',date:iso_(date),category:category,item:item,amount:Math.round(amount*100)/100};
}
function getExpenses_(year,month) {
  validatePeriod_(year,month);const sh=ss_().getSheetByName('EXPENSES_'+year);
  if(!sh||sh.getLastRow()<2)return {ok:true,year:year,month:month,entries:[],totalExpense:0,entryCount:0};
  const rows=sh.getRange(2,1,sh.getLastRow()-1,Math.max(7,sh.getLastColumn())).getValues();
  const entries=rows.map((r,i)=>({r:r,rowIndex:i+2})).filter(x=>x.r[0] instanceof Date&&x.r[0].getFullYear()===year&&x.r[0].getMonth()+1===month)
    .map(x=>{const id=String(x.r[6]||('GROCERY-'+year+'-'+x.rowIndex));if(!x.r[6])sh.getRange(x.rowIndex,7).setValue(id);const a=Number(x.r[3])||0,m=ensurePaymentMeta_('GROCERY',id,x.r[0],a,String(x.r[1])+' · '+String(x.r[2]));return {date:iso_(x.r[0]),category:String(x.r[1]),item:String(x.r[2]),amount:a,notes:String(x.r[4]||''),rowIndex:x.rowIndex,paymentId:id,paymentStatus:m.status,paidDate:m.paidDate||''};})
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
  if(lastCol<8){sh.getRange(1,8).setValue('Sub-subcategory');sh.getRange(1,8).setFontWeight('bold').setBackground('#111713').setFontColor('#c5ff2e');}if(sh.getLastColumn()<9)sh.getRange(1,9).setValue('Payment ID');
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
  const id='OTHER-'+Utilities.getUuid();sh.appendRow([date,h.name,sub,caption,value,new Date(),Utilities.formatDate(date,Session.getScriptTimeZone(),'yyyy-MM'),subsub,id]);ensurePaymentMeta_('OTHER',id,date,value,[h.name,sub,subsub,caption].filter(Boolean).join(' · '));
  return {ok:true,message:'Other expense saved.',date:iso_(date),head:h.name,subhead:sub,subsubhead:subsub,description:caption,amount:value};
}
function getOtherExpenses_(year,month) {
  validatePeriod_(year,month);const sh=ss_().getSheetByName('OTHER_EXPENSES_'+year);
  if(!sh||sh.getLastRow()<2)return {ok:true,year:year,month:month,entries:[],totalExpense:0,entryCount:0};
  const lastCol=Math.max(9,sh.getLastColumn()),rows=sh.getRange(2,1,sh.getLastRow()-1,lastCol).getValues();
  const entries=rows.map((r,i)=>({r:r,rowIndex:i+2})).filter(x=>x.r[0] instanceof Date&&x.r[0].getFullYear()===year&&x.r[0].getMonth()+1===month)
    .map(x=>{const id=String(x.r[8]||('OTHER-'+year+'-'+x.rowIndex));if(!x.r[8])sh.getRange(x.rowIndex,9).setValue(id);const a=Number(x.r[4])||0,m=ensurePaymentMeta_('OTHER',id,x.r[0],a,[x.r[1],x.r[2],x.r[7],x.r[3]].filter(Boolean).join(' · '));return {date:iso_(x.r[0]),head:String(x.r[1]),subhead:String(x.r[2]||''),description:String(x.r[3]||''),amount:a,rowIndex:x.rowIndex,subsubhead:String(x.r[7]||''),paymentId:id,paymentStatus:m.status,paidDate:m.paidDate||''};})
    .sort((a,b)=>b.date.localeCompare(a.date));
  return {ok:true,year:year,month:month,entries:entries,totalExpense:entries.reduce((s,x)=>s+x.amount,0),entryCount:entries.length};
}

/** Delete only the selected transaction row. Category/setup records are never deleted. */
function deleteMilk_(p) {
  const year=Number(p.year),month=Number(p.month),row=Number(p.rowIndex);validatePeriod_(year,month);
  const sh=ss_().getSheetByName(String(year));const c=1+(month-1)*4;
  if(!sh||!(row>=3&&row<=33))throw new Error('Milk record not found.');
  const date=sh.getRange(row,c).getValue();if(!(date instanceof Date)||date.getFullYear()!==year||date.getMonth()+1!==month)throw new Error('Milk record not found at that date.');
  const id=String(sh.getRange(row,c+3).getValue()||('MILK-'+iso_(date)));sh.getRange(row,c,1,4).clearContent();removePaymentMeta_(id);return {ok:true,message:'Milk record deleted.'};
}
function deleteLedgerRow_(type,p) {
  const year=Number(p.year),month=Number(p.month),row=Number(p.rowIndex);validatePeriod_(year,month);
  const name=type==='grocery'?'EXPENSES_'+year:'OTHER_EXPENSES_'+year,sh=ss_().getSheetByName(name);
  if(!sh||!(row>=2&&row<=sh.getLastRow()))throw new Error('Expense record not found.');
  const d=sh.getRange(row,1).getValue();if(!(d instanceof Date)||d.getFullYear()!==year||d.getMonth()+1!==month)throw new Error('Expense record does not match the selected month.');
  const id=String(sh.getRange(row,type==='grocery'?7:9).getValue()||'');sh.deleteRow(row);removePaymentMeta_(id);return {ok:true,message:'Expense record deleted.'};
}


/** Update an existing milk transaction without creating a duplicate daily entry. */
function updateMilk_(p) {
  const oldYear=Number(p.year),oldMonth=Number(p.month),row=Number(p.rowIndex);
  validatePeriod_(oldYear,oldMonth);
  if(!(row>=3&&row<=33)) throw new Error('Milk record not found.');
  const date=dateFromISO_(p.date), quantity=Number(p.quantity);
  if(!(quantity>0)||quantity>100) throw new Error('Enter a valid milk quantity.');
  const oldSh=ss_().getSheetByName(String(oldYear));
  if(!oldSh) throw new Error('Original milk sheet was not found.');
  const oldCol=1+(oldMonth-1)*4, oldDate=oldSh.getRange(row,oldCol).getValue();
  if(!(oldDate instanceof Date)||oldDate.getFullYear()!==oldYear||oldDate.getMonth()+1!==oldMonth) throw new Error('Original milk record no longer exists. Refresh and try again.');
  const newYear=date.getFullYear(),newMonth=date.getMonth()+1,newCol=1+(newMonth-1)*4;
  const newSh=yearSheet_(newYear);
  const vals=newSh.getRange(3,newCol,31,3).getValues();
  let target=0;
  for(let i=0;i<vals.length;i++) if(vals[i][0] instanceof Date && iso_(vals[i][0])===iso_(date)) { target=i+3; break; }
  const sameCell=oldYear===newYear&&oldMonth===newMonth&&row===target;
  if(target&&!sameCell) throw new Error('A milk entry already exists for the selected date. Choose another date.');
  if(!target){ for(let i=0;i<vals.length;i++) if(!vals[i][0]){target=i+3;break;} }
  if(!target) throw new Error('No free daily row remains in the selected month.');
  const rate=getRateForDate_(date), amount=Math.round(quantity*rate*100)/100;
  const paymentId=String(oldSh.getRange(row,oldCol+3).getValue()||('MILK-'+iso_(oldDate)));
  newSh.getRange(target,newCol,1,4).setValues([[date,quantity,amount,paymentId]]);
  if(!(oldYear===newYear&&oldMonth===newMonth&&row===target)) oldSh.getRange(row,oldCol,1,4).clearContent();
  SpreadsheetApp.flush();
  return {ok:true,message:'Milk entry updated.',date:iso_(date),quantity:quantity,rate:rate,amount:amount,rowIndex:target};
}

/** Update grocery or other-expense ledger row, preserving the existing transaction. */
function updateLedgerRow_(type,p) {
  const year=Number(p.year),month=Number(p.month),row=Number(p.rowIndex);
  validatePeriod_(year,month);
  const date=dateFromISO_(p.date),newYear=date.getFullYear();
  const name=type==='grocery'?'EXPENSES_'+year:'OTHER_EXPENSES_'+year;
  const sh=ss_().getSheetByName(name);
  if(!sh||!(row>=2&&row<=sh.getLastRow())) throw new Error('Expense record not found.');
  const oldDate=sh.getRange(row,1).getValue();
  if(!(oldDate instanceof Date)||oldDate.getFullYear()!==year||oldDate.getMonth()+1!==month) throw new Error('Original expense record no longer exists. Refresh and try again.');
  let values;
  if(type==='grocery') {
    const category=String(p.category||'').trim(),item=String(p.item||'').trim(),amount=Number(p.amount),notes=String(p.notes||'').trim();
    if(!['Vegetables','Fruits','Groceries','Household','Other'].includes(category)) throw new Error('Choose a valid grocery category.');
    if(!item||item.length>100) throw new Error('Enter an item name (maximum 100 characters).');
    if(!(amount>0)||amount>10000000) throw new Error('Enter a valid expense amount.');
    values=[date,category,item,Math.round(amount*100)/100,notes,sh.getRange(row,6).getValue()||new Date(),sh.getRange(row,7).getValue()||('GROCERY-'+Utilities.getUuid())];
  } else {
    const head=String(p.head||'').trim(),sub=String(p.subhead||'').trim(),subsub=String(p.subsubhead||'').trim();
    const description=String(p.description||'').trim(),amount=Number(p.amount);
    if(!head) throw new Error('Choose a main category.');
    if(!(amount>0)||amount>100000000) throw new Error('Enter a valid amount.');
    const setup=getOtherSetup_(),h=setup.heads.find(x=>x.name.toLowerCase()===head.toLowerCase());
    if(!h) throw new Error('Main category not found in expense setup.');
    if(sub&&!h.subheads.some(x=>x.name.toLowerCase()===sub.toLowerCase())) throw new Error('Subcategory does not belong to this main category.');
    if(subsub){const z=h.subheads.find(x=>x.name.toLowerCase()===sub.toLowerCase());if(!z||!z.subsubheads.some(x=>x.toLowerCase()===subsub.toLowerCase())) throw new Error('Sub-subcategory does not belong to this subcategory.');}
    values=[date,h.name,sub,description,Math.round(amount*100)/100,sh.getRange(row,6).getValue()||new Date(),Utilities.formatDate(date,Session.getScriptTimeZone(),'yyyy-MM'),subsub,sh.getRange(row,9).getValue()||('OTHER-'+Utilities.getUuid())];
  }
  if(newYear===year) {
    if(type==='grocery') sh.getRange(row,1,1,7).setValues([values]);
    else { otherExpenseSheet_(year).getRange(row,1,1,9).setValues([values]); }
  } else {
    // Move across annual tabs only after validating the destination data.
    if(type==='grocery') { const dest=expenseYearSheet_(newYear);dest.appendRow(values); }
    else { const dest=otherExpenseSheet_(newYear);dest.appendRow(values); }
    sh.deleteRow(row);
  }
  SpreadsheetApp.flush();
  return {ok:true,message:'Expense updated.'};
}


function paymentSheet_(){const ss=ss_();let sh=ss.getSheetByName('PAYMENT_LEDGER');if(!sh){sh=ss.insertSheet('PAYMENT_LEDGER');sh.getRange(1,1,1,7).setValues([['Payment ID','Type','Original Date','Description','Amount (₹)','Status','Paid Date']]);sh.setFrozenRows(1);sh.getRange(1,1,1,7).setFontWeight('bold').setBackground('#111713').setFontColor('#c5ff2e');}return sh;}
function ensurePaymentMeta_(type,id,date,amount,description){const sh=paymentSheet_(),last=sh.getLastRow();let row=0;if(last>1){const ids=sh.getRange(2,1,last-1,1).getDisplayValues();for(let i=0;i<ids.length;i++)if(ids[i][0]===id){row=i+2;break;}}if(!row){sh.appendRow([id,type,date,description,Number(amount)||0,'PENDING','']);return {status:'PENDING',paidDate:''};}const old=sh.getRange(row,1,1,7).getValues()[0];sh.getRange(row,2,1,4).setValues([[type,date,description,Number(amount)||0]]);return {status:String(old[5]||'PENDING').toUpperCase(),paidDate:old[6] instanceof Date?iso_(old[6]):(old[6]||'')};}
function removePaymentMeta_(id){if(!id)return;const sh=paymentSheet_(),last=sh.getLastRow();if(last<2)return;const ids=sh.getRange(2,1,last-1,1).getDisplayValues();for(let i=ids.length-1;i>=0;i--)if(ids[i][0]===String(id)){sh.deleteRow(i+2);break;}}
function markPaid_(p){const id=String(p.paymentId||'').trim();if(!id)throw new Error('Payment record ID is missing.');const paidDate=p.paidDate?dateFromISO_(p.paidDate):new Date(),sh=paymentSheet_(),last=sh.getLastRow();if(last<2)throw new Error('Payment record not found.');const ids=sh.getRange(2,1,last-1,1).getDisplayValues();let row=0;for(let i=0;i<ids.length;i++)if(ids[i][0]===id){row=i+2;break;}if(!row)throw new Error('Payment record not found. Refresh the list.');if(String(sh.getRange(row,6).getValue()).toUpperCase()==='PAID')return {ok:true,alreadyPaid:true,message:'Already marked as paid.'};sh.getRange(row,6,1,2).setValues([['PAID',paidDate]]);SpreadsheetApp.flush();return {ok:true,message:'Marked as paid.',paymentId:id,paidDate:iso_(paidDate)};}
function getPaymentData_(year,month){validatePeriod_(year,month);const ss=ss_(),years=ss.getSheets().map(s=>s.getName()).map(n=>n.match(/^(?:(?:EXPENSES|OTHER_EXPENSES)_)?(20\\d{2})$/)).filter(Boolean).map(m=>Number(m[1])).filter((v,i,a)=>a.indexOf(v)===i);years.forEach(y=>{const milk=ss.getSheetByName(String(y));if(milk){for(let m=1;m<=12;m++){const c=1+(m-1)*4,rs=milk.getRange(3,c,31,4).getValues();rs.forEach((r,i)=>{if(r[0] instanceof Date){const id=String(r[3]||('MILK-'+iso_(r[0])));if(!r[3])milk.getRange(i+3,c+3).setValue(id);ensurePaymentMeta_('MILK',id,r[0],r[2],'Milk');}});}}const g=ss.getSheetByName('EXPENSES_'+y);if(g&&g.getLastRow()>1){const rs=g.getRange(2,1,g.getLastRow()-1,Math.max(7,g.getLastColumn())).getValues();rs.forEach((r,i)=>{if(r[0] instanceof Date){const id=String(r[6]||('GROCERY-'+y+'-'+(i+2)));if(!r[6])g.getRange(i+2,7).setValue(id);ensurePaymentMeta_('GROCERY',id,r[0],r[3],[r[1],r[2]].join(' · '));}});}const o=ss.getSheetByName('OTHER_EXPENSES_'+y);if(o&&o.getLastRow()>1){const rs=o.getRange(2,1,o.getLastRow()-1,Math.max(9,o.getLastColumn())).getValues();rs.forEach((r,i)=>{if(r[0] instanceof Date){const id=String(r[8]||('OTHER-'+y+'-'+(i+2)));if(!r[8])o.getRange(i+2,9).setValue(id);ensurePaymentMeta_('OTHER',id,r[0],r[4],[r[1],r[2],r[7],r[3]].filter(Boolean).join(' · '));}});}});const sh=paymentSheet_(),last=sh.getLastRow(),pending=[],paid=[];if(last>1)sh.getRange(2,1,last-1,7).getValues().forEach(r=>{if(!(r[2] instanceof Date))return;const x={paymentId:String(r[0]),type:String(r[1]),date:iso_(r[2]),description:String(r[3]||''),amount:Number(r[4])||0,status:String(r[5]||'PENDING').toUpperCase(),paidDate:r[6] instanceof Date?iso_(r[6]):''};if(x.status==='PAID'){if(x.paidDate&&x.paidDate.slice(0,7)===year+'-'+String(month).padStart(2,'0'))paid.push(x);}else pending.push(x);});pending.sort((a,b)=>a.date.localeCompare(b.date));paid.sort((a,b)=>a.paidDate.localeCompare(b.paidDate));return {ok:true,pending,paid,pendingTotal:pending.reduce((s,x)=>s+x.amount,0),paidTotal:paid.reduce((s,x)=>s+x.amount,0),year,month};}

/** Run once manually and authorize. Creates/repairs the current YYYY milk sheet daily. */
function installYearlySheetTrigger_() {
  const exists=ScriptApp.getProjectTriggers().some(t=>t.getHandlerFunction()==='ensureCurrentYearSheet_');
  if(!exists) ScriptApp.newTrigger('ensureCurrentYearSheet_').timeBased().everyDays(1).atHour(1).create();
}
function ensureCurrentYearSheet_() {
  yearSheet_(new Date().getFullYear());
}