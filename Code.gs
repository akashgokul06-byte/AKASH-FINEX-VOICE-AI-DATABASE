function markPaid_(p){const id=String(p.paymentId||'').trim();if(!id)throw new Error('Payment record ID is missing.');const paidDate=p.paidDate?dateFromISO_(p.paidDate):new Date(),sh=paymentSheet_(),last=sh.getLastRow();if(last<2)throw new Error('Payment record not found.');const ids=sh.getRange(2,1,last-1,1).getDisplayValues();let row=0;for(let i=0;i<ids.length;i++)if(ids[i][0]===id){row=i+2;break;}if(!row)throw new Error('Payment record not found. Refresh the list.');if(String(sh.getRange(row,6).getValue()).toUpperCase()==='PAID')return {ok:true,alreadyPaid:true,message:'Already marked as paid.'};sh.getRange(row,6,1,2).setValues([['PAID',paidDate]]);SpreadsheetApp.flush();return {ok:true,message:'Marked as paid.',paymentId:id,paidDate:iso_(paidDate)};}
function getPaymentData_(year,month){
  validatePeriod_(year,month);
  const ss=ss_(),years=ss.getSheets().map(s=>s.getName()).map(n=>n.match(/^(?:(?:EXPENSES|OTHER_EXPENSES)_)?(20\\d{2})$/)).filter(Boolean).map(m=>Number(m[1])).filter((v,i,a)=>a.indexOf(v)===i);
  years.forEach(y=>{
    const milk=ss.getSheetByName(String(y));
    if(milk){for(let m=1;m<=12;m++){const c=1+(m-1)*4,rs=milk.getRange(3,c,31,4).getValues();rs.forEach((r,i)=>{if(r[0] instanceof Date){const id=String(r[3]||('MILK-'+iso_(r[0])));if(!r[3])milk.getRange(i+3,c+3).setValue(id);ensurePaymentMeta_('MILK',id,r[0],r[2],'Milk');}});}}
    const g=ss.getSheetByName('EXPENSES_'+y);if(g&&g.getLastRow()>1){const rs=g.getRange(2,1,g.getLastRow()-1,Math.max(7,g.getLastColumn())).getValues();rs.forEach((r,i)=>{if(r[0] instanceof Date){const id=String(r[6]||('GROCERY-'+y+'-'+(i+2)));if(!r[6])g.getRange(i+2,7).setValue(id);ensurePaymentMeta_('GROCERY',id,r[0],r[3],[r[1],r[2]].join(' · '));}});}
    const o=ss.getSheetByName('OTHER_EXPENSES_'+y);if(o&&o.getLastRow()>1){const rs=o.getRange(2,1,o.getLastRow()-1,Math.max(9,o.getLastColumn())).getValues();rs.forEach((r,i)=>{if(r[0] instanceof Date){const id=String(r[8]||('OTHER-'+y+'-'+(i+2)));if(!r[8])o.getRange(i+2,9).setValue(id);ensurePaymentMeta_('OTHER',id,r[0],r[4],[r[1],r[2],r[7],r[3]].filter(Boolean).join(' · '));}});}
  });
  const sh=paymentSheet_(),last=sh.getLastRow(),records=[];
  if(last>1)sh.getRange(2,1,last-1,7).getValues().forEach(r=>{if(!(r[2] instanceof Date))return;records.push({paymentId:String(r[0]),type:String(r[1]),date:iso_(r[2]),description:String(r[3]||''),amount:Number(r[4])||0,status:String(r[5]||'PENDING').toUpperCase(),paidDate:r[6] instanceof Date?iso_(r[6]):''});});
  const pending=[],paid=[],milkGroups={};
  records.forEach(x=>{
    if(x.type==='MILK'){
      const key=x.date.slice(0,7);if(!milkGroups[key])milkGroups[key]={paymentIds:[],date:key+'-01',description:'Milk bill · '+key,amount:0,pendingAmount:0,paidAmount:0,paidDates:[],pendingCount:0,paidCount:0};
      const g=milkGroups[key];g.paymentIds.push(x.paymentId);g.amount+=x.amount;
      if(x.status==='PAID'){g.paidAmount+=x.amount;g.paidCount++;if(x.paidDate)g.paidDates.push(x.paidDate);}
      else{g.pendingAmount+=x.amount;g.pendingCount++;}
    } else if(x.status==='PAID'){if(x.paidDate&&x.paidDate.slice(0,7)===year+'-'+String(month).padStart(2,'0'))paid.push(x);}
    else pending.push(x);
  });
  Object.keys(milkGroups).forEach(key=>{
    const g=milkGroups[key],monthLabel=key;
    if(g.pendingAmount>0)pending.push({paymentId:'MILK-GROUP-'+key,paymentIds:g.paymentIds.filter(id=>{const x=records.find(r=>r.paymentId===id);return x&&x.status!=='PAID';}),type:'MILK',date:g.date,description:'Milk · '+monthLabel+' ('+g.pendingCount+' daily entries)',amount:Math.round(g.pendingAmount*100)/100});
    if(g.paidAmount>0&&g.pendingAmount===0&&g.paidDates.length&&g.paidDates.every(d=>d.slice(0,7)===year+'-'+String(month).padStart(2,'0')))paid.push({paymentId:'MILK-GROUP-'+key,type:'MILK',date:g.date,paidDate:g.paidDates.sort()[g.paidDates.length-1],description:'Milk · '+monthLabel+' ('+g.paidCount+' daily entries)',amount:Math.round(g.paidAmount*100)/100});
    else if(g.paidAmount>0&&g.paidDates.some(d=>d.slice(0,7)===year+'-'+String(month).padStart(2,'0')))paid.push({paymentId:'MILK-GROUP-PAID-'+key,type:'MILK',date:g.date,paidDate:g.paidDates.filter(d=>d.slice(0,7)===year+'-'+String(month).padStart(2,'0')).sort().pop(),description:'Milk · '+monthLabel+' (paid portion)',amount:Math.round(g.paidAmount*100)/100});
  });
  pending.sort((a,b)=>a.date.localeCompare(b.date));paid.sort((a,b)=>a.paidDate.localeCompare(b.paidDate));
  return {ok:true,pending,paid,pendingTotal:pending.reduce((s,x)=>s+x.amount,0),paidTotal:paid.reduce((s,x)=>s+x.amount,0),year,month};
}

/** Run once manually and authorize. Creates/repairs the current YYYY milk sheet daily. */
function installYearlySheetTrigger_() {
  const exists=ScriptApp.getProjectTriggers().some(t=>t.getHandlerFunction()==='ensureCurrentYearSheet_');
  if(!exists) ScriptApp.newTrigger('ensureCurrentYearSheet_').timeBased().everyDays(1).atHour(1).create();
}
function ensureCurrentYearSheet_() {
  yearSheet_(new Date().getFullYear());
}
function getPaymentData_(year,month){
  validatePeriod_(year,month);
  const ss=ss_(),years=ss.getSheets().map(s=>s.getName()).map(n=>n.match(/^(?:(?:EXPENSES|OTHER_EXPENSES)_)?(20\\d{2})$/)).filter(Boolean).map(m=>Number(m[1])).filter((v,i,a)=>a.indexOf(v)===i);
  years.forEach(y=>{
    const milk=ss.getSheetByName(String(y));
    if(milk){for(let m=1;m<=12;m++){const c=1+(m-1)*4,rs=milk.getRange(3,c,31,4).getValues();rs.forEach((r,i)=>{if(r[0] instanceof Date){const id=String(r[3]||('MILK-'+iso_(r[0])));if(!r[3])milk.getRange(i+3,c+3).setValue(id);ensurePaymentMeta_('MILK',id,r[0],r[2],'Milk');}});}}
    const g=ss.getSheetByName('EXPENSES_'+y);if(g&&g.getLastRow()>1){const rs=g.getRange(2,1,g.getLastRow()-1,Math.max(7,g.getLastColumn())).getValues();rs.forEach((r,i)=>{if(r[0] instanceof Date){const id=String(r[6]||('GROCERY-'+y+'-'+(i+2)));if(!r[6])g.getRange(i+2,7).setValue(id);ensurePaymentMeta_('GROCERY',id,r[0],r[3],[r[1],r[2]].join(' · '));}});}
    const o=ss.getSheetByName('OTHER_EXPENSES_'+y);if(o&&o.getLastRow()>1){const rs=o.getRange(2,1,o.getLastRow()-1,Math.max(9,o.getLastColumn())).getValues();rs.forEach((r,i)=>{if(r[0] instanceof Date){const id=String(r[8]||('OTHER-'+y+'-'+(i+2)));if(!r[8])o.getRange(i+2,9).setValue(id);ensurePaymentMeta_('OTHER',id,r[0],r[4],[r[1],r[2],r[7],r[3]].filter(Boolean).join(' · '));}});}
  });
  const sh=paymentSheet_(),last=sh.getLastRow(),records=[];
  if(last>1)sh.getRange(2,1,last-1,7).getValues().forEach(r=>{if(!(r[2] instanceof Date))return;records.push({paymentId:String(r[0]),type:String(r[1]),date:iso_(r[2]),description:String(r[3]||''),amount:Number(r[4])||0,status:String(r[5]||'PENDING').toUpperCase(),paidDate:r[6] instanceof Date?iso_(r[6]):''});});
  const pending=[],paid=[],milkGroups={};
  records.forEach(x=>{
    if(x.type==='MILK'){
      const key=x.date.slice(0,7);if(!milkGroups[key])milkGroups[key]={paymentIds:[],date:key+'-01',description:'Milk bill · '+key,amount:0,pendingAmount:0,paidAmount:0,paidDates:[],pendingCount:0,paidCount:0};
      const g=milkGroups[key];g.paymentIds.push(x.paymentId);g.amount+=x.amount;
      if(x.status==='PAID'){g.paidAmount+=x.amount;g.paidCount++;if(x.paidDate)g.paidDates.push(x.paidDate);}
      else{g.pendingAmount+=x.amount;g.pendingCount++;}
    } else if(x.status==='PAID'){if(x.paidDate&&x.paidDate.slice(0,7)===year+'-'+String(month).padStart(2,'0'))paid.push(x);}
    else pending.push(x);
  });
  Object.keys(milkGroups).forEach(key=>{
    const g=milkGroups[key],monthLabel=key;
    if(g.pendingAmount>0)pending.push({paymentId:'MILK-GROUP-'+key,paymentIds:g.paymentIds.filter(id=>{const x=records.find(r=>r.paymentId===id);return x&&x.status!=='PAID';}),type:'MILK',date:g.date,description:'Milk · '+monthLabel+' ('+g.pendingCount+' daily entries)',amount:Math.round(g.pendingAmount*100)/100});
    if(g.paidAmount>0&&g.pendingAmount===0&&g.paidDates.length&&g.paidDates.every(d=>d.slice(0,7)===year+'-'+String(month).padStart(2,'0')))paid.push({paymentId:'MILK-GROUP-'+key,type:'MILK',date:g.date,paidDate:g.paidDates.sort()[g.paidDates.length-1],description:'Milk · '+monthLabel+' ('+g.paidCount+' daily entries)',amount:Math.round(g.paidAmount*100)/100});
    else if(g.paidAmount>0&&g.paidDates.some(d=>d.slice(0,7)===year+'-'+String(month).padStart(2,'0')))paid.push({paymentId:'MILK-GROUP-PAID-'+key,type:'MILK',date:g.date,paidDate:g.paidDates.filter(d=>d.slice(0,7)===year+'-'+String(month).padStart(2,'0')).sort().pop(),description:'Milk · '+monthLabel+' (paid portion)',amount:Math.round(g.paidAmount*100)/100});
  });
  pending.sort((a,b)=>a.date.localeCompare(b.date));paid.sort((a,b)=>a.paidDate.localeCompare(b.paidDate));
  return {ok:true,pending,paid,pendingTotal:pending.reduce((s,x)=>s+x.amount,0),paidTotal:paid.reduce((s,x)=>s+x.amount,0),year,month};
}

/** Run once manually and authorize. Creates/repairs the current YYYY milk sheet daily. */
function installYearlySheetTrigger_() {
  const exists=ScriptApp.getProjectTriggers().some(t=>t.getHandlerFunction()==='ensureCurrentYearSheet_');
  if(!exists) ScriptApp.newTrigger('ensureCurrentYearSheet_').timeBased().everyDays(1).atHour(1).create();
}
function ensureCurrentYearSheet_() {
  yearSheet_(new Date().getFullYear());
}function markPaid_(p){
  const ids=Array.isArray(p.paymentIds)?p.paymentIds.map(String):[String(p.paymentId||'').trim()];
  const clean=ids.filter(Boolean);if(!clean.length)throw new Error('Payment record ID is missing.');
  const paidDate=p.paidDate?dateFromISO_(p.paidDate):new Date(),sh=paymentSheet_(),last=sh.getLastRow();
  if(last<2)throw new Error('Payment record not found.');
  const all=sh.getRange(2,1,last-1,7).getValues(),map={};all.forEach((r,i)=>map[String(r[0])]=i+2);
  let changed=0;clean.forEach(id=>{const row=map[id];if(!row)return;if(String(sh.getRange(row,6).getValue()).toUpperCase()==='PAID')return;sh.getRange(row,6,1,2).setValues([['PAID',paidDate]]);changed++;});
  if(!changed&&clean.some(id=>map[id]))return {ok:true,alreadyPaid:true,message:'Already marked as paid.'};
  if(!changed)throw new Error('Payment record not found. Refresh the list.');
  SpreadsheetApp.flush();return {ok:true,message:'Marked as paid.',paymentIds:clean,paidDate:iso_(paidDate)};
}