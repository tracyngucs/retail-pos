/**
 * Retail POS v2.115 — Google Sheets state backend (includes pick-up dates).
 * Add this file to the EXISTING Apps Script project. In authenticated doPost,
 * AFTER lock.waitLock(10000), dispatch:
 *   if (['posLoad','posInitialize','posCommit','undoVoidOrder'].includes(req.action)) {
 *     return json_(posBackend_(req));
 *   }
 * All functions end in _ so they are private to Google Apps Script.
 * The existing SHEET_ID, SHEET_NAME and customer/receipt functions stay unchanged.
 */
const POS_SCHEMA_ = 1;
const POS_SLOT_NAMES_ = ['POS State A','POS State B'];
const POS_VIEWS_ = ['POS Products','POS Sales','POS Sales Items','POS Pre-Orders','POS Payments','POS Packing','POS Discounts','POS Settings','POS Audit Log'];
const POS_STATE_MARKER_ = 'RETAIL_POS_STATE_V1';
function posSheet_(ss,name){return ss.getSheetByName(name)||ss.insertSheet(name)}
function posHash_(s){return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,s,Utilities.Charset.UTF_8))}
function posString_(v){return v==null?'':String(v)}
function posRef_(o){return posString_(o.transactionRef||o.date)}
function posSafeCell_(v){if(v==null)return '';if(typeof v==='number'||typeof v==='boolean')return v;let s=typeof v==='string'?v:JSON.stringify(v);if(s.length>39000)s=s.slice(0,38000)+' [full value in POS State]';return /^[=+\-@\t\r\n]/.test(s)?"'"+s:s}
function posValidate_(db){
  if(!db||typeof db!=='object'||Array.isArray(db)||!Array.isArray(db.products)||!Array.isArray(db.sales)||('preorders' in db&&!Array.isArray(db.preorders)))throw Error('Invalid POS database');
  if(JSON.stringify(db).length>8000000)throw Error('POS database exceeds the 8 MB state limit; reduce embedded image sizes.');
  const check=(rows,key,valid)=>{const seen=new Set();for(const r of rows){if(!r||typeof r[key]!=='string'||!r[key]||seen.has(r[key])||!valid(r))throw Error('Invalid or duplicate POS '+key);seen.add(r[key])}};
  const integer=n=>Number.isSafeInteger(n),items=a=>Array.isArray(a)&&a.every(i=>i&&typeof i.barcode==='string'&&integer(i.qty)&&i.qty>0&&integer(i.price)&&i.price>=0);
  check(db.products,'barcode',p=>typeof p.name==='string'&&integer(p.price)&&p.price>=0&&integer(p.stock));
  check(db.sales,'id',s=>items(s.items)&&integer(s.total)&&s.total>=0&&integer(s.paid??s.total)&&(s.paid??s.total)>=0&&(s.paid??s.total)<=s.total);
  check(db.preorders||[],'id',o=>items(o.items)&&integer(o.total)&&o.total>=0&&integer(o.paid)&&o.paid>=0&&o.paid<=o.total);
  return db;
}
function posReadSlot_(ss,name){
  const sh=ss.getSheetByName(name);if(!sh||sh.getLastRow()===0)return null;
  const h=sh.getRange(1,1,1,9).getValues()[0];
  if(h[0]!==POS_STATE_MARKER_||!Number.isSafeInteger(h[1])||h[1]<1||!Number.isSafeInteger(h[4])||h[4]<1||h[4]>1000)throw Error('Invalid state slot '+name+'; do not edit POS State sheets manually.');
  const cells=sh.getRange(2,1,h[4],1).getValues().flat();
  if(cells.some(x=>typeof x!=='string'||!x.startsWith('b:')))throw Error('Incomplete state slot '+name);
  const packed=cells.map(x=>x.slice(2)).join('');
  if(posHash_(packed)!==h[5])throw Error('State checksum mismatch in '+name);
  const db=JSON.parse(Utilities.ungzip(Utilities.newBlob(Utilities.base64DecodeWebSafe(packed),'application/gzip')).getDataAsString('UTF-8'));
  return {name,revision:h[1],mutationId:String(h[2]),date:String(h[3]),device:String(h[6]),operation:String(h[7]),changes:String(h[8]),db:posValidate_(db)};
}
function posRead_(ss){const states=POS_SLOT_NAMES_.map(n=>posReadSlot_(ss,n)).filter(Boolean).sort((a,b)=>b.revision-a.revision);if(states.length===2&&states[0].revision===states[1].revision)throw Error('Conflicting POS state slots');return states[0]||null}
function posWriteState_(ss,previous,db,mutationId,device,operation,changes){
  posValidate_(db);const revision=previous?previous.revision+1:1,name=previous&&previous.name===POS_SLOT_NAMES_[0]?POS_SLOT_NAMES_[1]:POS_SLOT_NAMES_[0],date=new Date().toISOString();
  const packed=Utilities.base64EncodeWebSafe(Utilities.gzip(Utilities.newBlob(JSON.stringify(db),'application/json')).getBytes());
  const chunks=packed.match(/.{1,30000}/g)||[''],sh=posSheet_(ss,name),rows=[[POS_STATE_MARKER_,revision,mutationId,date,chunks.length,posHash_(packed),posSafeCell_(device),posSafeCell_(operation),posSafeCell_(changes)],...chunks.map(s=>['b:'+s,'','','','','','','',''])];
  if(sh.getMaxRows()<rows.length)sh.insertRowsAfter(sh.getMaxRows(),rows.length-sh.getMaxRows());
  sh.getRange(1,1,rows.length,9).setValues(rows);SpreadsheetApp.flush();
  const verified=posReadSlot_(ss,name);if(!verified||verified.revision!==revision||verified.mutationId!==mutationId)throw Error('State write verification failed');
  return verified;
}
function posWriteView_(ss,name,header,rows){
  const sh=posSheet_(ss,name),old=sh.getLastRow(),values=[header,...rows].map(row=>row.map(posSafeCell_));
  if(sh.getMaxRows()<values.length)sh.insertRowsAfter(sh.getMaxRows(),values.length-sh.getMaxRows());
  if(sh.getMaxColumns()<header.length)sh.insertColumnsAfter(sh.getMaxColumns(),header.length-sh.getMaxColumns());
  sh.getRange(1,1,values.length,header.length).setValues(values);
  if(old>values.length)sh.getRange(values.length+1,1,old-values.length,Math.max(header.length,sh.getLastColumn())).clearContent();
  if(sh.getFrozenRows()!==1)sh.setFrozenRows(1);
}
function posAudit_(ss,s){
  const sh=posSheet_(ss,'POS Audit Log');
  if(sh.getLastRow()===0){sh.appendRow(['Revision','Mutation ID','Saved at','Device','Operation','Change summary']);sh.setFrozenRows(1)}
  const last=sh.getLastRow();
  if(last>1&&sh.getRange(2,2,last-1,1).createTextFinder(s.mutationId).matchEntireCell(true).findNext())return;
  sh.appendRow([s.revision,s.mutationId,s.date,posSafeCell_(s.device),posSafeCell_(s.operation),posSafeCell_(s.changes)]);
}
function posViews_(ss,s,previous){
  const props=PropertiesService.getScriptProperties(),viewKey='RETAIL_POS_VIEW_REVISION',projected=props.getProperty(viewKey);
  if(projected===String(s.revision))return;
  posAudit_(ss,s);
  // Only use incremental projections when every previous view was confirmed. If a save
  // was interrupted, a later request rebuilds all views before another write is allowed.
  const old=previous&&projected===String(previous.revision)?previous.db:null;
  const changed=k=>!old||JSON.stringify(old[k])!==JSON.stringify(s.db[k]);
  const productsChanged=changed('products'),salesChanged=changed('sales'),ordersChanged=changed('preorders');
  const d=s.db,po=d.preorders||[],rm=n=>Number(n||0)/100,packing=o=>o.voidedAt||o.status==='Voided'?'Voided':o.packedAt?'Complete':'To pack',rev=s.revision;
  if(productsChanged)posWriteView_(ss,'POS Products',['Barcode','Product','Category','Price (RM)','Stock','Track stock','Image','Updated at','Revision'],d.products.map(p=>[p.barcode,p.name,p.category,rm(p.price),p.stock,p.trackStock!==false,p.image&&p.image.startsWith('data:')?'Embedded image (POS State)':p.image,p.updatedAt,rev]));
  if(salesChanged)posWriteView_(ss,'POS Sales',['Transaction ID','Date','Event','Method','Total (RM)','Paid (RM)','Balance (RM)','Status','Void reason','Pre-order ID','Packing','Packing completed at','Revision'],d.sales.map(o=>[o.id,o.date,o.eventName,o.payment,rm(o.total),rm(o.paid??o.total),rm(o.total-(o.paid??o.total)),o.voidedAt?'Voided':'Completed',o.voidReason,o.preorderId,o.items.some(i=>!i.preorder)?packing(o):'',o.packedAt,rev]));
  if(salesChanged)posWriteView_(ss,'POS Sales Items',['Transaction ID','Barcode','Product','Category','Quantity','Unit price (RM)','Line total (RM)','Order type','Revision'],d.sales.flatMap(o=>o.items.map(i=>[o.id,i.barcode,i.name,i.category,i.qty,rm(i.price),rm(i.price*i.qty),i.preorder?'Pre-order':'In-store',rev])));
  if(ordersChanged)posWriteView_(ss,'POS Pre-Orders',['Order ID','Original ID','Date','Customer','Email','Phone','Method','Address','Pick-up date (DD/MM/YYYY)','Total (RM)','Paid (RM)','Balance (RM)','Order status','Packing','Voided at','Archive date','Items','Revision'],po.map(o=>[o.id,o.originalPreorderId,o.date,o.name,o.email,o.phone,o.method,o.address,o.pickupDate?String(o.pickupDate).split('-').reverse().join('/'):'',rm(o.total),rm(o.paid),rm(o.total-o.paid),o.status,packing(o),o.voidedAt,o.archivedPreorderAt,JSON.stringify(o.items),rev]));
  if(salesChanged||ordersChanged)posWriteView_(ss,'POS Payments',['Reference','Order type','Payment ID','Date','Method','Payment (RM)','Receipt status','Voided','Revision'],[...d.sales.map(o=>[o.id,'Checkout',o.transactionRef||o.id,o.date,o.payment,rm(o.initialPaid??((o.paid??o.total)-(po.find(p=>p.id===o.preorderId)?.payments||[]).filter(p=>p.id).reduce((n,p)=>n+Number(p.amount||0),0))),'',!!o.voidedAt,rev]),...po.flatMap(o=>(o.payments||[]).filter(p=>!o.checkoutSale||p.id).map(p=>[o.id,'Pre-order',p.id||'',p.date,p.method,rm(p.amount),p.syncPending?'Pending sync':p.emailStatus,o.status==='Voided',rev]))]);
  if(salesChanged||ordersChanged)posWriteView_(ss,'POS Packing',['Reference','Order type','Packing status','Completed at','Pick-up date (DD/MM/YYYY)','Items','Revision'],[...d.sales.filter(o=>o.items.some(i=>!i.preorder)).map(o=>[o.id,'In-store',packing(o),o.packedAt,'',JSON.stringify(o.items.filter(i=>!i.preorder)),rev]),...po.map(o=>[o.id,'Pre-order',packing(o),o.packedAt,o.pickupDate?String(o.pickupDate).split('-').reverse().join('/'):'',JSON.stringify(o.items),rev])]);
  const discountKeys=['unifiedPromos','unifiedOverlap','preorderVouchers','productPromotions','promotions'];
  if(discountKeys.some(changed))posWriteView_(ss,'POS Discounts',['Configuration','Rule / value','Revision'],discountKeys.filter(k=>k in d).flatMap(k=>Array.isArray(d[k])?d[k].map(v=>[k,JSON.stringify(v),rev]):[[k,JSON.stringify(d[k]),rev]]));
  if(!old||[...new Set([...Object.keys(old),...Object.keys(d)])].filter(k=>!['products','sales','preorders',...discountKeys].includes(k)).some(changed))posWriteView_(ss,'POS Settings',['Setting','Value','Revision'],Object.keys(d).filter(k=>!['products','sales','preorders',...discountKeys].includes(k)).map(k=>[k,JSON.stringify(d[k]),rev]));
  SpreadsheetApp.flush();props.setProperty(viewKey,String(rev));
}
function posChanges_(old,next){
  const bits=[];
  for(const [key,id] of [['products','barcode'],['sales','id'],['preorders','id']]){
    const a=new Map((old?.[key]||[]).map(v=>[v[id],JSON.stringify(v)])),b=new Map((next[key]||[]).map(v=>[v[id],JSON.stringify(v)]));
    let added=[],updated=[],removed=[];for(const [k,v] of b){if(!a.has(k))added.push(k);else if(a.get(k)!==v)updated.push(k)}for(const k of a.keys())if(!b.has(k))removed.push(k);
    for(const [type,list] of [['added',added],['updated',updated],['removed',removed]])if(list.length)bits.push(key+' '+type+': '+list.length+' ('+list.slice(0,15).join(', ')+(list.length>15?', …':'')+')');
  }
  const keys=new Set([...Object.keys(old||{}),...Object.keys(next)]);for(const k of keys)if(!['products','sales','preorders'].includes(k)&&JSON.stringify(old?.[k])!==JSON.stringify(next[k]))bits.push('setting '+k);
  return bits.join('; ').slice(0,3000)||'No record changes';
}
function posRemoteRows_(ss){
  const sh=ss.getSheetByName(SHEET_NAME);if(!sh||sh.getLastRow()<2)return [];
  return sh.getRange(2,1,sh.getLastRow()-1,8).getValues().map((v,i)=>({v,row:i+2,order:v[3]?JSON.parse(v[3]):null})).filter(r=>r.v[0]&&r.order);
}
function posMergeCustomer_(ss,db){
  if(!(db.preorders||[]).length)return false;
  let changed=false;
  const rem=new Map(posRemoteRows_(ss).map(r=>[String(r.v[0]),r]));
  for(const o of db.preorders||[]){
    const r=rem.get(o.id);if(!r||posRef_(r.order)!==posRef_(o)||o.status==='Voided')continue;
    if(r.v[4]&&r.v[5]==='Confirmed'){
      const c=JSON.parse(r.v[4]);for(const k of ['name','email','phone','address'])if(o[k]!==String(c[k]||'')){o[k]=String(c[k]||'');changed=true}
      if(typeof c.pickupDate==='string'&&o.pickupDate!==c.pickupDate){o.pickupDate=c.pickupDate;changed=true}
      if(!o.customerSubmitted){o.customerSubmitted=true;changed=true}if(o.emailStatus!==r.v[7]){o.emailStatus=r.v[7];changed=true}
    }
    if(!o.customerUrl&&r.v[1]){o.customerUrl=ScriptApp.getService().getUrl()+'?token='+encodeURIComponent(r.v[1]);changed=true}
    for(const p of o.payments||[]){if(!p.id)continue;const rp=(r.order.payments||[]).find(x=>x.id===p.id&&x.amount===p.amount&&x.method===p.method);if(rp){const receipt=rp.emailStatus||'Pending';if(p.syncPending||p.emailStatus!==receipt){p.syncPending=false;p.emailStatus=receipt;changed=true}}}
  }
  return changed;
}
// Called only from the existing authenticated, locked doPost dispatcher.
function posUndoOnlineVoid_(ss,req){
  const id=String(req.id||''),ref=String(req.transactionRef||''),expected=String(req.expectedVoidedAt||'');
  if(!/^PO-[a-zA-Z0-9-]+$/.test(id)||!ref||!expected||!Number.isSafeInteger(req.expectedPaid)||req.expectedPaid<0)throw Error('Invalid Undo Void order reference.');
  const matches=posRemoteRows_(ss).filter(r=>String(r.v[0])===id);
  if(matches.length>1)throw Error('Duplicate online order ID: '+id);
  if(!matches.length){if(req.allowMissing===true)return {success:true,notPublished:true};throw Error('Published customer order not found: '+id)}
  const r=matches[0],o=r.order;
  if(posRef_(o)!==ref||o.originalPreorderId||o.archivedPreorderAt)throw Error('Order reference mismatch or archived order: '+id);
  if(o.paid!==req.expectedPaid)throw Error('Online payment total differs from the POS. Reconcile payments before undoing the void.');
  const customer=r.v[4]?JSON.parse(r.v[4]):null;
  if(customer&&(!customer.name||!customer.email||!customer.phone))throw Error('Online customer details need verification.');
  const restoredStatus=customer?'Confirmed':'Awaiting customer';
  if(r.v[5]==='Voided'){
    if(o.status!=='Voided'||String(o.voidedAt||'')!==expected)throw Error('The online void has changed. Verify the order before retrying.');
    o.voidHistory=Array.isArray(o.voidHistory)?o.voidHistory:[];
    o.voidHistory.push({voidedAt:o.voidedAt,voidReason:o.voidReason||'',undoneAt:new Date().toISOString()});
    o.status='Open';delete o.voidedAt;delete o.voidReason;
    const sh=ss.getSheetByName(SHEET_NAME);
    sh.getRange(r.row,4,1,3).setValues([[JSON.stringify(o),r.v[4],restoredStatus]]);
    SpreadsheetApp.flush();
  }else if(r.v[5]!==restoredStatus||o.status==='Voided'||!(o.voidHistory||[]).some(v=>String(v.voidedAt||'')===expected&&v.undoneAt)){
    throw Error('The online order is not the same voided record. Verify it before retrying.');
  }
  return {success:true,status:restoredStatus,customer,emailStatus:r.v[7],paid:o.paid,...(r.v[1]?{url:ScriptApp.getService().getUrl()+'?token='+encodeURIComponent(r.v[1])}:{})};
}
function posCheckRemote_(ss,old,next,operation){
  const remote=posRemoteRows_(ss),prev=new Map((old?.preorders||[]).map(o=>[o.id,o])),current=new Map((next.preorders||[]).map(o=>[o.id,o]));
  if(operation==='initialize'){
    for(const r of remote){const id=String(r.v[0]),o=current.get(id);if(/^PO-/i.test(id)&&r.v[5]!=='Voided'&&(!o||posRef_(o)!==posRef_(r.order)))throw Error('Existing online order '+id+' is missing or different in this browser. Restore the correct POS backup before initialising.')}
  }
  if(operation==='resetPreorderNumbering'){
    for(const r of remote)if(/^PO-/i.test(String(r.v[0]))&&r.v[5]!=='Voided')throw Error('Online pre-order '+r.v[0]+' has not been voided; reset blocked.');
  }else if(operation!=='clearOrders'){
    for(const o of next.preorders||[]){if(!/^PO-/i.test(o.id))continue;const r=remote.find(x=>String(x.v[0])===o.id);if(r&&posRef_(r.order)!==posRef_(o))throw Error('Online pre-order ID '+o.id+' already belongs to another order. Archive old voided IDs before retrying.');if(r&&r.v[5]==='Voided'&&o.status!=='Voided'&&!(operation==='undoVoid'&&prev.get(o.id)?.status==='Voided'&&o.status==='Open'))throw Error('Online pre-order '+o.id+' is voided; refresh and reconcile before saving.')}
  }
  if(operation==='clearOrders'&&(next.sales.length||(next.preorders||[]).some(o=>o.orderType!=='prebook'&&!/^PB-/i.test(o.id))))throw Error('Clear-all request still contains sales or pre-orders.');
  const sh=ss.getSheetByName(SHEET_NAME);if(!sh){if(operation==='undoVoid'&&(next.preorders||[]).some(o=>prev.get(o.id)?.status==='Voided'&&o.status==='Open'&&o.remote&&o.customerUrl))throw Error('Published customer order sheet not found.');return}
  if(operation==='clearOrders'){if(sh.getLastRow()>1)sh.getRange(2,1,sh.getLastRow()-1,sh.getLastColumn()).clearContent();SpreadsheetApp.flush();return}
  if(operation==='resetPreorderNumbering'){
    const used=new Set([...remote.map(r=>String(r.v[0])),...current.keys()]);
    for(const r of remote){const oldId=String(r.v[0]);if(!/^PO-/i.test(oldId)||r.v[5]!=='Voided')continue;
      const local=(next.preorders||[]).find(o=>o.originalPreorderId===oldId&&posRef_(o)===posRef_(r.order)&&o.status==='Voided');
      let id=local?.id||'VOID-'+oldId,n=2;while(remote.some(x=>x!==r&&String(x.v[0])===id)||!local&&used.has(id))id='VOID-'+oldId+'-'+n++;
      used.add(id);r.order.originalPreorderId=oldId;r.order.id=id;r.order.archivedPreorderAt=local?.archivedPreorderAt||new Date().toISOString();r.v[0]=id;r.v[3]=JSON.stringify(r.order);sh.getRange(r.row,1,1,8).setValues([r.v]);
    }SpreadsheetApp.flush();return;
  }
  if(operation==='undoVoid'){
    const reopened=(next.preorders||[]).filter(o=>prev.get(o.id)?.status==='Voided'&&o.status!=='Voided');
    if(reopened.length>1)throw Error('Undo one pre-order at a time.');
    for(const o of reopened){
      const before=prev.get(o.id),row=remote.find(r=>String(r.v[0])===o.id);
      if(o.status!=='Open'||before.originalPreorderId||before.archivedPreorderAt||o.originalPreorderId||o.archivedPreorderAt||posRef_(before)!==posRef_(o)||before.paid!==o.paid)throw Error('Invalid archived or changed pre-order restoration.');
      if(before.remote||row)posUndoOnlineVoid_(ss,{id:o.id,transactionRef:posRef_(o),expectedVoidedAt:before.voidedAt,expectedPaid:before.paid,allowMissing:!before.customerUrl});
    }
  }
  let touched=false;
  for(const o of next.preorders||[]){const oldOrder=prev.get(o.id);if(o.status!=='Voided'||!oldOrder||oldOrder.status==='Voided')continue;const r=remote.find(x=>String(x.v[0])===o.id);if(!r)continue;if(posRef_(r.order)!==posRef_(o))throw Error('Order reference mismatch: '+o.id);r.order.status='Voided';r.order.voidedAt=o.voidedAt;r.order.voidReason=o.voidReason;sh.getRange(r.row,4,1,3).setValues([[JSON.stringify(r.order),r.v[4],'Voided']]);touched=true;}
  if(touched)SpreadsheetApp.flush();
}
function posFindMutation_(ss,id){const sh=ss.getSheetByName('POS Audit Log');return !!(sh&&sh.getLastRow()>1&&sh.getRange(2,2,sh.getLastRow()-1,1).createTextFinder(id).matchEntireCell(true).findNext())}
function posPatch_(base,patch){
  if(!patch||!Array.isArray(patch.set)||!Array.isArray(patch.drop)||!Array.isArray(patch.tables))throw Error('Invalid compact POS commit');
  const next=JSON.parse(JSON.stringify(base)),keys={products:'barcode',sales:'id',preorders:'id'},own=(o,k)=>Object.prototype.hasOwnProperty.call(o,k);
  const validKey=k=>typeof k==='string'&&k.length>0&&!['__proto__','prototype','constructor'].includes(k);
  function fields(obj,set,drop,protectedKey){
    if(!Array.isArray(set)||!Array.isArray(drop))throw Error('Invalid compact POS field updates');
    for(const k of drop){if(!validKey(k)||k===protectedKey)throw Error('Invalid compact POS field');delete obj[k]}
    for(const entry of set){if(!Array.isArray(entry)||entry.length!==2||!validKey(entry[0])||entry[0]===protectedKey)throw Error('Invalid compact POS field');obj[entry[0]]=entry[1]}
  }
  fields(next,patch.set,patch.drop);
  const seen=new Set();
  for(const table of patch.tables){
    if(!table||!own(keys,table.name)||seen.has(table.name)||!Array.isArray(next[table.name])||!Array.isArray(table.rows))throw Error('Invalid compact POS table');
    seen.add(table.name);
    const key=keys[table.name],map=new Map(next[table.name].map(r=>[r[key],r])),updates=new Set();
    for(const u of table.rows){
      if(!u||typeof u.id!=='string'||!u.id||updates.has(u.id))throw Error('Invalid compact POS row');
      updates.add(u.id);
      if(own(u,'replace')){
        if(!u.replace||u.replace[key]!==u.id||map.has(u.id))throw Error('Invalid compact POS insert');
        map.set(u.id,u.replace);
      }else{
        const row=map.get(u.id);if(!row)throw Error('Compact POS row not found');
        fields(row,u.set,u.drop,key);
      }
    }
    if(own(table,'order')){
      if(!Array.isArray(table.order)||new Set(table.order).size!==table.order.length||table.order.some(id=>typeof id!=='string'||!map.has(id))||[...updates].some(id=>!table.order.includes(id)))throw Error('Invalid compact POS row order');
      next[table.name]=table.order.map(id=>map.get(id));
    }else{
      if(map.size!==next[table.name].length)throw Error('Compact POS insertion needs row order');
      next[table.name]=next[table.name].map(r=>map.get(r[key]));
    }
  }
  return posValidate_(next);
}
function posResponse_(state,extra){return {success:true,schema:POS_SCHEMA_,patchVersion:1,undoVoidVersion:1,initialized:!!state,revision:state?.revision||0,...(state?{db:state.db}:{}),...extra}}
function posProjectSafely_(ss,s,previous){try{posViews_(ss,s,previous);return ''}catch(e){return 'Saved to POS State; reporting tabs need repair: '+e.message}}
function posBackend_(req){
  const ss=SpreadsheetApp.openById(SHEET_ID);if(req.action==='undoVoidOrder')return posUndoOnlineVoid_(ss,req);let state=posRead_(ss);
  if(req.action==='posLoad'){
    if(!state)return posResponse_(null,{mutationApplied:false});
    const previous=state,db=JSON.parse(JSON.stringify(state.db));
    if(posMergeCustomer_(ss,db)){
      posViews_(ss,state);
      state=posWriteState_(ss,state,db,Utilities.getUuid(),'Customer form','customerSync',posChanges_(state.db,db));
    }
    const warning=posProjectSafely_(ss,state,previous===state?null:previous);
    if(req.revision===state.revision)return {success:true,schema:POS_SCHEMA_,patchVersion:1,undoVoidVersion:1,initialized:true,revision:state.revision,notModified:true,warning};
    return posResponse_(state,{warning,mutationApplied:!!req.mutationId&&(state.mutationId===req.mutationId||posFindMutation_(ss,req.mutationId))});
  }
  if(!['posInitialize','posCommit'].includes(req.action))throw Error('Unknown POS action');
  if(!/^[a-zA-Z0-9-]{16,80}$/.test(req.mutationId||''))throw Error('Invalid mutation ID');
  if(state){
    posViews_(ss,state); // repair history/views before allowing another write
    if(state.mutationId===req.mutationId||posFindMutation_(ss,req.mutationId))return posResponse_(state,{applied:true});
  }
  if(req.action==='posInitialize'&&state||req.action==='posCommit'&&(!state||req.baseRevision!==state.revision))return {success:false,code:'CONFLICT',error:'Google Sheets has changed. Refresh before saving.',revision:state?.revision||0};
  if(!state&&POS_VIEWS_.some(name=>{const sh=ss.getSheetByName(name);return sh&&sh.getLastRow()>0}))throw Error('POS reporting sheets exist without a valid state; do not initialise over them.');
  const compact=req.action==='posCommit'&&!!req.patch;
  if(compact&&req.db)throw Error('Ambiguous POS commit');
  const next=compact?posPatch_(state.db,req.patch):posValidate_(req.db),op=req.action==='posInitialize'?'initialize':String(req.operation||'save').slice(0,60),device=String(req.device||'POS browser').slice(0,120);
  posCheckRemote_(ss,state?.db,next,op);
  const merged=posMergeCustomer_(ss,next);
  const saved=posWriteState_(ss,state,next,req.mutationId,device,op,posChanges_(state?.db,next));
  if(op==='clearOrders'&&state){const sh=ss.getSheetByName(state.name);if(sh)sh.clearContents();SpreadsheetApp.flush()}
  const warning=posProjectSafely_(ss,saved,state);
  if(compact&&!merged)return {success:true,schema:POS_SCHEMA_,patchVersion:1,undoVoidVersion:1,initialized:true,revision:saved.revision,mutationId:saved.mutationId,applied:true,patchAccepted:true,warning};
  return posResponse_(saved,{applied:true,warning});
}
