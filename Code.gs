function doGet(e) {
  ensureCore_();
  const page = String((e && e.parameter && e.parameter.page) || 'index').trim();
  return renderPage_(page);
}

function renderPage_(page) {
  const allowed = {
    'index': 'index',
    'مندوب-البيع': 'مندوب-البيع',
    'الكاشير': 'الكاشير',
    'خدمة-العملاء': 'خدمة-العملاء',
    'مشرف-الفرع': 'مشرف-الفرع',
    'الإدارة': 'الإدارة',
    'الدليفري': 'الدليفري'
  };
  const file = allowed[page] || 'index';
  const t = HtmlService.createTemplateFromFile(file);
  t.APP_URL = getAppUrl_();
  return t.evaluate().setTitle('سكر V3').setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function getAppUrl_() {
  try {
    return ScriptApp.getService().getUrl() || '';
  } catch (err) {
    return '';
  }
}

function ss_(){ return SpreadsheetApp.getActiveSpreadsheet(); }
function sh_(name){ return ss_().getSheetByName(name); }
function rows_(sh){ if(!sh) return []; const lr=sh.getLastRow(), lc=sh.getLastColumn(); return lr<2 ? [] : sh.getRange(2,1,lr-1,lc).getValues(); }
function tz(){ return 'Africa/Cairo'; }
function nowStr(){ return Utilities.formatDate(new Date(), tz(), 'yyyy/MM/dd HH:mm:ss'); }
function ensureSheet_(name, headers){ let sh = sh_(name); if(!sh) sh = ss_().insertSheet(name); if(sh.getLastRow()===0 && headers && headers.length) sh.appendRow(headers); return sh; }
function parsePerms_(v){ return String(v||'').split(',').map(s=>s.trim()).filter(Boolean); }

function ensureCore_(){
  ensureSheet_('الأقسام', ['القسم','الترتيب','التفعيل','اللون','ملاحظات']);
  ensureSheet_('المنتجات', ['الصنف','القسم','السعر','الوحدة','كود الصنف','التفعيل','الترتيب','ملاحظات']);
  ensureSheet_('المستخدمين', ['اسم المستخدم','كلمة المرور','سوبر باس','نوع النقطة','الفرع','الصلاحيات','نشط','الاسم الظاهر','رقم الهاتف','ملاحظات']);
  ensureSheet_('المخزون', ['الفرع','الصنف','الرصيد الحالي','آخر حركة','آخر تحديث','آخر مستخدم','ملاحظات']);
  ensureSheet_('المبيعات', ['التاريخ','الفرع','التفاصيل','الإجمالي','رقم الفاتورة','التاريخ_الفعلي','الوردية','المنفذ','نوع العملية','الخصم','التوصيل','مصدر الطلب','كود QR','ملاحظات']);
  ensureSheet_('Qr_Orders', ['الكود','التاريخ','المنفذ','الفرع','المنتجات','الإجمالي','الخصم','التوصيل','الحالة','الكاشير','تاريخ الإغلاق','اسم العميل','هاتف العميل','ملاحظات','نوع الطلب','آخر تحديث']);
  ensureSheet_('طلبات_CRM', ['الكود','تاريخ الإنشاء','الفرع','العميل','الهاتف','العنوان','الأصناف','الإجمالي','ملاحظات','الحالة','بواسطة','جهة التنفيذ','حالة التنفيذ','آخر تحديث','تم الاستلام بواسطة','نوع الطلب','رابط/مرجع','ملاحظات الفرع']);
  ensureSheet_('سجل_العمليات', ['التاريخ','المستخدم','الدور','الفرع','العملية','المرجع','التفاصيل','القيمة','ملاحظات']);
  ensureSheet_('الفروع', ['اسم الفرع','الحالة','المنطقة','نوع الفرع','ملاحظات']);
}

function logAction_(user, role, branch, action, ref, details, value, note){
  const sh = ensureSheet_('سجل_العمليات', ['التاريخ','المستخدم','الدور','الفرع','العملية','المرجع','التفاصيل','القيمة','ملاحظات']);
  sh.appendRow([nowStr(), user||'', role||'', branch||'', action||'', ref||'', details||'', value||'', note||'']);
}

function getInitialData(){
  ensureCore_();
  const sp = sh_('المنتجات'), su = sh_('المستخدمين'), ss = sh_('المخزون'), sa = sh_('المبيعات'), sq = sh_('Qr_Orders'), sc = sh_('طلبات_CRM'), sca = sh_('الأقسام'), sb = sh_('الفروع');
  return {
    ok:true,
    appUrl:getAppUrl_(),
    categories: rows_(sca).map(r=>({name:r[0], order:Number(r[1]||0), active:String(r[2]||'1')!=='0', color:r[3]||'', notes:r[4]||''})).filter(x=>x.name),
    branches: rows_(sb).map(r=>({name:r[0], active:String(r[1]||'نشط')!=='0' && String(r[1]||'نشط')!=='مغلق', area:r[2]||'', type:r[3]||'', notes:r[4]||''})).filter(x=>x.name),
    products: rows_(sp).map(r=>({name:r[0], cat:r[1], price:Number(r[2]||0), unit:r[3]||'قطعة', code:r[4]||'', active:String(r[5]||'1')!=='0', order:Number(r[6]||0), notes:r[7]||''})).filter(x=>x.name),
    users: rows_(su).map(r=>({user:String(r[0]||'').trim(), pass:String(r[1]||'').trim(), superPass:String(r[2]||'').trim(), pointType:String(r[3]||'').trim(), branch:String(r[4]||'').trim(), permissions:parsePerms_(r[5]), active:String(r[6]||'1')!=='0', displayName:String(r[7]||'').trim(), phone:String(r[8]||'').trim(), notes:String(r[9]||'').trim()})).filter(x=>x.user),
    stock: rows_(ss).map(r=>({branch:r[0], item:r[1], qty:Number(r[2]||0), lastMove:Number(r[3]||0), lastUpdate:r[4]||'', lastUser:r[5]||'', notes:r[6]||''})).filter(x=>x.branch&&x.item),
    sales: rows_(sa).map(r=>({date:r[0], branch:r[1], details:r[2], total:Number(r[3]||0), invoice:r[4], actualDate:r[5], shift:r[6], by:r[7], type:r[8], discount:Number(r[9]||0), delivery:Number(r[10]||0), source:r[11], qr:r[12], notes:r[13]})),
    qrOrders: rows_(sq).map(r=>({code:r[0], date:r[1], by:r[2], branch:r[3], items:r[4], total:Number(r[5]||0), discount:Number(r[6]||0), delivery:Number(r[7]||0), status:r[8], cashier:r[9], closedAt:r[10], customer:r[11], phone:r[12], notes:r[13], orderType:r[14], updatedAt:r[15]})),
    crmOrders: rows_(sc).map(r=>({code:r[0], createdAt:r[1], branch:r[2], customer:r[3], phone:r[4], address:r[5], items:r[6], total:Number(r[7]||0), notes:r[8], status:r[9], by:r[10], execTo:r[11], execStatus:r[12], updatedAt:r[13], receivedBy:r[14], orderType:r[15], ref:r[16], branchNotes:r[17]}))
  };
}

function findUser_(name){ const sh=sh_('المستخدمين'); const rs=rows_(sh); for(let i=0;i<rs.length;i++) if(String(rs[i][0]||'').trim()===String(name||'').trim()) return {row:i+2, data:rs[i]}; return null; }
function findProduct_(name){ const sh=sh_('المنتجات'); const rs=rows_(sh); for(let i=0;i<rs.length;i++) if(String(rs[i][0]||'').trim()===String(name||'').trim()) return {row:i+2, data:rs[i]}; return null; }

function saveQrOrder(order){
  ensureCore_();
  const sh=sh_('Qr_Orders');
  const code='Q-'+Utilities.formatDate(new Date(), tz(), 'yyMMddHHmmss');
  sh.appendRow([code, nowStr(), String(order.by||'مندوب بيع').trim(), String(order.branch||'').trim(), String(order.items||'').trim(), Number(order.total||0), Number(order.discount||0), Number(order.delivery||0), 'جاهز للكاشير', '', '', String(order.customer||'').trim(), String(order.phone||'').trim(), String(order.notes||'').trim(), String(order.orderType||'صالة').trim(), nowStr()]);
  logAction_(order.by||'', 'مندوب بيع', order.branch||'', 'إنشاء QR', code, String(order.items||''), Number(order.total||0), '');
  return {ok:true, code:code, message:'تم إنشاء QR'};
}

function getQrOrder(code){
  ensureCore_();
  const sh=sh_('Qr_Orders');
  const rs=rows_(sh);
  for(const r of rs) if(String(r[0]||'').trim()===String(code||'').trim()) return {ok:true, order:{code:r[0], date:r[1], by:r[2], branch:r[3], items:r[4], total:Number(r[5]||0), discount:Number(r[6]||0), delivery:Number(r[7]||0), status:r[8], cashier:r[9], closedAt:r[10], customer:r[11], phone:r[12], notes:r[13], orderType:r[14], updatedAt:r[15]}};
  throw new Error('الطلب غير موجود');
}

function completeQrOrder(code, invoice, cashier){
  ensureCore_();
  const sh=sh_('Qr_Orders');
  const rs=rows_(sh);
  for(let i=0;i<rs.length;i++){
    if(String(rs[i][0]||'').trim()===String(code||'').trim()){
      sh.getRange(i+2,9).setValue('تم الإغلاق');
      sh.getRange(i+2,10).setValue(String(cashier||'').trim());
      sh.getRange(i+2,11).setValue(nowStr());
      sh.getRange(i+2,16).setValue(nowStr());
      logAction_(cashier||'', 'كاشير', rs[i][3], 'إغلاق QR', code, invoice||'', '', '');
      return {ok:true, message:'تم إغلاق QR'};
    }
  }
  throw new Error('QR غير موجود');
}

function parseOrderDetails_(details){
  return String(details||'').split('+').map(s=>s.trim()).filter(Boolean).map(x=>{
    const m=x.match(/^(.*)\(([-\d.]+)\)$/);
    return m ? {name:m[1].trim(), qty:Number(m[2]||0)} : null;
  }).filter(Boolean);
}

function deductSoldItemsFromStock_(shSt, branch, details, user){
  const items=parseOrderDetails_(details);
  if(!items.length) return;
  const rs=rows_(shSt);
  items.forEach(it=>{
    let rowIndex=-1;
    for(let i=0;i<rs.length;i++) if(String(rs[i][0]||'').trim()===branch && String(rs[i][1]||'').trim()===it.name){ rowIndex=i+2; break; }
    if(rowIndex>-1){
      const cur=Number(shSt.getRange(rowIndex,3).getValue()||0);
      shSt.getRange(rowIndex,3).setValue(cur-Number(it.qty||0));
      shSt.getRange(rowIndex,4).setValue(-Math.abs(Number(it.qty||0)));
      shSt.getRange(rowIndex,5).setValue(nowStr());
      shSt.getRange(rowIndex,6).setValue(user||'');
    } else {
      shSt.appendRow([branch, it.name, -Math.abs(Number(it.qty||0)), -Math.abs(Number(it.qty||0)), nowStr(), user||'', 'خصم من فاتورة']);
    }
  });
}

function saveOrder(order){
  ensureCore_();
  const shS=sh_('المبيعات');
  const shSt=sh_('المخزون');
  shS.appendRow([String(order.date||'').trim(), String(order.branch||'').trim(), String(order.details||'').trim(), Number(order.total||0), String(order.invoice||'').trim(), String(order.isoDate||nowStr()).trim(), String(order.shift||'').trim(), String(order.by||'').trim(), String(order.type||'بيع مباشر').trim(), Number(order.discount||0), Number(order.delivery||0), String(order.source||'Direct').trim(), String(order.qr||'').trim(), String(order.notes||'').trim()]);
  if(order.branch && order.details) deductSoldItemsFromStock_(shSt, String(order.branch).trim(), String(order.details).trim(), String(order.by||'').trim());
  logAction_(order.by||'', String(order.type||'بيع مباشر'), order.branch||'', 'حفظ مبيعات', String(order.invoice||''), String(order.details||''), Number(order.total||0), '');
  return {ok:true, message:'تم حفظ الفاتورة'};
}

function saveCrmOrder(order){
  ensureCore_();
  const sh=sh_('طلبات_CRM');
  const code='CRM-'+Utilities.formatDate(new Date(), tz(), 'yyMMddHHmmss');
  sh.appendRow([code, nowStr(), String(order.branch||'').trim(), String(order.customer||'').trim(), String(order.phone||'').trim(), String(order.address||'').trim(), String(order.items||'').trim(), Number(order.total||0), String(order.notes||'').trim(), 'جديد', String(order.createdBy||'خدمة العملاء').trim(), String(order.execTo||String(order.branch||'')).trim(), 'مرسل', nowStr(), '', String(order.orderType||'تيليفون').trim(), String(order.ref||''), '']);
  logAction_(order.createdBy||'', 'خدمة العملاء', order.branch||'', 'إنشاء CRM', code, String(order.items||''), Number(order.total||0), '');
  return {ok:true, code:code, message:'تم حفظ طلب CRM'};
}

function acceptCrmOrder(id, branch, by){
  ensureCore_();
  const sh=sh_('طلبات_CRM');
  const rs=rows_(sh);
  for(let i=0;i<rs.length;i++) if(String(rs[i][0]||'').trim()===String(id||'').trim()){
    if(branch) sh.getRange(i+2,3).setValue(String(branch).trim());
    sh.getRange(i+2,10).setValue('تم الاستلام من الفرع');
    sh.getRange(i+2,12).setValue(String(branch||'').trim());
    sh.getRange(i+2,13).setValue('تم الاستلام من الفرع');
    sh.getRange(i+2,14).setValue(nowStr());
    sh.getRange(i+2,15).setValue(String(by||branch||'').trim());
    logAction_(by||'', 'فرع', branch||'', 'استلام CRM', id, '', '', '');
    return {ok:true, message:'تم استلام الأوردر'};
  }
  throw new Error('الطلب غير موجود');
}

function updateCrmOrderStatus(id, status, by){
  ensureCore_();
  const sh=sh_('طلبات_CRM');
  const rs=rows_(sh);
  for(let i=0;i<rs.length;i++) if(String(rs[i][0]||'').trim()===String(id||'').trim()){
    sh.getRange(i+2,10).setValue(String(status||'').trim());
    sh.getRange(i+2,13).setValue(String(status||'').trim());
    sh.getRange(i+2,14).setValue(nowStr());
    sh.getRange(i+2,15).setValue(String(by||'').trim());
    logAction_(by||'', 'فرع', rs[i][2], 'تحديث CRM', id, String(status||''), '', '');
    return {ok:true, message:'تم تحديث الحالة'};
  }
  throw new Error('الطلب غير موجود');
}

function bulkStockUpdate(branch, updates, by){
  ensureCore_();
  branch=String(branch||'').trim();
  const sh=sh_('المخزون');
  const rs=rows_(sh);
  (updates||[]).forEach(upd=>{
    const item=String(upd.item||'').trim();
    const qty=Number(upd.qty||0);
    if(!item || qty===0) return;
    let rowIndex=-1;
    for(let i=0;i<rs.length;i++) if(String(rs[i][0]||'').trim()===branch && String(rs[i][1]||'').trim()===item){ rowIndex=i+2; break; }
    if(rowIndex>-1){
      const cur=Number(sh.getRange(rowIndex,3).getValue()||0);
      sh.getRange(rowIndex,3).setValue(cur+qty);
      sh.getRange(rowIndex,4).setValue(qty);
      sh.getRange(rowIndex,5).setValue(nowStr());
      sh.getRange(rowIndex,6).setValue(by||'');
    } else {
      sh.appendRow([branch, item, qty, qty, nowStr(), by||'', 'تحديث']);
    }
  });
  logAction_(by||'', 'إدارة', branch, 'تحديث مخزون', branch, JSON.stringify(updates||[]), '', '');
  return {ok:true, message:'تم تحديث المخزون'};
}

function manageProduct(mode, product){
  ensureCore_();
  const sh=sh_('المنتجات');
  const name=String(product.name||'').trim();
  const cat=String(product.cat||'').trim();
  const price=Number(product.price||0);
  const unit=String(product.unit||'قطعة').trim();
  const code=String(product.code||'').trim();
  const active=(String(product.active)==='0')?'0':'1';
  const order=Number(product.order||0);
  const notes=String(product.notes||'').trim();
  const found=findProduct_(String(product.oldName||name));
  if(mode==='add'){
    if(found) throw new Error('المنتج موجود');
    sh.appendRow([name, cat, price, unit, code, active, order, notes]);
    logAction_('', 'إدارة', '', 'إضافة منتج', code||name, cat, price, '');
    return {ok:true, message:'تمت إضافة المنتج'};
  }
  if(mode==='update'){
    if(!found) throw new Error('المنتج غير موجود');
    sh.getRange(found.row,1,1,8).setValues([[name, cat, price, unit, code, active, order, notes]]);
    logAction_('', 'إدارة', '', 'تعديل منتج', code||name, cat, price, '');
    return {ok:true, message:'تم تعديل المنتج'};
  }
  throw new Error('mode غير مدعوم');
}

function manageUser(mode, user){
  ensureCore_();
  const sh=sh_('المستخدمين');
  const name=String(user.user||'').trim();
  const pass=String(user.pass||'').trim();
  const superPass=String(user.superPass||'').trim();
  const pointType=String(user.pointType||'').trim();
  const branch=String(user.branch||'').trim();
  const perms=Array.isArray(user.permissions)?user.permissions.join(','):String(user.permissions||'').trim();
  const active=(String(user.active)==='0')?'0':'1';
  const display=String(user.displayName||'').trim();
  const phone=String(user.phone||'').trim();
  const notes=String(user.notes||'').trim();
  const found=findUser_(name);
  if(mode==='add'){
    if(found) throw new Error('المستخدم موجود');
    sh.appendRow([name, pass, superPass, pointType, branch, perms, active, display, phone, notes]);
    logAction_(name, pointType, branch, 'إضافة مستخدم', name, '', '', '');
    return {ok:true, message:'تمت إضافة المستخدم'};
  }
  if(mode==='update'){
    if(!found) throw new Error('المستخدم غير موجود');
    sh.getRange(found.row,1,1,10).setValues([[name, pass, superPass, pointType, branch, perms, active, display, phone, notes]]);
    logAction_(name, pointType, branch, 'تعديل مستخدم', name, '', '', '');
    return {ok:true, message:'تم تحديث المستخدم'};
  }
  throw new Error('mode غير مدعوم');
}

function deleteUser(userName){
  ensureCore_();
  const sh=sh_('المستخدمين');
  const rs=rows_(sh);
  for(let i=0;i<rs.length;i++) if(String(rs[i][0]||'').trim()===String(userName||'').trim()){
    sh.deleteRow(i+2);
    return {ok:true, message:'تم حذف المستخدم'};
  }
  throw new Error('المستخدم غير موجود');
}
