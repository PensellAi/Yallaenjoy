/**
 * يلا إنجوي — قاعدة بيانات الموقع على Google Sheets
 * 1) افتح Google Sheet جديد ← Extensions ← Apps Script ← امسح الكود والصق الملف ده كله
 * 2) اختار الدالة setup من فوق واضغط Run (ووافق على الصلاحيات مرة واحدة)
 * 3) Deploy ← New deployment ← Web app ← Execute as: Me ← Who has access: Anyone ← Deploy
 * 4) انسخ رابط الـ Web app وحطه في ملف الموقع مكان API_URL
 * كلمة السر الافتراضية للوحة التحكم: yalla2026  (غيرها من Project Settings ← Script Properties ← ADMIN_PASSWORD)
 */

const SCHEMA = {
  trips: { sheet: 'الرحلات', fields: [
    ['id','الكود'],['type','النوع (day / multi / religious)'],['title','اسم الرحلة'],['destination','الوجهة'],
    ['date','تاريخ البداية'],['endDate','تاريخ النهاية'],['duration','المدة'],['price','السعر للفرد'],['oldPrice','السعر قبل الخصم'],
    ['pickup','نقط التجمع'],['program','البرنامج'],['includes','المميزات / شامل'],['image','الصورة'],['badge','الشارة'],
    ['seats','الأماكن المتاحة'],['active','ظاهرة']]},
  cruises: { sheet: 'النايل كروز', fields: [
    ['id','الكود'],['ship','المركب'],['stars','النجوم'],['image','الصورة'],['nights','الليالي (3 / 4)'],['startCity','التحرك من'],
    ['weekday','يوم التحرك'],['price1','سعر الفترة 1'],['price2','سعر الفترة 2'],['price3','سعر الفترة 3'],['price4','سعر الفترة 4'],['active','ظاهرة']]},
  services: { sheet: 'الخدمات', fields: [['id','الكود'],['title','الخدمة'],['icon','الأيقونة'],['desc','الوصف'],['active','ظاهرة']]},
  portfolio: { sheet: 'أعمالنا', fields: [['id','الكود'],['title','العنوان'],['date','التاريخ'],['image','الصورة'],['desc','الوصف'],['active','ظاهرة']]},
  destinations: { sheet: 'الرحلات الثابتة', fields: [['id','الكود'],['name','الوجهة'],['desc','الوصف'],['highlights','أهم الأماكن'],['image','الصورة'],['active','ظاهرة']]},
  partners: { sheet: 'الشركاء', fields: [['id','الكود'],['name','الاسم'],['kind','النوع (company / brand)'],['logo','اللوجو'],['link','الرابط'],['active','ظاهر']]}
};
const LEADS = { sheet: 'الحجوزات', fields: [
  ['id','الكود'],['time','التاريخ والوقت'],['name','الاسم'],['phone','الموبايل'],['item','الطلب'],['category','النوع'],
  ['people','عدد الأفراد'],['prefDate','الميعاد المفضل'],['notes','ملاحظات العميل'],['source','المصدر'],['status','الحالة'],['adminNote','ملاحظات الإدارة'],['company','اسم الشركة']]};
const SETTINGS_SHEET = 'الإعدادات';
const STATUSES = ['جديد','تم التواصل','مؤكد','ملغي'];
const NAVY = '#0D2B4A', YELLOW = '#FFC10E', CYAN = '#DDF6FE';
const TZ = 'Africa/Cairo';

/* ---------- الإعداد لأول مرة ---------- */
function setup() {
  const ss = SpreadsheetApp.getActive();
  ss.setSpreadsheetTimeZone(TZ);
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('ADMIN_PASSWORD')) props.setProperty('ADMIN_PASSWORD', 'yalla2026');

  // الحجوزات أول شيت
  const lsh = makeSheet_(ss, LEADS.sheet, LEADS.fields.map(f => f[1]));
  lsh.getRange('D:D').setNumberFormat('@');
  const rule = SpreadsheetApp.newDataValidation().requireValueInList(STATUSES, true).build();
  lsh.getRange('K2:K').setDataValidation(rule);
  const colors = {'جديد':'#FFF3C4','تم التواصل':'#DBEAFE','مؤكد':'#DCFCE7','ملغي':'#FEE2E2'};
  lsh.setConditionalFormatRules(Object.keys(colors).map(s =>
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(s).setBackground(colors[s]).setRanges([lsh.getRange('K2:K')]).build()));
  [90,140,140,120,260,140,80,110,220,80,100,220,160].forEach((w,i) => lsh.setColumnWidth(i+1, w));

  Object.keys(SCHEMA).forEach(k => {
    const sh = makeSheet_(ss, SCHEMA[k].sheet, SCHEMA[k].fields.map(f => f[1]));
    if (sh.getLastRow() < 2) seed_(k, sh);
  });
  const st = makeSheet_(ss, SETTINGS_SHEET, ['المفتاح','القيمة','الشرح']);
  if (st.getLastRow() < 2) {
    st.getRange(2,1,6,3).setValues([
      ['cruise_periods','لحد 18 ديسمبر|لحد 2 يناير|لحد 22 يناير|لحد 10 فبراير','أسماء فترات أسعار الكروز'],
      ['member_single','200','سعر العضوية الفردية'],
      ['member_family','500','سعر العضوية العائلية'],
      ['member_benefits','خصم على كل رحلات وخدمات يلا إنجوي\nخصومات عند براندات ومحلات في قنا\nأولوية حجز في رحلات الأعياد والمواسم\nرحلة أعضاء بسعر خاص','مزايا النادي (كل ميزة في سطر)'],
      ['review_url','','رابط تقييم جوجل'],
      ['notify_email','yallaenjoy@gmail.com','إيميل يوصله تنبيه مع كل حجز']]);
    st.setColumnWidth(1,150); st.setColumnWidth(2,420); st.setColumnWidth(3,220);
  }
  const s1 = ss.getSheetByName('Sheet1') || ss.getSheetByName('ورقة1');
  if (s1 && ss.getSheets().length > 1 && s1.getLastRow() === 0) ss.deleteSheet(s1);
  ss.setActiveSheet(lsh); ss.moveActiveSheet(1);
  uploadFolder_();
  ss.toast('تم تجهيز الشيت ✅ اعمل Deploy دلوقتي', 'يلا إنجوي', 8);
}

function makeSheet_(ss, name, headers) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  sh.setRightToLeft(true);
  try { if (!sh.getBandings().length) sh.getRange(1,1,1000,headers.length).applyRowBanding(SpreadsheetApp.BandingTheme.LIGHT_GREY, true, false); } catch (e) {}
  const h = sh.getRange(1,1,1,headers.length);
  h.setValues([headers]).setBackground(NAVY).setFontColor('#ffffff').setFontWeight('bold').setHorizontalAlignment('center').setVerticalAlignment('middle');
  sh.setRowHeight(1, 36); sh.setFrozenRows(1);
  sh.getRange(2,1,999,headers.length).setVerticalAlignment('top').setWrap(true);
  sh.setTabColor(name === LEADS.sheet ? YELLOW : '#1EC8F5');
  return sh;
}

function seed_(k, sh) {
  const day = (d, dest, i) => ({id:'d'+i,type:'day',title:'رحلة '+dest+' يوم واحد',destination:dest,date:d,duration:'يوم واحد',price:dest==='أسوان'?620:'',pickup:'قنا ومراكزها',
    program: dest==='أسوان' ? 'جزيرة النباتات\nمقابر النبلاء بجبل أبو الهوا\nغدا فلاحي\nغرب سهيل والقرية النوبية\nحفلة نوبية\nجولة نيلية ومشاهدة فيلا منير\nالملاهي\nجولة حرة' : 'معبد الكرنك\nالبر الغربي: الدير البحري ووادي الملوك\nتمثالي ممنون\nفلوكة على كورنيش الأقصر\nالرجوع لقنا بالليل',
    includes:'أتوبيس سياحي مكيف\nمشرف طول الرحلة\nجروب واتساب للرحلة\nعضوية نادي يلا إنجوي ببلاش', badge:'كل جمعة', active:true});
  const mid = (i, a, b) => ({id:'m'+i,type:'multi',title:'رحلات نص السنة: أسوان 3 أيام (الرحلة '+i+')',destination:'أسوان',date:a,endDate:b,duration:'3 أيام / ليلتين',price:2650,pickup:'قنا',
    program:'اليوم 1: التحرك فجرًا، السد العالي ورمز الصداقة، التسكين والغدا، متحف النوبة، وجولة حرة\nاليوم 2: الفطار، متحف النيل، جزيرة معبد فيلة، الغدا في الفندق، والملاهي\nاليوم 3: الفطار، مقابر النبلاء بجبل أبو الهوا، جزيرة النباتات، القرية النوبية بغرب سهيل والمشروبات النوبية، الغدا الفلاحي، حفلة نوبية، جولة نيلية بالمركب وفيلا منير، جولة حرة في السوق السياحي، والرجوع',
    includes:'إقامة ليلتين في الفندق\nأتوبيس سياحي مكيف\nالوجبات حسب البرنامج\nمشرف طول الرحلة\nعضوية نادي يلا إنجوي ببلاش', badge:'نص السنة', active:true});
  const data = {
    trips: [Object.assign(day('2026-12-11','أسوان',1),{badge:'لبلاد السحر والجمال'}),day('2026-12-18','الأقصر',2),day('2026-12-25','أسوان',3),day('2027-01-01','الأقصر',4),day('2027-01-08','أسوان',5),
      day('2027-01-15','الأقصر',6),day('2027-01-22','أسوان',7),day('2027-01-29','الأقصر',8),day('2027-02-05','أسوان',9),
      mid(1,'2027-01-24','2027-01-26'),mid(2,'2027-01-28','2027-01-30'),mid(3,'2027-02-01','2027-02-03'),
      {id:'u1',type:'religious',title:'عمرة الشهرين: رجب وشعبان',destination:'مكة والمدينة',date:'2026-12-29',duration:'حسب البرنامج',price:39500,
       pickup:'التجمع من قنا · الطيران من مطار الأقصر',program:'تعتمر في رجب وتعتمر في شعبان\nليلة الإسراء والمعراج في الحرم\nالتجمع من قنا والطيران من مطار الأقصر، من غير مشوار سوهاج وأسيوط\nالمدينة: فندق على خطوات من المسجد النبوي\nمكة: باص مجاني من الفندق للحرم\nبنخلّص لك الباسبور والأوراق لحد ما ترجع بيتك\nمشرف إداري ومشرف ديني معاك طول الرحلة',
       includes:'عرض عمرة البر: احجز لأهلك معاك وخصم 1000 جنيه على كل فرد\nالمجموعات ليها خصم كبير خاص، غير عرض الـ 1000 جنيه',badge:'19 رجب',active:true}],
    cruises: [
      ['c1','جراند روز',5,'','3','أسوان','الأربعاء',16200,19650,16200,19650],['c2','جراند روز',5,'','4','الأقصر','السبت',20800,25400,20800,25400],
      ['c3','كومودور',5,'','3','أسوان','الاثنين',12200,13650,11200,13650],['c4','كومودور',5,'','4','الأقصر','السبت',15700,17400,14100,17400],
      ['c5','أوديسي',5,'','3','أسوان','الأربعاء',12250,13650,11200,13650],['c6','أوديسي',5,'','4','الأقصر','السبت',15700,17350,14500,17350]]
      .map(r => ({id:r[0],ship:r[1],stars:r[2],image:r[3],nights:r[4],startCity:r[5],weekday:r[6],price1:r[7],price2:r[8],price3:r[9],price4:r[10],active:true})),
    services: [{id:'s1',title:'حجز فنادق',icon:'hotel',desc:'فنادق في الأقصر وأسوان والغردقة وكل مصر بأحسن سعر.',active:true},
               {id:'s2',title:'تأجير سيارات',icon:'car',desc:'ملاكي وميكروباص وأتوبيسات للرحلات والمناسبات، بسواق.',active:true}],
    destinations: [['g1','الأقصر','أكبر متحف مفتوح في العالم، على ساعة من قنا.','معبد الكرنك\nالبر الغربي ووادي الملوك\nفلوكة على النيل'],
      ['g2','أسوان','النيل والقرية النوبية والجو الحلو.','معبد فيلة\nالسد العالي\nالقرية النوبية'],
      ['g3','الغردقة','بحر وشمس وأنشطة مائية، على ساعتين ونص من قنا.','رحلة جزيرة\nسنوركلينج\nممشى المارينا'],
      ['g4','مرسى علم','أهدى شواطئ البحر الأحمر وأحلى شعاب مرجانية.','أبو دباب\nسنوركلينج مع السلاحف\nمنتجعات على البحر'],
      ['g5','شرم الشيخ','خليج نعمة ورأس محمد والسهر.','رأس محمد\nخليج نعمة\nالسوهو'],
      ['g6','دهب','الهدوء والبلو هول وروح الشباب.','البلو هول\nالكانيون\nكافيهات على البحر'],
      ['g7','الإسكندرية','عروس البحر المتوسط، بحر وأكل وتاريخ.','قلعة قايتباي\nمكتبة الإسكندرية\nالكورنيش والمنتزه']]
      .map(r => ({id:r[0],name:r[1],desc:r[2],highlights:r[3],image:'',active:true})),
    portfolio: [], partners: []
  };
  const rows = (data[k]||[]).map(o => SCHEMA[k].fields.map(f => o[f[0]] === undefined ? '' : o[f[0]]));
  if (rows.length) sh.getRange(2,1,rows.length,rows[0].length).setValues(rows);
}

/* ---------- قراءة وكتابة ---------- */
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function cell_(v) { return v instanceof Date ? Utilities.formatDate(v, TZ, 'yyyy-MM-dd') : v; }
function safe_(v) { v = (v === null || v === undefined) ? '' : v; if (typeof v === 'string') { v = v.slice(0, 3000); if (/^[=+\-@]/.test(v)) v = "'" + v; } return v; }

function readAll_(def) {
  const sh = SpreadsheetApp.getActive().getSheetByName(def.sheet);
  if (!sh || sh.getLastRow() < 2) return [];
  const vals = sh.getRange(2,1,sh.getLastRow()-1,def.fields.length).getValues();
  return vals.filter(r => r[0] !== '').map(r => { const o = {}; def.fields.forEach((f,i) => o[f[0]] = cell_(r[i])); return o; });
}
function settings_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(SETTINGS_SHEET), o = {};
  if (sh && sh.getLastRow() > 1) sh.getRange(2,1,sh.getLastRow()-1,2).getValues().forEach(r => { if (r[0]) o[r[0]] = String(r[1]); });
  return o;
}
const isOn_ = v => v === true || String(v).toUpperCase() === 'TRUE' || v === 1 || v === '1';

function doGet(e) {
  const out = { settings: settings_() };
  delete out.settings.notify_email;
  Object.keys(SCHEMA).forEach(k => out[k] = readAll_(SCHEMA[k]).filter(x => isOn_(x.active)));
  return json_(out);
}

function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (err) { return json_({error:'طلب غير صحيح'}); }
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    if (b.action === 'lead') return json_(addLead_(b.lead || {}));
    if (b.password !== PropertiesService.getScriptProperties().getProperty('ADMIN_PASSWORD')) { Utilities.sleep(800); return json_({error:'كلمة السر غلط'}); }
    switch (b.action) {
      case 'login': return json_({ok:true});
      case 'admin_data': {
        const out = { settings: settings_(), leads: readAll_(LEADS).reverse() };
        Object.keys(SCHEMA).forEach(k => out[k] = readAll_(SCHEMA[k]));
        return json_(out);
      }
      case 'save': return json_(saveItem_(b.col, b.item));
      case 'delete': return json_(deleteItem_(b.col, b.id));
      case 'lead_update': return json_(updateLead_(b.id, b.status, b.adminNote));
      case 'settings_save': return json_(saveSettings_(b.settings || {}));
      case 'upload': return json_(upload_(b.name, b.data));
    }
    return json_({error:'أمر غير معروف'});
  } catch (err) {
    return json_({error: String(err.message || err)});
  } finally { lock.releaseLock(); }
}

function addLead_(l) {
  const name = String(l.name||'').trim(), phone = String(l.phone||'').replace(/\s/g,'');
  if (name.length < 2 || !/^\+?\d{8,15}$/.test(phone)) return {error:'بيانات ناقصة'};
  const sh = SpreadsheetApp.getActive().getSheetByName(LEADS.sheet);
  const id = 'L' + Date.now().toString(36);
  const time = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm');
  const row = {id, time, name, phone, item:l.item, category:l.category, people:l.people, prefDate:l.prefDate, notes:l.notes, source:l.source||'الموقع', status:'جديد', adminNote:'', company:l.company||''};
  sh.appendRow(LEADS.fields.map(f => safe_(row[f[0]])));
  const mail = settings_().notify_email;
  if (mail) try { MailApp.sendEmail(mail, 'حجز جديد من موقع يلا إنجوي: ' + name, [l.company||'', name, phone, l.item, 'الأفراد: '+(l.people||''), l.prefDate||'', l.notes||''].join('\n')); } catch (e) {}
  return {ok:true};
}
function findRow_(sh, id) {
  if (sh.getLastRow() < 2) return -1;
  const ids = sh.getRange(2,1,sh.getLastRow()-1,1).getValues().map(r => String(r[0]));
  const i = ids.indexOf(String(id)); return i < 0 ? -1 : i + 2;
}
function saveItem_(col, item) {
  const def = SCHEMA[col]; if (!def || !item) return {error:'قسم غير معروف'};
  const sh = SpreadsheetApp.getActive().getSheetByName(def.sheet);
  if (!item.id) item.id = col.charAt(0) + Date.now().toString(36);
  const row = def.fields.map(f => f[0] === 'active' ? isOn_(item.active) : safe_(item[f[0]]));
  const r = findRow_(sh, item.id);
  if (r > 0) sh.getRange(r,1,1,row.length).setValues([row]); else sh.appendRow(row);
  return {ok:true, item};
}
function deleteItem_(col, id) {
  const def = SCHEMA[col]; if (!def) return {error:'قسم غير معروف'};
  const sh = SpreadsheetApp.getActive().getSheetByName(def.sheet);
  const r = findRow_(sh, id); if (r > 0) sh.deleteRow(r);
  return {ok:true};
}
function updateLead_(id, status, note) {
  const sh = SpreadsheetApp.getActive().getSheetByName(LEADS.sheet);
  const r = findRow_(sh, id); if (r < 0) return {error:'الطلب مش موجود'};
  if (STATUSES.indexOf(status) >= 0) sh.getRange(r, 11).setValue(status);
  sh.getRange(r, 12).setValue(safe_(note || ''));
  return {ok:true};
}
function saveSettings_(o) {
  const sh = SpreadsheetApp.getActive().getSheetByName(SETTINGS_SHEET);
  Object.keys(o).forEach(k => {
    const keys = sh.getLastRow() > 1 ? sh.getRange(2,1,sh.getLastRow()-1,1).getValues().map(r => r[0]) : [];
    const i = keys.indexOf(k);
    if (i >= 0) sh.getRange(i+2, 2).setValue(safe_(o[k])); else sh.appendRow([k, safe_(o[k]), '']);
  });
  return {ok:true};
}
function uploadFolder_() {
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty('FOLDER_ID');
  if (id) try { return DriveApp.getFolderById(id); } catch (e) {}
  const f = DriveApp.createFolder('صور موقع يلا إنجوي'); props.setProperty('FOLDER_ID', f.getId()); return f;
}
function upload_(name, dataUrl) {
  const m = String(dataUrl||'').match(/^data:(image\/[\w+.-]+);base64,(.+)$/);
  if (!m) return {error:'صورة غير صالحة'};
  const blob = Utilities.newBlob(Utilities.base64Decode(m[2]), m[1], name || 'image.jpg');
  const file = uploadFolder_().createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return {ok:true, url:'https://lh3.googleusercontent.com/d/' + file.getId()};
}
