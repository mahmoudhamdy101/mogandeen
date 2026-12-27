/**
 * سيرفر برنامج المجندين — Google Apps Script
 * بيحفظ البيانات في نفس الشيت ده، وبيدخّل كل مستخدم بالاسم والباسورد بتاعه.
 * متغيرش أي حاجة هنا. انسخ الكود كله زي ما هو.
 */
const SH_DATA = 'المجندين', SH_USERS = 'المستخدمين', SH_LOG = 'السجل';
const KEYS   = ['id','updatedAt','updatedBy','deleted','serial','police','name','enlist','qual','gov','markaz','birth','nid','blood','jiha','strike','weapon'];
const TITLES = ['id','آخر تعديل','عدّل بواسطة','محذوف','م','رقم الشرطة','الاسم بالكامل','تاريخ التجنيد','المؤهل الدراسي','المحافظة','المركز','تاريخ الميلاد','الرقم القومي','فصيلة الدم','الجهة','نوع الشطب','المنع من السلاح'];
const ROLE_AR = {admin:'مدير', editor:'تعديل', viewer:'مشاهدة'};
const ROLE_EN = {'مدير':'admin','تعديل':'editor','مشاهدة':'viewer'};
const TOKEN_DAYS = 30;

function doGet() { return out({ok:true, app:'mogandeen'}); }
function doPost(e) {
  let req;
  try { req = JSON.parse(e.postData.contents); } catch (x) { return out({ok:false, err:'طلب مش مفهوم'}); }
  try { return out(handle(req)); } catch (x) { return out({ok:false, err:String(x && x.message || x)}); }
}
function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function handle(q) {
  if (q.action === 'login') return login(q.user, q.pass);
  const me = auth(q.token);
  switch (q.action) {
    case 'pull':       return pull(me, Number(q.since) || 0);
    case 'push':       return push(me, q.changes || []);
    case 'changePass': return changePass(me, q.oldPass, q.newPass);
    case 'listUsers':  return listUsers(me);
    case 'saveUser':   return saveUser(me, q.u || {});
    case 'logout':     PropertiesService.getScriptProperties().deleteProperty('t_' + q.token); return {ok:true};
  }
  throw new Error('عملية مش معروفة');
}

/* ---------- الشيتات ---------- */
function sheet(name, titles) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.setRightToLeft(true);
    if (titles) {
      sh.getRange(1, 1, 1, titles.length).setValues([titles]).setFontWeight('bold').setBackground('#1d4ed8').setFontColor('#ffffff');
      sh.setFrozenRows(1);
      sh.getRange(1, 1, sh.getMaxRows(), titles.length).setNumberFormat('@');
    }
  }
  return sh;
}
function dataSheet()  { return sheet(SH_DATA, TITLES); }
function usersSheet() { return sheet(SH_USERS, ['اسم المستخدم','salt','hash','الصلاحية','مفعّل','اتعمل في']); }
function logSheet()   { return sheet(SH_LOG, ['الوقت','المستخدم','العملية','رقم الشرطة','الاسم']); }

/* ---------- المستخدمين ---------- */
function hashPass(salt, pass) {
  let h = salt + ':' + pass;
  for (let i = 0; i < 300; i++) {
    h = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, h, Utilities.Charset.UTF_8)
      .map(b => ('0' + (b & 255).toString(16)).slice(-2)).join('');
  }
  return h;
}
function readUsers() {
  const sh = usersSheet(), v = sh.getDataRange().getValues();
  return v.slice(1).map((r, i) => ({row: i + 2, user: String(r[0]).trim(), salt: String(r[1]), hash: String(r[2]),
    role: ROLE_EN[String(r[3]).trim()] || 'viewer', active: String(r[4]).trim() !== 'لا'})).filter(u => u.user);
}
function login(user, pass) {
  user = String(user || '').trim(); pass = String(pass || '');
  if (!user || !pass) throw new Error('اكتب اسم المستخدم والباسورد');
  const cache = CacheService.getScriptCache(), ck = 'fail_' + user;
  const fails = Number(cache.get(ck) || 0);
  if (fails >= 8) throw new Error('محاولات غلط كتير. استنى ربع ساعة وجرب تاني');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    let users = readUsers(), u = users.find(x => x.user === user);
    if (!users.length) {               // أول دخول خالص: أول مستخدم بيبقى المدير
      if (pass.length < 6) throw new Error('الباسورد لازم 6 حروف أو أرقام على الأقل');
      const salt = Utilities.getUuid();
      usersSheet().appendRow([user, salt, hashPass(salt, pass), 'مدير', 'نعم', new Date()]);
      u = {user, role: 'admin', active: true};
    } else if (!u || hashPass(u.salt, pass) !== u.hash) {
      cache.put(ck, String(fails + 1), 900);
      throw new Error('اسم المستخدم أو الباسورد غلط');
    }
    if (!u.active) throw new Error('الحساب ده موقوف. كلم المدير');
    cache.remove(ck);
    const token = Utilities.getUuid() + Utilities.getUuid().slice(0, 8);
    PropertiesService.getScriptProperties().setProperty('t_' + token, JSON.stringify({u: u.user, exp: Date.now() + TOKEN_DAYS * 864e5}));
    cleanTokens();
    return {ok: true, token, user: u.user, role: u.role, now: Date.now()};
  } finally { lock.releaseLock(); }
}
function auth(token) {
  const p = PropertiesService.getScriptProperties(), raw = token && p.getProperty('t_' + token);
  if (!raw) throw new Error('AUTH');
  const t = JSON.parse(raw);
  if (t.exp < Date.now()) { p.deleteProperty('t_' + token); throw new Error('AUTH'); }
  const u = readUsers().find(x => x.user === t.u);
  if (!u || !u.active) { p.deleteProperty('t_' + token); throw new Error('AUTH'); }
  return u;
}
function cleanTokens() {
  const p = PropertiesService.getScriptProperties(), all = p.getProperties(), now = Date.now();
  Object.keys(all).forEach(k => { if (k.indexOf('t_') === 0) { try { if (JSON.parse(all[k]).exp < now) p.deleteProperty(k); } catch (e) { p.deleteProperty(k); } } });
}
function changePass(me, oldPass, newPass) {
  if (String(newPass || '').length < 6) throw new Error('الباسورد الجديد لازم 6 على الأقل');
  if (hashPass(me.salt, String(oldPass || '')) !== me.hash) throw new Error('الباسورد الحالي غلط');
  const salt = Utilities.getUuid();
  usersSheet().getRange(me.row, 2, 1, 2).setValues([[salt, hashPass(salt, newPass)]]);
  return {ok: true};
}
function listUsers(me) {
  if (me.role !== 'admin') throw new Error('المدير بس');
  return {ok: true, users: readUsers().map(u => ({user: u.user, role: u.role, active: u.active}))};
}
function saveUser(me, x) {
  if (me.role !== 'admin') throw new Error('المدير بس');
  const name = String(x.user || '').trim(); if (!name) throw new Error('اكتب اسم المستخدم');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const users = readUsers(), u = users.find(y => y.user === name), sh = usersSheet();
    if (u && u.user === me.user && (x.active === false || (x.role && x.role !== 'admin'))) throw new Error('مينفعش توقف حسابك أو تشيل منه صلاحية المدير');
    if (!u) {
      if (String(x.pass || '').length < 6) throw new Error('الباسورد لازم 6 حروف أو أرقام على الأقل');
      const salt = Utilities.getUuid();
      sh.appendRow([name, salt, hashPass(salt, x.pass), ROLE_AR[x.role] || 'مشاهدة', 'نعم', new Date()]);
    } else {
      if (x.role) sh.getRange(u.row, 4).setValue(ROLE_AR[x.role] || 'مشاهدة');
      if (x.active !== undefined) sh.getRange(u.row, 5).setValue(x.active ? 'نعم' : 'لا');
      if (x.pass) { if (String(x.pass).length < 6) throw new Error('الباسورد لازم 6 على الأقل'); const salt = Utilities.getUuid(); sh.getRange(u.row, 2, 1, 2).setValues([[salt, hashPass(salt, x.pass)]]); }
    }
    return listUsers(me);
  } finally { lock.releaseLock(); }
}

/* ---------- البيانات ---------- */
function rowsAsObjects() {
  const sh = dataSheet(), n = sh.getLastRow();
  if (n < 2) return [];
  return sh.getRange(2, 1, n - 1, KEYS.length).getValues().map(r => { const o = {}; KEYS.forEach((k, i) => o[k] = r[i] === '' ? '' : String(r[i])); return o; });
}
function pull(me, since) {
  const now = Date.now();
  const rows = rowsAsObjects().filter(o => o.id && Number(o.updatedAt) > since).map(o => { o.updatedAt = Number(o.updatedAt); return o; });
  return {ok: true, now, rows, role: me.role};
}
function push(me, changes) {
  if (me.role === 'viewer') throw new Error('حسابك مشاهدة بس، مينفعش تعدّل');
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const sh = dataSheet(), n = sh.getLastRow();
    const vals = n >= 2 ? sh.getRange(2, 1, n - 1, KEYS.length).getValues() : [];
    const at = {}; vals.forEach((r, i) => { if (r[0]) at[String(r[0])] = i; });
    const now = Date.now(), log = [], added = [];
    changes.forEach((c, k) => {
      if (!c || !c.id) return;
      const t = now + k;                       // كل تعديل له وقت مختلف
      const row = KEYS.map(key => key === 'id' ? c.id : key === 'updatedAt' ? String(t) : key === 'updatedBy' ? me.user : key === 'deleted' ? (c.deleted ? '1' : '') : (c[key] == null ? '' : String(c[key])));
      if (c.deleted && typeof at[c.id] === 'number') { const old = vals[at[c.id]]; KEYS.forEach((key, i) => { if (i > 3) row[i] = String(old[i]); }); }
      let act;
      if (at[c.id] === undefined) { at[c.id] = 'n' + added.length; added.push(row); act = 'إضافة'; }
      else if (typeof at[c.id] === 'string') { added[Number(at[c.id].slice(1))] = row; act = 'إضافة'; }
      else { vals[at[c.id]] = row; act = 'تعديل'; }
      log.push([new Date(), me.user, c.deleted ? 'حذف' : act, row[5], row[6]]);
    });
    if (vals.length) sh.getRange(2, 1, vals.length, KEYS.length).setValues(vals);
    if (added.length) { const r0 = sh.getLastRow() + 1; sh.getRange(r0, 1, added.length, KEYS.length).setNumberFormat('@').setValues(added); }
    if (log.length) { const lg = logSheet(); lg.getRange(lg.getLastRow() + 1, 1, log.length, 5).setValues(log); }
    return {ok: true, now: now + changes.length, count: changes.length};
  } finally { lock.releaseLock(); }
}

/* لو حد عدّل في شيت المجندين بإيده، التعديل يوصل للموبايلات برضه */
function onEdit(e) {
  try {
    const sh = e.range.getSheet();
    if (sh.getName() !== SH_DATA || e.range.getRow() < 2 || e.range.getLastColumn() <= 4) return;
    const r0 = e.range.getRow(), n = e.range.getNumRows(), now = Date.now();
    const vals = [];
    for (let i = 0; i < n; i++) vals.push([String(now + i), 'الشيت']);
    sh.getRange(r0, 2, n, 2).setValues(vals);
  } catch (x) {}
}
