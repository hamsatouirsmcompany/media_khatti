// ميديا خطى — الباك إند (Google Apps Script مربوط بالشيت)
const SHEETS = {
  Users: ['user','name','role','salt','hash'],
  Contacts: ['id','date','platform','type','handle','note','staff','status','reply','doneAt'],
  Leads: ['id','date','staff','name','platform','details','status','lastFollow']
};
const sheet = n => SpreadsheetApp.getActive().getSheetByName(n);
const now = () => new Date().toISOString();
const day = d => Utilities.formatDate(d ? new Date(d) : new Date(), 'Africa/Cairo', 'yyyy-MM-dd');
const safe = v => "'" + String(v == null ? '' : v).slice(0, 2000); // يمنع حقن المعادلات
const hash = (p, s) => Utilities.base64Encode(Utilities.computeDigest(
  Utilities.DigestAlgorithm.SHA_256, s + p, Utilities.Charset.UTF_8));
function rows(n) {
  const v = sheet(n).getDataRange().getValues(), h = v.shift();
  return v.map((r, i) => h.reduce((o, k, j) => (o[k] = String(r[j]), o), { _row: i + 2 }));
}
function write(n, o) {
  const s = sheet(n), line = SHEETS[n].map(k => safe(o[k]));
  s.getRange(o._row || s.getLastRow() + 1, 1, 1, line.length).setValues([line]);
}
function saveUser(user, name, role, pass) {
  const old = rows('Users').find(u => u.user === user), salt = Utilities.getUuid();
  if (old && old.role !== role) throw new Error('اسم المستخدم محجوز');
  write('Users', { _row: old && old._row, user, name, role, salt, hash: hash(pass, salt) });
}
// شغّلها مرة واحدة من المحرر
function setup() {
  const ss = SpreadsheetApp.getActive();
  Object.keys(SHEETS).forEach(n => {
    const s = ss.getSheetByName(n) || ss.insertSheet(n);
    if (!s.getLastRow()) s.appendRow(SHEETS[n]);
  });
  if (!rows('Users').some(u => u.user === 'admin')) {
    const pass = Utilities.getUuid().slice(0, 10);
    saveUser('admin', 'المدير', 'manager', pass);
    Logger.log('اليوزر: admin  |  الباسورد: ' + pass);
  }
}
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const q = JSON.parse(e.postData.contents);
    return out({ ok: true, data: handle(q) });
  } catch (err) {
    return out({ ok: false, error: err.message });
  } finally { lock.releaseLock(); }
}
const out = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
function handle(q) {
  const cache = CacheService.getScriptCache();
  if (q.action === 'login') {
    const key = 'try_' + q.user, tries = Number(cache.get(key) || 0);
    if (tries >= 5) throw new Error('محاولات كتير، استنى 10 دقايق');
    const u = rows('Users').find(x => x.user === q.user);
    if (!u || hash(q.pass, u.salt) !== u.hash) {
      cache.put(key, String(tries + 1), 600);
      throw new Error('اليوزر أو الباسورد غلط');
    }
    const token = Utilities.getUuid();
    cache.put(token, u.user, 21600);
    return { token };
  }
  const me = rows('Users').find(u => u.user === cache.get(q.token));
  if (!me) throw new Error('auth');
  const boss = me.role === 'manager';
  const mine = (n, id) => {
    const r = rows(n).find(x => x.id === id);
    if (!r || (!boss && r.staff !== me.user)) throw new Error('غير مسموح');
    return r;
  };
  const need = ok => { if (!ok) throw new Error('بيانات ناقصة أو غير مسموح'); };

  if (q.action === 'addStaff') {
    need(boss && q.user && q.name && String(q.pass).length >= 6);
    saveUser(q.user.trim(), q.name, 'staff', q.pass);
  } else if (q.action === 'addContacts') {
    need(boss && q.staff && q.handles.length);
    q.handles.slice(0, 200).forEach(handle => write('Contacts', {
      id: Utilities.getUuid(), date: now(), platform: q.platform, type: q.type,
      handle, note: q.note, staff: q.staff, status: 'new' }));
  } else if (q.action === 'done') {
    const c = mine('Contacts', q.id);
    write('Contacts', Object.assign(c, { status: 'done', reply: q.reply, doneAt: now() }));
  } else if (q.action === 'addLead') {
    need(q.name && q.platform);
    write('Leads', { id: Utilities.getUuid(), date: now(), staff: me.user, name: q.name,
      platform: q.platform, details: q.details, status: 'following', lastFollow: now() });
  } else if (q.action === 'lead') {
    const l = mine('Leads', q.id);
    write('Leads', Object.assign(l, { status: q.status === 'subscribed' ? 'subscribed' : 'following',
      details: q.details, lastFollow: now() }));
  }
  const own = r => boss || r.staff === me.user;
  return {
    me: { user: me.user, name: me.name, role: me.role },
    staff: boss ? rows('Users').filter(u => u.role === 'staff').map(u => ({ user: u.user, name: u.name })) : [],
    contacts: rows('Contacts').filter(own),
    leads: rows('Leads').filter(own).map(l => Object.assign(l, { due: l.status === 'following' && day(l.lastFollow) < day() }))
  };
}
