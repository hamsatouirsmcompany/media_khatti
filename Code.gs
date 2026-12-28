// ميديا خطى — الباك إند (Google Apps Script مربوط بالشيت)
const SHEETS = {
  Users: ['user','name','role','salt','hash','active'],
  Contacts: ['id','date','platform','type','handle','note','staff','status','reply','doneAt','sentAt','urgent'],
  Leads: ['id','date','staff','name','platform','details','status','lastFollow','next','log','phone'],
  Log: ['at','by','action','target']
};
const sheet = n => SpreadsheetApp.getActive().getSheetByName(n);
const now = () => new Date().toISOString();
const day = d => Utilities.formatDate(d ? new Date(d) : new Date(), 'Africa/Cairo', 'yyyy-MM-dd');
const safe = v => "'" + String(v == null ? '' : v).slice(0, 45000); // يمنع حقن المعادلات
const hash = (p, s) => Utilities.base64Encode(Utilities.computeDigest(
  Utilities.DigestAlgorithm.SHA_256, s + p, Utilities.Charset.UTF_8));
const memo = {}; // نسخة من الشيت جوه الطلب الواحد، بتتمسح بعد أي كتابة
function rows(n) {
  if (!memo[n]) {
    const v = sheet(n).getDataRange().getValues(), h = v.shift();
    memo[n] = v.map((r, i) => h.reduce((o, k, j) => (o[k] = String(r[j]), o), { _row: i + 2 }));
  }
  return memo[n].map(o => Object.assign({}, o));
}
function write(n, o) {
  const s = sheet(n), line = SHEETS[n].map(k => safe(o[k]));
  s.getRange(o._row || s.getLastRow() + 1, 1, 1, line.length).setValues([line]);
  delete memo[n];
}
function saveUser(user, name, role, pass) {
  const old = rows('Users').find(u => u.user === user), salt = Utilities.getUuid();
  if (old && old.role !== role) throw new Error('اسم المستخدم محجوز');
  write('Users', { _row: old && old._row, user, name, role, salt, hash: hash(pass, salt), active: old ? old.active : '' });
}
// شغّلها مرة واحدة من المحرر
function setup() {
  const ss = SpreadsheetApp.getActive();
  Object.keys(SHEETS).forEach(n => {
    const s = ss.getSheetByName(n) || ss.insertSheet(n);
    s.getRange(1, 1, 1, SHEETS[n].length).setValues([SHEETS[n]]); // الأعمدة الجديدة في الآخر، القديم زي ما هو
  });
  if (!rows('Users').some(u => u.user === 'admin')) {
    const pass = Utilities.getUuid().slice(0, 10);
    saveUser('admin', 'المدير', 'manager', pass);
    Logger.log('اليوزر: admin  |  الباسورد: ' + pass);
  }
}
// لو نسيت باسورد المدير: اكتب الجديد هنا، Save، Run مرة واحدة، وبعدين رجّع السطر زي ما كان
function resetAdmin() {
  const NEW_PASSWORD = 'MyPass123';
  saveUser('admin', 'المدير', 'manager', NEW_PASSWORD);
  CacheService.getScriptCache().remove('try_admin'); // يفك الحظر بعد المحاولات الغلط
}
function addMany(list) {
  if (!list.length) return;
  const s = sheet('Contacts'), at = s.getLastRow() + 1;
  s.getRange(at, 1, list.length, SHEETS.Contacts.length)
    .setValues(list.map(o => SHEETS.Contacts.map(k => safe(o[k]))));
  delete memo.Contacts;
}
function addLog(by, action, target) { write('Log', { at: now(), by, action, target }); }
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const q = JSON.parse(e.postData.contents);
    if (q.action !== 'get') lock.waitLock(20000); // القراءة مش بتقف في الطابور
    return out({ ok: true, data: handle(q) });
  } catch (err) {
    return out({ ok: false, error: /[\u0600-\u06FF]|^auth$/.test(err.message) ? err.message : 'حصل خطأ في السيرفر' });
  } finally { lock.releaseLock(); }
}
const out = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
function handle(q) {
  const cache = CacheService.getScriptCache();
  if (q.action === 'login') {
    const key = 'try_' + q.user, tries = Number(cache.get(key) || 0);
    if (tries >= 5) throw new Error('محاولات كتير، استنى 10 دقايق');
    const u = rows('Users').find(x => x.user === q.user);
    if (!u || u.active === '0' || hash(q.pass, u.salt) !== u.hash) {
      cache.put(key, String(tries + 1), 600);
      throw new Error('اليوزر أو الباسورد غلط');
    }
    const token = Utilities.getUuid();
    cache.put(token, u.user, 21600);
    addLog(u.user, 'دخول', '');
    return { token };
  }
  const me = rows('Users').find(u => u.user === cache.get(q.token));
  if (!me || me.active === '0') throw new Error('auth');
  if (q.action === 'logout') { cache.remove(q.token); return {}; }
  if (me.role === 'bot') {
    // الأداة تضيف من الموقع أو بـ import، ومش بتشوف أي بيانات
    const empty = { me: { user: me.user, name: me.name, role: me.role }, staff: [], names: {}, log: [], contacts: [], leads: [] };
    if (q.action === 'get') return empty;
    if (q.action === 'addContacts') {
      const key = c => [c.platform, c.type, c.handle, c.note].join('|');
      const pending = new Set(rows('Contacts').filter(c => c.status !== 'done').map(key));
      const list = (q.handles || []).slice(0, 200).map(handle => ({ id: Utilities.getUuid(), date: now(), platform: q.platform, type: q.type,
        handle, note: q.note || '', staff: '', status: 'new', sentAt: q.sentAt || now(), urgent: '1' })).filter(c => !pending.has(key(c)));
      addMany(list);
      addLog(me.user, 'addContacts', list.map(c => c.handle).join('، '));
      return empty;
    }
    if (q.action !== 'import') throw new Error('غير مسموح');
    const have = new Set(rows('Contacts').map(c => c.id));
    const fresh = (q.items || []).slice(0, 200).filter(i => i.id && i.handle && !have.has('x_' + i.id)
      && ['instagram', 'facebook'].includes(i.platform)
      && ['comment', 'message', 'story', 'reply'].includes(i.type));
    addMany(fresh.map(i => ({ id: 'x_' + i.id, date: now(), platform: i.platform,
      type: i.type === 'message' ? 'message' : 'comment', handle: String(i.handle).slice(0, 100),
      note: [i.type === 'story' ? 'رد على ستوري' : i.type === 'reply' ? 'رد على كومنت' : '', i.text, i.url].filter(Boolean).join('\n').slice(0, 1000),
      staff: '', status: 'new', sentAt: i.at || now(), urgent: '1' })));
    addLog(me.user, 'import', fresh.length + ' جديد');
    return { added: fresh.length };
  }
  const boss = me.role === 'manager';
  const mine = (n, id) => {
    const r = rows(n).find(x => x.id === id);
    if (!r || (!boss && r.staff !== me.user)) throw new Error('غير مسموح');
    return r;
  };
  const need = ok => { if (!ok) throw new Error('بيانات ناقصة أو غير مسموح'); };

  if (q.action === 'addStaff') {
    need(boss && q.user && q.name && String(q.pass).length >= 8);
    saveUser(q.user.trim(), q.name, q.bot ? 'bot' : 'staff', q.pass);
  } else if (q.action === 'addContacts') {
    if (!boss) q.staff = me.user;
    const urgent = boss && q.urgent ? '1' : '';
    need((q.staff || urgent) && q.handles.length);
    addMany(q.handles.slice(0, 200).map(handle => ({
      id: Utilities.getUuid(), date: now(), platform: q.platform, type: q.type,
      handle, note: q.note, staff: q.staff, status: 'new', sentAt: q.sentAt || now(), urgent })));
  } else if (q.action === 'done') {
    let c = rows('Contacts').find(x => x.id === q.id);
    if (!c || c.urgent !== '1') c = mine('Contacts', q.id);
    else if (c.status === 'done') throw new Error('زميلك رد عليه خلاص، دوس تحديث');
    else if (!boss) c.staff = me.user;
    need(String(q.reply || '').trim());
    write('Contacts', Object.assign(c, { status: 'done', reply: q.reply, doneAt: now() }));
  } else if (q.action === 'addLead') {
    need(q.name && q.platform);
    write('Leads', { id: Utilities.getUuid(), date: now(), staff: me.user, name: q.name,
      platform: q.platform, details: q.details, status: 'following', lastFollow: now(), next: q.next, phone: q.phone });
  } else if (q.action === 'lead') {
    const l = mine('Leads', q.id);
    need(['following', 'subscribed', 'lost'].includes(q.status));
    const log = JSON.parse(l.log || '[]');
    if (q.text) log.push({ at: now(), by: me.name, text: String(q.text).slice(0, 500) });
    write('Leads', Object.assign(l, { status: q.status, next: q.next, lastFollow: now(), log: JSON.stringify(log.slice(-60)) }));
  } else if (q.action === 'alert') {
    need(boss);
    write('Contacts', Object.assign(mine('Contacts', q.id), { urgent: q.on ? '1' : '' }));
  } else if (q.action === 'reopen') {
    write('Contacts', Object.assign(mine('Contacts', q.id), { status: 'new', doneAt: '' }));
  } else if (q.action === 'edit') {
    const fields = { Contacts: ['handle', 'note', 'reply'], Leads: ['name', 'details', 'phone'] }[q.sheet];
    need(fields && fields.includes(q.field) && String(q.value).trim());
    const r = mine(q.sheet, q.id);
    r[q.field] = q.value;
    write(q.sheet, r);
  } else if (q.action === 'remove') {
    need(boss && ['Contacts', 'Leads'].includes(q.sheet));
    sheet(q.sheet).deleteRow(mine(q.sheet, q.id)._row);
    delete memo[q.sheet];
  } else if (q.action === 'staffSet') {
    const u = rows('Users').find(x => x.user === q.user && x.role !== 'manager');
    need(boss && u);
    if (q.name) u.name = q.name;
    if (q.active !== undefined) u.active = q.active;
    write('Users', u);
  } else if (q.action === 'password') {
    need(hash(q.old, me.salt) === me.hash && String(q.pass).length >= 8);
    saveUser(me.user, me.name, me.role, q.pass);
  }
  if (q.action !== 'get') addLog(me.user, q.action, q.handles ? q.handles.join('، ') : q.id || q.user || q.name || '');
  const own = r => boss || r.staff === me.user;
  return {
    me: { user: me.user, name: me.name, role: me.role },
    staff: boss ? rows('Users').filter(u => u.role !== 'manager').map(u => ({ user: u.user, name: u.name, active: u.active, role: u.role })) : [],
    names: rows('Users').reduce((o, u) => (o[u.user] = u.name, o), {}),
    log: boss ? rows('Log').slice(-200).reverse() : [],
    contacts: rows('Contacts'), // كل الموظفين يشوفوا كل الردود، والتعديل لصاحبها بس
    leads: rows('Leads').filter(own).map(l => Object.assign(l, { due: l.status === 'following' && (l.next ? l.next <= day() : day(l.lastFollow) < day()) }))
  };
}
