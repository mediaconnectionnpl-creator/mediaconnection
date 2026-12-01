/**
 * Media Connection — backend (Google Apps Script + Google Sheets).
 * Bound to a Google Sheet (Extensions > Apps Script). All data checks happen here.
 * Helpers end with "_" so the browser cannot call them. Only api() and doGet() are public.
 */
var SHEETS = {
  Studios:  ['studioId','name','contact','phone','email','salt','hash','active','createdAt'],
  Staff:    ['staffId','name','role','email','salt','hash','active','createdAt','mustChange'],
  Projects: ['projectId','studioId','title','service','eventName','eventDate','priority','deadline','resolution','instructions','links','editorId','stage','total','clientUpdate','internalNotes','createdAt','updatedAt'],
  Payments: ['paymentId','projectId','amount','date','method','reference','createdAt'],
  Messages: ['msgId','projectId','fromRole','fromId','text','ts'],
  Portfolio:['itemId','type','title','category','url','thumb','active','createdAt'],
  AuditLog: ['ts','actor','action','detail']
};
var STAGES = ['New Project','Received','Footage Downloading','Footage Organized','Editing Started','Rough Cut Completed','Color Grading','Audio Editing','Quality Check','Client Preview','Revision','Final Export','Delivered','Completed'];
var DELIVERED_AT = 12;
// First-login password for the ADMIN account. It must be changed at the first login.
var DEFAULT_ADMIN_PASSWORD = 'MediaConnect@2026';
var SERVICES = ['Wedding Video Editing','Wedding Highlight Film','Cinematic Wedding Film','Wedding Teaser','Reels & Short-form Videos','Traditional Wedding Video','Event Video Editing','Corporate Video Editing','Photo Editing','Wedding Photo Retouching','Color Correction & Grading','Album Photo Selection & Design','Cinematic Slideshow','Other'];
var PRIORITIES = ['Normal','High','Urgent'];
var RESOLUTIONS = ['1080p','4K','Other'];
var ADMIN_ROLES = ['SuperAdmin','Admin','ProjectManager'];
var EDITOR_ROLES = ['VideoEditor','PhotoEditor'];
var LINK_HOSTS = /^(drive\.google\.com|docs\.google\.com|www\.youtube\.com|youtube\.com|youtu\.be|vimeo\.com|player\.vimeo\.com)$/;

function doGet() {
  try {
    return HtmlService.createHtmlOutputFromFile('Index').setTitle('Media Connection')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  } catch (e) {
    return json_({ ok: true, app: 'Media Connection API' });
  }
}
// Used when the website is hosted elsewhere (for example GitHub Pages).
function doPost(e) {
  var out;
  try {
    var b = JSON.parse(e.postData.contents);
    out = api(String(b.action || ''), b.token, b.payload);
  } catch (err) { out = { ok: false, error: 'Bad request.' }; }
  return json_(out);
}
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

/* ---------- sheet helpers ---------- */
function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }
function cell_(v) {
  if (Object.prototype.toString.call(v) !== '[object Date]') return v;
  var tz = Session.getScriptTimeZone();
  var t = Utilities.formatDate(v, tz, 'HH:mm');
  return Utilities.formatDate(v, tz, t === '00:00' ? 'yyyy-MM-dd' : "yyyy-MM-dd'T'HH:mm");
}
function rows_(name) {
  var v = ss_().getSheetByName(name).getDataRange().getValues(), h = v.shift();
  return v.map(function (r, i) { var o = { _row: i + 2 }; h.forEach(function (k, j) { o[k] = cell_(r[j]); }); return o; });
}
function line_(name, o) { return SHEETS[name].map(function (k) { return o[k] === undefined ? '' : o[k]; }); }
function add_(name, o) { ss_().getSheetByName(name).appendRow(line_(name, o)); }
function set_(name, o) { ss_().getSheetByName(name).getRange(o._row, 1, 1, SHEETS[name].length).setValues([line_(name, o)]); }
function nextId_(name, field, prefix, pad) {
  var max = 0;
  rows_(name).forEach(function (r) { var n = parseInt(String(r[field]).replace(/\D/g, '').slice(-pad), 10); if (n > max) max = n; });
  return prefix + ('0000000' + (max + 1)).slice(-pad);
}
function now_() { return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd'T'HH:mm:ss"); }
function log_(actor, action, detail) { try { add_('AuditLog', { ts: now_(), actor: actor, action: action, detail: detail }); } catch (e) {} }

/* ---------- security helpers ---------- */
function hash_(salt, pw) {
  var d = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + ':' + pw, Utilities.Charset.UTF_8);
  return d.map(function (b) { return ('0' + ((b + 256) % 256).toString(16)).slice(-2); }).join('');
}
function newSecret_() { return Utilities.getUuid().replace(/-/g, '').slice(0, 10); }
function text_(v, max, label, required) {
  v = String(v == null ? '' : v).trim();
  if (required && !v) throw new Error(label + ' is required.');
  if (v.length > max) throw new Error(label + ' is too long.');
  return v;
}
function pick_(v, list, label) {
  if (list.indexOf(v) < 0) throw new Error('Choose a valid ' + label + '.');
  return v;
}
function date_(v, label, required) {
  v = String(v || '').trim();
  if (!v && !required) return '';
  if (!/^\d{4}-\d{2}-\d{2}$/.test(v) || isNaN(new Date(v).getTime())) throw new Error(label + ' must be a valid date.');
  return v;
}
function url_(v, label) {
  v = String(v || '').trim();
  var m = /^https:\/\/([^\/\s?#]+)(\/\S*)?$/i.exec(v);
  if (!m) throw new Error(label + ' must be a full https:// link.');
  return v;
}
function session_(t) {
  if (!t) throw new Error('Please log in.');
  var v = CacheService.getScriptCache().get('s:' + t);
  if (!v) throw new Error('Session expired. Please log in again.');
  return JSON.parse(v);
}

/* ---------- views ---------- */
function staffMap_() { var m = {}; rows_('Staff').forEach(function (r) { m[r.staffId] = r; }); return m; }
function studioMap_() { var m = {}; rows_('Studios').forEach(function (r) { m[r.studioId] = r; }); return m; }
function paidMap_() {
  var m = {}, list = {};
  rows_('Payments').forEach(function (r) {
    m[r.projectId] = (m[r.projectId] || 0) + Number(r.amount || 0);
    (list[r.projectId] = list[r.projectId] || []).push({ date: r.date, amount: Number(r.amount), method: r.method, reference: r.reference });
  });
  return { sum: m, list: list };
}
function view_(p, role, staff, studios, pay) {
  var stage = Number(p.stage) || 0, total = Number(p.total) || 0, paid = pay.sum[p.projectId] || 0;
  var o = {
    projectId: p.projectId, title: p.title, service: p.service, eventName: p.eventName, eventDate: p.eventDate,
    priority: p.priority, deadline: p.deadline, resolution: p.resolution, links: p.links, instructions: p.instructions,
    stage: stage, stageName: STAGES[stage], progress: Math.round((stage + 1) / STAGES.length * 100),
    clientUpdate: p.clientUpdate, editorName: p.editorId && staff[p.editorId] ? staff[p.editorId].name : 'Not assigned yet',
    createdAt: p.createdAt
  };
  if (role !== 'editor') {
    o.total = total; o.paid = paid; o.balance = total - paid;
    o.payStatus = total > 0 && paid >= total ? 'Paid' : (paid > 0 ? 'Partial' : 'Unpaid');
    o.payments = pay.list[p.projectId] || [];
  }
  if (role !== 'studio') {
    o.internalNotes = p.internalNotes; o.editorId = p.editorId; o.studioId = p.studioId;
    o.studioName = studios[p.studioId] ? studios[p.studioId].name : p.studioId;
  }
  return o;
}
function projectFor_(s, id) {
  var p = rows_('Projects').filter(function (r) { return r.projectId === id; })[0];
  var denied = new Error('Project not found.');
  if (!p) throw denied;
  if (s.role === 'studio' && p.studioId !== s.id) throw denied;
  if (s.role === 'editor' && p.editorId !== s.id) throw denied;
  return p;
}
function mail_(to, subject, body) {
  try { if (to) MailApp.sendEmail(to, 'Media Connection: ' + subject, body); } catch (e) {}
}

/* ---------- API ---------- */
function api(action, token, p) {
  try {
    p = p || {};
    if (!Object.prototype.hasOwnProperty.call(ACTIONS, action)) throw new Error('Unknown action.');
    var a = ACTIONS[action], s = null;
    if (a.roles) {
      s = session_(token);
      if (a.roles.indexOf(s.role) < 0) throw new Error('Not allowed.');
      if (s.mustChange && action !== 'account.changePassword' && action !== 'logout') throw new Error('Change your password first.');
    }
    return { ok: true, data: a.run(s, p, token) };
  } catch (e) {
    return { ok: false, error: String(e && e.message ? e.message : e) };
  }
}

var ALL = ['studio', 'editor', 'admin'];
var ACTIONS = {
  'portfolio.list': { run: function () {
    return rows_('Portfolio').filter(function (r) { return r.active !== false; })
      .map(function (r) { return { type: r.type, title: r.title, category: r.category, url: r.url, thumb: r.thumb }; });
  } },

  'login': { run: function (s, p) {
    var kind = p.kind === 'staff' ? 'staff' : 'studio';
    var id = String(p.id || '').trim().toUpperCase(), pw = String(p.password || '');
    if (!id || !pw) throw new Error('Enter your ID and password.');
    var cache = CacheService.getScriptCache(), key = 'f:' + kind + ':' + id, n = Number(cache.get(key) || 0);
    if (n >= 5) throw new Error('Too many attempts. Try again in 15 minutes.');
    var sheet = kind === 'staff' ? 'Staff' : 'Studios', idf = kind === 'staff' ? 'staffId' : 'studioId';
    var u = rows_(sheet).filter(function (r) { return String(r[idf]).toUpperCase() === id; })[0];
    if (!u || u.active === false || String(u.active).toLowerCase() === 'false' || hash_(u.salt, pw) !== u.hash) {
      cache.put(key, String(n + 1), 900); log_(id, 'login_failed', kind);
      throw new Error('Wrong ID or password.');
    }
    cache.remove(key);
    var role = kind === 'studio' ? 'studio' : (ADMIN_ROLES.indexOf(u.role) >= 0 ? 'admin' : 'editor');
    var token = Utilities.getUuid() + Utilities.getUuid();
    var must = kind === 'staff' && u.mustChange === true;
    cache.put('s:' + token, JSON.stringify({ role: role, id: u[idf], staffRole: u.role || '', mustChange: must }), 21600);
    log_(u[idf], 'login', kind);
    return { token: token, mustChange: must };
  } },

  'logout': { roles: ALL, run: function (s, p, token) { CacheService.getScriptCache().remove('s:' + token); return true; } },

  'bootstrap': { roles: ALL, run: function (s) {
    var staff = staffMap_(), studios = studioMap_(), pay = paidMap_(), me, list = rows_('Projects');
    if (s.role === 'studio') { list = list.filter(function (r) { return r.studioId === s.id; }); me = { id: s.id, name: studios[s.id].name, role: 'studio' }; }
    else if (s.role === 'editor') { list = list.filter(function (r) { return r.editorId === s.id; }); me = { id: s.id, name: staff[s.id].name, role: 'editor' }; }
    else me = { id: s.id, name: staff[s.id].name, role: 'admin', staffRole: s.staffRole };
    var out = { me: me, stages: STAGES, services: SERVICES, priorities: PRIORITIES, resolutions: RESOLUTIONS,
      projects: list.reverse().map(function (r) { return view_(r, s.role, staff, studios, pay); }) };
    if (s.role === 'studio') {
      out.totals = out.projects.reduce(function (a, p) { a.total += p.total; a.paid += p.paid; return a; }, { total: 0, paid: 0 });
    }
    if (s.role === 'admin') {
      var all = out.projects, month = now_().slice(0, 7), done = all.filter(function (p) { return p.stage >= DELIVERED_AT; });
      var rev = 0; rows_('Payments').forEach(function (r) { if (String(r.date).slice(0, 7) === month) rev += Number(r.amount || 0); });
      var days = done.map(function (p) { var pr = list.filter(function (x) { return x.projectId === p.projectId; })[0]; return (new Date(pr.updatedAt) - new Date(pr.createdAt)) / 864e5; });
      out.stats = { projects: all.length, active: all.length - done.length, completed: done.length,
        pending: all.filter(function (p) { return p.stage <= 1; }).length, clients: Object.keys(studios).length, monthRevenue: rev,
        outstanding: all.reduce(function (a, p) { return a + (p.balance || 0); }, 0),
        avgDays: days.length ? Math.round(days.reduce(function (a, b) { return a + b; }, 0) / days.length * 10) / 10 : 0 };
      out.studios = Object.keys(studios).map(function (k) { return { studioId: k, name: studios[k].name, contact: studios[k].contact, phone: studios[k].phone, email: studios[k].email, active: studios[k].active !== false }; });
      out.editors = Object.keys(staff).filter(function (k) { return EDITOR_ROLES.indexOf(staff[k].role) >= 0 && staff[k].active !== false; }).map(function (k) { return { id: k, name: staff[k].name, role: staff[k].role }; });
      out.portfolio = rows_('Portfolio').map(function (r) { return { itemId: r.itemId, type: r.type, title: r.title, category: r.category, url: r.url }; });
      out.staffRoles = ADMIN_ROLES.concat(EDITOR_ROLES);
    }
    return out;
  } },

  'project.submit': { roles: ['studio'], run: function (s, p) {
    var links = String(p.links || '').split(/\s+/).filter(Boolean);
    if (links.length > 8) throw new Error('Add at most 8 links.');
    links = links.map(function (l) { return url_(l, 'Each link'); });
    var lock = LockService.getScriptLock(); lock.waitLock(10000);
    try {
      var o = { projectId: nextId_('Projects', 'projectId', 'MC-' + now_().slice(2, 4) + '-', 4), studioId: s.id,
        title: text_(p.eventName, 120, 'Event name', true) + ' — ' + pick_(p.service, SERVICES, 'service'),
        service: p.service, eventName: text_(p.eventName, 120, 'Event name', true), eventDate: date_(p.eventDate, 'Event date', false),
        priority: pick_(p.priority, PRIORITIES, 'priority'), deadline: date_(p.deadline, 'Deadline', true),
        resolution: pick_(p.resolution, RESOLUTIONS, 'resolution'), instructions: text_(p.instructions, 2000, 'Instructions', false),
        links: links.join('\n'), editorId: '', stage: 0, total: 0, clientUpdate: 'Project received. We will confirm shortly.', internalNotes: '',
        createdAt: now_(), updatedAt: now_() };
      add_('Projects', o); log_(s.id, 'project_submit', o.projectId);
      return { projectId: o.projectId };
    } finally { lock.releaseLock(); }
  } },

  'project.update': { roles: ['admin', 'editor'], run: function (s, p) {
    var pr = projectFor_(s, String(p.projectId)), before = pr.stage;
    var st = Number(p.stage); if (!(st >= 0 && st < STAGES.length)) throw new Error('Choose a valid stage.');
    pr.stage = st; pr.clientUpdate = text_(p.clientUpdate, 500, 'Client update', false); pr.internalNotes = text_(p.internalNotes, 2000, 'Internal notes', false);
    if (s.role === 'admin') {
      pr.priority = pick_(p.priority, PRIORITIES, 'priority'); pr.deadline = date_(p.deadline, 'Deadline', true);
      var total = Number(p.total); if (!(total >= 0) || total > 1e9) throw new Error('Enter a valid total.'); pr.total = total;
      if (p.editorId) { var ed = staffMap_()[p.editorId]; if (!ed || EDITOR_ROLES.indexOf(ed.role) < 0) throw new Error('Choose a valid editor.'); }
      pr.editorId = p.editorId || '';
    }
    pr.updatedAt = now_(); set_('Projects', pr); log_(s.id, 'project_update', pr.projectId + ' stage ' + before + '>' + st);
    if (st !== before) { var stu = studioMap_()[pr.studioId]; mail_(stu && stu.email, 'Project ' + pr.projectId + ' is now: ' + STAGES[st], pr.title + '\n\n' + pr.clientUpdate); }
    return true;
  } },

  'payment.add': { roles: ['admin'], run: function (s, p) {
    var pr = projectFor_(s, String(p.projectId)), amt = Number(p.amount);
    if (!(amt > 0) || amt > 1e9) throw new Error('Enter a valid amount.');
    add_('Payments', { paymentId: nextId_('Payments', 'paymentId', 'PAY-', 5), projectId: pr.projectId, amount: amt, date: date_(p.date, 'Payment date', true),
      method: text_(p.method, 40, 'Method', true), reference: text_(p.reference, 80, 'Reference', false), createdAt: now_() });
    log_(s.id, 'payment_add', pr.projectId + ' NPR ' + amt); return true;
  } },

  'chat.list': { roles: ALL, run: function (s, p) {
    var pr = projectFor_(s, String(p.projectId)), staff = staffMap_(), studios = studioMap_();
    return rows_('Messages').filter(function (m) { return m.projectId === pr.projectId; }).map(function (m) {
      var who = m.fromRole === 'studio' ? studios[m.fromId] : staff[m.fromId];
      return { mine: m.fromId === s.id, name: who ? who.name : m.fromRole, text: m.text, ts: m.ts };
    });
  } },

  'chat.send': { roles: ALL, run: function (s, p) {
    var pr = projectFor_(s, String(p.projectId)), t = text_(p.text, 1000, 'Message', true);
    add_('Messages', { msgId: nextId_('Messages', 'msgId', 'M-', 7), projectId: pr.projectId, fromRole: s.role, fromId: s.id, text: t, ts: now_() });
    if (s.role !== 'studio') { var stu = studioMap_()[pr.studioId]; mail_(stu && stu.email, 'New message on ' + pr.projectId, t); }
    return true;
  } },

  'studio.create': { roles: ['admin'], run: function (s, p) {
    var pw = newSecret_(), salt = Utilities.getUuid(), lock = LockService.getScriptLock(); lock.waitLock(10000);
    try {
      var id = nextId_('Studios', 'studioId', 'MC-S', 3);
      add_('Studios', { studioId: id, name: text_(p.name, 100, 'Studio name', true), contact: text_(p.contact, 100, 'Contact person', false), phone: text_(p.phone, 30, 'Phone', false),
        email: text_(p.email, 120, 'Email', false), salt: salt, hash: hash_(salt, pw), active: true, createdAt: now_() });
      log_(s.id, 'studio_create', id); return { studioId: id, password: pw };
    } finally { lock.releaseLock(); }
  } },

  'studio.resetPassword': { roles: ['admin'], run: function (s, p) {
    var u = rows_('Studios').filter(function (r) { return r.studioId === p.studioId; })[0]; if (!u) throw new Error('Studio not found.');
    var pw = newSecret_(); u.salt = Utilities.getUuid(); u.hash = hash_(u.salt, pw); set_('Studios', u); log_(s.id, 'studio_reset', u.studioId);
    return { studioId: u.studioId, password: pw };
  } },

  'staff.create': { roles: ['admin'], run: function (s, p) {
    if (s.staffRole !== 'SuperAdmin') throw new Error('Only a Super Admin can add staff.');
    var role = pick_(p.role, ADMIN_ROLES.concat(EDITOR_ROLES), 'role'), pw = newSecret_(), salt = Utilities.getUuid(), lock = LockService.getScriptLock(); lock.waitLock(10000);
    try {
      var id = nextId_('Staff', 'staffId', 'ST-', 3);
      add_('Staff', { staffId: id, name: text_(p.name, 100, 'Name', true), role: role, email: text_(p.email, 120, 'Email', false), salt: salt, hash: hash_(salt, pw), active: true, createdAt: now_() });
      log_(s.id, 'staff_create', id); return { staffId: id, password: pw };
    } finally { lock.releaseLock(); }
  } },

  'account.changePassword': { roles: ALL, run: function (s, p, token) {
    var sheet = s.role === 'studio' ? 'Studios' : 'Staff', f = s.role === 'studio' ? 'studioId' : 'staffId', np = String(p.newPassword || '');
    if (np.length < 8) throw new Error('New password must be at least 8 characters.');
    var u = rows_(sheet).filter(function (r) { return r[f] === s.id; })[0];
    if (hash_(u.salt, String(p.oldPassword || '')) !== u.hash) throw new Error('Current password is wrong.');
    if (np === String(p.oldPassword)) throw new Error('Choose a different password.');
    u.salt = Utilities.getUuid(); u.hash = hash_(u.salt, np); u.mustChange = false; set_(sheet, u); log_(s.id, 'password_change', '');
    CacheService.getScriptCache().put('s:' + token, JSON.stringify({ role: s.role, id: s.id, staffRole: s.staffRole, mustChange: false }), 21600);
    return true;
  } },

  'portfolio.add': { roles: ['admin'], run: function (s, p) {
    var type = pick_(p.type, ['photo', 'video'], 'type'), url = url_(p.url, 'Link'), host = /^https:\/\/([^\/]+)/i.exec(url)[1].toLowerCase();
    if (!LINK_HOSTS.test(host)) throw new Error('Use a Google Drive, YouTube or Vimeo link.');
    var m = /\/d\/([\w-]+)|[?&]id=([\w-]+)/.exec(url), thumb = type === 'photo' && m ? 'https://drive.google.com/thumbnail?id=' + (m[1] || m[2]) + '&sz=w800' : '';
    add_('Portfolio', { itemId: nextId_('Portfolio', 'itemId', 'P-', 4), type: type, title: text_(p.title, 100, 'Title', true), category: text_(p.category, 50, 'Category', false), url: url, thumb: thumb, active: true, createdAt: now_() });
    log_(s.id, 'portfolio_add', p.title); return true;
  } },

  'portfolio.remove': { roles: ['admin'], run: function (s, p) {
    var r = rows_('Portfolio').filter(function (x) { return x.itemId === p.itemId; })[0]; if (!r) throw new Error('Item not found.');
    r.active = false; set_('Portfolio', r); log_(s.id, 'portfolio_remove', r.itemId); return true;
  } }
};

/* ---------- setup & backup (run setup once from the editor) ---------- */
function setup() {
  var book = ss_();
  Object.keys(SHEETS).forEach(function (n) {
    var sh = book.getSheetByName(n) || book.insertSheet(n);
    if (sh.getLastRow() === 0) { sh.appendRow(SHEETS[n]); sh.setFrozenRows(1); }
    else if (sh.getLastColumn() < SHEETS[n].length) { sh.getRange(1, 1, 1, SHEETS[n].length).setValues([SHEETS[n]]); }
  });
  var props = PropertiesService.getScriptProperties(), pw = props.getProperty('ADMIN_PASSWORD');
  if (!rows_('Staff').length) {
    var salt = Utilities.getUuid(), own = !!pw;
    add_('Staff', { staffId: 'ADMIN', name: 'Super Admin', role: 'SuperAdmin', email: '', salt: salt, hash: hash_(salt, pw || DEFAULT_ADMIN_PASSWORD), active: true, createdAt: now_(), mustChange: !own });
    if (own) props.deleteProperty('ADMIN_PASSWORD');
  }
  var has = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'dailyBackup'; });
  if (!has) ScriptApp.newTrigger('dailyBackup').timeBased().everyDays(1).atHour(2).create();
  return 'Setup complete. Staff rows: ' + rows_('Staff').length;
}
function dailyBackup() {
  var props = PropertiesService.getScriptProperties(), last = Number(props.getProperty('LAST_BACKUP') || 0);
  if (Date.now() - last < 36e5) return;
  props.setProperty('LAST_BACKUP', String(Date.now()));
  var f = DriveApp.getFileById(ss_().getId()), id = props.getProperty('BACKUP_FOLDER_ID');
  var name = 'MediaConnection backup ' + now_().slice(0, 10);
  if (id) f.makeCopy(name, DriveApp.getFolderById(id)); else f.makeCopy(name);
}
