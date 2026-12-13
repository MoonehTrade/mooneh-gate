/*
 * مونة · حركة المركبات — طبقة البيانات
 * تسجيل الدخول بحساب Microsoft، والبيانات على قوائم SharePoint عبر Microsoft Graph.
 * لا تعدّل هذا الملف؛ الإعدادات في config.js وفي قائمة GateSettings.
 */
(function () {
  'use strict';

  const CFG = window.GATE_CONFIG || {};
  const TEST = window.GATE_TEST || null;
  const GRAPH = 'https://graph.microsoft.com/v1.0';
  const SCOPES = ['User.Read', 'Sites.ReadWrite.All'];
  const SETUP_SCOPES = ['User.Read', 'Sites.Manage.All'];

  const HANGARS = [
    { id: 1, name: 'مونة 1', ramps: 8, full: true },
    { id: 2, name: 'مونة 2', ramps: 8, full: false },
    { id: 3, name: 'مونة 3', ramps: 6, full: true },
    { id: 4, name: 'مونة 4', ramps: 6, full: true },
    { id: 5, name: 'مونة 5', ramps: 6, full: false }
  ];
  const PURPOSES = ['تحميل', 'تنزيل', 'تنزيل + تحميل', 'نقل داخلي'];
  const TRANSFER = 'نقل داخلي', BOTH = 'تنزيل + تحميل';
  const MOVES = ['تحميل', 'تنزيل'];
  const DEFAULT_UNITS = ['طبالي', 'كراتين', 'حبات'];
  const ROLES = { gate: 'البوابة', hangar1: 'مونة 1', hangar3: 'مونة 3', hangar4: 'مونة 4', manager: 'مدير الأمن', viewer: 'الإدارة', admin: 'مسؤول النظام' };

  // تعريف القوائم: [الاسم الداخلي، النوع، مفهرس، الاسم الظاهر]
  const LISTS = {
    visits: { name: 'GateVisits', title: 'رقم السيارة', cols: [
      ['Driver', 'text', 0, 'السائق'], ['Customer', 'text', 0, 'العميل'], ['FirstHangar', 'number', 0, 'الهنجر الأول'],
      ['Purpose', 'text', 0, 'الغاية'], ['Category', 'text', 0, 'الصنف الرئيسي'], ['Notes', 'text', 0, 'ملاحظات'],
      ['Arrival', 'dateTime', 1, 'وقت الوصول'], ['Exit', 'dateTime', 1, 'وقت الخروج'], ['Status', 'text', 1, 'الحالة'],
      ['Loc', 'text', 0, 'رمز الموقع'], ['ArrivalBy', 'text', 0, 'سجّل الوصول'], ['ExitBy', 'text', 0, 'سجّل الخروج'],
      ['NoOp', 'text', 0, 'سبب عدم العملية'], ['NoOpNote', 'text', 0, 'ملاحظة عدم العملية']] },
    stops: { name: 'GateStops', title: 'المحطة', cols: [
      ['VisitId', 'number', 1, 'رقم الزيارة'], ['Plate', 'text', 0, 'رقم السيارة'], ['Hangar', 'number', 1, 'الهنجر'],
      ['Ramp', 'number', 0, 'الرمبة'], ['Customer', 'text', 0, 'العميل'], ['Park', 'dateTime', 1, 'وقت الاصطفاف'],
      ['Depart', 'dateTime', 0, 'وقت المغادرة'], ['Next', 'text', 0, 'الوجهة التالية'], ['Open', 'text', 1, 'على الرمبة'],
      ['ParkBy', 'text', 0, 'سجّل الاصطفاف'], ['DepartBy', 'text', 0, 'سجّل المغادرة'],
      ['NoOp', 'text', 0, 'سبب عدم العملية'], ['NoOpNote', 'text', 0, 'ملاحظة عدم العملية']] },
    lines: { name: 'GateLines', title: 'الغرفة', cols: [
      ['StopId', 'number', 1, 'رقم المحطة'], ['VisitId', 'number', 1, 'رقم الزيارة'], ['Plate', 'text', 0, 'رقم السيارة'],
      ['Hangar', 'number', 0, 'الهنجر'], ['Customer', 'text', 0, 'العميل'], ['Qty', 'number', 0, 'العدد'],
      ['Unit', 'text', 0, 'النوع'], ['Move', 'text', 0, 'الحركة'], ['Time', 'dateTime', 1, 'الوقت']] },
    options: { name: 'GateOptions', title: 'القيمة', cols: [['Kind', 'text', 1, 'النوع']] },
    users: { name: 'GateUsers', title: 'الإيميل', cols: [['Role', 'text', 0, 'الصلاحية'], ['FullName', 'text', 0, 'الاسم']] },
    settings: { name: 'GateSettings', title: 'الإعداد', cols: [['Value', 'text', 0, 'القيمة']] },
    guests: { name: 'GateGuests', title: 'اسم الزائر', cols: [
      ['Company', 'text', 0, 'الجهة'], ['Dept', 'text', 0, 'القسم'], ['Host', 'text', 0, 'المسؤول'], ['Purpose', 'text', 0, 'سبب الزيارة'],
      ['Plate', 'text', 0, 'رقم السيارة'], ['Companions', 'number', 0, 'المرافقين'], ['In', 'dateTime', 1, 'وقت الدخول'],
      ['Out', 'dateTime', 1, 'وقت الخروج'], ['Status', 'text', 1, 'الحالة'], ['InBy', 'text', 0, 'سجّل الدخول'], ['OutBy', 'text', 0, 'سجّل الخروج']] },
    emps: { name: 'GateEmployees', title: 'اسم الموظف', cols: [
      ['EmpNo', 'text', 0, 'الرقم الوظيفي'], ['Dept', 'text', 0, 'القسم'], ['ShiftType', 'text', 0, 'نوع الدوام'], ['Active', 'text', 0, 'فعّال']] },
    attend: { name: 'GateAttend', title: 'اسم الموظف', cols: [
      ['EmpId', 'number', 1, 'رقم الموظف الداخلي'], ['EmpNo', 'text', 0, 'الرقم الوظيفي'], ['Dept', 'text', 0, 'القسم'], ['Kind', 'text', 0, 'الحركة'],
      ['Time', 'dateTime', 1, 'الوقت'], ['ShiftDay', 'text', 1, 'يوم الوردية'], ['Shift', 'text', 0, 'الوردية'], ['Reason', 'text', 0, 'السبب'],
      ['Mins', 'number', 0, 'الدقائق'], ['Note', 'text', 0, 'ملاحظة'], ['By', 'text', 0, 'سجّلها']] },
    log: { name: 'GateLog', title: 'العملية', cols: [
      ['Device', 'text', 0, 'الجهاز'], ['By', 'text', 0, 'المستخدم'], ['Details', 'note', 0, 'التفاصيل'],
      ['Time', 'dateTime', 1, 'الوقت'], ['VisitId', 'number', 1, 'رقم الزيارة']] }
  };

  const SETTINGS_DEFAULTS = [
    ['تنبيه الانتظار قبل الرمبة (دقيقة)', '30'], ['تنبيه البقاء على الرمبة (دقيقة)', '120'],
    ['تنبيه عدم الخروج بعد الانتهاء (دقيقة)', '30'], ['تنبيه التنقل بين الهناجر (دقيقة)', '30'],
    ['تنبيه توقف التابلت (دقيقة)', '60'], ['بداية الدوام', '7:30 ص'], ['نهاية الدوام', '4:30 م'],
    ['إيقاف التسجيل من', '11:55 م'], ['إيقاف التسجيل إلى', '12:05 ص'],
    ['وردية الأمن الليلية من', '4:00 م'], ['وردية الأمن الليلية إلى', '7:00 ص'],
    ['وردية الصيانة الليلية من', '4:00 م'], ['وردية الصيانة الليلية إلى', '8:00 ص'],
    ['أيام العطلة الأسبوعية', 'الجمعة، السبت'], ['الزيارة الطويلة (ساعة)', '4']
  ];
  const NOOP_REASONS = ['البضاعة غير جاهزة', 'نقص بالأوراق أو المستندات', 'رفض استلام: بضاعة تالفة أو مخالفة', 'حرارة غير مطابقة', 'موعد خاطئ أو هنجر خاطئ', 'طلب العميل', 'أخرى'];
  const GUEST_PURPOSES = ['زائر', 'اجتماع', 'صيانة', 'توريد', 'مقابلة عمل', 'أخرى'];
  const DEFAULT_DEPTS = ['العمليات - ياسر مهيزع', 'المالية - رافت ضمره', 'الأمن - رائد العمري', 'الصيانة والتبريد - طارق الصياد',
    'الإدارة - عدي أبو شهاب & نادر الشريف', 'المبيعات - نادر الشريف & ياسر مهيزع', 'الجودة - جنا أبو شهاب'];
  const SHIFT_TYPES = ['شركة', 'أمن', 'صيانة'];
  const ATT_REASONS = ['تأخير', 'مغادرة', 'مغادرة عمل'];

  // ===================== أدوات عامة =====================

  const pad = function (n) { return ('0' + n).slice(-2); };
  function digits(s) {
    return String(s == null ? '' : s)
      .replace(/[٠-٩]/g, function (c) { return String(c.charCodeAt(0) - 0x0660); })
      .replace(/[۰-۹]/g, function (c) { return String(c.charCodeAt(0) - 0x06F0); });
  }
  function txt(v, max) { return String(v == null ? '' : v).replace(/\s+/g, ' ').trim().slice(0, max || 120); }
  function plate(p) { return digits(p).replace(/\s+/g, '').replace(/[–—_/]/g, '-').toUpperCase().slice(0, 20); }
  function ms(v) { return v ? new Date(v).getTime() : 0; }
  function iso(d) { return new Date(d).toISOString(); }
  function dayKey(v) { const d = new Date(v); return d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate()); }
  function dayStart(key) { const p = key.split('-'); return new Date(+p[0], +p[1] - 1, +p[2]).getTime(); }
  function todayStart() { return dayStart(dayKey(Date.now())); }
  function t12(v) { const d = new Date(v), h = d.getHours(); return (h % 12 || 12) + ':' + pad(d.getMinutes()) + ' ' + (h < 12 ? 'ص' : 'م'); }
  function dm(v) { const d = new Date(v); return pad(d.getDate()) + '/' + pad(d.getMonth() + 1) + ' ' + t12(v); }
  function full(v) { const d = new Date(v); return pad(d.getDate()) + '/' + pad(d.getMonth() + 1) + '/' + d.getFullYear() + ' ' + t12(v); }
  function show(v) { return v instanceof Date || (typeof v === 'string' && /^\d{4}-\d{2}-\d{2}T/.test(v)) ? full(v) : (v == null ? '' : String(v)); }
  function m12(min) { const h = Math.floor(min / 60) % 24, m = min % 60; return (h % 12 || 12) + ':' + pad(m) + ' ' + (h < 12 ? 'ص' : 'م'); }
  function minsBetween(a, b) { return Math.max(0, Math.round((b - a) / 60000)); }
  function fmtMins(m) { return m == null ? '—' : (m < 60 ? m + ' د' : Math.floor(m / 60) + ' س ' + (m % 60) + ' د'); }
  function localIso(v) { if (!v) return ''; const d = new Date(v); return d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate()) + 'T' + pad(d.getHours()) + ':' + pad(d.getMinutes()); }
  function parseLocal(s, label) {
    s = String(s || '').trim();
    if (!s) return null;
    const m = s.match(/^(\d{4})-(\d{2})-(\d{2})T(\d{2}):(\d{2})$/);
    if (!m) throw new Error('صيغة الوقت غير صحيحة: ' + label);
    return new Date(+m[1], +m[2] - 1, +m[3], +m[4], +m[5]);
  }
  function minutesOfDay(v, d) {
    const s = digits(v || '').toLowerCase();
    const m = s.match(/(\d{1,2})[:.](\d{2})/);
    if (!m) return d;
    let h = Number(m[1]) % 24;
    if (/م|pm|مساء/.test(s) && h < 12) h += 12;
    if (/ص|am|صباح/.test(s) && h === 12) h = 0;
    return h * 60 + Number(m[2]);
  }
  function num(v, d) { const n = Number(digits(v)); return isFinite(n) && n > 0 ? n : d; }
  function hangar(id) { const h = HANGARS.filter(function (x) { return x.id === Number(id); })[0]; if (!h) throw new Error('رقم الهنجر غير صحيح.'); return h; }
  function hName(id) { return hangar(id).name; }
  function q(s) { return "'" + String(s).replace(/'/g, "''") + "'"; }
  function F(name) { return 'fields/' + name; }

  // ===================== تسجيل الدخول =====================

  let msalApp = null, account = null, user = null, siteId = null;
  const listIds = {};

  async function signIn() {
    if (TEST) { account = { username: TEST.email, name: TEST.name || TEST.email }; return account; }
    if (!window.msal) throw new Error('تعذّر تحميل مكتبة تسجيل الدخول. تأكد من الاتصال بالإنترنت.');
    if (!CFG.clientId || !CFG.tenantId) throw new Error('ملف config.js غير مكتمل: clientId و tenantId مطلوبان.');
    msalApp = new msal.PublicClientApplication({
      auth: { clientId: CFG.clientId, authority: 'https://login.microsoftonline.com/' + CFG.tenantId, redirectUri: location.origin + location.pathname },
      cache: { cacheLocation: 'localStorage' }
    });
    await msalApp.initialize();
    const res = await msalApp.handleRedirectPromise();
    if (res && res.state && res.state !== location.search) history.replaceState(null, '', location.pathname + res.state);
    account = res ? res.account : (msalApp.getAllAccounts()[0] || null);
    if (!account) {
      await msalApp.loginRedirect({ scopes: SCOPES, state: location.search, prompt: 'select_account' });
      return null;
    }
    return account;
  }

  async function signOut() {
    if (TEST) return;
    await msalApp.logoutRedirect({ account: account, postLogoutRedirectUri: location.origin + location.pathname + location.search });
  }

  async function token(scopes) {
    if (TEST) return 'test';
    const req = { scopes: scopes || SCOPES, account: account };
    try { return (await msalApp.acquireTokenSilent(req)).accessToken; }
    catch (e) {
      await msalApp.acquireTokenRedirect(Object.assign({ state: location.search }, req));
      throw new Error('جارٍ تجديد تسجيل الدخول…');
    }
  }

  async function graph(method, path, body, scopes, retry) {
    const t = await token(scopes);
    const r = await fetch(path.indexOf('http') === 0 ? path : GRAPH + path, {
      method: method,
      headers: { Authorization: 'Bearer ' + t, 'Content-Type': 'application/json', Prefer: 'HonorNonIndexedQueriesWarningMayFailRandomly' },
      body: body ? JSON.stringify(body) : undefined
    });
    if ((r.status === 429 || r.status === 503) && !retry) {
      await new Promise(function (res) { setTimeout(res, 1500); });
      return graph(method, path, body, scopes, true);
    }
    if (r.status === 204) return null;
    const j = await r.json().catch(function () { return {}; });
    if (!r.ok) {
      const msg = (j.error && j.error.message) || ('HTTP ' + r.status);
      if (r.status === 401 || r.status === 403) throw new Error('لا توجد صلاحية على موقع البوابة في SharePoint (' + msg + ')');
      if (r.status === 404) throw new Error('غير موجود في SharePoint: ' + msg);
      throw new Error('خطأ من SharePoint: ' + msg);
    }
    return j;
  }

  async function site(scopes) {
    if (siteId) return siteId;
    if (!CFG.siteHost || !CFG.sitePath) throw new Error('ملف config.js غير مكتمل: siteHost و sitePath مطلوبان.');
    const s = await graph('GET', '/sites/' + CFG.siteHost + ':' + CFG.sitePath + '?$select=id', null, scopes);
    siteId = s.id;
    return siteId;
  }

  async function listId(k, scopes) {
    if (listIds[k]) return listIds[k];
    const sid = await site(scopes);
    const r = await graph('GET', '/sites/' + sid + "/lists?$filter=displayName eq " + q(LISTS[k].name) + '&$select=id,displayName', null, scopes);
    if (!r.value || !r.value.length) throw new Error('القائمة ' + LISTS[k].name + ' غير موجودة. افتح صفحة الإعداد (?s=setup) أولاً.');
    listIds[k] = r.value[0].id;
    return listIds[k];
  }

  async function safeItems(k, filter) {
    try { return await items(k, filter); } catch (e) { if (/غير موجودة/.test(e.message)) return []; throw e; }
  }

  function mapItem(it) { const f = Object.assign({}, it.fields || {}); f.id = Number(it.id); return f; }

  async function items(k, filter) {
    const lid = await listId(k);
    let url = GRAPH + '/sites/' + siteId + '/lists/' + lid + '/items?$expand=fields&$top=999' + (filter ? '&$filter=' + encodeURIComponent(filter) : '');
    const out = [];
    while (url) {
      const r = await graph('GET', url);
      (r.value || []).forEach(function (it) { out.push(mapItem(it)); });
      url = r['@odata.nextLink'] || null;
    }
    return out;
  }

  async function item(k, id) {
    const lid = await listId(k);
    try { return mapItem(await graph('GET', '/sites/' + siteId + '/lists/' + lid + '/items/' + Number(id) + '?$expand=fields')); }
    catch (e) { if (/غير موجود/.test(e.message)) return null; throw e; }
  }

  async function create(k, fields) {
    const lid = await listId(k);
    return mapItem(await graph('POST', '/sites/' + siteId + '/lists/' + lid + '/items', { fields: fields }));
  }

  async function createMany(k, arr) {
    const lid = await listId(k);
    for (let i = 0; i < arr.length; i += 20) {
      const chunk = arr.slice(i, i + 20);
      const r = await graph('POST', '/$batch', { requests: chunk.map(function (f, j) {
        return { id: String(j + 1), method: 'POST', url: '/sites/' + siteId + '/lists/' + lid + '/items', headers: { 'Content-Type': 'application/json' }, body: { fields: f } };
      }) });
      const bad = (r.responses || []).filter(function (x) { return x.status >= 300; });
      if (bad.length) throw new Error('تعذّر حفظ بعض الأسطر: ' + ((bad[0].body && bad[0].body.error && bad[0].body.error.message) || bad[0].status));
    }
  }

  async function update(k, id, fields) {
    const lid = await listId(k);
    return graph('PATCH', '/sites/' + siteId + '/lists/' + lid + '/items/' + Number(id) + '/fields', fields);
  }

  async function remove(k, id) {
    const lid = await listId(k);
    return graph('DELETE', '/sites/' + siteId + '/lists/' + lid + '/items/' + Number(id));
  }

  // ===================== المستخدم والصلاحيات =====================

  async function loadUser() {
    const email = String(account.username || '').toLowerCase();
    const rows = await items('users');
    const me = rows.filter(function (r) { return String(r.Title || '').trim().toLowerCase() === email; })[0];
    user = { email: email, name: (me && me.FullName) || account.name || email, role: me ? String(me.Role || '').trim() : '' };
    return user;
  }

  function need(roles) {
    if (!user || !user.role) throw new Error('حسابك غير مضاف لصلاحيات البوابة.');
    if (user.role === 'admin') return;
    if (roles.indexOf(user.role) < 0) throw new Error('ليس لديك صلاحية على هذه الشاشة.');
  }
  function needHangar(h) { need(['hangar' + Number(h)]); }
  function device() { return ROLES[user.role] || user.role || '—'; }

  async function log(action, details, visitId) {
    try { await create('log', { Title: action, Device: device(), By: user.email, Details: details, Time: iso(Date.now()), VisitId: visitId ? Number(visitId) : null }); }
    catch (e) { /* السجل لا يوقف العملية */ }
  }

  // ===================== الإعدادات والقوائم =====================

  let settingsCache = null, settingsAt = 0, optionsCache = null, optionsAt = 0;

  async function settings() {
    if (settingsCache && Date.now() - settingsAt < 60000) return settingsCache;
    const out = {};
    (await items('settings')).forEach(function (r) { out[String(r.Title || '').trim()] = r.Value; });
    settingsCache = out; settingsAt = Date.now();
    return out;
  }

  async function thresholds() {
    const s = await settings();
    return {
      wait: num(s['تنبيه الانتظار قبل الرمبة (دقيقة)'], 30), ramp: num(s['تنبيه البقاء على الرمبة (دقيقة)'], 120),
      done: num(s['تنبيه عدم الخروج بعد الانتهاء (دقيقة)'], 30), transit: num(s['تنبيه التنقل بين الهناجر (دقيقة)'], 30),
      idle: num(s['تنبيه توقف التابلت (دقيقة)'], 60), start: minutesOfDay(s['بداية الدوام'], 450), end: minutesOfDay(s['نهاية الدوام'], 990)
    };
  }

  async function openCheck() {
    const s = await settings();
    const from = minutesOfDay(s['إيقاف التسجيل من'], -1), to = minutesOfDay(s['إيقاف التسجيل إلى'], -1);
    if (from < 0 || to < 0 || from === to) return;
    const d = new Date(), now = d.getHours() * 60 + d.getMinutes();
    const closed = from < to ? (now >= from && now < to) : (now >= from || now < to);
    if (closed) throw new Error('التسجيل متوقف مؤقتاً من ' + m12(from) + ' حتى ' + m12(to) + '. حاول بعد ' + m12(to) + '.');
  }

  async function options() {
    if (optionsCache && Date.now() - optionsAt < 300000) return optionsCache;
    const out = { customers: [], categories: [], units: [], rooms: { 1: [], 3: [], 4: [] }, noop: [], guestPurposes: [], depts: [] };
    const seen = {};
    (await items('options')).sort(function (a, b) { return a.id - b.id; }).forEach(function (r) {
      const v = txt(r.Title, 80), k = String(r.Kind || '').trim();
      if (!v || seen[k + '|' + v]) return;
      seen[k + '|' + v] = 1;
      if (k === 'عميل') out.customers.push(v);
      else if (k === 'صنف') out.categories.push(v);
      else if (k === 'نوع الكمية') out.units.push(v);
      else if (k === 'سبب عدم العملية') out.noop.push(v);
      else if (k === 'سبب الزيارة') out.guestPurposes.push(v);
      else if (k === 'قسم') { const pr = String(r.Title || '').split(/\s+-\s+/); out.depts.push({ name: txt(pr[0], 60), hosts: (pr[1] || '').split(/\s*&\s*/).map(function (x) { return txt(x, 60); }).filter(Boolean) }); }
      else { const m = k.match(/^غرف مونة (\d)$/); if (m && out.rooms[m[1]]) out.rooms[m[1]].push(v); }
    });
    if (!out.units.length) out.units = DEFAULT_UNITS.slice();
    if (!out.noop.length) out.noop = NOOP_REASONS.slice();
    if (out.noop.indexOf('أخرى') < 0) out.noop.push('أخرى');
    if (!out.guestPurposes.length) out.guestPurposes = GUEST_PURPOSES.slice();
    const nat = function (a, b) { return a.localeCompare(b, 'ar', { numeric: true }); };
    out.customers.sort(nat);
    [1, 3, 4].forEach(function (h) { out.rooms[h].sort(nat); });
    optionsCache = out; optionsAt = Date.now();
    return out;
  }

  // ===================== مساعدات الزيارة =====================

  function kind(loc) { return String(loc || '').split('|')[0]; }
  function locLabel(loc, hadStops) {
    const p = String(loc || '').split('|');
    switch (p[0]) {
      case 'W': return hadStops ? 'في الطريق إلى ' + hName(p[1]) : 'بانتظار الرمبة · ' + hName(p[1]);
      case 'R': return 'على رمبة ' + p[2] + ' · ' + hName(p[1]);
      case 'D': return 'أنهت العمل · ' + hName(p[1]);
      case 'G': return 'بوابة فقط · ' + hName(p[1]);
      case 'X': return 'خرجت';
      default: return '';
    }
  }
  function byPark(a, b) { return ms(a.Park) - ms(b.Park); }
  function groupBy(arr, key) { const g = {}; arr.forEach(function (x) { (g[x[key]] = g[x[key]] || []).push(x); }); return g; }
  function sumLines(ls) {
    const s = {};
    ls.forEach(function (l) { const k = l.Move + ' ' + l.Unit; s[k] = (s[k] || 0) + Number(l.Qty || 0); });
    return Object.keys(s).map(function (k) { const w = k.split(' '); return w[0] + ' ' + s[k] + ' ' + w.slice(1).join(' '); }).join('، ');
  }
  function cleanLines(arr, units, fixedMove) {
    const out = (Array.isArray(arr) ? arr : []).map(function (x) {
      return { room: txt(x.room, 40), qty: Number(digits(x.qty)), unit: txt(x.unit, 30), move: txt(x.move, 20) };
    }).filter(function (x) { return x.room || x.qty; });
    if (!out.length) throw new Error('أدخل غرفة وعدداً واحداً على الأقل.');
    out.forEach(function (x, i) {
      const n = 'السطر ' + (i + 1) + ': ';
      if (!x.room) throw new Error(n + 'اختر الغرفة.');
      if (!(x.qty > 0) || Math.floor(x.qty) !== x.qty) throw new Error(n + 'العدد يجب أن يكون رقماً صحيحاً أكبر من صفر.');
      if (units.indexOf(x.unit) < 0) throw new Error(n + 'اختر النوع.');
      if (fixedMove) x.move = fixedMove;
      else if (MOVES.indexOf(x.move) < 0) throw new Error(n + 'اختر الحركة.');
    });
    return out;
  }
  async function openVisits() { return items('visits', F('Status') + " eq 'IN'"); }
  async function stopsSince(t) { return items('stops', F('Park') + ' ge ' + q(iso(t))); }
  async function visitStops(visitId) { return (await items('stops', F('VisitId') + ' eq ' + Number(visitId))).sort(byPark); }

  // ===================== الواجهة العامة =====================

  async function init() {
    const acc = await signIn();
    if (!acc) return null;
    if ((new URLSearchParams(location.search)).get('s') === 'setup') {
      user = { email: String(acc.username || '').toLowerCase(), name: acc.name || acc.username, role: 'setup' };
      return user;
    }
    await loadUser();
    return user;
  }

  async function getConfig() {
    const o = await options();
    return { hangars: HANGARS, purposes: PURPOSES, customers: o.customers, categories: o.categories, units: o.units, rooms: o.rooms,
      user: user, roles: ROLES };
  }

  // ---------- البوابة ----------
  async function registerArrival(_, d) {
    need(['gate']);
    await openCheck();
    d = d || {};
    const p = plate(d.plate), driver = txt(d.driver, 60), customer = txt(d.customer, 80), category = txt(d.category, 60);
    const purpose = txt(d.purpose, 30), notes = txt(d.notes, 200);
    if (!p) throw new Error('رقم المركبة مطلوب.');
    if (!driver) throw new Error('اسم السائق مطلوب.');
    if (!customer) throw new Error('العميل مطلوب.');
    if (PURPOSES.indexOf(purpose) < 0) throw new Error('اختر الغاية.');
    if (!category) throw new Error('الصنف الرئيسي مطلوب.');
    const h = hangar(d.hangar);
    if (purpose === TRANSFER && !h.full) throw new Error('النقل الداخلي متاح فقط بين مونة 1 و3 و4.');
    const dup = (await openVisits()).some(function (v) { return plate(v.Title) === p; });
    if (dup) throw new Error('المركبة ' + p + ' مسجّلة داخل الموقع ولم يُسجَّل خروجها.');
    const v = await create('visits', { Title: p, Driver: driver, Customer: customer, FirstHangar: h.id, Purpose: purpose, Category: category,
      Notes: notes, Arrival: iso(Date.now()), Status: 'IN', Loc: (h.full ? 'W|' : 'G|') + h.id, ArrivalBy: user.email });
    await log('وصول', 'V-' + v.id + ' · ' + p + ' · ' + h.name, v.id);
    return { id: v.id, plate: p, hangar: h.name };
  }

  async function getGateState() {
    need(['gate']);
    const t0 = todayStart();
    const open = await openVisits();
    const minArr = open.reduce(function (m, v) { return Math.min(m, ms(v.Arrival)); }, t0);
    const res = await Promise.all([items('visits', F('Arrival') + ' ge ' + q(iso(t0))), items('visits', F('Exit') + ' ge ' + q(iso(t0))), stopsSince(minArr),
      items('lines', F('Time') + ' ge ' + q(iso(minArr))), options(), safeItems('guests', F('Status') + " eq 'IN'")]);
    const sBy = groupBy(res[2], 'VisitId'), lBy = groupBy(res[3], 'VisitId');
    const inside = open.map(function (v) {
      const vs = sBy[v.id] || [], n = vs.length, full = HANGARS.some(function (h) { return h.full && h.id === Number(v.FirstHangar); });
      const needReason = full && !(lBy[v.id] || []).length && !vs.some(function (x) { return x.NoOp; });
      return { id: String(v.id), plate: String(v.Title), driver: String(v.Driver || ''), customer: String(v.Customer || ''), purpose: String(v.Purpose || ''),
        arrival: ms(v.Arrival), kind: kind(v.Loc), label: locLabel(v.Loc, n > 0), stops: n, needReason: needReason };
    }).sort(function (a, b) { return b.arrival - a.arrival; });
    return { now: Date.now(), inside: inside, arrivedToday: res[0].length, exitedToday: res[1].length, noopReasons: res[4].noop, guestsInside: res[5].length };
  }

  function cleanNoop(o, list) {
    o = o || {};
    const reason = txt(o.reason, 80), note = txt(o.note, 200);
    if (!reason || list.indexOf(reason) < 0) throw new Error('اختر سبب عدم العملية.');
    if (reason === 'أخرى' && !note) throw new Error('اكتب ملاحظة توضّح السبب.');
    return { reason: reason, note: note };
  }

  async function registerExit(_, visitId, force, noop) {
    need(['gate']);
    await openCheck();
    const v = await item('visits', visitId);
    if (!v) throw new Error('الزيارة غير موجودة.');
    if (v.Status !== 'IN') throw new Error('هذه المركبة مسجّل خروجها مسبقاً.');
    const k = kind(v.Loc), p = String(v.Loc).split('|');
    if (!force) {
      if (k === 'R') return { needConfirm: true, message: 'المركبة ما زالت مسجّلة على رمبة ' + p[2] + ' في ' + hName(p[1]) + '. هل تريد تسجيل خروجها؟' };
      if (k === 'W') {
        const had = (await visitStops(visitId)).length > 0;
        return { needConfirm: true, message: had ? 'المركبة مسجّلة في الطريق إلى ' + hName(p[1]) + '. هل تريد تسجيل خروجها؟'
          : 'المركبة لم تُسجَّل على أي رمبة في ' + hName(p[1]) + '. هل تريد تسجيل خروجها؟' };
      }
    }
    let nr = null;
    if (hangar(v.FirstHangar).full) {
      const res = await Promise.all([visitStops(visitId), items('lines', F('VisitId') + ' eq ' + Number(visitId))]);
      if (!res[1].length && !res[0].some(function (x) { return x.NoOp; })) nr = cleanNoop(noop, (await options()).noop);
    }
    const now = iso(Date.now());
    if (k === 'R' && p[3]) {
      const s = await item('stops', p[3]);
      if (s && s.Open === 'Y') await update('stops', s.id, { Depart: now, Next: 'خروج (سُجّل من البوابة)', Open: 'N', DepartBy: user.email });
    }
    await update('visits', v.id, Object.assign({ Exit: now, Status: 'OUT', Loc: 'X', ExitBy: user.email }, nr ? { NoOp: nr.reason, NoOpNote: nr.note } : {}));
    await log(force ? 'خروج (مع تأكيد)' : 'خروج', 'V-' + v.id + ' · ' + v.Title + (nr ? ' · بدون عملية: ' + nr.reason + (nr.note ? ' (' + nr.note + ')' : '') : ''), v.id);
    return { ok: true, plate: String(v.Title) };
  }

  // ---------- الأمن الداخلي ----------
  async function getHangarState(_, hid) {
    needHangar(hid);
    const h = hangar(hid);
    const open = await openVisits();
    const waitingV = open.filter(function (v) { return String(v.Loc) === 'W|' + h.id; });
    const minArr = waitingV.reduce(function (m, v) { return Math.min(m, ms(v.Arrival)); }, Date.now());
    const res = await Promise.all([
      items('stops', F('Hangar') + ' eq ' + h.id + ' and ' + F('Open') + " eq 'Y'"),
      waitingV.length ? stopsSince(minArr) : Promise.resolve([]),
      waitingV.length ? items('lines', F('Time') + ' ge ' + q(iso(minArr))) : Promise.resolve([])
    ]);
    const sBy = groupBy(res[1], 'VisitId'), lBy = groupBy(res[2], 'StopId');
    const vById = {}; open.forEach(function (v) { vById[v.id] = v; });
    const waiting = waitingV.map(function (v) {
      const vs = (sBy[v.id] || []).sort(byPark), prev = vs[vs.length - 1];
      return { id: String(v.id), plate: String(v.Title), driver: String(v.Driver || ''), customer: String(prev ? prev.Customer : v.Customer),
        purpose: String(v.Purpose || ''), category: String(v.Category || ''), since: prev ? ms(prev.Depart) : ms(v.Arrival),
        from: prev ? hName(prev.Hangar) : '', fromQty: prev ? sumLines(lBy[prev.id] || []) : '' };
    }).sort(function (a, b) { return a.since - b.since; });
    const onRamp = res[0].map(function (s) {
      const v = vById[s.VisitId] || {};
      return { stopId: String(s.id), visitId: String(s.VisitId), plate: String(s.Plate), ramp: Number(s.Ramp), customer: String(s.Customer || ''),
        purpose: String(v.Purpose || ''), category: String(v.Category || ''), since: ms(s.Park) };
    }).sort(function (a, b) { return a.ramp - b.ramp; });
    return { now: Date.now(), hangar: h, waiting: waiting, onRamp: onRamp, busy: onRamp.map(function (x) { return x.ramp; }) };
  }

  async function park(_, visitId, hid, ramp) {
    needHangar(hid);
    await openCheck();
    const h = hangar(hid);
    ramp = Number(ramp);
    if (!(ramp >= 1 && ramp <= h.ramps)) throw new Error('رقم الرمبة غير صحيح.');
    const v = await item('visits', visitId);
    if (!v || v.Status !== 'IN' || String(v.Loc) !== 'W|' + h.id) throw new Error('المركبة لم تعد في قائمة الانتظار. حدّث الشاشة.');
    const busy = await items('stops', F('Hangar') + ' eq ' + h.id + ' and ' + F('Open') + " eq 'Y'");
    if (busy.some(function (s) { return Number(s.Ramp) === ramp; })) throw new Error('الرمبة ' + ramp + ' مشغولة.');
    const prev = (await visitStops(visitId)).pop();
    const s = await create('stops', { Title: h.name + ' · رمبة ' + ramp, VisitId: v.id, Plate: v.Title, Hangar: h.id, Ramp: ramp,
      Customer: prev ? prev.Customer : v.Customer, Park: iso(Date.now()), Open: 'Y', ParkBy: user.email });
    await update('visits', v.id, { Loc: ['R', h.id, ramp, s.id].join('|') });
    await log('اصطفاف', 'S-' + s.id + ' · ' + v.Title + ' · ' + h.name + ' رمبة ' + ramp, v.id);
    return { ok: true, stopId: s.id };
  }

  async function cancelPark(_, stopId) {
    const s = await item('stops', stopId);
    if (!s || s.Open !== 'Y') throw new Error('لا يمكن التراجع عن هذه المحطة.');
    needHangar(s.Hangar);
    await openCheck();
    await remove('stops', s.id);
    await update('visits', s.VisitId, { Loc: 'W|' + s.Hangar });
    await log('تراجع عن اصطفاف', 'S-' + s.id + ' · ' + s.Plate, s.VisitId);
    return { ok: true };
  }

  async function getDepartInfo(_, stopId) {
    const s = await item('stops', stopId);
    if (!s || s.Open !== 'Y') throw new Error('هذه المركبة لم تعد على الرمبة. حدّث الشاشة.');
    needHangar(s.Hangar);
    const v = await item('visits', s.VisitId);
    const vs = await visitStops(s.VisitId);
    const index = vs.map(function (x) { return x.id; }).indexOf(s.id);
    const purpose = String(v.Purpose);
    let move = purpose;
    if (purpose === TRANSFER) move = index === 0 ? 'تحميل' : 'تنزيل';
    if (purpose === BOTH) move = 'تنزيل';
    const o = await options();
    return { stopId: String(s.id), plate: String(s.Plate), hangar: Number(s.Hangar), ramp: Number(s.Ramp), customer: String(s.Customer || ''),
      purpose: purpose, category: String(v.Category || ''), stopIndex: index, defaultMove: move, chooseMove: purpose === TRANSFER || purpose === BOTH,
      destinations: purpose === TRANSFER ? HANGARS.filter(function (x) { return x.full && x.id !== Number(s.Hangar); }).map(function (x) { return { id: x.id, name: x.name }; }) : [],
      rooms: o.rooms[s.Hangar] || [], units: o.units, customers: o.customers, noopReasons: o.noop };
  }

  async function depart(_, stopId, d) {
    d = d || {};
    const s = await item('stops', stopId);
    if (!s || s.Open !== 'Y') throw new Error('هذه المركبة لم تعد على الرمبة. حدّث الشاشة.');
    needHangar(s.Hangar);
    await openCheck();
    const v = await item('visits', s.VisitId);
    const h = hangar(s.Hangar), purpose = String(v.Purpose);
    const customer = txt(d.customer, 80) || String(s.Customer);
    const o = await options();
    const nr = d.noop ? cleanNoop(d.noop, o.noop) : null;
    const lines = nr ? [] : cleanLines(d.lines, o.units, purpose === TRANSFER || purpose === BOTH ? null : purpose);
    let next = 'exit';
    if (purpose === TRANSFER && d.next && d.next !== 'exit') {
      const nh = hangar(d.next);
      if (!nh.full || nh.id === h.id) throw new Error('وجهة غير صحيحة.');
      next = nh.id;
    }
    const now = iso(Date.now());
    await update('stops', s.id, Object.assign({ Customer: customer, Depart: now, Next: next === 'exit' ? 'خروج' : hName(next), Open: 'N', DepartBy: user.email },
      nr ? { NoOp: nr.reason, NoOpNote: nr.note } : {}));
    if (lines.length) await createMany('lines', lines.map(function (x) {
      return { Title: x.room, StopId: s.id, VisitId: v.id, Plate: v.Title, Hangar: h.id, Customer: customer, Qty: x.qty, Unit: x.unit, Move: x.move, Time: now };
    }));
    await update('visits', v.id, { Loc: next === 'exit' ? 'D|' + h.id : 'W|' + next });
    await log('مغادرة رمبة', 'S-' + s.id + ' · ' + v.Title + ' · ' + (next === 'exit' ? 'إلى الخروج' : 'إلى ' + hName(next)) + ' · ' + (nr ? 'بدون عملية: ' + nr.reason + (nr.note ? ' (' + nr.note + ')' : '') : '') +
      lines.map(function (x) { return x.room + ': ' + x.qty + ' ' + x.unit + ' ' + x.move; }).join('، '), v.id);
    return { ok: true, next: next === 'exit' ? 'الخروج' : hName(next) };
  }

  // ---------- مدير الأمن: المتابعة ----------
  // الحالة كما كانت في نهاية يوم سابق (الأرشيف)
  function locAt(v, vs) {
    const last = vs[vs.length - 1];
    if (last && last.Open === 'Y') return 'R|' + last.Hangar + '|' + last.Ramp + '|' + last.id;
    if (last) {
      const nx = String(last.Next || ''), m = nx.match(/مونة\s*(\d)/);
      return /^خروج/.test(nx) || !m ? 'D|' + last.Hangar : 'W|' + m[1];
    }
    const fh = hangar(v.FirstHangar);
    return (fh.full ? 'W|' : 'G|') + fh.id;
  }

  async function getManagerState(_, day) {
    need(['manager', 'viewer']);
    const T = await thresholds();
    const archive = /^\d{4}-\d{2}-\d{2}$/.test(day || '') && dayStart(day) < todayStart();
    const t0 = archive ? dayStart(day) : todayStart();
    const now = archive ? t0 + 86400000 - 1000 : Date.now();
    const lt = function (col) { return archive ? ' and ' + F(col) + ' lt ' + q(iso(t0 + 86400000)) : ''; };
    let open;
    if (archive) {
      const lo = t0 - 7 * 86400000;
      const r0 = await Promise.all([items('visits', F('Arrival') + ' ge ' + q(iso(lo)) + lt('Arrival')), openVisits()]);
      open = r0[0].concat(r0[1].filter(function (v) { return ms(v.Arrival) < lo; }))
        .filter(function (v) { return !v.Exit || ms(v.Exit) > now; });
    } else open = await openVisits();
    const minArr = open.reduce(function (m, v) { return Math.min(m, ms(v.Arrival)); }, t0);
    const res = await Promise.all([
      items('visits', F('Arrival') + ' ge ' + q(iso(t0)) + lt('Arrival')), items('visits', F('Exit') + ' ge ' + q(iso(t0)) + lt('Exit')),
      stopsSince(Math.min(minArr, t0 - 86400000)), items('log', F('Time') + ' ge ' + q(iso(t0)) + lt('Time'))
    ]);
    const arrivedToday = res[0], exitedToday = res[1], logs = res[3];
    let stops = res[2];
    const ext = await Promise.all([safeItems('guests', F('In') + ' ge ' + q(iso(t0 - 7 * 86400000)) + lt('In')), archive ? Promise.resolve([]) : safeItems('attend', F('Time') + ' ge ' + q(iso(Date.now() - 40 * 3600000))),
      archive ? Promise.resolve([]) : activeEmps(), shiftCfg()]);
    if (archive) {
      stops = stops.filter(function (s) { return ms(s.Park) <= now; });
      stops.forEach(function (s) { if (!s.Depart || ms(s.Depart) > now) { s.Open = 'Y'; s.Depart = null; } else s.Open = 'N'; });
    }
    const sBy = groupBy(stops, 'VisitId');
    Object.keys(sBy).forEach(function (k) { sBy[k].sort(byPark); });
    if (archive) open.forEach(function (v) { v.Loc = locAt(v, sBy[v.id] || []); });
    const vById = {}; open.concat(arrivedToday, exitedToday).forEach(function (v) { vById[v.id] = v; });
    const kpi = { inside: open.length, waiting: 0, onRamp: 0, done: 0, arrived: arrivedToday.length, exited: exitedToday.length };
    const alerts = [], lateVisit = {};

    const board = HANGARS.filter(function (h) { return h.full; }).map(function (h) {
      const ramps = []; for (let r = 1; r <= h.ramps; r++) ramps.push({ ramp: r, busy: false });
      return { id: h.id, name: h.name, ramps: ramps, busy: 0 };
    });
    stops.forEach(function (s) {
      if (s.Open !== 'Y') return;
      const b = board.filter(function (x) { return x.id === Number(s.Hangar); })[0];
      const slot = b && b.ramps[Number(s.Ramp) - 1];
      if (!slot) return;
      const v = vById[s.VisitId] || {}, m = minsBetween(ms(s.Park), now);
      Object.assign(slot, { busy: true, plate: String(s.Plate), purpose: String(v.Purpose || ''), visitId: String(s.VisitId), mins: m, late: m > T.ramp });
      b.busy++;
      if (slot.late) {
        lateVisit[s.VisitId] = true;
        alerts.push({ level: 2, visitId: String(s.VisitId), plate: String(s.Plate), mins: m, title: 'على رمبة ' + s.Ramp + ' · ' + hName(s.Hangar),
          note: 'اصطفت ' + t12(s.Park) + ' · ' + (s.Customer || ''), tag: 'على الرمبة ' + fmtMins(m) });
      }
    });

    const inside = open.map(function (v) {
      const vs = sBy[v.id] || [], last = vs[vs.length - 1], k = kind(v.Loc), p = String(v.Loc).split('|');
      const prevDay = ms(v.Arrival) < t0;
      if (k === 'W') kpi.waiting++;
      if (k === 'R') kpi.onRamp++;
      if (k === 'D' || k === 'G') kpi.done++;
      if (prevDay) {
        lateVisit[v.id] = true;
        alerts.push({ level: 2, visitId: String(v.id), plate: String(v.Title), mins: minsBetween(ms(v.Arrival), now), title: 'داخل الموقع من يوم سابق',
          note: 'وصلت ' + dm(v.Arrival) + ' · لم يُسجَّل خروجها', tag: 'منذ ' + fmtMins(minsBetween(ms(v.Arrival), now)) });
      } else if (k === 'W') {
        const since = last ? ms(last.Depart) : ms(v.Arrival), m = minsBetween(since, now);
        if (m > (last ? T.transit : T.wait)) {
          lateVisit[v.id] = true;
          alerts.push({ level: 1, visitId: String(v.id), plate: String(v.Title), mins: m, title: last ? 'في الطريق إلى ' + hName(p[1]) : 'بانتظار رمبة · ' + hName(p[1]),
            note: (last ? 'غادرت ' + hName(last.Hangar) + ' ' : 'وصلت ') + t12(since), tag: (last ? 'بالطريق ' : 'ينتظر ') + fmtMins(m) });
        }
      } else if (k === 'D' && last) {
        const m = minsBetween(ms(last.Depart), now);
        if (m > T.done) {
          lateVisit[v.id] = true;
          alerts.push({ level: 1, visitId: String(v.id), plate: String(v.Title), mins: m, title: 'أنهت العمل · ' + hName(p[1]),
            note: 'غادرت الرمبة ' + t12(last.Depart) + ' · لم تخرج من البوابة', tag: fmtMins(m) + ' بعد الانتهاء' });
        }
      }
      return { id: String(v.id), plate: String(v.Title), customer: String(last ? last.Customer : v.Customer), driver: String(v.Driver || ''),
        purpose: String(v.Purpose || ''), kind: k, label: locLabel(v.Loc, vs.length > 0) + (v.Purpose === TRANSFER && k === 'R' ? ' · المحطة ' + vs.length : ''),
        arrival: ms(v.Arrival), mins: minsBetween(ms(v.Arrival), now) };
    });
    inside.forEach(function (x) { x.late = !!lateVisit[x.id]; });
    inside.sort(function (a, b) { return (b.late - a.late) || (a.arrival - b.arrival); });

    const exited = exitedToday.map(function (v) {
      const xs = sBy[v.id] || [];
      const fh = hangar(v.FirstHangar);
      return { id: String(v.id), plate: String(v.Title), customer: String(v.Customer || ''), driver: String(v.Driver || ''), purpose: String(v.Purpose || ''),
        arrival: ms(v.Arrival), exit: ms(v.Exit), mins: minsBetween(ms(v.Arrival), ms(v.Exit)),
        label: (v.NoOp || xs.some(function (s) { return s.NoOp; }) ? 'بدون عملية · ' : '') + (xs.length ? xs.map(function (s) { return hName(s.Hangar); }).join(' ← ') : (fh.full ? (v.NoOp ? String(v.NoOp) : 'بدون محطات مسجّلة') : 'بوابة فقط · ' + fh.name)),
        noStops: !xs.length && fh.full && !v.NoOp };
    }).sort(function (a, b) { return b.exit - a.exit; });

    const nowMin = new Date().getHours() * 60 + new Date().getMinutes();
    const inHours = !archive && nowMin >= T.start && nowMin <= T.end;
    const startToday = t0 + T.start * 60000;
    const lastAct = {};
    logs.forEach(function (r) { lastAct[r.Device] = Math.max(lastAct[r.Device] || 0, ms(r.Time)); });
    const devices = ['البوابة', 'مونة 1', 'مونة 3', 'مونة 4'].map(function (d) {
      const last = lastAct[d] || 0, ref = Math.max(last, startToday), idle = inHours && minsBetween(ref, now) > T.idle;
      if (idle) alerts.push({ level: 1, device: d, mins: minsBetween(ref, now), title: 'تابلت ' + d + ' · لا حركة مسجّلة',
        note: last ? 'آخر عملية ' + dm(last) : 'لا توجد عمليات اليوم', tag: 'منذ ' + fmtMins(minsBetween(ref, now)) });
      return { name: d, last: last, idle: idle };
    });
    // الزوار والدوام
    const endT = t0 + T.end * 60000;
    const guestsIn = ext[0].filter(function (g) { return ms(g.In) <= now && (!g.Out || ms(g.Out) > now); });
    guestsIn.forEach(function (g) {
      if (now > endT || ms(g.In) < t0) alerts.push({ level: 1, guest: true, mins: minsBetween(ms(g.In), now), title: 'زائر داخل بعد نهاية الدوام · ' + String(g.Title),
        note: String(g.Dept || '') + (g.Host ? ' · ' + g.Host : '') + ' · دخل ' + t12(g.In), tag: 'منذ ' + fmtMins(minsBetween(ms(g.In), now)) });
    });
    kpi.guests = guestsIn.length;
    kpi.noop = exitedToday.filter(function (v) { return v.NoOp; }).length + stops.filter(function (s) { return s.NoOp && s.Depart && ms(s.Depart) >= t0 && !(vById[s.VisitId] || {}).NoOp; }).length;
    if (!archive) {
      const rBy = groupBy(ext[1], 'EmpId'); let present = 0;
      ext[2].forEach(function (e) {
        const rs = (rBy[e.id] || []).sort(function (a, b) { return ms(a.Time) - ms(b.Time); }), last = rs[rs.length - 1];
        if (!last || last.Kind !== 'دخول') return;
        present++;
        const w = shiftWin(e.type, { shift: String(last.Shift), day: String(last.ShiftDay) }, ext[3]);
        if (now > w.end + 3600000) alerts.push({ level: 1, emp: true, mins: minsBetween(w.end, now), title: 'موظف لم يُسجَّل خروجه · ' + e.name,
          note: e.dept + ' · وردية ' + last.Shift + ' انتهت ' + t12(w.end), tag: 'متأخر ' + fmtMins(minsBetween(w.end, now)) });
      });
      kpi.present = present; kpi.empTotal = ext[2].length;
    }
    alerts.sort(function (a, b) { return (b.level - a.level) || (b.mins - a.mins); });

    const hours = []; for (let i = 0; i < 24; i++) hours.push(0);
    let transfers = 0;
    arrivedToday.forEach(function (v) { hours[new Date(v.Arrival).getHours()]++; if (v.Purpose === TRANSFER) transfers++; });
    const waits = [], rampsM = [], totals = [];
    exitedToday.forEach(function (v) { totals.push(minsBetween(ms(v.Arrival), ms(v.Exit))); });
    Object.keys(sBy).forEach(function (vid) {
      const v = vById[vid];
      sBy[vid].forEach(function (s, i) {
        if (i === 0 && v && ms(s.Park) >= t0) waits.push(minsBetween(ms(v.Arrival), ms(s.Park)));
        if (s.Depart && ms(s.Depart) >= t0 && !s.NoOp) rampsM.push(minsBetween(ms(s.Park), ms(s.Depart)));
      });
    });
    const avg = function (a) { return a.length ? Math.round(a.reduce(function (x, y) { return x + y; }, 0) / a.length) : null; };
    return { now: archive ? Date.now() : now, archive: archive ? day : '', at: now, kpi: kpi, alerts: alerts, board: board, inside: inside, exited: exited, devices: devices, T: T,
      stats: { avgWait: avg(waits), avgRamp: avg(rampsM), avgTotal: avg(totals), transfers: transfers, hours: hours } };
  }

  // ---------- مدير الأمن: البحث وبطاقة الزيارة ----------
  // ---------- جدول الحركة المفصّل (سطر لكل حركة) ----------
  const MOVE_COLS = ['المركبة', 'السائق', 'العميل', 'الغاية', 'الصنف', 'الهنجر', 'رقم الرمبة', 'الحركة', 'الوحدة', 'العدد',
    'تاريخ الوصول', 'وقت الوصول', 'تاريخ الخروج', 'وقت الخروج', 'المدة', 'السبب'];
  function dDate(v) { if (!v) return ''; const d = new Date(v); return pad(d.getDate()) + '/' + pad(d.getMonth() + 1) + '/' + d.getFullYear(); }
  function tAm(v) { if (!v) return ''; const d = new Date(v), h = d.getHours(); return (h % 12 || 12) + ':' + pad(d.getMinutes()) + ' ' + (h < 12 ? 'AM' : 'PM'); }
  function movementRows(vlist, sByV, lByS, hf) {
    const rows = [], ids = [];
    vlist.slice().sort(function (x, y) { return ms(x.Arrival) - ms(y.Arrival); }).forEach(function (v) {
      const base = function (cust) { return [String(v.Title), String(v.Driver || ''), String(cust || v.Customer || ''), String(v.Purpose || ''), String(v.Category || '')]; };
      const tail = [dDate(v.Arrival), tAm(v.Arrival), v.Exit ? dDate(v.Exit) : 'داخل الموقع', v.Exit ? tAm(v.Exit) : '',
        v.Exit ? fmtMins(minsBetween(ms(v.Arrival), ms(v.Exit))) : '—'];
      const why = function (x) { return x && x.NoOp ? String(x.NoOp) + (x.NoOpNote ? ' · ' + x.NoOpNote : '') : ''; };
      const vs = (sByV[v.id] || []).filter(function (x) { return !hf || Number(x.Hangar) === hf; });
      if (!vs.length) { rows.push(base().concat([hName(v.FirstHangar), '', v.NoOp ? 'بدون عملية' : '', '', ''], tail, [why(v)])); ids.push(String(v.id)); return; }
      vs.forEach(function (st0) {
        const ls = (lByS[st0.id] || []).slice().sort(function (a, b) { return a.id - b.id; });
        if (!ls.length) { rows.push(base(st0.Customer).concat([hName(st0.Hangar), Number(st0.Ramp) || '', st0.Open === 'Y' ? 'على الرمبة' : (st0.NoOp || v.NoOp ? 'بدون عملية' : ''), '', ''], tail, [why(st0) || why(v)])); ids.push(String(v.id)); return; }
        ls.forEach(function (l) { rows.push(base(st0.Customer).concat([hName(st0.Hangar), Number(st0.Ramp) || '', String(l.Move), String(l.Unit), Number(l.Qty)], tail, [''])); ids.push(String(v.id)); });
      });
    });
    return { rows: rows, ids: ids };
  }
  function reportMeta(from, to, hf, cq, extra, kind) {
    const now = Date.now();
    return [['الفترة من:', from ? from.split('-').reverse().join('/') : ''], ['الفترة الى:', to ? to.split('-').reverse().join('/') : '']]
      .concat(kind ? [] : [['الهنجر:', hf ? hName(hf) : 'كل الهناجر']], cq ? [[kind === 'emp' ? 'البحث:' : kind === 'guest' ? 'البحث:' : 'العميل:', cq]] : [], extra || [],
      [['تاريخ الطباعة:', dDate(now)], ['وقت الطباعة:', tAm(now)]]);
  }

  async function searchVisits(_, qtext, from, to) {
    need(['manager', 'viewer']);
    const qq = /\d/.test(qtext || '') ? plate(qtext) : txt(qtext, 60);
    const fromT = from ? dayStart(from) : Date.now() - 90 * 86400000;
    const toT = to ? dayStart(to) + 86400000 : Date.now() + 60000;
    const rngT = function (n) { return F(n) + ' ge ' + q(iso(fromT)) + ' and ' + F(n) + ' lt ' + q(iso(toT + 7 * 86400000)); };
    const res = await Promise.all([items('visits', F('Arrival') + ' ge ' + q(iso(fromT)) + ' and ' + F('Arrival') + ' lt ' + q(iso(toT))),
      items('stops', rngT('Park')), items('lines', rngT('Time'))]);
    const list = res[0].filter(function (v) {
      return !qq || (plate(v.Title) + ' ' + v.Driver + ' ' + v.Customer + ' V-' + v.id).indexOf(qq) >= 0;
    }).sort(function (a, b) { return ms(b.Arrival) - ms(a.Arrival); }).slice(0, 300);
    const sByV = groupBy(res[1], 'VisitId'), lByS = groupBy(res[2], 'StopId');
    Object.keys(sByV).forEach(function (k) { sByV[k].sort(byPark); });
    const m = movementRows(list, sByV, lByS, 0);
    const f0 = from || dayKey(fromT), t0 = to || dayKey(Date.now());
    return { title: 'نتائج البحث في السجل', columns: MOVE_COLS, rows: m.rows, ids: m.ids, visits: list.length, more: list.length >= 300,
      totals: ['المجموع: ' + list.length + ' زيارة'], range: f0.split('-').reverse().join('/') + ' – ' + t0.split('-').reverse().join('/'),
      meta: reportMeta(f0, t0, 0, '', qtext ? [['البحث:', String(qtext)]] : []) };
  }

  async function getVisit(_, id) {
    need(['manager', 'viewer']);
    const v = await item('visits', id);
    if (!v) throw new Error('الزيارة غير موجودة.');
    const res = await Promise.all([visitStops(id), items('lines', F('VisitId') + ' eq ' + Number(id)), items('log', F('VisitId') + ' eq ' + Number(id)), options()]);
    const lBy = groupBy(res[1], 'StopId');
    const stops = res[0].map(function (s, i) {
      return { id: String(s.id), index: i, hangar: Number(s.Hangar), hangarName: hName(s.Hangar), ramps: hangar(s.Hangar).ramps, ramp: Number(s.Ramp),
        customer: String(s.Customer || ''), park: ms(s.Park), parkIso: localIso(s.Park), depart: ms(s.Depart), departIso: localIso(s.Depart),
        next: String(s.Next || ''), parkBy: String(s.ParkBy || ''), departBy: String(s.DepartBy || ''), open: s.Open === 'Y', noop: String(s.NoOp || ''), noopNote: String(s.NoOpNote || ''),
        lines: (lBy[s.id] || []).sort(function (a, b) { return a.id - b.id; }).map(function (l) { return { room: String(l.Title), qty: Number(l.Qty), unit: String(l.Unit), move: String(l.Move) }; }) };
    });
    const o = res[3];
    return { id: String(v.id), plate: String(v.Title), driver: String(v.Driver || ''), customer: String(v.Customer || ''), first: Number(v.FirstHangar),
      firstName: hName(v.FirstHangar), purpose: String(v.Purpose || ''), category: String(v.Category || ''), notes: String(v.Notes || ''),
      arrival: ms(v.Arrival), arrivalIso: localIso(v.Arrival), exit: ms(v.Exit), exitIso: localIso(v.Exit), status: v.Status === 'IN' ? 'داخل الموقع' : 'خرج',
      arrivalBy: String(v.ArrivalBy || ''), exitBy: String(v.ExitBy || ''), noop: String(v.NoOp || ''), noopNote: String(v.NoOpNote || ''), noopReasons: res[3].noop, label: locLabel(v.Loc, stops.length > 0), stops: stops,
      history: res[2].sort(function (a, b) { return ms(a.Time) - ms(b.Time); }).map(function (r) {
        return { time: ms(r.Time), action: String(r.Title), device: String(r.Device || ''), by: String(r.By || ''), details: String(r.Details || '') }; }),
      purposes: PURPOSES, units: o.units, rooms: o.rooms, customers: o.customers, categories: o.categories,
      hangars: HANGARS.filter(function (h) { return h.full; }) };
  }

  function diff(before, after) {
    return Object.keys(after).filter(function (k) { return String(before[k]) !== String(after[k]); })
      .map(function (k) { return k + ': «' + before[k] + '» ← «' + after[k] + '»'; }).join(' · ');
  }

  async function updateVisit(_, id, d, reason) {
    need(['manager']);
    reason = txt(reason, 200); d = d || {};
    const v = await item('visits', id);
    if (!v) throw new Error('الزيارة غير موجودة.');
    const nv = { plate: plate(d.plate), driver: txt(d.driver, 60), customer: txt(d.customer, 80), purpose: txt(d.purpose, 30),
      category: txt(d.category, 60), notes: txt(d.notes, 200), arrival: parseLocal(d.arrival, 'وقت الوصول'), exit: parseLocal(d.exit, 'وقت الخروج') };
    if (!nv.plate || !nv.driver || !nv.customer || !nv.category) throw new Error('رقم المركبة والسائق والعميل والصنف مطلوبة.');
    if (PURPOSES.indexOf(nv.purpose) < 0) throw new Error('الغاية غير صحيحة.');
    if (nv.purpose === TRANSFER && !hangar(v.FirstHangar).full) throw new Error('النقل الداخلي متاح فقط بين مونة 1 و3 و4.');
    if (!nv.arrival) throw new Error('وقت الوصول مطلوب.');
    if (v.Exit && !nv.exit) throw new Error('لا يمكن مسح وقت الخروج.');
    if (nv.exit && nv.exit < nv.arrival) throw new Error('وقت الخروج قبل وقت الوصول.');
    if (nv.plate !== plate(v.Title) && v.Status === 'IN') {
      const dup = (await openVisits()).some(function (x) { return x.id !== v.id && plate(x.Title) === nv.plate; });
      if (dup) throw new Error('توجد مركبة أخرى بالرقم نفسه داخل الموقع.');
    }
    const before = { 'رقم المركبة': v.Title, 'السائق': v.Driver || '', 'العميل': v.Customer || '', 'الغاية': v.Purpose, 'الصنف': v.Category || '',
      'ملاحظات': v.Notes || '', 'الوصول': show(v.Arrival), 'الخروج': v.Exit ? show(v.Exit) : '' };
    const after = { 'رقم المركبة': nv.plate, 'السائق': nv.driver, 'العميل': nv.customer, 'الغاية': nv.purpose, 'الصنف': nv.category,
      'ملاحظات': nv.notes, 'الوصول': full(nv.arrival), 'الخروج': nv.exit ? full(nv.exit) : '' };
    const changes = diff(before, after);
    if (!changes) return { ok: true, changed: false };
    const f = { Title: nv.plate, Driver: nv.driver, Customer: nv.customer, Purpose: nv.purpose, Category: nv.category, Notes: nv.notes, Arrival: iso(nv.arrival) };
    if (nv.exit) f.Exit = iso(nv.exit);
    if (nv.exit && v.Status === 'IN') {
      const p = String(v.Loc).split('|');
      if (p[0] === 'R' && p[3]) {
        const s = await item('stops', p[3]);
        if (s && s.Open === 'Y') await update('stops', s.id, { Depart: iso(nv.exit), Next: 'خروج (سجّله مدير الأمن)', Open: 'N', DepartBy: user.email });
      }
      f.Status = 'OUT'; f.Loc = 'X'; f.ExitBy = user.email;
    }
    await update('visits', v.id, f);
    if (nv.plate !== String(v.Title)) {
      const ss = await visitStops(v.id), ls = await items('lines', F('VisitId') + ' eq ' + v.id);
      for (const s of ss) await update('stops', s.id, { Plate: nv.plate });
      for (const l of ls) await update('lines', l.id, { Plate: nv.plate });
    }
    await log('تعديل زيارة', 'V-' + v.id + ' · ' + changes + (reason ? ' · السبب: ' + reason : ''), v.id);
    return { ok: true, changed: true };
  }

  async function updateStop(_, stopId, d, reason) {
    need(['manager']);
    reason = txt(reason, 200); d = d || {};
    const s = await item('stops', stopId);
    if (!s) throw new Error('المحطة غير موجودة.');
    const h = hangar(s.Hangar);
    const ramp = Number(d.ramp);
    if (!(ramp >= 1 && ramp <= h.ramps)) throw new Error('رقم الرمبة غير صحيح.');
    const customer = txt(d.customer, 80);
    if (!customer) throw new Error('العميل مطلوب.');
    const parkT = parseLocal(d.park, 'وقت الاصطفاف');
    if (!parkT) throw new Error('وقت الاصطفاف مطلوب.');
    const depT = parseLocal(d.depart, 'وقت المغادرة');
    const isOpen = s.Open === 'Y';
    if (!isOpen && !depT) throw new Error('لا يمكن مسح وقت المغادرة.');
    if (isOpen && depT) throw new Error('المركبة ما زالت على الرمبة؛ المغادرة تُسجَّل من تابلت الهنجر.');
    if (depT && depT < parkT) throw new Error('وقت المغادرة قبل وقت الاصطفاف.');
    if (ramp !== Number(s.Ramp) && isOpen) {
      const busy = await items('stops', F('Hangar') + ' eq ' + h.id + ' and ' + F('Open') + " eq 'Y'");
      if (busy.some(function (x) { return x.id !== s.id && Number(x.Ramp) === ramp; })) throw new Error('الرمبة ' + ramp + ' مشغولة الآن.');
    }
    const before = { 'الرمبة': s.Ramp, 'العميل': s.Customer || '', 'الاصطفاف': show(s.Park), 'المغادرة': s.Depart ? show(s.Depart) : '' };
    const after = { 'الرمبة': ramp, 'العميل': customer, 'الاصطفاف': full(parkT), 'المغادرة': depT ? full(depT) : '' };
    let changes = diff(before, after);
    let newLines = null, oldLines = [];
    if (Array.isArray(d.lines) && !isOpen) {
      const o = await options();
      newLines = cleanLines(d.lines, o.units, null);
      oldLines = (await items('lines', F('StopId') + ' eq ' + s.id)).sort(function (a, b) { return a.id - b.id; });
      const fmt = function (l) { return l.room + ':' + l.qty + ' ' + l.unit + ' ' + l.move; };
      const oldT = oldLines.map(function (l) { return fmt({ room: l.Title, qty: l.Qty, unit: l.Unit, move: l.Move }); }).join('، ');
      const newT = newLines.map(fmt).join('، ');
      if (oldT !== newT) changes += (changes ? ' · ' : '') + 'الكميات: «' + oldT + '» ← «' + newT + '»';
      else newLines = null;
    }
    if (!changes) return { ok: true, changed: false };
    const f = { Ramp: ramp, Customer: customer, Park: iso(parkT), Title: h.name + ' · رمبة ' + ramp };
    if (depT) f.Depart = iso(depT);
    await update('stops', s.id, f);
    if (isOpen && ramp !== Number(s.Ramp)) await update('visits', s.VisitId, { Loc: ['R', h.id, ramp, s.id].join('|') });
    if (newLines) {
      for (const l of oldLines) await remove('lines', l.id);
      const t = iso(depT || s.Depart);
      await createMany('lines', newLines.map(function (x) {
        return { Title: x.room, StopId: s.id, VisitId: s.VisitId, Plate: s.Plate, Hangar: h.id, Customer: customer, Qty: x.qty, Unit: x.unit, Move: x.move, Time: t };
      }));
    } else if (customer !== String(s.Customer || '') && !isOpen) {
      const ls = await items('lines', F('StopId') + ' eq ' + s.id);
      for (const l of ls) await update('lines', l.id, { Customer: customer });
    }
    await log('تعديل محطة', 'S-' + s.id + ' · ' + s.Plate + ' · ' + changes + (reason ? ' · السبب: ' + reason : ''), s.VisitId);
    return { ok: true, changed: true };
  }

  async function addStop(_, visitId, d, reason) {
    need(['manager']);
    reason = txt(reason, 200); d = d || {};
    const v = await item('visits', visitId);
    if (!v) throw new Error('الزيارة غير موجودة.');
    const h = hangar(d.hangar);
    if (!h.full) throw new Error('اختر مونة 1 أو 3 أو 4.');
    const ramp = Number(d.ramp);
    if (!(ramp >= 1 && ramp <= h.ramps)) throw new Error('رقم الرمبة غير صحيح.');
    const customer = txt(d.customer, 80) || String(v.Customer);
    const parkT = parseLocal(d.park, 'وقت الاصطفاف'), depT = parseLocal(d.depart, 'وقت المغادرة');
    if (!parkT || !depT) throw new Error('وقت الاصطفاف ووقت المغادرة مطلوبان.');
    if (depT < parkT) throw new Error('وقت المغادرة قبل وقت الاصطفاف.');
    if (parkT.getTime() < ms(v.Arrival)) throw new Error('وقت الاصطفاف قبل وقت وصول المركبة.');
    if (v.Exit && depT.getTime() > ms(v.Exit)) throw new Error('وقت المغادرة بعد وقت خروج المركبة.');
    const o = await options();
    const lines = cleanLines(d.lines, o.units, null);
    const nextName = d.next && d.next !== 'exit' ? hName(d.next) : 'خروج';
    const s = await create('stops', { Title: h.name + ' · رمبة ' + ramp, VisitId: v.id, Plate: v.Title, Hangar: h.id, Ramp: ramp, Customer: customer,
      Park: iso(parkT), Depart: iso(depT), Next: nextName + ' (أضافها مدير الأمن)', Open: 'N', ParkBy: user.email, DepartBy: user.email });
    await createMany('lines', lines.map(function (x) {
      return { Title: x.room, StopId: s.id, VisitId: v.id, Plate: v.Title, Hangar: h.id, Customer: customer, Qty: x.qty, Unit: x.unit, Move: x.move, Time: iso(depT) };
    }));
    if (v.Status === 'IN' && String(v.Loc) === 'W|' + h.id) {
      await update('visits', v.id, { Loc: d.next && d.next !== 'exit' ? 'W|' + hangar(d.next).id : 'D|' + h.id });
    }
    await log('إضافة محطة', 'S-' + s.id + ' · ' + v.Title + ' · ' + h.name + ' رمبة ' + ramp + ' · ' + full(parkT) + ' – ' + full(depT) + ' · ' +
      lines.map(function (l) { return l.room + ':' + l.qty + ' ' + l.unit + ' ' + l.move; }).join('، ') + (reason ? ' · السبب: ' + reason : ''), v.id);
    return { ok: true, stopId: s.id };
  }

  // ---------- مدير الأمن: التقارير ----------
  const REPORTS = [
    { id: 'log', name: 'سجل الحركة · بحث وتعديل' }, { id: 'daily', name: 'ملخص يومي حسب الهنجر' }, { id: 'times', name: 'أوقات الانتظار والعمل' },
    { id: 'ramps', name: 'إشغال الرمبات' }, { id: 'customers', name: 'الحركة حسب العميل' }, { id: 'rooms', name: 'الكميات حسب الغرفة' },
    { id: 'transfers', name: 'النقل الداخلي' }, { id: 'peak', name: 'أوقات الذروة' }, { id: 'audit', name: 'التدقيق: حالات تحتاج مراجعة' },
    { id: 'edits', name: 'سجل تعديلات مدير الأمن' }, { id: 'noop', name: 'الزيارات بدون عملية' }, { id: 'guests', name: 'سجل الزوار' },
    { id: 'attday', name: 'كشف الدوام اليومي' }, { id: 'attmonth', name: 'ملخص دوام الموظفين للفترة' },
    { id: 'attpay', name: 'كشف الشهر للرواتب' }, { id: 'absence', name: 'الغياب' }, { id: 'latefreq', name: 'التأخير المتكرر' },
    { id: 'workleave', name: 'مغادرات العمل' }, { id: 'attdept', name: 'الحضور حسب القسم' }, { id: 'attaudit', name: 'حالات تحتاج إلى مراجعة (الدوام)' },
    { id: 'gsum', name: 'ملخص الزوار حسب القسم والمسؤول' }, { id: 'gfreq', name: 'الجهات المتكررة' }, { id: 'glong', name: 'زيارات طويلة أو بدون خروج' },
    { id: 'gpeak', name: 'أوقات الذروة للزوار' }, { id: 'attedits', name: 'سجل تعديلات الدوام والزوار' }
  ];
  const NONVEH = { guests: 1, attday: 1, attmonth: 1, attpay: 1, absence: 1, latefreq: 1, workleave: 1, attdept: 1, attaudit: 1, gsum: 1, gfreq: 1, glong: 1, gpeak: 1, attedits: 1 };
  const EDIT_LOG = ['تعديل حركة موظف', 'إضافة حركة موظف', 'حذف حركة موظف', 'تعديل زائر'];
  async function getReportList() { need(['manager', 'viewer']); return REPORTS; }

  function qtyText(o) { const k = Object.keys(o).filter(function (u) { return o[u]; }); return k.length ? k.map(function (u) { return o[u] + ' ' + u; }).join('، ') : '—'; }

  async function getReport(_, type, from, to, hid, cq) {
    need(['manager', 'viewer']);
    const rep = REPORTS.filter(function (r) { return r.id === type; })[0];
    if (!rep) throw new Error('تقرير غير معروف.');
    if (!from || !to) throw new Error('اختر الفترة.');
    if (from > to) throw new Error('تاريخ البداية بعد تاريخ النهاية.');
    const hf = Number(hid) || 0;
    cq = txt(cq, 60);
    const T = await thresholds();
    const a = iso(dayStart(from)), b = iso(dayStart(to) + 86400000);
    const rng = function (n) { return F(n) + ' ge ' + q(a) + ' and ' + F(n) + ' lt ' + q(b); };
    const VEH = !NONVEH[type];
    const res = await Promise.all([VEH ? items('visits', rng('Arrival')) : [], VEH ? items('stops', rng('Park')) : [], VEH ? items('lines', rng('Time')) : [],
      type === 'edits' || type === 'attedits' ? items('log', rng('Time')) : Promise.resolve([])]);
    const visits = res[0], stops = res[1], lines = res[2];
    const vById = {}; visits.forEach(function (v) { vById[v.id] = v; });
    const sByV = groupBy(stops, 'VisitId'), lByS = groupBy(lines, 'StopId');
    Object.keys(sByV).forEach(function (k) { sByV[k].sort(byPark); });
    const custOk = function (c) { return !cq || String(c || '').indexOf(cq) >= 0; };
    const qq = type === 'log' && cq ? (/\d/.test(cq) ? plate(cq) : cq) : '';
    const vlist = visits.filter(function (v) {
      return (type === 'log' ? (!qq || (plate(v.Title) + ' ' + v.Driver + ' ' + v.Customer + ' V-' + v.id).indexOf(qq) >= 0) : custOk(v.Customer)) && (!hf || Number(v.FirstHangar) === hf || (sByV[v.id] || []).some(function (s) { return Number(s.Hangar) === hf; }));
    });
    const slist = stops.filter(function (s) { return (!hf || Number(s.Hangar) === hf) && custOk(s.Customer); });
    const add = function (o, k, n) { o[k] = (o[k] || 0) + n; };
    const avg = function (x) { return x.length ? Math.round(x.reduce(function (p, c) { return p + c; }, 0) / x.length) : null; };
    const out = { title: rep.name, columns: [], rows: [], totals: null, note: '' };
    const qOf = function (vid) { const o = {}; (sByV[vid] || []).forEach(function (s) { (lByS[s.id] || []).forEach(function (l) { add(o, l.Move + ' ' + l.Unit, Number(l.Qty)); }); }); return o; };

    switch (type) {
      case 'log': {
        out.columns = MOVE_COLS;
        const mv = movementRows(vlist, sByV, lByS, hf);
        out.rows = mv.rows; out.ids = mv.ids;
        out.totals = ['المجموع: ' + vlist.length + ' زيارة'];
        break;
      }
      case 'daily': {
        out.columns = ['اليوم', 'الهنجر', 'مركبات', 'تحميل', 'تنزيل', 'نقل داخلي', 'الكميات'];
        const g = {};
        const slot = function (k) { return g[k] = g[k] || { n: 0, load: 0, unload: 0, tr: 0, q: {} }; };
        vlist.forEach(function (v) {
          const o = slot(dayKey(v.Arrival) + '|' + v.FirstHangar);
          o.n++;
          if (v.Purpose === 'تحميل') o.load++; else if (v.Purpose === 'تنزيل') o.unload++;
          else if (v.Purpose === BOTH) { o.load++; o.unload++; } else if (v.Purpose === TRANSFER) o.tr++;
        });
        slist.forEach(function (s) { const o = slot(dayKey(s.Park) + '|' + s.Hangar); (lByS[s.id] || []).forEach(function (l) { add(o.q, l.Move + ' ' + l.Unit, Number(l.Qty)); }); });
        let tn = 0;
        Object.keys(g).sort().forEach(function (k) {
          const p = k.split('|'), o = g[k];
          if (hf && Number(p[1]) !== hf) return;
          tn += o.n;
          out.rows.push([p[0].split('-').reverse().join('/'), hName(p[1]), o.n, o.load, o.unload, o.tr, qtyText(o.q)]);
        });
        out.totals = ['المجموع', '', tn, '', '', '', ''];
        out.note = 'المركبات محسوبة على الهنجر الأول عند الدخول، والكميات على الهنجر الذي سُجّلت فيه.';
        break;
      }
      case 'times':
        out.columns = ['الهنجر', 'عدد المحطات', 'متوسط الانتظار', 'متوسط العمل على الرمبة', 'أطول مدة على الرمبة', 'تجاوزت حد الرمبة', 'متوسط المدة الكلية'];
        HANGARS.forEach(function (h) {
          if (hf && h.id !== hf) return;
          const ss = slist.filter(function (s) { return Number(s.Hangar) === h.id; });
          const w = [], r = [], t = [];
          ss.forEach(function (s) {
            const vs = sByV[s.VisitId] || [], v = vById[s.VisitId];
            if (vs[0] === s && v) w.push(minsBetween(ms(v.Arrival), ms(s.Park)));
            if (s.Depart) r.push(minsBetween(ms(s.Park), ms(s.Depart)));
          });
          vlist.forEach(function (v) { if (Number(v.FirstHangar) === h.id && v.Exit) t.push(minsBetween(ms(v.Arrival), ms(v.Exit))); });
          if (!ss.length && !t.length) return;
          out.rows.push([h.name, ss.length, fmtMins(avg(w)), fmtMins(avg(r)), fmtMins(r.length ? Math.max.apply(null, r) : null),
            r.filter(function (m) { return m > T.ramp; }).length, fmtMins(avg(t))]);
        });
        out.note = 'الانتظار: من الوصول للبوابة حتى أول اصطفاف. حد الرمبة الحالي: ' + fmtMins(T.ramp) + '.';
        break;
      case 'ramps':
        out.columns = ['الهنجر', 'الرمبة', 'عدد المركبات', 'مجموع ساعات الإشغال', 'متوسط المدة'];
        HANGARS.filter(function (h) { return h.full && (!hf || h.id === hf); }).forEach(function (h) {
          for (let r = 1; r <= h.ramps; r++) {
            const ds = slist.filter(function (s) { return Number(s.Hangar) === h.id && Number(s.Ramp) === r && s.Depart; })
              .map(function (s) { return minsBetween(ms(s.Park), ms(s.Depart)); });
            out.rows.push([h.name, r, ds.length, fmtMins(ds.reduce(function (p, c) { return p + c; }, 0)), fmtMins(avg(ds))]);
          }
        });
        break;
      case 'customers': {
        out.columns = ['العميل', 'مركبات', 'تحميل', 'تنزيل', 'الكميات'];
        const g = {};
        const slot = function (c) { return g[c] = g[c] || { n: 0, load: 0, unload: 0, q: {} }; };
        vlist.forEach(function (v) { slot(v.Customer).n++; });
        slist.forEach(function (s) {
          const o = slot(s.Customer);
          (lByS[s.id] || []).forEach(function (l) { add(o.q, l.Move + ' ' + l.Unit, Number(l.Qty)); if (l.Move === 'تحميل') o.load += Number(l.Qty); else o.unload += Number(l.Qty); });
        });
        Object.keys(g).sort(function (x, y) { return g[y].n - g[x].n; }).forEach(function (c) { out.rows.push([c, g[c].n, g[c].load || '—', g[c].unload || '—', qtyText(g[c].q)]); });
        out.note = 'أعمدة التحميل والتنزيل مجموع الأعداد بكل الأنواع؛ التفصيل حسب النوع في عمود الكميات.';
        break;
      }
      case 'rooms': {
        out.columns = ['الهنجر', 'الغرفة', 'تنزيل (دخل)', 'تحميل (خرج)', 'عدد المركبات'];
        const g = {};
        slist.forEach(function (s) {
          (lByS[s.id] || []).forEach(function (l) {
            const k = s.Hangar + '|' + l.Title, o = g[k] = g[k] || { inQ: {}, outQ: {}, v: {} };
            add(l.Move === 'تنزيل' ? o.inQ : o.outQ, l.Unit, Number(l.Qty));
            o.v[s.VisitId] = 1;
          });
        });
        Object.keys(g).sort().forEach(function (k) { const p = k.split('|'); out.rows.push([hName(p[0]), p.slice(1).join('|'), qtyText(g[k].inQ), qtyText(g[k].outQ), Object.keys(g[k].v).length]); });
        break;
      }
      case 'transfers':
        out.columns = ['المركبة', 'العميل', 'المسار', 'الكميات', 'وقت التنقل', 'الوصول', 'الخروج'];
        vlist.filter(function (v) { return v.Purpose === TRANSFER; }).forEach(function (v) {
          const vs = sByV[v.id] || [], tr = [];
          for (let i = 1; i < vs.length; i++) if (vs[i - 1].Depart) tr.push(minsBetween(ms(vs[i - 1].Depart), ms(vs[i].Park)));
          out.rows.push([v.Title, v.Customer, vs.map(function (s) { return hName(s.Hangar); }).join(' ← ') || '—', qtyText(qOf(v.id)),
            tr.length ? tr.map(fmtMins).join(' + ') : '—', dm(v.Arrival), v.Exit ? dm(v.Exit) : 'داخل الموقع']); (out.ids = out.ids || []).push(String(v.id));
        });
        out.totals = ['المجموع: ' + out.rows.length + ' عملية نقل'];
        break;
      case 'peak': {
        out.columns = ['الساعة', 'عدد المركبات الواصلة', 'المتوسط اليومي'];
        const days = {}, hrs = []; for (let i = 0; i < 24; i++) hrs.push(0);
        vlist.forEach(function (v) { hrs[new Date(v.Arrival).getHours()]++; days[dayKey(v.Arrival)] = 1; });
        const nd = Math.max(1, Object.keys(days).length);
        hrs.forEach(function (n, h) { if (n) out.rows.push([m12(h * 60) + ' – ' + m12(h * 60 + 59), n, (n / nd).toFixed(1)]); });
        out.chart = hrs;
        out.note = 'عدد الأيام في الفترة التي فيها حركة: ' + Object.keys(days).length + '.';
        break;
      }
      case 'audit':
        out.columns = ['المركبة', 'العميل', 'الوصول', 'الملاحظة'];
        vlist.forEach(function (v) {
          const vs = sByV[v.id] || [], is = [];
          if (hangar(v.FirstHangar).full && !vs.length && v.Exit) is.push('خرجت بدون أي محطة مسجّلة');
          if (!v.Exit && ms(v.Arrival) < todayStart()) is.push('لم يُسجَّل خروجها');
          vs.forEach(function (s) {
            if (String(s.Next).indexOf('من البوابة') >= 0) is.push('خرجت وهي مسجّلة على رمبة ' + s.Ramp + ' · ' + hName(s.Hangar));
            if (String(s.Next).indexOf('مدير الأمن') >= 0) is.push('محطة أضافها مدير الأمن · ' + hName(s.Hangar));
            if (s.Depart && minsBetween(ms(s.Park), ms(s.Depart)) > T.ramp) is.push('على الرمبة ' + fmtMins(minsBetween(ms(s.Park), ms(s.Depart))) + ' · ' + hName(s.Hangar));
            if (s.Depart && !(lByS[s.id] || []).length) is.push('محطة بدون كميات · ' + hName(s.Hangar));
          });
          if (vs[0]) { const w = minsBetween(ms(v.Arrival), ms(vs[0].Park)); if (w > T.wait) is.push('انتظار ' + fmtMins(w) + ' قبل الرمبة'); }
          is.forEach(function (x) { out.rows.push([v.Title, v.Customer, dm(v.Arrival), x]); (out.ids = out.ids || []).push(String(v.id)); });
        });
        out.totals = ['المجموع: ' + out.rows.length + ' حالة'];
        break;
      case 'edits':
        out.columns = ['الوقت', 'المستخدم', 'العملية', 'التفاصيل'];
        res[3].filter(function (r) { return r.Device === ROLES.manager && (!cq || String(r.Details).indexOf(cq) >= 0); })
          .sort(function (x, y) { return ms(y.Time) - ms(x.Time); })
          .forEach(function (r) { out.rows.push([dm(r.Time), r.By, r.Title, r.Details]); });
        break;
      case 'noop': {
        out.columns = ['التاريخ', 'المركبة', 'العميل', 'الغاية', 'المرحلة', 'الهنجر', 'السبب', 'ملاحظة'];
        const byR = {}, byC = {};
        vlist.forEach(function (v) {
          const vs = (sByV[v.id] || []).filter(function (x) { return x.NoOp && (!hf || Number(x.Hangar) === hf); });
          vs.forEach(function (x) { (out.ids = out.ids || []).push(String(v.id)); out.rows.push([dDate(x.Depart || x.Park), v.Title, x.Customer || v.Customer, v.Purpose, 'على الرمبة', hName(x.Hangar), x.NoOp, x.NoOpNote || '']); add(byR, x.NoOp, 1); add(byC, x.Customer || v.Customer, 1); });
          if (v.NoOp && !vs.length) { (out.ids = out.ids || []).push(String(v.id)); out.rows.push([dDate(v.Exit || v.Arrival), v.Title, v.Customer, v.Purpose, 'قبل الاصطفاف (البوابة)', hName(v.FirstHangar), v.NoOp, v.NoOpNote || '']); add(byR, v.NoOp, 1); add(byC, v.Customer, 1); }
        });
        out.totals = ['المجموع: ' + out.rows.length + ' حالة'];
        out.note = 'حسب السبب: ' + (Object.keys(byR).map(function (k) { return k + ' ' + byR[k]; }).join(' · ') || '—') + '  |  حسب العميل: ' + (Object.keys(byC).sort(function (x, y) { return byC[y] - byC[x]; }).map(function (k) { return k + ' ' + byC[k]; }).join(' · ') || '—');
        break;
      }
      case 'guests': {
        out.columns = ['الزائر', 'الجهة', 'القسم', 'المسؤول', 'سبب الزيارة', 'المركبة', 'المرافقين', 'تاريخ الدخول', 'وقت الدخول', 'تاريخ الخروج', 'وقت الخروج', 'المدة'];
        const gs = (await safeItems('guests', rng('In'))).filter(function (g) { return !cq || (String(g.Title) + ' ' + g.Company + ' ' + g.Dept + ' ' + g.Host).indexOf(cq) >= 0; })
          .sort(function (x, y) { return ms(x.In) - ms(y.In); });
        const byD = {};
        out.idKind = 'guest';
        gs.forEach(function (g) {
          (out.ids = out.ids || []).push(String(g.id));
          out.rows.push([g.Title, g.Company || '', g.Dept || '', g.Host || '', g.Purpose || '', g.Plate || '', Number(g.Companions || 0), dDate(g.In), tAm(g.In),
            g.Out ? dDate(g.Out) : 'داخل الموقع', g.Out ? tAm(g.Out) : '', g.Out ? fmtMins(minsBetween(ms(g.In), ms(g.Out))) : '—']);
          add(byD, g.Dept || '—', 1);
        });
        out.totals = ['المجموع: ' + gs.length + ' زائر'];
        out.note = 'حسب القسم: ' + (Object.keys(byD).sort(function (x, y) { return byD[y] - byD[x]; }).map(function (k) { return k + ' ' + byD[k]; }).join(' · ') || '—');
        break;
      }
      case 'attday': case 'attmonth': {
        const A = await attendSummaries(from, to);
        const flt = function (e) { return !cq || (e.name + ' ' + e.no + ' ' + e.dept).indexOf(cq) >= 0; };
        if (type === 'attday') {
          out.columns = ['اليوم', 'الموظف', 'الرقم', 'القسم', 'الوردية', 'أول دخول', 'آخر خروج', 'ساعات التواجد', 'تأخير', 'مغادرة', 'مغادرة عمل', 'الحركات'];
          A.rows.filter(function (r) { return flt(r.emp); }).sort(function (x, y) { return (x.day < y.day ? -1 : x.day > y.day ? 1 : 0) || x.emp.name.localeCompare(y.emp.name, 'ar'); }).forEach(function (r) {
            out.rows.push([r.day.split('-').reverse().join('/'), r.emp.name, r.emp.no, r.emp.dept, r.shift + (r.emp.type !== 'شركة' ? ' · ' + r.emp.type : ''),
              r.firstIn ? tAm(r.firstIn) : '', r.lastOut ? tAm(r.lastOut) : (r.open ? 'متواجد' : ''), fmtMins(r.present),
              r['تأخير'] ? fmtMins(r['تأخير']) : '', r['مغادرة'] ? fmtMins(r['مغادرة']) : '', r['مغادرة عمل'] ? fmtMins(r['مغادرة عمل']) : '', r.events.join(' · ')]);
          });
          if (from === to) {
            const seen = {}; A.rows.forEach(function (r) { seen[r.emp.id] = 1; });
            const absent = A.emps.filter(function (e) { return !seen[e.id] && flt(e); });
            out.note = 'غير متواجدين ' + absent.length + ': ' + (absent.map(function (e) { return e.name; }).join('، ') || '—');
          }
          out.totals = ['المجموع: ' + out.rows.length + ' وردية'];
        } else {
          out.columns = ['الموظف', 'الرقم', 'القسم', 'نوع الدوام', 'أيام الحضور', 'ساعات التواجد', 'مرات التأخير', 'التأخير', 'المغادرة', 'مغادرة العمل'];
          const g = {};
          A.rows.forEach(function (r) { const k = r.emp.id, o = g[k] = g[k] || { e: r.emp, d: {}, p: 0, nl: 0, l: 0, m: 0, w: 0 };
            o.d[r.day] = 1; o.p += r.present; if (r['تأخير']) o.nl++; o.l += r['تأخير']; o.m += r['مغادرة']; o.w += r['مغادرة عمل']; });
          A.emps.forEach(function (e) { if (!g[e.id]) g[e.id] = { e: e, d: {}, p: 0, nl: 0, l: 0, m: 0, w: 0 }; });
          Object.keys(g).map(function (k) { return g[k]; }).filter(function (o) { return flt(o.e); }).sort(function (x, y) { return x.e.name.localeCompare(y.e.name, 'ar'); }).forEach(function (o) {
            out.rows.push([o.e.name, o.e.no, o.e.dept, o.e.type, Object.keys(o.d).length, fmtMins(o.p), o.nl, fmtMins(o.l), fmtMins(o.m), fmtMins(o.w)]);
          });
          out.totals = ['المجموع: ' + out.rows.length + ' موظف'];
        }
        out.note = (out.note ? out.note + '  |  ' : '') + 'المغادرة والتأخير على حساب الموظف، ومغادرة العمل لمهمة عمل.';
        break;
      }
      case 'attpay': case 'absence': case 'latefreq': case 'workleave': case 'attdept': case 'attaudit': {
        const A = await attendSummaries(from, to), off = await offDays();
        const flt = function (e) { return !cq || (e.name + ' ' + e.no + ' ' + e.dept).indexOf(cq) >= 0; };
        const today = localDay(Date.now()), days = [];
        for (let d = from; d <= to && days.length < 400; d = addDay(d, 1)) days.push(d);
        const byE = {}; A.rows.forEach(function (r) { (byE[r.emp.id] = byE[r.emp.id] || []).push(r); });
        const st = function (e, d) {
          const rs = (byE[e.id] || []).filter(function (r) { return r.day === d; });
          if (rs.length) return { k: rs.some(function (r) { return r['تأخير']; }) ? 'ت' : '✓', rs: rs };
          if (d > today || (e.since && d < e.since)) return { k: '' };
          if (off.isOff(d)) return { k: 'ع' };
          if (e.type !== 'شركة' && (byE[e.id] || []).some(function (r) { return r.day === addDay(d, -1) && r.shift === 'ليلي'; })) return { k: 'ع', why: 'بعد وردية ليلية' };
          if (d === today && Date.now() < dayStart(d) + (await_C(A)).start * 60000) return { k: '' };
          return { k: '✗' };
        };
        const emps = A.emps.filter(flt);
        if (type === 'attpay') {
          if (days.length > 31) throw new Error('كشف الرواتب لشهر واحد كحد أقصى. اختر فترة 31 يوماً أو أقل.');
          out.columns = ['الموظف', 'الرقم', 'القسم'].concat(days.map(function (d) { return d.slice(8) + '/' + d.slice(5, 7); }), ['حضور', 'غياب', 'عطل', 'مرات التأخير', 'التأخير', 'المغادرة', 'مغادرة العمل', 'ساعات التواجد']);
          emps.forEach(function (e) {
            let pr = 0, ab = 0, of = 0, nl = 0, l = 0, m = 0, w = 0, p = 0;
            const cells = days.map(function (d) { const x = st(e, d); if (x.k === '✓' || x.k === 'ت') pr++; if (x.k === '✗') ab++; if (x.k === 'ع') of++; if (x.k === 'ت') nl++; return x.k; });
            (byE[e.id] || []).forEach(function (r) { l += r['تأخير']; m += r['مغادرة']; w += r['مغادرة عمل']; p += r.present; });
            out.rows.push([e.name, e.no, e.dept].concat(cells, [pr, ab, of, nl, fmtMins(l), fmtMins(m), fmtMins(w), fmtMins(p)]));
          });
          out.totals = ['المجموع: ' + emps.length + ' موظف'];
          out.note = '✓ حضر · ت حضر متأخر · ✗ غاب · ع عطلة (' + off.label + '، العطل الرسمية، أو اليوم التالي لوردية ليلية للأمن والصيانة).';
          out.wide = true;
        } else if (type === 'absence') {
          out.columns = ['الموظف', 'الرقم', 'القسم', 'نوع الدوام', 'أيام الغياب', 'التواريخ'];
          emps.forEach(function (e) {
            const ab = days.filter(function (d) { return st(e, d).k === '✗'; });
            if (ab.length) { out.rows.push([e.name, e.no, e.dept, e.type, ab.length, ab.map(function (d) { return d.slice(8) + '/' + d.slice(5, 7); }).join('، ')]); (out.ids = out.ids || []).push(e.id); }
          });
          const ordA = out.rows.map(function (r, i) { return i; }).sort(function (a, b) { return out.rows[b][4] - out.rows[a][4]; });
          out.rows = ordA.map(function (i) { return out.rows[i]; }); if (out.ids) out.ids = ordA.map(function (i) { return out.ids[i]; });
          out.totals = ['المجموع: ' + out.rows.length + ' موظف غاب · ' + out.rows.reduce(function (a, r) { return a + r[4]; }, 0) + ' يوم غياب'];
          out.note = 'الغياب = يوم دوام لا يوجد فيه أي دخول. لا يُحتسب: ' + off.label + '، العطل الرسمية، اليوم التالي لوردية ليلية، والأيام السابقة لإضافة الموظف.';
          out.idKind = 'emp';
        } else if (type === 'latefreq') {
          out.columns = ['الموظف', 'الرقم', 'القسم', 'مرات التأخير', 'مجموع التأخير', 'متوسط التأخير', 'أطول تأخير', 'الأيام'];
          emps.forEach(function (e) {
            const ls = (byE[e.id] || []).filter(function (r) { return r['تأخير']; });
            if (!ls.length) return;
            const sum = ls.reduce(function (a, r) { return a + r['تأخير']; }, 0), mx = Math.max.apply(null, ls.map(function (r) { return r['تأخير']; }));
            out.rows.push([e.name, e.no, e.dept, ls.length, fmtMins(sum), fmtMins(Math.round(sum / ls.length)), fmtMins(mx), ls.map(function (r) { return r.day.slice(8) + '/' + r.day.slice(5, 7); }).join('، '), sum]);
            (out.ids = out.ids || []).push(e.id);
          });
          const ord = out.rows.map(function (r, i) { return i; }).sort(function (a, b) { return (out.rows[b][3] - out.rows[a][3]) || (out.rows[b][8] - out.rows[a][8]); });
          out.rows = ord.map(function (i) { return out.rows[i].slice(0, 8); }); out.ids = out.ids ? ord.map(function (i) { return out.ids[i]; }) : null;
          out.totals = ['المجموع: ' + out.rows.length + ' موظف تأخر'];
          out.idKind = 'emp';
        } else if (type === 'workleave') {
          out.columns = ['اليوم', 'الموظف', 'القسم', 'خرج', 'عاد', 'المدة', 'ملاحظة'];
          let tot = 0;
          emps.forEach(function (e) { (byE[e.id] || []).forEach(function (r) {
            r.recs.forEach(function (x, i) {
              if (x.Kind !== 'خروج' || x.Reason !== 'مغادرة عمل') return;
              const nx = r.recs[i + 1], t = ms(x.Time), b = nx && nx.Kind === 'دخول' ? ms(nx.Time) : 0;
              const mins = b ? minsBetween(t, b) : 0; tot += mins;
              out.rows.push([r.day.split('-').reverse().join('/'), e.name, e.dept, t12(t), b ? t12(b) : 'لم يعد', b ? fmtMins(mins) : '—', String(x.Note || '')]);
              (out.ids = out.ids || []).push(e.id);
            });
          }); });
          out.totals = ['المجموع: ' + out.rows.length + ' مغادرة · ' + fmtMins(tot)];
          out.idKind = 'emp';
        } else if (type === 'attdept') {
          out.columns = ['القسم', 'الموظفين', 'أيام الدوام المطلوبة', 'أيام الحضور', 'أيام الغياب', 'نسبة الحضور', 'مرات التأخير', 'مجموع التأخير', 'مغادرة', 'مغادرة عمل'];
          const g = {};
          emps.forEach(function (e) {
            const o = g[e.dept || '—'] = g[e.dept || '—'] || { n: 0, req: 0, pr: 0, ab: 0, nl: 0, l: 0, m: 0, w: 0 };
            o.n++;
            days.forEach(function (d) { const k = st(e, d).k; if (k === '✓' || k === 'ت') { o.pr++; o.req++; } if (k === '✗') { o.ab++; o.req++; } });
            (byE[e.id] || []).forEach(function (r) { if (r['تأخير']) o.nl++; o.l += r['تأخير']; o.m += r['مغادرة']; o.w += r['مغادرة عمل']; });
          });
          Object.keys(g).sort(function (a, b) { return a.localeCompare(b, 'ar'); }).forEach(function (k) { const o = g[k];
            out.rows.push([k, o.n, o.req, o.pr, o.ab, o.req ? Math.round(o.pr / o.req * 100) + '%' : '—', o.nl, fmtMins(o.l), fmtMins(o.m), fmtMins(o.w)]); });
          out.totals = ['المجموع: ' + emps.length + ' موظف'];
        } else {
          out.columns = ['اليوم', 'الموظف', 'القسم', 'الوردية', 'المشكلة'];
          const nowT = Date.now(), C = await_C(A);
          emps.forEach(function (e) { (byE[e.id] || []).forEach(function (r) {
            const is = [], w = shiftWin(e.type, { shift: r.shift, day: r.day }, C);
            for (let i = 1; i < r.recs.length; i++) if (r.recs[i].Kind === r.recs[i - 1].Kind) is.push(r.recs[i].Kind + ' مكرر الساعة ' + t12(ms(r.recs[i].Time)));
            if (r.recs[0].Kind === 'خروج') is.push('خروج بدون دخول قبله');
            if (r.open && nowT > w.end + 2 * 3600000) is.push('لم يسجّل خروجاً (انتهت الوردية ' + t12(w.end) + ')');
            if (r.present > 16 * 60) is.push('تواجد ' + fmtMins(r.present) + ' في وردية واحدة');
            is.forEach(function (x) { out.rows.push([r.day.split('-').reverse().join('/'), e.name, e.dept, r.shift, x]); (out.ids = out.ids || []).push(e.id); });
          }); });
          out.totals = ['المجموع: ' + out.rows.length + ' حالة'];
          out.note = 'اضغط على السطر لفتح حركات الموظف وتصحيحها.';
          out.idKind = 'emp';
        }
        break;
      }
      case 'gsum': case 'gfreq': case 'glong': case 'gpeak': {
        const T2 = await thresholds(), s2 = await settings(), longH = num(s2['الزيارة الطويلة (ساعة)'], 4);
        const gs = (await safeItems('guests', rng('In'))).filter(function (g) { return !cq || (String(g.Title) + ' ' + g.Company + ' ' + g.Dept + ' ' + g.Host).indexOf(cq) >= 0; });
        const dur = function (g) { return g.Out ? minsBetween(ms(g.In), ms(g.Out)) : null; };
        const avgD = function (arr) { const d = arr.map(dur).filter(function (x) { return x != null; }); return d.length ? fmtMins(Math.round(d.reduce(function (a, b) { return a + b; }, 0) / d.length)) : '—'; };
        if (type === 'gsum') {
          out.columns = ['القسم', 'المسؤول', 'عدد الزيارات', 'المرافقين', 'أكثر سبب', 'متوسط المدة'];
          const g = {};
          gs.forEach(function (x) { const k = (x.Dept || '—') + '|' + (x.Host || '—'); (g[k] = g[k] || []).push(x); });
          Object.keys(g).sort(function (a, b) { return g[b].length - g[a].length; }).forEach(function (k) {
            const arr = g[k], pc = {}; arr.forEach(function (x) { add(pc, x.Purpose || '—', 1); });
            const top = Object.keys(pc).sort(function (a, b) { return pc[b] - pc[a]; })[0];
            out.rows.push([k.split('|')[0], k.split('|')[1], arr.length, arr.reduce(function (a, x) { return a + Number(x.Companions || 0); }, 0), top + ' (' + pc[top] + ')', avgD(arr)]);
          });
          out.totals = ['المجموع: ' + gs.length + ' زيارة'];
        } else if (type === 'gfreq') {
          out.columns = ['الجهة / الشركة', 'عدد الزيارات', 'عدد الزوار المختلفين', 'الأقسام', 'متوسط المدة', 'آخر زيارة'];
          const g = {};
          gs.forEach(function (x) { const k = String(x.Company || '').trim() || '(بدون جهة)'; (g[k] = g[k] || []).push(x); });
          Object.keys(g).sort(function (a, b) { return g[b].length - g[a].length; }).forEach(function (k) {
            const arr = g[k], nm = {}, dp = {}; arr.forEach(function (x) { nm[String(x.Title).trim()] = 1; dp[x.Dept || '—'] = 1; });
            const last = Math.max.apply(null, arr.map(function (x) { return ms(x.In); }));
            out.rows.push([k, arr.length, Object.keys(nm).length, Object.keys(dp).join('، '), avgD(arr), dDate(last)]);
          });
          out.totals = ['المجموع: ' + Object.keys(g).length + ' جهة · ' + gs.length + ' زيارة'];
        } else if (type === 'glong') {
          out.columns = ['الزائر', 'الجهة', 'القسم', 'المسؤول', 'الدخول', 'الخروج', 'المدة', 'المشكلة'];
          const nowT = Date.now();
          gs.sort(function (a, b) { return ms(a.In) - ms(b.In); }).forEach(function (x) {
            const tin = ms(x.In), endT = dayStart(dayKey(tin)) + T2.end * 60000, d = x.Out ? minsBetween(tin, ms(x.Out)) : minsBetween(tin, nowT), is = [];
            if (!x.Out && dayKey(tin) < localDay(nowT)) is.push('لم يسجّل خروجاً');
            else if (!x.Out && nowT > endT) is.push('ما زال داخل الموقع بعد نهاية الدوام');
            if (d > longH * 60) is.push('أطول من ' + longH + ' ساعات');
            if (x.Out && ms(x.Out) > endT) is.push('خرج بعد نهاية الدوام');
            if (!is.length) return;
            out.rows.push([String(x.Title), x.Company || '', x.Dept || '', x.Host || '', dm(tin), x.Out ? dm(x.Out) : 'داخل الموقع', fmtMins(d), is.join(' · ')]);
            (out.ids = out.ids || []).push(String(x.id));
          });
          out.totals = ['المجموع: ' + out.rows.length + ' حالة'];
          out.note = 'الزيارة الطويلة = أكثر من ' + longH + ' ساعات (تُعدَّل من الإعدادات). اضغط على السطر لتصحيح الخروج.';
          out.idKind = 'guest';
        } else {
          out.columns = ['الساعة', 'عدد الزوار', 'المتوسط اليومي'];
          const hrs = [], days = {}, wd = [0, 0, 0, 0, 0, 0, 0]; for (let i = 0; i < 24; i++) hrs.push(0);
          gs.forEach(function (x) { const d = new Date(ms(x.In)); hrs[d.getHours()]++; days[dayKey(d)] = 1; wd[d.getDay()]++; });
          const nd = Math.max(1, Object.keys(days).length);
          hrs.forEach(function (n, h) { if (n) out.rows.push([m12(h * 60) + ' – ' + m12(h * 60 + 59), n, (n / nd).toFixed(1)]); });
          out.chart = hrs;
          const WD = ['الأحد', 'الاثنين', 'الثلاثاء', 'الأربعاء', 'الخميس', 'الجمعة', 'السبت'];
          out.note = 'حسب اليوم: ' + WD.map(function (n, i) { return wd[i] ? n + ' ' + wd[i] : ''; }).filter(Boolean).join(' · ') + '  |  أيام فيها زوار: ' + Object.keys(days).length;
          out.totals = ['المجموع: ' + gs.length + ' زائر'];
        }
        break;
      }
      case 'attedits':
        out.columns = ['الوقت', 'المستخدم', 'العملية', 'التفاصيل'];
        res[3].filter(function (r) { return EDIT_LOG.indexOf(String(r.Title)) >= 0 && (!cq || String(r.Details).indexOf(cq) >= 0); })
          .sort(function (x, y) { return ms(y.Time) - ms(x.Time); })
          .forEach(function (r) { out.rows.push([dm(r.Time), r.By, r.Title, r.Details]); });
        out.totals = ['المجموع: ' + out.rows.length + ' تعديل'];
        break;
    }
    out.rows = out.rows.map(function (row) { return row.map(function (c) { return c == null ? '' : String(c); }); });
    if (out.totals) out.totals = out.totals.map(String);
    out.range = from.split('-').reverse().join('/') + ' – ' + to.split('-').reverse().join('/');
    out.filters = (hf ? hName(hf) : 'كل الهناجر') + (cq ? ' · العميل: ' + cq : '');
    out.printed = dm(Date.now());
    out.meta = reportMeta(from, to, hf, cq, null, NONVEH[type] ? (/^g/.test(type) ? 'guest' : 'emp') : '');
    return out;
  }


  // ===================== الزوار =====================

  async function getGuestState() {
    need(['gate', 'manager', 'viewer']);
    const res = await Promise.all([items('guests', F('Status') + " eq 'IN'"), items('guests', F('In') + ' ge ' + q(iso(todayStart()))), options(), thresholds()]);
    const T = res[3], endT = todayStart() + T.end * 60000;
    return { now: Date.now(), depts: res[2].depts, purposes: res[2].guestPurposes, todayCount: res[1].length,
      today: res[1].map(function (g) { return { id: String(g.id), name: String(g.Title), company: String(g.Company || ''), dept: String(g.Dept || ''), host: String(g.Host || ''), purpose: String(g.Purpose || ''), in: ms(g.In), out: g.Out ? ms(g.Out) : 0 }; })
        .sort(function (a, b) { return b.in - a.in; }),
      inside: res[0].map(function (g) {
        return { id: String(g.id), name: String(g.Title), company: String(g.Company || ''), dept: String(g.Dept || ''), host: String(g.Host || ''),
          purpose: String(g.Purpose || ''), plate: String(g.Plate || ''), companions: Number(g.Companions || 0), in: ms(g.In), late: Date.now() > endT || ms(g.In) < todayStart() };
      }).sort(function (a, b) { return a.in - b.in; }) };
  }

  async function registerGuest(_, d) {
    need(['gate']);
    await openCheck();
    d = d || {};
    const o = await options();
    const name = txt(d.name, 80), company = txt(d.company, 80), dept = txt(d.dept, 60), host = txt(d.host, 60), purpose = txt(d.purpose, 40);
    if (!name) throw new Error('اسم الزائر مطلوب.');
    const dp = o.depts.filter(function (x) { return x.name === dept; })[0];
    if (!dp) throw new Error('اختر القسم.');
    if (dp.hosts.length > 1 && dp.hosts.indexOf(host) < 0) throw new Error('اختر المسؤول في قسم ' + dept + '.');
    if (o.guestPurposes.indexOf(purpose) < 0) throw new Error('اختر سبب الزيارة.');
    const g = await create('guests', { Title: name, Company: company, Dept: dept, Host: dp.hosts.length > 1 ? host : (dp.hosts[0] || ''), Purpose: purpose,
      Plate: plate(d.plate || ''), Companions: Math.max(0, Number(digits(d.companions)) || 0), In: iso(Date.now()), Status: 'IN', InBy: user.email });
    await log('دخول زائر', name + ' · ' + dept + ' · ' + purpose);
    return { ok: true, name: name, id: g.id };
  }

  async function guestExit(_, id) {
    need(['gate']);
    await openCheck();
    const g = await item('guests', id);
    if (!g || g.Status !== 'IN') throw new Error('الزائر مسجّل خروجه مسبقاً.');
    await update('guests', g.id, { Out: iso(Date.now()), Status: 'OUT', OutBy: user.email });
    await log('خروج زائر', String(g.Title) + ' · ' + String(g.Dept || ''));
    return { ok: true, name: String(g.Title) };
  }

  // ===================== دوام الموظفين =====================

  async function shiftCfg() {
    const s = await settings(), T = await thresholds();
    return { start: T.start, end: T.end,
      'أمن': { from: minutesOfDay(s['وردية الأمن الليلية من'], 960), to: minutesOfDay(s['وردية الأمن الليلية إلى'], 420) },
      'صيانة': { from: minutesOfDay(s['وردية الصيانة الليلية من'], 960), to: minutesOfDay(s['وردية الصيانة الليلية إلى'], 480) } };
  }
  function addDay(key, n) { const t = dayStart(key) + n * 86400000 + 3 * 3600000; return dayKey(t); }
  // الوردية من وقت الدخول: الشركة صباحي دائماً؛ الأمن والصيانة: قبل 12 الظهر صباحي، بعدها ليلي، وقبل 5 الصبح تابع لليلي أمس
  function shiftOf(type, t, C) {
    const d = new Date(t), m = d.getHours() * 60 + d.getMinutes(), day = dayKey(t);
    if (type === 'أمن' || type === 'صيانة') {
      if (m < 300) return { shift: 'ليلي', day: addDay(day, -1) };
      if (m >= 720) return { shift: 'ليلي', day: day };
    }
    return { shift: 'صباحي', day: day };
  }
  function shiftWin(type, sh, C) {
    const base = dayStart(sh.day);
    if (sh.shift === 'ليلي') { const n = C[type] || C['أمن']; return { start: base + n.from * 60000, end: base + 86400000 + n.to * 60000, label: m12(n.from) + ' – ' + m12(n.to) }; }
    return { start: base + C.start * 60000, end: base + C.end * 60000, label: m12(C.start) + ' – ' + m12(C.end) };
  }
  function empRow(e) {
    return { id: String(e.id), name: String(e.Title || ''), no: String(e.EmpNo || ''), dept: String(e.Dept || ''),
      type: SHIFT_TYPES.indexOf(String(e.ShiftType || '').trim()) >= 0 ? String(e.ShiftType).trim() : 'شركة', since: e.Created ? dayKey(e.Created) : '' };
  }
  async function activeEmps() {
    return (await safeItems('emps')).filter(function (e) { return String(e.Active || 'نعم').trim() !== 'لا'; }).map(empRow)
      .sort(function (a, b) { return a.name.localeCompare(b.name, 'ar'); });
  }

  async function getAttendState() {
    need(['gate', 'manager', 'viewer']);
    const since = Date.now() - 40 * 3600000;
    const res = await Promise.all([activeEmps(), safeItems('attend', F('Time') + ' ge ' + q(iso(since))), shiftCfg()]);
    const C = res[2], rBy = groupBy(res[1], 'EmpId');
    const list = res[0].map(function (e) {
      const rs = (rBy[e.id] || []).sort(function (a, b) { return ms(a.Time) - ms(b.Time); }), last = rs[rs.length - 1];
      const inside = !!last && last.Kind === 'دخول';
      const t0 = todayStart();
      const x = Object.assign(e, { inside: inside, last: last ? ms(last.Time) : 0, lastKind: last ? String(last.Kind) : '', lastReason: last ? String(last.Reason || '') : '',
        today: rs.filter(function (r) { return ms(r.Time) >= t0 || (inside && r.ShiftDay === last.ShiftDay && r.Shift === last.Shift); })
          .map(function (r) { return { k: String(r.Kind), t: ms(r.Time), r: String(r.Reason || ''), m: Number(r.Mins || 0), n: String(r.Note || '') }; }) });
      if (inside) { const sh = { shift: String(last.Shift), day: String(last.ShiftDay) }; x.shift = sh.shift; x.win = shiftWin(e.type, sh, C).label;
        const first = rs.filter(function (r) { return r.ShiftDay === last.ShiftDay && r.Shift === last.Shift && r.Kind === 'دخول'; })[0];
        x.lateMins = first && first.Reason === 'تأخير' ? Number(first.Mins || 0) : 0; }
      return x;
    });
    return { now: Date.now(), emps: list, present: list.filter(function (e) { return e.inside; }).length };
  }

  async function getEmpHistory(_, empId, fromKey, toKey) {
    need(['manager', 'viewer']);
    const e0 = await item('emps', empId);
    if (!e0) throw new Error('الموظف غير موجود.');
    const e = empRow(e0), C = await shiftCfg();
    const today = localDay(Date.now());
    toKey = /^\d{4}-\d{2}-\d{2}$/.test(toKey || '') ? toKey : today;
    fromKey = /^\d{4}-\d{2}-\d{2}$/.test(fromKey || '') ? fromKey : addDay(toKey, -6);
    if (fromKey > toKey) { const t = fromKey; fromKey = toKey; toKey = t; }
    const recs = (await safeItems('attend', F('EmpId') + ' eq ' + e.id + ' and ' + F('Time') + ' ge ' + q(iso(dayStart(fromKey))) + ' and ' + F('Time') + ' lt ' + q(iso(dayStart(toKey) + 2 * 86400000))))
      .filter(function (r) { return r.ShiftDay >= fromKey && r.ShiftDay <= toKey; }).sort(function (a, b) { return ms(a.Time) - ms(b.Time); });
    const g = {}, order = [];
    recs.forEach(function (r) { const k = r.ShiftDay + '|' + r.Shift; if (!g[k]) { g[k] = []; order.push(k); } g[k].push(r); });
    const tot = { days: {}, present: 0, 'تأخير': 0, 'مغادرة': 0, 'مغادرة عمل': 0, lateCount: 0 };
    const shifts = order.reverse().map(function (k) {
      const rs = g[k], sm = shiftSummary(e, rs, C, Date.now());
      tot.days[sm.day] = 1; tot.present += sm.present; tot['تأخير'] += sm['تأخير']; tot['مغادرة'] += sm['مغادرة']; tot['مغادرة عمل'] += sm['مغادرة عمل']; if (sm['تأخير']) tot.lateCount++;
      let lastOut = null;
      return { day: sm.day, shift: sm.shift, win: shiftWin(e.type, { shift: sm.shift, day: sm.day }, C).label, present: sm.present, open: sm.open,
        late: sm['تأخير'], leave: sm['مغادرة'], work: sm['مغادرة عمل'],
        events: rs.map(function (r) {
          const t = ms(r.Time), ev = { id: String(r.id), k: String(r.Kind), t: t, r: String(r.Reason || ''), m: Number(r.Mins || 0), n: String(r.Note || ''), by: String(r.By || ''), back: 0 };
          if (r.Kind === 'دخول' && lastOut) { ev.back = minsBetween(lastOut, t); }
          lastOut = r.Kind === 'خروج' ? t : null;
          return ev;
        }) };
    });
    return { emp: e, from: fromKey, to: toKey, shifts: shifts,
      totals: { days: Object.keys(tot.days).length, present: tot.present, late: tot['تأخير'], lateCount: tot.lateCount, leave: tot['مغادرة'], work: tot['مغادرة عمل'] } };
  }

  function parseLocal(v) {
    const m = String(v || '').match(/^(\d{4})-(\d{2})-(\d{2})T(\d{2}):(\d{2})/);
    if (!m) throw new Error('اكتب التاريخ والوقت.');
    const t = new Date(+m[1], +m[2] - 1, +m[3], +m[4], +m[5]).getTime();
    if (t > Date.now() + 5 * 60000) throw new Error('الوقت بالمستقبل.');
    return t;
  }
  function attFields(e, kind, t, reason, note, C, lastIn) {
    const sh = kind === 'خروج' && lastIn ? { shift: String(lastIn.Shift), day: String(lastIn.ShiftDay) } : shiftOf(e.type, t, C), w = shiftWin(e.type, sh, C);
    let mins = 0;
    if (reason === 'تأخير' && kind === 'دخول') mins = minsBetween(w.start, t);
    else if (reason && kind === 'خروج') mins = minsBetween(t, Math.max(t, w.end));
    return { Kind: kind, Time: iso(t), ShiftDay: sh.day, Shift: sh.shift, Reason: reason, Mins: mins, Note: note };
  }
  function cleanAtt(d) {
    const kind = d.kind === 'خروج' ? 'خروج' : d.kind === 'دخول' ? 'دخول' : '';
    if (!kind) throw new Error('اختر نوع الحركة.');
    const reason = ATT_REASONS.indexOf(d.reason) >= 0 ? d.reason : '';
    return { kind: kind, reason: reason, note: txt(d.note, 120) };
  }
  function needWhy(why) { why = txt(why, 120); if (!why) throw new Error('اكتب سبب التعديل.'); return why; }
  async function saveAttend(_, recId, empId, d, why) {
    need(['manager']);
    why = needWhy(why); d = d || {};
    const C = await shiftCfg(), c = cleanAtt(d), t = parseLocal(d.time);
    let e, old = null;
    if (recId) { old = await item('attend', recId); if (!old) throw new Error('الحركة غير موجودة.'); empId = old.EmpId; }
    const e0 = await item('emps', empId); if (!e0) throw new Error('الموظف غير موجود.'); e = empRow(e0);
    let lastIn = null;
    if (c.kind === 'خروج') {
      const near = (await items('attend', F('EmpId') + ' eq ' + e.id + ' and ' + F('Time') + ' ge ' + q(iso(t - 20 * 3600000)) + ' and ' + F('Time') + ' le ' + q(iso(t))))
        .filter(function (r) { return !old || r.id !== old.id; }).sort(function (a, b) { return ms(a.Time) - ms(b.Time); });
      const lr = near[near.length - 1]; if (lr && lr.Kind === 'دخول') lastIn = lr;
    }
    const f = attFields(e, c.kind, t, c.reason, c.note, C, lastIn);
    if (old) {
      await update('attend', old.id, f);
      await log('تعديل حركة موظف', e.name + ' · كانت ' + old.Kind + ' ' + dm(old.Time) + (old.Reason ? ' (' + old.Reason + ')' : '') + ' ← أصبحت ' + c.kind + ' ' + dm(t) + (c.reason ? ' (' + c.reason + ')' : '') + ' · السبب: ' + why);
    } else {
      await create('attend', Object.assign({ Title: e.name, EmpId: Number(e.id), EmpNo: e.no, Dept: e.dept, By: user.email }, f));
      await log('إضافة حركة موظف', e.name + ' · ' + c.kind + ' ' + dm(t) + (c.reason ? ' (' + c.reason + ')' : '') + ' · السبب: ' + why);
    }
    return { ok: true, day: f.ShiftDay };
  }
  async function deleteAttend(_, recId, why) {
    need(['manager']);
    why = needWhy(why);
    const old = await item('attend', recId); if (!old) throw new Error('الحركة غير موجودة.');
    await remove('attend', old.id);
    await log('حذف حركة موظف', String(old.Title) + ' · ' + old.Kind + ' ' + dm(old.Time) + (old.Reason ? ' (' + old.Reason + ')' : '') + ' · السبب: ' + why);
    return { ok: true };
  }
  async function getGuest(_, id) {
    need(['manager', 'viewer']);
    const g = await item('guests', id); if (!g) throw new Error('الزيارة غير موجودة.');
    const o = await options();
    return { id: String(g.id), name: String(g.Title), company: String(g.Company || ''), dept: String(g.Dept || ''), host: String(g.Host || ''), purpose: String(g.Purpose || ''),
      plate: String(g.Plate || ''), companions: Number(g.Companions || 0), in: ms(g.In), out: g.Out ? ms(g.Out) : 0, inBy: String(g.InBy || ''), outBy: String(g.OutBy || ''),
      depts: o.depts, purposes: o.guestPurposes };
  }
  async function updateGuest(_, id, d, why) {
    need(['manager']);
    why = needWhy(why); d = d || {};
    const g = await item('guests', id); if (!g) throw new Error('الزيارة غير موجودة.');
    const name = txt(d.name, 80); if (!name) throw new Error('اسم الزائر مطلوب.');
    const sameMin = function (a, b) { return Math.floor(a / 60000) === Math.floor(b / 60000); };
    let tin = parseLocal(d.in), tout = d.out ? parseLocal(d.out) : 0;
    if (sameMin(tin, ms(g.In))) tin = ms(g.In);
    if (tout && g.Out && sameMin(tout, ms(g.Out))) tout = ms(g.Out);
    if (tout && tout < tin) throw new Error('وقت الخروج قبل وقت الدخول.');
    const f = { Title: name, Company: txt(d.company, 80), Dept: txt(d.dept, 60), Host: txt(d.host, 60), Purpose: txt(d.purpose, 40), Plate: txt(d.plate, 20),
      Companions: Math.max(0, Math.min(50, Number(d.companions) || 0)), In: iso(tin), Out: tout ? iso(tout) : null, Status: tout ? 'OUT' : 'IN' };
    const ch = [];
    [['Title', 'الاسم'], ['Company', 'الجهة'], ['Dept', 'القسم'], ['Host', 'المسؤول'], ['Purpose', 'السبب'], ['Plate', 'المركبة'], ['Companions', 'المرافقين']].forEach(function (k) {
      if (String(g[k[0]] == null ? '' : g[k[0]]) !== String(f[k[0]])) ch.push(k[1] + ': ' + (g[k[0]] || '—') + ' ← ' + (f[k[0]] || '—')); });
    if (ms(g.In) !== tin) ch.push('الدخول: ' + dm(g.In) + ' ← ' + dm(tin));
    if ((g.Out ? ms(g.Out) : 0) !== tout) ch.push('الخروج: ' + (g.Out ? dm(g.Out) : '—') + ' ← ' + (tout ? dm(tout) : '—'));
    if (!ch.length) return { changed: false };
    if (!tout && g.Out) f.OutBy = ''; if (tout && !g.Out) f.OutBy = user.email;
    await update('guests', g.id, f);
    await log('تعديل زائر', name + ' · ' + ch.join(' · ') + ' · السبب: ' + why);
    return { changed: true };
  }

  async function clockEmp(_, empId, kindIn, reason, note) {
    need(['gate']);
    await openCheck();
    const e0 = await item('emps', empId);
    if (!e0) throw new Error('الموظف غير موجود.');
    const e = empRow(e0), K = kindIn === 'in' ? 'دخول' : 'خروج', now = Date.now(), C = await shiftCfg();
    const rs = (await items('attend', F('EmpId') + ' eq ' + e.id + ' and ' + F('Time') + ' ge ' + q(iso(now - 40 * 3600000)))).sort(function (a, b) { return ms(a.Time) - ms(b.Time); });
    const last = rs[rs.length - 1], isIn = !!last && last.Kind === 'دخول';
    let sh;
    if (K === 'خروج' && isIn) sh = { shift: String(last.Shift), day: String(last.ShiftDay) };
    else if (K === 'دخول' && last && last.Kind === 'خروج') {
      const prev = { shift: String(last.Shift), day: String(last.ShiftDay) }, w = shiftWin(e.type, prev, C);
      sh = now < w.end ? prev : shiftOf(e.type, now, C);
    } else sh = shiftOf(e.type, now, C);
    const w = shiftWin(e.type, sh, C);
    let mins = 0, outside = false, msg = '';
    if (K === 'دخول' && now >= w.start + 60000) {
      const backFrom = last && last.Kind === 'خروج' && last.ShiftDay === sh.day && last.Shift === sh.shift ? ms(last.Time) : 0;
      outside = now < w.end || !backFrom;
      mins = backFrom ? minsBetween(backFrom, now) : minsBetween(w.start, now);
      msg = backFrom ? 'رجوع بعد غياب ' + fmtMins(mins) + ' (من ' + t12(backFrom) + ')' : 'الدخول ' + t12(now) + ' بعد بداية الدوام (' + t12(w.start) + ') بـ ' + fmtMins(mins);
    }
    if (K === 'خروج' && now < w.end && now > w.start) { outside = true; mins = minsBetween(now, w.end); msg = 'الخروج ' + t12(now) + ' قبل نهاية الدوام (' + t12(w.end) + ') بـ ' + fmtMins(mins); }
    if (outside && !reason) return { needReason: true, message: msg, reasons: ATT_REASONS, name: e.name };
    if (outside && ATT_REASONS.indexOf(reason) < 0) throw new Error('اختر السبب.');
    await create('attend', { Title: e.name, EmpId: Number(e.id), EmpNo: e.no, Dept: e.dept, Kind: K, Time: iso(now), ShiftDay: sh.day, Shift: sh.shift,
      Reason: outside ? reason : '', Mins: outside ? mins : 0, Note: txt(note, 120), By: user.email });
    await log(K + ' موظف', e.name + (outside ? ' · ' + reason + ' · ' + fmtMins(mins) : ''));
    return { ok: true, name: e.name, kind: K };
  }

  // ملخص دوام موظف لوردية: الحضور، التأخير، المغادرة، مغادرة العمل
  function shiftSummary(e, recs, C, nowT) {
    const sh = { shift: String(recs[0].Shift), day: String(recs[0].ShiftDay) }, w = shiftWin(e.type, sh, C);
    const out = { day: sh.day, shift: sh.shift, firstIn: 0, lastOut: 0, present: 0, 'تأخير': 0, 'مغادرة': 0, 'مغادرة عمل': 0, open: false, events: [] };
    let inAt = 0, pend = null;
    recs.forEach(function (r) {
      const t = ms(r.Time);
      out.events.push((r.Kind === 'دخول' ? 'د ' : 'خ ') + t12(t) + (r.Reason ? ' (' + r.Reason + ')' : ''));
      if (r.Kind === 'دخول') {
        if (!out.firstIn) { out.firstIn = t; if (r.Reason && !pend) out[r.Reason] += Number(r.Mins || 0); }
        if (pend) { out[pend.reason] += minsBetween(pend.t, t); pend = null; }
        inAt = t;
      } else {
        if (inAt) { out.present += minsBetween(inAt, t); inAt = 0; }
        out.lastOut = t;
        if (r.Reason) pend = { reason: r.Reason, t: t };
      }
    });
    if (pend) out[pend.reason] += minsBetween(pend.t, Math.max(pend.t, w.end));
    if (inAt) { out.open = true; out.present += minsBetween(inAt, Math.min(nowT, Math.max(inAt, w.end))); }
    return out;
  }
  function await_C(A) { return A.C; }
  const WDAYS = ['الأحد', 'الاثنين', 'الثلاثاء', 'الأربعاء', 'الخميس', 'الجمعة', 'السبت'];
  function holidayKey(v) {
    let m = String(v).match(/(\d{4})-(\d{1,2})-(\d{1,2})/); if (m) return m[1] + '-' + pad(m[2]) + '-' + pad(m[3]);
    m = String(v).match(/(\d{1,2})\/(\d{1,2})\/(\d{4})/); if (m) return m[3] + '-' + pad(m[2]) + '-' + pad(m[1]);
    return '';
  }
  async function offDays() {
    const s = await settings(), raw = String(s['أيام العطلة الأسبوعية'] == null ? 'الجمعة، السبت' : s['أيام العطلة الأسبوعية']);
    const wd = WDAYS.map(function (n, i) { return raw.indexOf(n) >= 0 ? i : -1; }).filter(function (i) { return i >= 0; });
    const hol = {};
    (await items('options')).forEach(function (r) { if (String(r.Kind || '').trim() === 'عطلة رسمية') { const k = holidayKey(r.Title); if (k) hol[k] = String(r.Title); } });
    return { isOff: function (d) { return wd.indexOf(new Date(d + 'T12:00:00').getDay()) >= 0 || !!hol[d]; }, label: wd.map(function (i) { return WDAYS[i]; }).join(' و') || 'بدون عطلة أسبوعية' };
  }
  async function attendSummaries(fromKey, toKey) {
    const C = await shiftCfg(), emps = await activeEmps();
    const recs = await safeItems('attend', F('Time') + ' ge ' + q(iso(dayStart(fromKey))) + ' and ' + F('Time') + ' lt ' + q(iso(dayStart(toKey) + 2 * 86400000)));
    const eBy = {}; emps.forEach(function (e) { eBy[e.id] = e; });
    const g = {};
    recs.forEach(function (r) { if (r.ShiftDay < fromKey || r.ShiftDay > toKey) return; const k = r.EmpId + '|' + r.ShiftDay + '|' + r.Shift; (g[k] = g[k] || []).push(r); });
    const rows = Object.keys(g).map(function (k) {
      const rs = g[k].sort(function (a, b) { return ms(a.Time) - ms(b.Time); }), e = eBy[rs[0].EmpId] || { id: String(rs[0].EmpId), name: String(rs[0].Title), no: String(rs[0].EmpNo || ''), dept: String(rs[0].Dept || ''), type: 'شركة' };
      return Object.assign({ emp: e, recs: rs }, shiftSummary(e, rs, C, Date.now()));
    });
    return { emps: emps, rows: rows, C: C };
  }

  // ===================== إدارة الموظفين (مدير الأمن) =====================

  async function getEmpsAdmin() {
    need(['manager']);
    const o = await options();
    return { emps: (await safeItems('emps')).map(function (e) { return Object.assign(empRow(e), { active: String(e.Active || 'نعم').trim() !== 'لا' }); })
      .sort(function (a, b) { return a.name.localeCompare(b.name, 'ar'); }), types: SHIFT_TYPES, depts: o.depts.map(function (d) { return d.name; }) };
  }
  async function addEmps(_, text) {
    need(['manager']);
    const existing = {}, stopped = {}; (await items('emps')).forEach(function (e) { const n = String(e.Title).trim(); if (String(e.Active || 'نعم').trim() === 'لا') stopped[n] = e.id; else existing[n] = 1; });
    const revive = [];
    const add = [], bad = []; let dup = 0;
    String(text || '').split(/\r?\n/).forEach(function (line, i) {
      const c = line.split(/\t|\s*[,،|]\s*/).map(function (x) { return txt(x, 60); });
      if (!c[0]) return;
      if (existing[c[0]]) { dup++; return; }
      if (stopped[c[0]]) { revive.push(stopped[c[0]]); existing[c[0]] = 1; return; }
      const type = c[3] || 'شركة';
      if (SHIFT_TYPES.indexOf(type) < 0) { bad.push('السطر ' + (i + 1) + ': نوع الدوام لازم يكون شركة أو أمن أو صيانة'); return; }
      existing[c[0]] = 1;
      add.push({ Title: c[0], EmpNo: c[1] || '', Dept: c[2] || '', ShiftType: type, Active: 'نعم' });
    });
    if (bad.length) throw new Error(bad.slice(0, 3).join(' · '));
    if (!add.length && !revive.length) throw new Error(dup ? 'جميع الأسماء موجودة مسبقاً.' : 'الصق الموظفين أولاً: الاسم، الرقم الوظيفي، القسم، نوع الدوام.');
    if (add.length) await createMany('emps', add);
    for (let i = 0; i < revive.length; i++) await update('emps', revive[i], { Active: 'نعم' });
    await log('إضافة موظفين', add.length + ' موظف' + (revive.length ? ' · إعادة تفعيل ' + revive.length : ''));
    return { added: add.length + revive.length, dup: dup };
  }
  async function deleteEmp(_, id) {
    need(['manager']);
    const e = await item('emps', id);
    if (!e) return true;
    await update('emps', e.id, { Active: 'لا' });
    await log('إيقاف موظف', String(e.Title));
    return true;
  }

  // ===================== الإعداد لأول مرة =====================

  function colDef(c) {
    const d = { name: c[0], displayName: c[3] };
    if (c[1] === 'number') d.number = {};
    else if (c[1] === 'dateTime') d.dateTime = { format: 'dateTime' };
    else if (c[1] === 'note') d.text = { allowMultipleLines: true };
    else d.text = {};
    if (c[2]) d.indexed = true;
    return d;
  }

  // ===================== إدارة القوائم (مدير الأمن) =====================

  const OPTION_KINDS = ['عميل', 'صنف', 'نوع الكمية', 'غرف مونة 1', 'غرف مونة 3', 'غرف مونة 4', 'قسم', 'سبب الزيارة', 'سبب عدم العملية', 'عطلة رسمية'];

  async function getOptionsAdmin() {
    need(['manager']);
    const rows = (await items('options')).map(function (r) { return { id: r.id, value: String(r.Title || ''), kind: String(r.Kind || '').trim() }; });
    rows.sort(function (a, b) { return a.value.localeCompare(b.value, 'ar', { numeric: true }); });
    return { kinds: OPTION_KINDS.slice(), rows: rows };
  }

  async function addOptions(_, kind, text) {
    need(['manager']);
    kind = String(kind || '').trim();
    if (OPTION_KINDS.indexOf(kind) < 0) throw new Error('اختر نوع القائمة.');
    const existing = {};
    (await items('options')).forEach(function (r) { existing[String(r.Kind || '').trim() + '|' + String(r.Title || '').trim()] = 1; });
    const seen = {}, add = [];
    let dup = 0;
    String(text || '').split(/\r?\n/).forEach(function (line) {
      const v = txt(line.split('\t')[0], 80);
      if (!v) return;
      if (existing[kind + '|' + v] || seen[v]) { dup++; return; }
      seen[v] = 1; add.push({ Title: v, Kind: kind });
    });
    if (!add.length) throw new Error(dup ? 'جميع الأسماء موجودة مسبقاً.' : 'الصق الأسماء أولاً، كل اسم بسطر.');
    await createMany('options', add);
    optionsCache = null;
    await log('إضافة قائمة', kind + ': ' + add.length + ' سطر');
    return { added: add.length, dup: dup };
  }

  async function deleteOption(_, id) {
    need(['manager']);
    const r = await item('options', id);
    if (!r) return true;
    await remove('options', id);
    optionsCache = null;
    await log('حذف من قائمة', String(r.Kind || '') + ': ' + String(r.Title || ''));
    return true;
  }

  async function setupLists(progress) {
    const say = progress || function () {};
    const sid = await site(SETUP_SCOPES);
    say('تم الوصول لموقع SharePoint.');
    for (const k of Object.keys(LISTS)) {
      const L = LISTS[k];
      const r = await graph('GET', '/sites/' + sid + "/lists?$filter=displayName eq " + q(L.name) + '&$select=id', null, SETUP_SCOPES);
      if (r.value && r.value.length) {
        listIds[k] = r.value[0].id;
        const cols = await graph('GET', '/sites/' + sid + '/lists/' + listIds[k] + '/columns?$select=name', null, SETUP_SCOPES);
        const have = {}; (cols.value || []).forEach(function (c) { have[c.name] = 1; });
        const miss = L.cols.filter(function (c) { return !have[c[0]]; });
        for (const c of miss) await graph('POST', '/sites/' + sid + '/lists/' + listIds[k] + '/columns', colDef(c), SETUP_SCOPES);
        say('القائمة ' + L.name + ' موجودة' + (miss.length ? '، وأُضيفت ' + miss.length + ' أعمدة جديدة.' : '.'));
        continue;
      }
      const created = await graph('POST', '/sites/' + sid + '/lists', { displayName: L.name, columns: L.cols.map(colDef), list: { template: 'genericList' } }, SETUP_SCOPES);
      listIds[k] = created.id;
      say('تم إنشاء القائمة ' + L.name + '.');
    }
    const existing = {};
    (await items('settings')).forEach(function (r) { existing[String(r.Title).trim()] = 1; });
    for (const kv of SETTINGS_DEFAULTS) if (!existing[kv[0]]) await create('settings', { Title: kv[0], Value: kv[1] });
    say('تم تجهيز الإعدادات.');
    const opts = await items('options');
    if (!opts.length) {
      await createMany('options', DEFAULT_UNITS.map(function (u) { return { Title: u, Kind: 'نوع الكمية' }; })
        .concat([{ Title: 'أدوية', Kind: 'صنف' }, { Title: 'مجمدات', Kind: 'صنف' }]));
      say('تمت إضافة أنواع الكميات والأصناف الأولية.');
    }
    const kinds = {}; (await items('options')).forEach(function (r) { kinds[String(r.Kind || '').trim()] = 1; });
    const seed = [];
    if (!kinds['قسم']) DEFAULT_DEPTS.forEach(function (v) { seed.push({ Title: v, Kind: 'قسم' }); });
    if (!kinds['سبب الزيارة']) GUEST_PURPOSES.forEach(function (v) { seed.push({ Title: v, Kind: 'سبب الزيارة' }); });
    if (!kinds['سبب عدم العملية']) NOOP_REASONS.forEach(function (v) { seed.push({ Title: v, Kind: 'سبب عدم العملية' }); });
    if (seed.length) { await createMany('options', seed); say('تمت إضافة الأقسام وأسباب الزيارة وأسباب عدم العملية.'); }
    const users = await items('users');
    const me = String(account.username || '').toLowerCase();
    if (!users.length) {
      await create('users', { Title: me, Role: 'admin', FullName: account.name || '' });
      say('تمت إضافتك (' + me + ') كمسؤول النظام.');
    }
    say('اكتمل الإعداد.');
    return true;
  }

  // ===================== إعدادات الإيميلات =====================
  async function getMailCfg() {
    need([]); settingsCache = null;
    const s = await settings(), us = await items('users');
    return { settings: s, me: user.email, users: us.map(function (u) { return { email: String(u.Title || '').toLowerCase(), name: String(u.FullName || '') }; }) };
  }
  async function saveMailCfg(map) {
    need([]);
    const cur = {}; (await items('settings')).forEach(function (r) { cur[String(r.Title || '').trim()] = r; });
    for (const k of Object.keys(map)) {
      if (k.indexOf('إيميل · ') !== 0) continue;
      const v = String(map[k] == null ? '' : map[k]);
      if (cur[k]) { if (String(cur[k].Value || '') !== v) await update('settings', cur[k].id, { Value: v }); } else await create('settings', { Title: k, Value: v });
    }
    settingsCache = null;
    return true;
  }

  window.GateData = {
    init: init, signOut: signOut, getMailCfg: getMailCfg, saveMailCfg: saveMailCfg, user: function () { return user; }, roles: ROLES,
    getConfig: getConfig, registerArrival: registerArrival, getGateState: getGateState, registerExit: registerExit,
    getHangarState: getHangarState, park: park, cancelPark: cancelPark, getDepartInfo: getDepartInfo, depart: depart,
    getManagerState: getManagerState, searchVisits: searchVisits, getVisit: getVisit, updateVisit: updateVisit, updateStop: updateStop,
    addStop: addStop, getGuestState: getGuestState, registerGuest: registerGuest, guestExit: guestExit,
    getAttendState: getAttendState, getEmpHistory: getEmpHistory, saveAttend: saveAttend, deleteAttend: deleteAttend, getGuest: getGuest, updateGuest: updateGuest, clockEmp: clockEmp, getEmpsAdmin: getEmpsAdmin, addEmps: addEmps, deleteEmp: deleteEmp, getOptionsAdmin: getOptionsAdmin, addOptions: addOptions, deleteOption: deleteOption, getReportList: getReportList, getReport: getReport, setupLists: setupLists
  };
})();
