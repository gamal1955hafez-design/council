/* ================================================================
   مجلس قسم الجمباز والتمرينات والتعبير الحركي والعروض الرياضية
   Core: config, helpers, auth, routing, dashboard
   ================================================================ */
(function () {
  'use strict';

  var SB_URL = 'https://qsaygcxbxpznyylhmdou.supabase.co';
  var SB_KEY = 'sb_publishable_6VuUvs-uAh1dORIwG9-5zg_hvZiLcgw';
  var sb = window.supabase.createClient(SB_URL, SB_KEY, {
    auth: { persistSession: true, autoRefreshToken: true, detectSessionInUrl: false }
  });

  var LEVELS = ['الفرقة الأولى', 'الفرقة الثانية', 'الفرقة الثالثة', 'الفرقة الرابعة', 'دراسات عليا'];
  var TERMS = ['الأول', 'الثاني', 'الصيفي'];
  var EXAM_TYPES = {
    oral: 'شفوي',
    practical: 'تطبيقي / عملي',
    written: 'تحريري',
    correctors: 'المصححين وواضعي الأسئلة',
    subject: 'لجنة المادة (كنترول)'
  };
  var MEMBER_ROLES = ['رئيس اللجنة', 'عضو', 'مقرر اللجنة', 'ممتحن', 'ممتحن خارجي', 'مرافق', 'واضع الأسئلة', 'مصحح',
    'أستاذ المادة', 'رئيس الكنترول', 'وكيل الكلية', 'رئيس عام الامتحانات', 'نائب رئيس عام الامتحانات'];

  var S = {
    me: null,          // gc_users row
    email: '',
    settings: {},
    courses: [],
    staff: [],
    students: [],
    exams: [],
    units: [],
    members: [],
    memberships: [],
    forms: [],
    minutes: [],
    unit: null,
    view: 'dashboard',
    param: null,
    planLevel: 'all',
    planTerm: 'all',
    planQuery: '',
    studLevel: LEVELS[0],
    studQuery: ''
  };

  var VIEWS = {};

  /* ---------------- helpers ---------------- */
  function $(sel, root) { return (root || document).querySelector(sel); }
  function $$(sel, root) { return Array.prototype.slice.call((root || document).querySelectorAll(sel)); }
  function esc(s) {
    return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) {
      return ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c];
    });
  }
  function nl2br(s) { return esc(s).replace(/\n/g, '<br>'); }
  function toast(msg, isErr) {
    var t = $('#toast');
    t.textContent = msg;
    t.className = 'toast' + (isErr ? ' err' : '');
    t.hidden = false;
    clearTimeout(toast._t);
    toast._t = setTimeout(function () { t.hidden = true; }, 2600);
  }
  function arDate(d) {
    if (!d) return '';
    var dt = (d instanceof Date) ? d : new Date(d);
    if (isNaN(dt)) return String(d);
    try {
      return dt.toLocaleDateString('ar-EG', { weekday: 'long', day: 'numeric', month: 'long', year: 'numeric' });
    } catch (e) { return dt.toISOString().slice(0, 10); }
  }
  function isoDate(d) {
    var dt = d ? new Date(d) : new Date();
    return dt.getFullYear() + '-' + String(dt.getMonth() + 1).padStart(2, '0') + '-' + String(dt.getDate()).padStart(2, '0');
  }
  function num(n) { return (n == null || n === '') ? 0 : Number(n); }
  function sortBy(arr, key) {
    return arr.slice().sort(function (a, b) {
      var x = a[key], y = b[key];
      if (x == null) x = ''; if (y == null) y = '';
      return String(x).localeCompare(String(y), 'ar');
    });
  }
  function download(name, mime, content) {
    var blob = new Blob([content], { type: mime });
    var a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = name;
    document.body.appendChild(a); a.click();
    setTimeout(function () { URL.revokeObjectURL(a.href); a.remove(); }, 1500);
  }
  function csvCell(v) {
    var s = String(v == null ? '' : v).replace(/"/g, '""');
    return '"' + s + '"';
  }
  function toCSV(rows) {
    return '\uFEFF' + rows.map(function (r) { return r.map(csvCell).join(','); }).join('\r\n');
  }
  function wordDoc(title, innerHtml) {
    return '<html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w="urn:schemas-microsoft-com:office:word" xmlns="http://www.w3.org/TR/REC-html40">' +
      '<head><meta charset="utf-8"><title>' + esc(title) + '</title>' +
      '<style>body{font-family:"Arial",sans-serif;direction:rtl}table{border-collapse:collapse;width:100%}' +
      'td,th{border:1px solid #444;padding:5px;font-size:11pt}th{background:#eee}' +
      'h1{font-size:14pt;text-align:center}h2{font-size:12pt}h3{font-size:11pt}</style></head><body dir="rtl">' +
      innerHtml + '</body></html>';
  }
  function confirmBox(msg) { return window.confirm(msg); }

  /* ---------------- data access ---------------- */
  function q(table) { return sb.from(table); }

  async function loadSettings() {
    var r = await q('gc_settings').select('key,value');
    if (r.error) throw r.error;
    var o = {};
    (r.data || []).forEach(function (row) { o[row.key] = row.value; });
    S.settings = o;
  }
  async function loadCourses() {
    var r = await q('gc_courses').select('*').order('sort');
    if (r.error) throw r.error;
    var r2 = await q('gc_course_units').select('*').order('sort');
    if (r2.error) throw r2.error;
    S.courseMasters = r.data || [];
    S.offerings = r2.data || [];
    var byId = {};
    S.courseMasters.forEach(function (c) { byId[c.id] = c; });
    S.courses = S.offerings.map(function (o) {
      var m = byId[o.course_id] || {};
      var row = {};
      Object.keys(m).forEach(function (k) { row[k] = m[k]; });
      Object.keys(o).forEach(function (k) { if (o[k] !== null && o[k] !== undefined) row[k] = o[k]; });
      row.id = o.id;
      row.course_id = o.course_id;
      return row;
    });
  }
  async function loadCommitteeNames() {
    var r = await q('gc_committee_names').select('*').order('sort');
    S.committeeNames = (r.error ? [] : (r.data || []));
  }
  async function loadStaff() {
    var r = await q('gc_staff').select('*').order('sort').order('name');
    if (r.error) throw r.error;
    S.staff = r.data || [];
  }
  async function loadStudents() {
    var r = await q('gc_students').select('*').order('level').order('seat_no').order('name');
    if (r.error) throw r.error;
    S.students = r.data || [];
  }
  async function loadExams() {
    var r = await q('gc_exams').select('*,gc_committees(id)').order('created_at', { ascending: false });
    if (r.error) throw r.error;
    var rc = await q('gc_committees').select('*');
    S.committees = rc.error ? [] : (rc.data || []);
    var rm = await q('gc_committee_members').select('*');
    S.cmembers = rm.error ? [] : (rm.data || []);
    S.exams = (r.data || []).map(function (e) {
      e.committee_count = (e.gc_committees || []).length;
      delete e.gc_committees;
      return e;
    });
  }
  async function loadUnits() {
    var r = await q('gc_units').select('*').order('sort');
    if (r.error) throw r.error;
    S.units = r.data || [];
  }
  async function loadMembers() {
    var r = await q('gc_members').select('*').order('sort');
    if (r.error) throw r.error;
    S.members = r.data || [];
    var m = await q('gc_memberships').select('*');
    S.memberships = m.data || [];
  }
  async function loadForms() {
    var r = await q('gc_forms').select('*,gc_form_rows(*)').order('created_at', { ascending: false });
    if (r.error) throw r.error;
    S.forms = r.data || [];
  }
  async function loadAll() {
    await Promise.all([loadSettings(), loadCourses(), loadStaff(), loadStudents(), loadExams(), loadUnits(), loadMembers(), loadForms(), loadMinutes(), loadCommitteeNames()]);
    var allowed = myUnitIds();
    if (!S.unit || allowed.indexOf(S.unit) === -1) {
      var vu = visibleUnits();
      S.unit = vu.length ? vu[0].id : (allowed.length ? allowed[0] : (S.units.length ? S.units[0].id : null));
    }
  }
  function myUnitIds() {
    if (S.me && S.me.role === 'admin') return S.units.map(function (u) { return u.id; });
    var ids = S.memberships.filter(function (m) {
      var mem = S.members.find(function (x) { return x.id === m.member_id; });
      return mem && mem.user_id === S.me.id;
    }).map(function (m) { return m.unit_id; });
    return ids;
  }
  function visibleUnits() {
    var ids = myUnitIds();
    return S.units.filter(function (u) { return ids.indexOf(u.id) > -1; });
  }
  function unitName(id) { var u = S.units.find(function (x) { return x.id === id; }); return u ? u.name : '—'; }
  function arShort(d) {
    if (!d) return '—';
    var dt = new Date(d + 'T00:00:00');
    if (isNaN(dt)) return String(d);
    try { return dt.toLocaleDateString('ar-EG', { day: 'numeric', month: 'long', year: 'numeric' }); } catch (e) { return String(d); }
  }

  /* ---------------- auth ---------------- */
  async function resolveEmail(userInput) {
    var v = (userInput || '').trim();
    if (v.indexOf('@') > -1) return v;
    var r = await sb.rpc('gc_login_email', { p_username: v });
    if (r.error) throw r.error;
    return r.data || null;
  }

  async function doLogin(e) {
    e.preventDefault();
    var btn = $('#login-btn'), err = $('#login-err');
    var u = $('#login-user').value, p = $('#login-pass').value;
    err.hidden = true;
    if (!u || !p) return;
    btn.disabled = true; btn.textContent = 'جارٍ الدخول…';
    try {
      var email = await resolveEmail(u);
      if (!email) throw new Error('bad_user');
      var res = await sb.auth.signInWithPassword({ email: email, password: p });
      if (res.error) throw res.error;
      await boot();
    } catch (ex) {
      err.textContent = (ex && (ex.message === 'bad_user' || ex.message === 'Invalid login credentials'))
        ? 'اسم المستخدم أو كلمة المرور غير صحيحة'
        : 'تعذّر الدخول. تأكد من البيانات وحاول مرة أخرى.';
      err.hidden = false;
    } finally {
      btn.disabled = false; btn.textContent = 'دخول';
    }
  }

  async function loadMe() {
    var sess = await sb.auth.getSession();
    if (!sess.data.session) return null;
    S.email = sess.data.session.user.email || '';
    var r = await q('gc_users').select('*').eq('id', sess.data.session.user.id).maybeSingle();
    if (r.error) throw r.error;
    S.me = r.data;
    return S.me;
  }

  function recoveryMode() {
    var h = location.hash || '';
    return h.indexOf('type=recovery') > -1 && h.indexOf('access_token') > -1;
  }

  function showSetPassword() {
    $('#app').hidden = true;
    var wrap = $('#login');
    wrap.hidden = false;
    var card = wrap.querySelector('.login-card') || wrap.firstElementChild || wrap;
    card.innerHTML = '<h1 style="font-size:20px;margin:0 0 6px">تعيين كلمة المرور</h1>' +
      '<p style="font-size:13px;color:#666;margin:0 0 14px">اكتب كلمة مرور جديدة لحسابك، وبعدها تدخل بيها في أي وقت.</p>' +
      '<form id="sp-form" style="display:grid;gap:10px">' +
        '<label style="display:grid;gap:4px;font-size:13px"><span>كلمة المرور الجديدة</span>' +
          '<input id="sp-pass" type="password" minlength="6" required autocomplete="new-password" placeholder="6 أحرف على الأقل" style="padding:9px;border:1px solid #ccc;border-radius:8px"></label>' +
        '<label style="display:grid;gap:4px;font-size:13px"><span>تأكيد كلمة المرور</span>' +
          '<input id="sp-pass2" type="password" minlength="6" required autocomplete="new-password" style="padding:9px;border:1px solid #ccc;border-radius:8px"></label>' +
        '<button type="submit" id="sp-btn" style="padding:11px;border:0;border-radius:9px;background:#0a4a3b;color:#fff;font-weight:700;cursor:pointer">حفظ كلمة المرور</button>' +
        '<p id="sp-err" style="color:#a8412f;font-size:13px;margin:0" hidden></p>' +
      '</form>';
    $('#sp-form').addEventListener('submit', async function (ev) {
      ev.preventDefault();
      var p1 = $('#sp-pass').value, p2 = $('#sp-pass2').value, err = $('#sp-err');
      err.hidden = true;
      if (p1.length < 6) { err.textContent = 'كلمة المرور 6 أحرف على الأقل'; err.hidden = false; return; }
      if (p1 !== p2) { err.textContent = 'كلمتا المرور غير متطابقتين'; err.hidden = false; return; }
      var btn = $('#sp-btn'); btn.disabled = true; btn.textContent = 'جارٍ الحفظ…';
      var r = await sb.auth.updateUser({ password: p1 });
      btn.disabled = false; btn.textContent = 'حفظ كلمة المرور';
      if (r.error) { err.textContent = 'تعذّر الحفظ: ' + r.error.message; err.hidden = false; return; }
      history.replaceState(null, '', location.pathname);
      await boot();
    });
  }

  async function boot() {
    if (recoveryMode()) { showSetPassword(); return; }
    var me = await loadMe();
    if (!me) { showLogin(); return; }
    $('#login').hidden = true;
    $('#app').hidden = false;
    $('#who-name').textContent = me.display_name || me.username || 'مستخدم';
    $('#who-role').textContent = me.role === 'admin' ? 'مدير النظام' : 'عضو';
    await loadAll();
    applyBrand();
    renderUnitSwitcher();
    go('dashboard');
  }

  function showLogin() {
    $('#app').hidden = true;
    $('#login').hidden = false;
  }

  function renderUnitSwitcher() {
    var us = visibleUnits();
    var host = document.getElementById('unit-switch');
    if (!host) return;
    if (us.length <= 1) { host.innerHTML = '<span class="unit-single">' + esc(us.length ? us[0].name : '') + '</span>'; return; }
    host.innerHTML = '<select id="unit-select" class="unit-select">' +
      us.map(function (u) { return '<option value="' + u.id + '"' + (u.id === S.unit ? ' selected' : '') + '>' + esc(u.name) + '</option>'; }).join('') +
      '</select>';
    document.getElementById('unit-select').addEventListener('change', function () {
      S.unit = this.value; S.planLevel = 'all';
      go(S.view === 'exam' ? 'exams' : S.view);
    });
    var dl = document.getElementById('members-dl');
    if (dl) dl.innerHTML = unitMembers('plan').map(function (m) { return '<option value="' + esc((m.title ? m.title + '/ ' : '') + m.name) + '">'; }).join('');
  }

  function applyBrand() {
    var s = S.settings;
    if (s.department) $('#brand-dept').textContent = s.department.replace('قسم ', '');
    document.title = (s.council ? s.council + ' — ' : '') + (s.department || 'مجلس القسم');
  }

  async function logout() {
    await sb.auth.signOut();
    S.me = null;
    showLogin();
  }

  /* ---------------- router ---------------- */
  var TITLES = {
    dashboard: ['الرئيسية', 'نظرة سريعة على أعمال المجلس'],
    plan: ['الخطة الدراسية', 'كتابة وإدارة مقررات الأقسام والفرق المختلفة'],
    exams: ['تشكيلات الامتحانات', 'اللجان الشفوية والعملية والتحريرية وتوزيع الطلاب'],
    students: ['الطلاب', 'قوائم الطلاب المستخدمة في توزيع اللجان'],
    staff: ['أعضاء اللجان', 'أعضاء هيئة التدريس والهيئة المعاونة'],
    settings: ['الحساب والإعدادات', 'بيانات الحساب وترويسة المطبوعات'],
    forms: ['النماذج الرسمية', 'نماذج الخطة وتشكيل لجان الممتحنين والمصححين'],
    minutes: ['محاضر مجلس القسم', 'إنشاء وطباعة محاضر الجلسات'],
    members: ['أعضاء القسم', 'قائمة الأعضاء وعضويتهم في الوحدات وصلاحياتهم']
  };

  function go(view, param) {
    S.view = view; S.param = param || null;
    $$('.nav-item').forEach(function (b) { b.classList.toggle('active', b.dataset.view === view); });
    var t = TITLES[view] || ['', ''];
    $('#page-title').textContent = t[0];
    $('#page-sub').textContent = t[1];
    $('#page-actions').innerHTML = '';
    var v = $('#view');
    v.innerHTML = '<div class="card"><p style="color:var(--muted)">جارٍ التحميل…</p></div>';
    var fn = VIEWS[view];
    if (fn) fn(param);
    window.scrollTo({ top: 0, behavior: 'smooth' });
  }

  /* ---------------- dashboard ---------------- */
  function renderDashboard() {
    var s = S.settings;
    var courses = S.courses.length;
    var exams = S.exams.length;
    var committees = S.exams.reduce(function (a, e) { return a + (e.committee_count || 0); }, 0);
    var students = S.students.length;
    var staff = S.staff.length;
    var recent = S.exams.slice(0, 5);
    var html = '' +
      '<div class="stats">' +
        stat('▤', courses, 'مقرر في الخطة') +
        stat('▣', exams, 'امتحان مُشكَّل') +
        stat('◍', committees, 'لجنة امتحان') +
        stat('✦', students, 'طالب مسجَّل') +
      '</div>' +
      '<div class="grid-2">' +
        '<div class="card">' +
          '<div class="card-h"><h3>أحدث تشكيلات الامتحانات</h3>' +
          '<button class="btn btn-ghost btn-sm" data-act="new-exam">+ امتحان جديد</button></div>' +
          (recent.length ? '<div class="tbl-wrap"><table class="tbl"><thead><tr><th>الامتحان</th><th>النوع</th><th>الفرقة</th><th>التاريخ</th><th>اللجان</th></tr></thead><tbody>' +
            recent.map(function (e) {
              return '<tr data-act="open-exam" data-id="' + e.id + '" style="cursor:pointer">' +
                '<td><span class="cell-main">' + esc(e.title) + '</span><div class="cell-sub">' + esc(e.course_name || '') + '</div></td>' +
                '<td><span class="badge b-' + e.exam_type + '">' + EXAM_TYPES[e.exam_type] + '</span></td>' +
                '<td>' + esc(e.level || '—') + '</td>' +
                '<td>' + esc(arShort(e.exam_date)) + '</td>' +
                '<td class="mono">' + (e.committee_count || 0) + '</td></tr>';
            }).join('') + '</tbody></table></div>'
            : '<div class="empty"><div class="big">▣</div><h4>لا توجد امتحانات بعد</h4><p>ابدأ بإنشاء تشكيل لجان امتحان شفوي أو عملي أو تحريري.</p><button class="btn btn-gold btn-sm" data-act="new-exam">إنشاء امتحان</button></div>') +
        '</div>' +
        '<div class="card">' +
          '<div class="card-h"><h3>الخطة الدراسية</h3><button class="btn btn-ghost btn-sm" data-act="go-plan">عرض الكل</button></div>' +
          (courses ? levelSummary() : '<div class="empty"><div class="big">▤</div><h4>الخطة الدراسية فارغة</h4><p>أضف أول مقرر بكوده وساعاته وأهدافه.</p><button class="btn btn-gold btn-sm" data-act="new-course">إضافة مقرر</button></div>') +
        '</div>' +
      '</div>' +
      '<div class="card" style="margin-top:18px">' +
        '<div class="card-h"><h3>اختصارات</h3><span class="hint">' + esc(arDate(new Date())) + '</span></div>' +
        '<div style="display:flex;gap:10px;flex-wrap:wrap">' +
          '<button class="btn btn-ghost" data-act="new-course">+ مقرر جديد</button>' +
          '<button class="btn btn-ghost" data-act="new-exam">+ امتحان جديد</button>' +
          '<button class="btn btn-ghost" data-act="print-plan">طباعة الخطة الدراسية</button>' +
          '<button class="btn btn-ghost" data-act="go-students">قوائم الطلاب</button>' +
        '</div>' +
      '</div>';
    $('#view').innerHTML = html;
  }

  function stat(ico, n, label) {
    return '<div class="stat"><span class="ico">' + ico + '</span><b class="mono">' + n + '</b><span>' + label + '</span></div>';
  }

  function levelSummary() {
    var byLevel = {};
    S.courses.forEach(function (c) {
      byLevel[c.level] = byLevel[c.level] || { n: 0, th: 0, pr: 0 };
      byLevel[c.level].n++;
      byLevel[c.level].th += num(c.hours_theory);
      byLevel[c.level].pr += num(c.hours_practical);
    });
    var rows = LEVELS.filter(function (l) { return byLevel[l]; }).map(function (l) {
      var b = byLevel[l];
      return '<tr><td class="cell-main">' + esc(l) + '</td><td class="mono">' + b.n + '</td>' +
        '<td class="mono">' + b.th + '</td><td class="mono">' + b.pr + '</td></tr>';
    }).join('');
    return '<div class="tbl-wrap"><table class="tbl"><thead><tr><th>الفرقة</th><th>عدد المقررات</th><th>ساعات نظري</th><th>ساعات عملي</th></tr></thead><tbody>' + rows + '</tbody></table></div>';
  }

  VIEWS.dashboard = renderDashboard;

  /* ---------------- wire up ---------------- */
  $('#login-form').addEventListener('submit', doLogin);
  $('#logout-btn').addEventListener('click', logout);
  $('#nav').addEventListener('click', function (e) {
    var b = e.target.closest('.nav-item');
    if (b) go(b.dataset.view);
  });
  document.addEventListener('click', function (e) {
    var t = e.target.closest('[data-act]');
    if (!t) return;
    var act = t.dataset.act;
    if (act === 'go-plan') go('plan');
    if (act === 'go-students') go('students');
    if (act === 'new-exam') openExamEditor(null);
    if (act === 'new-course') openCourseEditor(null);
    if (act === 'open-exam') go('exam', t.dataset.id);
    if (act === 'print-plan') printPlan(S.planLevel);
  });

  sb.auth.onAuthStateChange(function (evt) {
    if (evt === 'SIGNED_OUT') showLogin();
  });

  boot().catch(function (err) {
    console.error(err);
    showLogin();
    var e = $('#login-err');
    if (e) { e.textContent = 'تعذّر تحميل البيانات. حدّث الصفحة وحاول مرة أخرى.'; e.hidden = false; }
  });

  /* ================================================================
     PART 2 — الخطة الدراسية
     ================================================================ */

  /* ---------------- drawer helpers ---------------- */
  function openDrawer(title, bodyHtml, footHtml) {
    $('#drawer-title').textContent = title;
    $('#drawer-body').innerHTML = bodyHtml;
    $('#drawer-foot').innerHTML = footHtml || '';
    $('#drawer').hidden = false;
    document.body.style.overflow = 'hidden';
  }
  function closeDrawer() {
    $('#drawer').hidden = true;
    $('#drawer-body').innerHTML = '';
    $('#drawer-foot').innerHTML = '';
    document.body.style.overflow = '';
  }
  $('#drawer-close').addEventListener('click', closeDrawer);
  $('#drawer').addEventListener('click', function (e) {
    if (e.target.id === 'drawer') closeDrawer();
  });
  document.addEventListener('keydown', function (e) {
    if (e.key === 'Escape' && !$('#drawer').hidden) closeDrawer();
  });

  function academicYear() {
    var d = new Date(), y = d.getFullYear();
    var start = d.getMonth() >= 8 ? y : y - 1;
    return '\u200E' + start + ' - ' + (start + 1) + '\u200E';
  }

  /* ---------------- plan view ---------------- */
  function planFiltered() {
    var qq = S.planQuery.trim();
    return S.courses.filter(function (c) {
      if (c.unit_id !== S.unit) return false;
      if (S.planLevel !== 'all' && c.level !== S.planLevel) return false;
      if (S.planTerm !== 'all' && c.term !== S.planTerm) return false;
      if (qq && (c.name + ' ' + (c.code || '') + ' ' + (c.objectives || '')).indexOf(qq) === -1) return false;
      return true;
    });
  }

  function teacherOptions(sel) {
    var pool = unitMembers('plan');
    var cur = String(sel || '').trim();
    var list = pool.map(function (m) {
      var label = (m.title ? m.title + '/ ' : '') + m.name;
      return '<option value="' + esc(label) + '"' + (cur === label ? ' selected' : '') + '>' + esc(label) + '</option>';
    }).join('');
    var known = pool.some(function (m) { return ((m.title ? m.title + '/ ' : '') + m.name) === cur; });
    return '<option value="">— بدون —</option>' + list + (cur && !known ? '<option value="' + esc(cur) + '" selected>' + esc(cur) + '</option>' : '');
  }

  function splitNames(v) {
    return String(v || '').split(/[\u060C,\u061B;]/).map(function (x) { return x.trim(); }).filter(Boolean);
  }

  function memberLabelOf(m) { return (m.title ? m.title + '/ ' : '') + m.name; }

  function multiBlock(role, label, value) {
    var names = splitNames(value);
    var pool = unitMembers('plan').map(memberLabelOf);
    var chips = names.map(function (n) {
      return '<li class="cc-chip"><span class="cc-chip-n">' + esc(n) + '</span>' +
        '<button type="button" class="chip-x" data-act="plan-del-teacher" data-name="' + esc(n) + '">حذف</button></li>';
    }).join('');
    var opts = pool.map(function (l) { return '<option value="' + esc(l) + '">' + esc(l) + '</option>'; }).join('');
    return '<div class="cc-fld cc-multi" data-role="' + role + '">' +
      '<span class="cc-lbl">' + esc(label) + '</span>' +
      '<ul class="cc-chips">' + chips + '</ul>' +
      '<p class="cc-none"' + (names.length ? ' hidden' : '') + '>لم يُضف أحد بعد.</p>' +
      '<div class="cc-add">' +
        '<select class="cc-pick"><option value="">— اختر عضوًا —</option>' + opts + '</select>' +
        '<button type="button" class="btn btn-ghost btn-sm" data-act="plan-add-teacher">+ إضافة عضو</button>' +
      '</div></div>';
  }

  function planCard(c) {
    return '<div class="cc-card" data-id="' + c.id + '">' +
      '<div class="cc-head"><b>' + esc(c.name) + '</b>' +
        '<div class="cc-meta mono">' + esc(c.code || '') + (c.code ? ' · ' : '') + esc(c.level || '') + ' · الترم ' + esc(c.term || '') + '</div></div>' +
      '<label class="cc-fld"><span>أستاذ المادة</span><select data-f="professor">' + teacherOptions(c.professor) + '</select></label>' +
      multiBlock('theory_teacher', 'القائم بالتدريس — نظري', c.theory_teacher) +
      multiBlock('practical_teacher', 'القائم بالتدريس — تطبيقي', c.practical_teacher) +
      '<div class="cc-actions">' +
        '<button class="btn btn-gold" data-act="plan-save-teachers">حفظ</button>' +
        '<button class="btn btn-ghost" data-act="plan-edit" data-id="' + c.id + '">تعديل بيانات المقرر</button>' +
      '</div></div>';
  }

  function renderPlan() {
    var rows = planFiltered().slice().sort(function (a, b) {
      var li = LEVELS.indexOf(a.level) - LEVELS.indexOf(b.level);
      if (li) return li;
      return String(a.code || a.name).localeCompare(String(b.code || b.name), 'ar');
    });
    var html = membersNotice('plan');
    html += '<details class="plan-tools"><summary>بحث وتصدير</summary><div class="toolbar">' +
        '<input class="search grow" id="plan-q" placeholder="ابحث باسم المقرر أو الكود…" value="' + esc(S.planQuery) + '">' +
        '<select class="mini" id="plan-term">' +
          '<option value="all"' + (S.planTerm === 'all' ? ' selected' : '') + '>كل الترمات</option>' +
          TERMS.map(function (t) { return '<option value="' + esc(t) + '"' + (S.planTerm === t ? ' selected' : '') + '>الترم ' + esc(t) + '</option>'; }).join('') +
        '</select>' +
        '<button class="btn btn-ghost btn-sm" data-act="plan-csv">تصدير Excel</button>' +
        '<button class="btn btn-ghost btn-sm" data-act="plan-word">تصدير Word</button>' +
        '<button class="btn btn-ghost btn-sm" data-act="plan-word-form">تشكيل الخطة (Word)</button>' +
        '<button class="btn btn-ghost btn-sm" data-act="plan-print">طباعة</button>' +
        '<button class="btn btn-ghost btn-sm" data-act="plan-import">استيراد جماعي</button>' +
        '<button class="btn btn-ghost btn-sm" data-act="plan-new">+ مقرر جديد</button>' +
      '</div></details>';

    if (!rows.length) {
      html += '<div class="empty"><div class="big">▤</div><h4>لا توجد مقررات</h4>' +
        '<p>أضف أول مقرر بكوده وساعاته وأهدافه ومحتواه.</p>' +
        '<button class="btn btn-gold btn-sm" data-act="plan-new">إضافة مقرر</button></div>';
    } else {
      var groups = {};
      rows.forEach(function (c) { (groups[c.level] = groups[c.level] || []).push(c); });
      LEVELS.forEach(function (lv) {
        if (!groups[lv]) return;
        html += '<div class="cc-group"><h3 class="cc-group-h">' + esc(lv) + ' <span class="mono">(' + groups[lv].length + ')</span></h3>' +
          groups[lv].map(planCard).join('') + '</div>';
      });
    }
    $('#view').innerHTML = html;
    refreshMembersDl('plan');
    var qEl = $('#plan-q');
    if (qEl) qEl.addEventListener('input', function () {
      S.planQuery = this.value;
      clearTimeout(renderPlan._t);
      renderPlan._t = setTimeout(function () { renderPlan(); var q2 = $('#plan-q'); if (q2) { q2.focus(); q2.setSelectionRange(q2.value.length, q2.value.length); } }, 300);
    });
    var tEl = $('#plan-term');
    if (tEl) tEl.addEventListener('change', function () { S.planTerm = this.value; renderPlan(); });
  }
  VIEWS.plan = renderPlan;

  /* ---------------- course editor ---------------- */
  function assessRows(list) {
    var rows = (list && list.length) ? list : [{ m: 'أعمال السنة', w: 20 }, { m: 'الامتحان العملي', w: 30 }, { m: 'الامتحان التحريري', w: 50 }];
    return rows.map(function (r) {
      return '<div class="assess-row"><input class="a-m" value="' + esc(r.m || '') + '" placeholder="بند التقييم">' +
        '<input class="a-w mono" type="number" min="0" max="100" value="' + num(r.w) + '" placeholder="%">' +
        '<button type="button" class="icon-btn danger a-rm" title="حذف">✕</button></div>';
    }).join('');
  }

  function cardNames(card, role) {
    var box = card.querySelector('.cc-multi[data-role="' + role + '"]');
    if (!box) return [];
    return [].slice.call(box.querySelectorAll('.cc-chip .cc-chip-n')).map(function (x) { return x.textContent.trim(); }).filter(Boolean);
  }

  function addTeacherFromCard(btn) {
    var box = btn.closest('.cc-multi');
    if (!box) return;
    var pick = box.querySelector('.cc-pick');
    var name = (pick.value || '').trim();
    if (!name) { toast('اختر عضوًا من القائمة الأول', true); return; }
    var have = [].slice.call(box.querySelectorAll('.cc-chip .cc-chip-n')).map(function (x) { return x.textContent.trim(); });
    if (have.indexOf(name) >= 0) { toast('العضو ده مضاف بالفعل', true); pick.value = ''; return; }
    var li = document.createElement('li');
    li.className = 'cc-chip';
    var sp = document.createElement('span');
    sp.className = 'cc-chip-n';
    sp.textContent = name;
    var bx = document.createElement('button');
    bx.type = 'button';
    bx.className = 'chip-x';
    bx.setAttribute('data-act', 'plan-del-teacher');
    bx.textContent = 'حذف';
    li.appendChild(sp); li.appendChild(bx);
    box.querySelector('.cc-chips').appendChild(li);
    var none = box.querySelector('.cc-none');
    if (none) none.hidden = true;
    pick.value = '';
    pick.focus();
  }

  function delTeacherFromCard(btn) {
    var li = btn.closest('.cc-chip');
    if (!li) return;
    var box = li.closest('.cc-multi');
    li.remove();
    if (box) {
      var left = box.querySelectorAll('.cc-chip').length;
      var none = box.querySelector('.cc-none');
      if (none) none.hidden = left > 0;
    }
  }

  async function saveTeachersFromCard(btn) {
    var card = btn.closest('.cc-card');
    if (!card) return;
    var payload = {
      professor: card.querySelector('[data-f=professor]').value,
      theory_teacher: cardNames(card, 'theory_teacher').join('، '),
      practical_teacher: cardNames(card, 'practical_teacher').join('، ')
    };
    btn.disabled = true; btn.textContent = 'جارٍ الحفظ…';
    var r = await q('gc_course_units').update(payload).eq('id', card.dataset.id);
    btn.disabled = false; btn.textContent = 'حفظ';
    if (r.error) { toast('تعذّر الحفظ: ' + r.error.message, true); return; }
    toast('تم حفظ الدكاترة');
    btn.textContent = 'تم الحفظ ✓';
    setTimeout(function () { btn.textContent = 'حفظ'; }, 2000);
  }

  function openTeachers(id) {
    var c = S.courses.filter(function (x) { return x.id === id; })[0];
    if (!c) return;
    var pool = unitMembers('plan');
    function opts(sel, multi) {
      var cur = multi ? splitNames(sel) : [String(sel || '').trim()].filter(Boolean);
      return (multi ? '' : '<option value="">— بدون —</option>') + pool.map(function (m) {
        var label = (m.title ? m.title + '/ ' : '') + m.name;
        return '<option value="' + esc(label) + '"' + (cur.indexOf(label) >= 0 ? ' selected' : '') + '>' + esc(label) + '</option>';
      }).join('');
    }
    var body = '<p class="hint" style="font-size:13px;margin:0 0 12px">اختر من أعضاء الوحدة: ' + esc(unitName(S.unit)) + ' — المقرر: <b>' + esc(c.name) + '</b> (' + esc(c.level || '') + ')</p>' +
      '<div class="form-grid">' +
        '<label class="fld full"><span>أستاذ المادة</span><select id="t-prof">' + opts(c.professor) + '</select></label>' +
        '<label class="fld full"><span>القائم بتدريس النظري (يمكن اختيار أكثر من عضو)</span><select id="t-th" multiple size="5">' + opts(c.theory_teacher, true) + '</select></label>' +
        '<label class="fld full"><span>القائم بتدريس التطبيقي (يمكن اختيار أكثر من عضو)</span><select id="t-pr" multiple size="5">' + opts(c.practical_teacher, true) + '</select></label>' +
        '<label class="fld"><span>عدد الشعب</span><input id="t-sec" type="number" min="1" value="' + num(c.sections || 1) + '"></label>' +
      '</div>' +
      '<p class="hint" style="font-size:12.5px;color:var(--muted);margin-top:8px">لو المقرر له أكتر من قائم بالتدريس، اكتب الأسماء مفصولة بفاصلة من «تعديل بيانات المقرر».</p>';
    var foot = '<button class="btn btn-gold" id="t-save">حفظ</button><button class="btn btn-ghost" id="t-cancel">إلغاء</button>';
    openDrawer('تحديد الدكاترة', body, foot);
    $('#t-cancel').addEventListener('click', closeDrawer);
    $('#t-save').addEventListener('click', async function () {
      var payload = {
        professor: $('#t-prof').value,
        theory_teacher: [].slice.call($('#t-th').selectedOptions).map(function (o) { return o.value; }).filter(Boolean).join('، '),
        practical_teacher: [].slice.call($('#t-pr').selectedOptions).map(function (o) { return o.value; }).filter(Boolean).join('، '),
        sections: num($('#t-sec').value) || 1
      };
      var btn = $('#t-save'); btn.disabled = true; btn.textContent = 'جارٍ الحفظ…';
      var r = await q('gc_course_units').update(payload).eq('id', c.id);
      btn.disabled = false; btn.textContent = 'حفظ';
      if (r.error) { toast('تعذّر الحفظ: ' + r.error.message, true); return; }
      await loadCourses();
      closeDrawer(); toast('تم تحديد الدكاترة');
      renderPlan();
    });
  }

  function openCourseEditor(id) {
    var c = id ? S.courses.filter(function (x) { return x.id === id; })[0] : null;
    var lv = c ? c.level : (S.planLevel !== 'all' ? S.planLevel : LEVELS[0]);
    var body = '' +
      '<div class="form-grid">' +
        '<label class="fld"><span>الفرقة</span><select id="c-level">' +
          LEVELS.map(function (l) { return '<option' + (l === lv ? ' selected' : '') + '>' + esc(l) + '</option>'; }).join('') +
        '</select></label>' +
        '<label class="fld"><span>الترم</span><select id="c-term">' +
          TERMS.map(function (t) { return '<option' + (c && c.term === t ? ' selected' : '') + '>الترم ' + esc(t) + '</option>'; }).join('') +
        '</select></label>' +
        '<label class="fld"><span>كود الجامعة</span><input id="c-ucode" value="' + esc(c ? c.uni_code : '') + '" placeholder="05"></label>' +
        '<label class="fld"><span>كود الكلية</span><input id="c-fcode" value="' + esc(c ? c.fac_code : '') + '" placeholder="11"></label>' +
        '<label class="fld"><span>كود القسم</span><input id="c-dcode" value="' + esc(c ? c.dept_code : '') + '" placeholder="08"></label>' +
        '<label class="fld"><span>كود المقرر</span><input id="c-code" value="' + esc(c ? c.code : '') + '" placeholder="مثال: 05-11-08121 ز"></label>' +
        '<label class="fld"><span>اسم المقرر</span><input id="c-name" value="' + esc(c ? c.name : '') + '" placeholder="اسم المقرر"></label>' +
        '<label class="fld"><span>ساعات نظري</span><input id="c-th" type="number" min="0" value="' + num(c ? c.hours_theory : 2) + '"></label>' +
        '<label class="fld"><span>ساعات عملي</span><input id="c-pr" type="number" min="0" value="' + num(c ? c.hours_practical : 2) + '"></label>' +
        '<label class="fld"><span>الساعات المعتمدة</span><input id="c-cr" type="number" min="0" step="0.5" value="' + num(c ? c.credits : 3) + '"></label>' +
        '<label class="fld"><span>الدرجة العظمى / النهاية الصغرى</span><input id="c-grades" value="' + esc(c ? c.grades : '100 / 50') + '"></label>' +
        '<label class="fld"><span>أستاذ المقرر</span><input id="c-prof" list="members-list" value="' + esc(c ? c.professor : '') + '"></label>' +
        '<label class="fld"><span>القائم بتدريس النظري</span><input id="c-th-t" list="members-list" value="' + esc(c ? c.theory_teacher : '') + '"></label>' +
        '<label class="fld"><span>القائم بتدريس التطبيقي</span><input id="c-pr-t" list="members-list" value="' + esc(c ? c.practical_teacher : '') + '"></label>' +
        '<label class="fld"><span>عدد الشعب</span><input id="c-sec" type="number" min="1" value="' + num(c ? c.sections : 1) + '"></label>' +
        '<label class="fld full"><span>أهداف المقرر</span><textarea id="c-obj" placeholder="الأهداف التعليمية للمقرر…">' + esc(c ? c.objectives : '') + '</textarea></label>' +
        '<label class="fld full"><span>محتوى المقرر (المفردات)</span><textarea id="c-content" placeholder="موضوعات المقرر أسبوعًا بأسبوع أو بالوحدات…" style="min-height:120px">' + esc(c ? c.content : '') + '</textarea></label>' +
        '<div class="fld full"><span>طرق التقييم وتوزيع الدرجات</span><div id="c-assess">' + assessRows(c ? c.assessment : null) + '</div>' +
          '<div><button type="button" class="btn btn-ghost btn-sm" id="c-add-assess" style="margin-top:6px">+ إضافة بند</button>' +
          '<span class="hint" id="c-assess-total" style="margin-inline-start:10px;font-size:12px;color:var(--muted)"></span></div></div>' +
        '<label class="fld full"><span>المراجع</span><textarea id="c-refs" placeholder="المراجع الأساسية والمساندة…">' + esc(c ? c.references_text : '') + '</textarea></label>' +
        '<label class="fld full"><span>ملاحظات</span><textarea id="c-notes" style="min-height:64px">' + esc(c ? c.notes : '') + '</textarea></label>' +
      '</div>';

    var foot = '<button class="btn btn-gold" id="c-save">حفظ</button>' +
      '<button class="btn btn-ghost" id="c-cancel">إلغاء</button>' +
      (c ? '<button class="btn btn-danger" id="c-del" style="margin-inline-start:auto">حذف المقرر</button>' : '');

    openDrawer(c ? 'تعديل مقرر' : 'مقرر جديد', body, foot);
    updateAssessTotal();

    $('#c-add-assess').addEventListener('click', function () {
      $('#c-assess').insertAdjacentHTML('beforeend',
        '<div class="assess-row"><input class="a-m" placeholder="بند التقييم">' +
        '<input class="a-w mono" type="number" min="0" max="100" value="0">' +
        '<button type="button" class="icon-btn danger a-rm" title="حذف">✕</button></div>');
      bindAssess();
    });
    bindAssess();
    $('#c-cancel').addEventListener('click', closeDrawer);
    $('#c-save').addEventListener('click', function () { saveCourse(c ? c.id : null); });
    if (c) $('#c-del').addEventListener('click', function () { deleteCourse(c); });
  }

  function bindAssess() {
    $$('#c-assess .a-rm').forEach(function (b) {
      b.onclick = function () { b.closest('.assess-row').remove(); updateAssessTotal(); };
    });
    $$('#c-assess .a-w').forEach(function (i) { i.oninput = updateAssessTotal; });
    updateAssessTotal();
  }
  function updateAssessTotal() {
    var t = $$('#c-assess .a-w').reduce(function (a, i) { return a + num(i.value); }, 0);
    var el = $('#c-assess-total');
    if (el) el.textContent = 'الإجمالي: ' + t + '%' + (t === 100 ? ' ✓' : '');
  }
  function readAssess() {
    return $$('#c-assess .assess-row').map(function (r) {
      return { m: $('.a-m', r).value.trim(), w: num($('.a-w', r).value) };
    }).filter(function (x) { return x.m; });
  }

  async function saveCourse(id) {
    var name = $('#c-name').value.trim();
    if (!name) { toast('اكتب اسم المقرر', true); return; }
    var cur = id ? S.courses.filter(function (x) { return x.id === id; })[0] : null;
    var master = {
      code: $('#c-code').value.trim(),
      uni_code: $('#c-ucode').value.trim(),
      fac_code: $('#c-fcode').value.trim(),
      dept_code: $('#c-dcode').value.trim(),
      name: name,
      hours_theory: num($('#c-th').value),
      hours_practical: num($('#c-pr').value),
      credits: num($('#c-cr').value),
      grades: $('#c-grades').value.trim(),
      objectives: $('#c-obj').value.trim(),
      content: $('#c-content').value.trim(),
      references_text: $('#c-refs').value.trim(),
      assessment: readAssess(),
      notes: $('#c-notes').value.trim()
    };
    var offering = {
      unit_id: S.unit,
      level: $('#c-level').value,
      term: $('#c-term').value.replace('الترم ', ''),
      professor: $('#c-prof').value.trim(),
      theory_teacher: $('#c-th-t').value.trim(),
      practical_teacher: $('#c-pr-t').value.trim(),
      sections: num($('#c-sec').value) || 1
    };
    var btn = $('#c-save'); btn.disabled = true; btn.textContent = 'جارٍ الحفظ…';
    var r;
    if (cur && cur.course_id) {
      r = await q('gc_courses').update(master).eq('id', cur.course_id);
      if (!r.error) r = await q('gc_course_units').update(offering).eq('id', cur.id);
    } else {
      var ins = await q('gc_courses').insert(master).select('id').single();
      if (ins.error) { r = ins; }
      else { offering.course_id = ins.data.id; r = await q('gc_course_units').insert(offering); }
    }
    btn.disabled = false; btn.textContent = 'حفظ';
    if (r.error) { toast('تعذّر الحفظ: ' + r.error.message, true); return; }
    await loadCourses();
    closeDrawer();
    toast(id ? 'تم تحديث المقرر' : 'تمت إضافة المقرر');
    if (S.view === 'plan') renderPlan(); else if (S.view === 'dashboard') renderDashboard();
  }

  async function deleteCourse(c) {
    if (!confirmBox('حذف المقرر «' + c.name + '» من خطة الوحدة دي؟')) return;
    var r = await q('gc_course_units').delete().eq('id', c.id);
    if (r.error) { toast('تعذّر الحذف: ' + r.error.message, true); return; }
    var others = S.courses.filter(function (x) { return x.course_id && x.course_id === c.course_id && x.id !== c.id; });
    if (c.course_id && !others.length) await q('gc_courses').delete().eq('id', c.course_id);
    await loadCourses();
    closeDrawer();
    toast('تم حذف المقرر');
    renderPlan();
  }

  /* ---------------- plan print / export ---------------- */
  function printHead() {
    var s = S.settings;
    return '<div class="p-head">' +
      '<div class="u">' + esc(s.university || '') + '</div>' +
      '<div class="f">' + esc(s.faculty || '') + '</div>' +
      '<div class="d">' + esc(s.department || '') + '</div>' +
      '</div>';
  }

  function printPlan(level) {
    var rows = S.courses.filter(function (c) { return level && level !== 'all' ? c.level === level : true; });
    if (!rows.length) { toast('لا توجد مقررات لطباعتها', true); return; }
    rows = rows.slice().sort(function (a, b) {
      var li = LEVELS.indexOf(a.level) - LEVELS.indexOf(b.level);
      if (li) return li;
      return String(a.code).localeCompare(String(b.code));
    });
    var title = (level && level !== 'all') ? 'الخطة الدراسية — ' + level : 'الخطة الدراسية لمقررات القسم';
    var summary = '<table class="p-tbl"><thead><tr><th>م</th><th>كود الجامعة</th><th>كود الكلية</th><th>كود القسم</th><th>كود المقرر</th><th>اسم المقرر</th><th>الفرقة</th><th>الترم</th><th>معتمد</th><th>نظري</th><th>عملي</th><th>الدرجة</th></tr></thead><tbody>' +
      rows.map(function (c, i) {
        return '<tr><td class="c">' + (i + 1) + '</td><td class="c">' + esc(c.uni_code || '—') + '</td><td class="c">' + esc(c.fac_code || '—') +
          '</td><td class="c">' + esc(c.dept_code || '—') + '</td><td class="c">' + esc(c.code || '—') + '</td><td>' + esc(c.name) + '</td>' +
          '<td>' + esc(c.level) + '</td><td class="c">' + esc(c.term || '') + '</td><td class="c">' + num(c.credits) + '</td><td class="c">' + num(c.hours_theory) + '</td>' +
          '<td class="c">' + num(c.hours_practical) + '</td><td class="c">' + esc(c.grades || '') + '</td></tr>';
      }).join('') + '</tbody></table>';

    var details = rows.map(function (c) {
      var ass = (c.assessment || []).map(function (a) { return esc(a.m) + ' (' + num(a.w) + '%)'; }).join(' — ');
      return '<div class="p-course">' +
        '<h4>' + esc(c.code ? '[' + c.code + '] ' : '') + esc(c.name) + ' — ' + esc(c.level) + ' — الترم ' + esc(c.term || '') + '</h4>' +
        '<div class="kv"><b>الساعات:</b> نظري ' + num(c.hours_theory) + ' — عملي ' + num(c.hours_practical) + ' — معتمدة ' + num(c.credits) + '</div>' +
        (c.objectives ? '<div class="kv"><b>أهداف المقرر:</b> ' + nl2br(c.objectives) + '</div>' : '') +
        (c.content ? '<div class="kv"><b>محتوى المقرر:</b> ' + nl2br(c.content) + '</div>' : '') +
        (ass ? '<div class="kv"><b>طرق التقييم:</b> ' + ass + '</div>' : '') +
        (c.grades ? '<div class="kv"><b>الدرجات:</b> ' + esc(c.grades) + '</div>' : '') +
        (c.references_text ? '<div class="kv"><b>المراجع:</b> ' + nl2br(c.references_text) + '</div>' : '') +
        '</div>';
    }).join('');

    var s = S.settings;
    var html = '<div class="p-doc">' + printHead() +
      '<div class="p-title">' + esc(title) + '</div>' +
      '<div class="p-sub">العام الجامعي ' + academicYear() + '</div>' +
      summary +
      '<div class="p-break"></div>' + printHead() +
      '<div class="p-title">تفصيل المقررات</div>' +
      details +
      '<div class="p-sign"><div><div class="ln">' + esc(s.head_title || 'رئيس مجلس القسم') + '</div><div>' + esc(s.head_name || '') + '</div></div></div>' +
      '<div class="p-foot"><span>' + esc(s.department || '') + '</span><span>طُبع بتاريخ ' + arDate(new Date()) + '</span></div>' +
      '</div>';
    doPrint(html);
  }

  function doPrint(html) {
    $('#print-root').innerHTML = html;
    setTimeout(function () { window.print(); }, 120);
  }

  function exportPlanCSV() {
    var rows = [['كود الجامعة', 'كود الكلية', 'كود القسم', 'الكود', 'اسم المقرر', 'الفرقة', 'الترم', 'ساعات نظري', 'ساعات عملي', 'معتمدة', 'الدرجات', 'أهداف المقرر', 'المحتوى', 'طرق التقييم', 'المراجع']];
    planFiltered().forEach(function (c) {
      rows.push([c.uni_code || '', c.fac_code || '', c.dept_code || '', c.code, c.name, c.level, c.term, c.hours_theory, c.hours_practical, c.credits, c.grades,
        c.objectives, c.content, (c.assessment || []).map(function (a) { return a.m + ' ' + a.w + '%'; }).join(' | '), c.references_text]);
    });
    download('الخطة-الدراسية.csv', 'text/csv;charset=utf-8', toCSV(rows));
    toast('تم تصدير ملف Excel');
  }

  function exportPlanWord() {
    var rows = planFiltered();
    if (!rows.length) { toast('لا توجد بيانات للتصدير', true); return; }
    var inner = printHead().replace(/class="[^"]*"/g, '') +
      '<h1>الخطة الدراسية — العام الجامعي ' + academicYear() + '</h1>' +
      '<table><thead><tr><th>م</th><th>كود الجامعة</th><th>كود الكلية</th><th>كود القسم</th><th>الكود</th><th>المقرر</th><th>الفرقة</th><th>الترم</th><th>معتمد</th><th>نظري</th><th>عملي</th><th>الدرجة</th></tr></thead><tbody>' +
      rows.map(function (c, i) {
        return '<tr><td>' + (i + 1) + '</td><td>' + esc(c.uni_code || '') + '</td><td>' + esc(c.fac_code || '') + '</td><td>' + esc(c.dept_code || '') +
          '</td><td>' + esc(c.code) + '</td><td>' + esc(c.name) + '</td><td>' + esc(c.level) + '</td><td>' + esc(c.term) +
          '</td><td>' + num(c.credits) + '</td><td>' + num(c.hours_theory) + '</td><td>' + num(c.hours_practical) + '</td><td>' + esc(c.grades) + '</td></tr>';
      }).join('') + '</tbody></table>' +
      rows.map(function (c) {
        return '<h2>' + esc(c.name) + '</h2><p><b>الكود:</b> ' + esc(c.code) + ' — <b>الفرقة:</b> ' + esc(c.level) + ' — <b>الترم:</b> ' + esc(c.term) +
          ' — <b>نظري:</b> ' + num(c.hours_theory) + ' — <b>عملي:</b> ' + num(c.hours_practical) + '</p>' +
          (c.objectives ? '<p><b>الأهداف:</b> ' + nl2br(c.objectives) + '</p>' : '') +
          (c.content ? '<p><b>المحتوى:</b> ' + nl2br(c.content) + '</p>' : '') +
          (c.references_text ? '<p><b>المراجع:</b> ' + nl2br(c.references_text) + '</p>' : '');
      }).join('');
    download('الخطة-الدراسية.doc', 'application/msword;charset=utf-8', wordDoc('الخطة الدراسية', inner));
    toast('تم تصدير ملف Word');
  }


  /* ---------------- codes + bulk import ---------------- */
  function fullCode(c) {
    var parts = [c.uni_code, c.fac_code, c.dept_code].filter(function (x) { return x && String(x).trim(); });
    return (parts.length ? parts.join('-') + ' · ' : '') + (c.code || '');
  }

  var BI = { rows: null };

  function biSplit(line) {
    if (line.indexOf('\t') > -1) return line.split('\t');
    if (line.indexOf('|') > -1) return line.split('|');
    if (line.indexOf(';') > -1) return line.split(';');
    return line.split(',');
  }
  function biLevel(v) {
    var t = String(v || '').replace(/\u0640/g, '').trim();
    if (!t) return '';
    if (LEVELS.indexOf(t) > -1) return t;
    if (/دراسات/.test(t)) return 'دراسات عليا';
    if (/أول|اول/.test(t) || t === '1') return 'الفرقة الأولى';
    if (/ثان/.test(t) || t === '2') return 'الفرقة الثانية';
    if (/ثالث/.test(t) || t === '3') return 'الفرقة الثالثة';
    if (/رابع/.test(t) || t === '4') return 'الفرقة الرابعة';
    return '';
  }
  function biTerm(v) {
    var t = String(v || '').trim();
    if (!t) return '';
    if (TERMS.indexOf(t) > -1) return t;
    if (/صيف/.test(t) || t === '3') return 'الصيفي';
    if (/ثان|2/.test(t)) return 'الثاني';
    if (/أول|اول|1/.test(t)) return 'الأول';
    return '';
  }
  function biNum(v) {
    var t = String(v || '').replace(/[٠-٩]/g, function (d) { return String('٠١٢٣٤٥٦٧٨٩'.indexOf(d)); }).replace(/[^\d.\-]/g, '');
    if (!t) return null;
    var n = Number(t);
    return isNaN(n) ? null : n;
  }
  function biUnit(v) {
    var t = String(v || '').trim();
    if (!t) return '';
    var u = S.units.filter(function (x) { return x.name.trim() === t; })[0];
    if (u) return u.id;
    var loose = S.units.filter(function (x) {
      var a = x.name.replace(/\s/g, ''), b = t.replace(/\s/g, '');
      return a.indexOf(b) > -1 || b.indexOf(a) > -1;
    })[0];
    return loose ? loose.id : '';
  }

  function parseBulk(text) {
    var lines = String(text || '').split(/\r?\n/).filter(function (l) { return l.trim(); });
    var out = [], seen = {}, existing = {};
    S.courses.forEach(function (c) {
      if (c.code) existing[c.unit_id + '|' + String(c.code).trim()] = true;
      existing[c.unit_id + '|name:' + String(c.name || '').trim()] = true;
    });
    lines.forEach(function (line, idx) {
      var cells = biSplit(line).map(function (x) { return x.trim(); });
      if (cells.length >= 12 && (/^م$/.test(cells[0]) || /^\d+$/.test(cells[0]))) cells.shift();
      if (/اسم\s*المقرر/.test(line) && /الوحدة|الفرقة|الترم/.test(line)) return;
      var r = {
        line: idx + 1,
        uni: cells[0] || '', fac: cells[1] || '', dept: cells[2] || '', code: cells[3] || '',
        name: cells[4] || '', credits: biNum(cells[5]), th: biNum(cells[6]), pr: biNum(cells[7]),
        term: biTerm(cells[8]), level: biLevel(cells[9]), unit: '', units: [],
        unitRaw: cells[10] || '', errs: []
      };
      var uNames = String(cells[10] || '').split(/[+\/،,]/).map(function (x) { return x.trim(); }).filter(Boolean);
      if (!uNames.length) { r.units = [S.unit]; r.unit = S.unit; r.unitNote = 'الوحدة الحالية'; }
      else {
        var bad = [];
        uNames.forEach(function (n) { var uid = biUnit(n); if (uid) { if (r.units.indexOf(uid) < 0) r.units.push(uid); } else bad.push(n); });
        r.unit = r.units[0] || '';
        if (bad.length) r.errs.push('وحدة غير معروفة: ' + bad.join('، '));
      }
      if (!r.name) r.errs.push('اسم المقرر ناقص');
      if (!r.code) r.errs.push('كود المقرر ناقص');
      if (!r.level) r.errs.push('الفرقة غير واضحة');
      if (!r.term) {
        if (String(cells[8] || '').trim()) r.errs.push('الترم غير واضح: ' + cells[8]);
        else r.errs.push('الترم ناقص — اكتبه في عمود الترم');
      }
      if (r.credits === null) r.errs.push('الساعات المعتمدة غير صحيحة');
      if (r.th === null) r.errs.push('ساعات النظري غير صحيحة');
      if (r.pr === null) r.errs.push('ساعات التطبيقي غير صحيحة');
      if (r.code) {
        var k1 = r.unit + '|' + r.code;
        if (existing[k1]) r.errs.push('الكود ده متسجل بالفعل في الوحدة');
        else if (seen[k1]) r.errs.push('مكرر في نفس اللصق');
        else seen[k1] = true;
      }
      if (r.name && existing[r.unit + '|name:' + r.name]) r.errs.push('نفس اسم المقرر متسجل بالفعل');
      out.push(r);
    });
    return out;
  }

  function renderBulkPreview() {
    var rows = BI.rows || [];
    var ok = rows.filter(function (r) { return !r.errs.length; }).length;
    var t1 = rows.filter(function (r) { return r.term === 'الأول'; }).length;
    var html = '<p class="hint" style="font-size:13px;margin:0 0 8px">إجمالي ' + rows.length +
      ' صف — جاهز للحفظ: <b>' + ok + '</b> — فيه مشكلة: <b style="color:#a8412f">' + (rows.length - ok) + '</b>' +
      ' — ترم أول: <b>' + t1 + '</b> — ترم تاني: <b>' + (ok - t1) + '</b>' +
      '<br>مقررات الترم الأول بتتحفظ بس مش بتظهر في خطة الترم التاني.</p>' +
      '<div class="tbl-wrap" style="max-height:320px;overflow:auto"><table class="tbl" style="font-size:12px"><thead><tr>' +
      '<th style="width:26px">#</th><th style="width:64px">الحالة</th><th>الكود</th><th>اسم المقرر</th><th style="width:74px">معتمد/نظري/عملي</th><th style="width:60px">الترم</th><th style="width:74px">الفرقة</th><th>ملاحظة</th>' +
      '</tr></thead><tbody>' + rows.map(function (r) {
        var good = !r.errs.length;
        return '<tr>' +
          '<td class="mono">' + r.line + '</td>' +
          '<td>' + (good ? '<span class="badge b-oral">جاهز</span>' : '<span class="badge" style="background:rgba(168,65,47,.12);color:#a8412f">مشكلة</span>') + '</td>' +
          '<td class="mono">' + esc(r.code || '—') + '</td>' +
          '<td>' + esc(r.name || '—') + '<div class="cell-sub">' + esc((r.units || []).map(unitName).join(' + ')) + (r.unitNote ? ' (' + r.unitNote + ')' : '') + '</div></td>' +
          '<td class="mono">' + (r.credits === null ? '—' : num(r.credits)) + '/' + (r.th === null ? '—' : num(r.th)) + '/' + (r.pr === null ? '—' : num(r.pr)) + '</td>' +
          '<td>' + esc(r.term || '—') + (r.termNote ? '<div class="cell-sub">(' + r.termNote + ')</div>' : '') + '</td>' +
          '<td>' + esc(String(r.level || '—').replace('الفرقة ', '')) + '</td>' +
          '<td style="font-size:11.5px;color:#a8412f">' + esc(r.errs.join(' — ')) + '</td></tr>';
      }).join('') + '</tbody></table></div>';
    $('#bi-out').innerHTML = html;
  }

  function openBulkImport() {
    BI.rows = null;
    var body = '<p class="hint" style="font-size:13px;margin:0 0 10px;line-height:1.9">' +
      'الصق الصفوف من Excel أو CSV أو نص مفصول بتاب. الترتيب: ' +
      '<b>كود الجامعة | كود الكلية | كود القسم | الكود | اسم المقرر | معتمد | نظري | تطبيقي | الترم | الفرقة | الوحدة</b>' +
      '<br>لو نسخت الصفوف بالعمود «م» في الأول هيتشال لوحده. الوحدة لو فاضية تتسجل على الوحدة الحالية (' + esc(unitName(S.unit)) + '). الترم لازم يكون مكتوب في العمود — مفيش استخراج تلقائي من الكود.</p>' +
      '<textarea id="bi-text" style="width:100%;min-height:170px;font-family:monospace;font-size:12.5px" placeholder="05\t11\t08\t05-11-08121 ز\tجمباز فني (1)\t2\t1\t2\tالثاني\tالفرقة الأولى\tجمباز بنات"></textarea>' +
      '<div style="margin-top:10px"><button class="btn btn-ghost btn-sm" id="bi-preview">معاينة</button></div>' +
      '<div id="bi-out" style="margin-top:12px"></div>';
    var foot = '<button class="btn btn-gold" id="bi-save">حفظ الصفوف الجاهزة</button>' +
      '<button class="btn btn-ghost" id="bi-cancel">إلغاء</button>';
    openDrawer('استيراد جماعي للمقررات', body, foot);
    $('#bi-cancel').addEventListener('click', closeDrawer);
    $('#bi-preview').addEventListener('click', function () {
      var txt = $('#bi-text').value;
      if (!txt.trim()) { toast('الصق الصفوف الأول', true); return; }
      BI.rows = parseBulk(txt);
      if (!BI.rows.length) { toast('مفيش صفوف مفهومة في اللصق', true); return; }
      renderBulkPreview();
    });
    $('#bi-save').addEventListener('click', saveBulk);
  }

  async function saveBulk() {
    if (!BI.rows || !BI.rows.length) { toast('اعمل معاينة الأول', true); return; }
    var ready = BI.rows.filter(function (r) { return !r.errs.length; });
    if (!ready.length) { toast('مفيش صفوف جاهزة للحفظ — صلّح اللي فيه مشاكل', true); return; }
    var btn = $('#bi-save'); btn.disabled = true; btn.textContent = 'جارٍ الحفظ…';
    var masters = ready.map(function (r, i) {
      return {
        level: r.level, term: r.term, code: r.code,
        uni_code: r.uni, fac_code: r.fac, dept_code: r.dept,
        name: r.name, credits: r.credits, hours_theory: r.th, hours_practical: r.pr,
        grades: '100 / 50', assessment: [], sort: i
      };
    });
    var res = await q('gc_courses').insert(masters).select('id,name');
    if (res.error) { btn.disabled = false; btn.textContent = 'حفظ الصفوف الجاهزة'; toast('تعذّر الحفظ: ' + res.error.message, true); return; }
    var idByName = {};
    (res.data || []).forEach(function (m) { idByName[m.name] = m.id; });
    var offers = [];
    ready.forEach(function (r, i) {
      var cid = idByName[r.name];
      if (!cid) return;
      (r.units && r.units.length ? r.units : [r.unit]).forEach(function (uid) {
        offers.push({ course_id: cid, unit_id: uid, level: r.level, term: r.term, sections: 1, sort: i });
      });
    });
    var res2 = offers.length ? await q('gc_course_units').insert(offers) : { error: null };
    btn.disabled = false; btn.textContent = 'حفظ الصفوف الجاهزة';
    if (res2.error) { toast('اتحفظت المقررات لكن الربط بالوحدات فشل: ' + res2.error.message, true); return; }
    await loadCourses();
    closeDrawer();
    toast('تم حفظ ' + ready.length + ' مقررًا في ' + offers.length + ' وحدة');
    renderPlan();
  }

  document.addEventListener('click', function (e) {
    var t = e.target.closest('[data-act]');
    if (!t) return;
    var a = t.dataset.act;
    if (a === 'plan-new') openCourseEditor(null);
    if (a === 'plan-edit') openCourseEditor(t.dataset.id);
    if (a === 'plan-teachers') openTeachers(t.dataset.id);
    if (a === 'plan-save-teachers') saveTeachersFromCard(t);
    if (a === 'plan-add-teacher') { addTeacherFromCard(t); return; }
    if (a === 'plan-del-teacher') { delTeacherFromCard(t); return; }
    if (a === 'plan-del') {
      var c = S.courses.filter(function (x) { return x.id === t.dataset.id; })[0];
      if (c) deleteCourse(c);
    }
    if (a === 'plan-print') printPlan(S.planLevel);
    if (a === 'plan-csv') exportPlanCSV();
    if (a === 'plan-word') exportPlanWord();
    if (a === 'plan-word-form') {
      var blob = buildPlanDocx();
      if (!blob) { toast('لا توجد مقررات للتصدير', true); return; }
      saveDocx('تشكيل-الخطة-الدراسية.docx', blob);
      toast('تم تصدير نموذج تشكيل الخطة');
    }
    if (a === 'plan-import') openBulkImport();
  });

  /* ================================================================
     PART 3 — تشكيلات الامتحانات
     ================================================================ */
  var ORDINALS = ['الأولى', 'الثانية', 'الثالثة', 'الرابعة', 'الخامسة', 'السادسة', 'السابعة', 'الثامنة', 'التاسعة', 'العاشرة',
    'الحادية عشرة', 'الثانية عشرة', 'الثالثة عشرة', 'الرابعة عشرة', 'الخامسة عشرة'];

  var FORMATION_TYPES = ['oral', 'practical', 'correctors', 'subject'];

  function examFor(c, type) {
    var cid = c.course_id || c.id;
    return S.exams.filter(function (e) {
      return e.unit_id === S.unit && e.exam_type === type && e.course_id === cid && e.level === c.level;
    })[0];
  }

  async function ensureExamFor(c, type) {
    var ex = examFor(c, type);
    if (ex) return ex.id;
    var r = await q('gc_exams').insert({
      unit_id: S.unit, term: c.term, title: c.name + ' — ' + EXAM_TYPES[type], exam_type: type,
      level: c.level, course_id: c.course_id || c.id, course_name: c.name,
      students_per_committee: 20, notes: ''
    }).select('id').single();
    if (r.error) { toast('تعذّر الإنشاء: ' + r.error.message, true); return null; }
    await loadExams();
    return r.data.id;
  }

  function examCourseCard(c) {
    var body = FORMATION_TYPES.map(function (t) {
      var ex = examFor(c, t);
      var comms = ex ? (S.committees || []).filter(function (k) { return k.exam_id === ex.id; }) : [];
      var list = comms.length
        ? '<ul class="ex-comm-list">' + comms.map(function (k) {
            var n = (S.cmembers || []).filter(function (m) { return m.committee_id === k.id; }).length;
            return '<li><button class="link-btn" data-act="exam-open" data-id="' + ex.id + '">' + esc(k.name) + '</button>' +
              ' <span class="mono">(' + n + ' عضو)</span></li>';
          }).join('') + '</ul>'
        : '<div class="ex-empty">لا توجد لجان بعد</div>';
      return '<div class="ex-type">' +
        '<div class="ex-type-h">' + esc(EXAM_TYPES[t]) + '</div>' + list +
        '<button class="btn btn-ghost btn-sm ex-add" data-act="exam-add" data-oid="' + c.id + '" data-type="' + t + '">إضافة لجنة</button>' +
        '</div>';
    }).join('');
    return '<div class="cc-card ex-course"><div class="cc-head"><b>' + esc(c.name) + '</b>' +
      '<div class="cc-meta mono">' + esc(c.code || '') + (c.code ? ' · ' : '') + esc(c.level || '') + ' · الترم ' + esc(c.term || '') + '</div></div>' +
      body + '</div>';
  }

  function renderExams() {
    var rows = S.courses.filter(function (c) { return c.unit_id === S.unit; }).slice().sort(function (a, b) {
      var li = LEVELS.indexOf(a.level) - LEVELS.indexOf(b.level);
      if (li) return li;
      return String(a.code || a.name).localeCompare(String(b.code || b.name), 'ar');
    });
    var html = membersNotice('exams');
    if (!rows.length) {
      html += '<div class="empty"><div class="big">▣</div><h4>لا توجد مقررات في الوحدة</h4>' +
        '<p>أضف مقررات الوحدة من صفحة الخطة الدراسية أولًا.</p></div>';
      $('#view').innerHTML = html;
      return;
    }
    var groups = {};
    rows.forEach(function (c) { (groups[c.level] = groups[c.level] || []).push(c); });
    LEVELS.forEach(function (lv) {
      if (!groups[lv]) return;
      html += '<div class="cc-group"><h3 class="cc-group-h">' + esc(lv) + ' <span class="mono">(' + groups[lv].length + ')</span></h3>' +
        groups[lv].map(examCourseCard).join('') + '</div>';
    });
    $('#view').innerHTML = html;
  }
  VIEWS.exams = renderExams;

  function openExamEditor(id) {
    var e = id ? S.exams.filter(function (x) { return x.id === id; })[0] : null;
    var lv = e ? e.level : LEVELS[0];
    function courseOpts(level, sel) {
      return '<option value="">— بدون ربط بمقرر —</option>' +
        S.courses.filter(function (c) { return c.level === level && c.unit_id === S.unit; }).map(function (c) {
          return '<option value="' + (c.course_id || c.id) + '"' + (sel === (c.course_id || c.id) ? ' selected' : '') + '>' + esc((c.code ? c.code + ' — ' : '') + c.name) + '</option>';
        }).join('');
    }
    var body = '<div class="form-grid">' +
      '<label class="fld full"><span>عنوان الامتحان</span><input id="e-title" value="' + esc(e ? e.title : '') + '" placeholder="مثال: امتحان نهاية الفصل — شفوي"></label>' +
      '<label class="fld"><span>نوع الامتحان</span><select id="e-type">' +
        Object.keys(EXAM_TYPES).map(function (k) { return '<option value="' + k + '"' + (e && e.exam_type === k ? ' selected' : '') + '>' + EXAM_TYPES[k] + '</option>'; }).join('') +
      '</select></label>' +
      '<label class="fld"><span>الفرقة</span><select id="e-level">' +
        LEVELS.map(function (l) { return '<option' + (l === lv ? ' selected' : '') + '>' + esc(l) + '</option>'; }).join('') +
      '</select></label>' +
      '<label class="fld full"><span>المقرر</span><select id="e-course">' + courseOpts(lv, e ? e.course_id : null) + '</select></label>' +
      '<label class="fld"><span>التاريخ</span><input id="e-date" type="date" value="' + esc(e && e.exam_date ? e.exam_date : isoDate()) + '"></label>' +
      '<label class="fld"><span>الوقت</span><input id="e-time" value="' + esc(e ? e.start_time : '') + '" placeholder="مثال: 10:00 ص"></label>' +
      '<label class="fld"><span>المكان</span><input id="e-place" value="' + esc(e ? e.place : '') + '" placeholder="مثال: صالة الجمباز"></label>' +
      '<label class="fld"><span>عدد الطلاب في اللجنة</span><input id="e-cap" type="number" min="1" value="' + num(e ? e.students_per_committee : 20) + '"></label>' +
      '<label class="fld"><span>الترم</span><select id="e-term">' + TERMS.map(function (t) { return '<option' + (e && e.term === t ? ' selected' : '') + '>' + esc(t) + '</option>'; }).join('') + '</select></label>' +
      '<label class="fld full"><span>ملاحظات</span><textarea id="e-notes" style="min-height:70px">' + esc(e ? e.notes : '') + '</textarea></label>' +
      '</div>';
    var foot = '<button class="btn btn-gold" id="e-save">حفظ</button><button class="btn btn-ghost" id="e-cancel">إلغاء</button>';
    openDrawer(e ? 'تعديل بيانات الامتحان' : 'امتحان جديد', body, foot);

    $('#e-level').addEventListener('change', function () {
      $('#e-course').innerHTML = courseOpts(this.value, null);
    });
    $('#e-cancel').addEventListener('click', closeDrawer);
    $('#e-save').addEventListener('click', async function () {
      var title = $('#e-title').value.trim();
      if (!title) { toast('اكتب عنوان الامتحان', true); return; }
      var cid = $('#e-course').value || null;
      var cname = '';
      if (cid) { var cc = S.courses.filter(function (x) { return (x.course_id || x.id) === cid; })[0]; cname = cc ? cc.name : ''; }
      var payload = {
        unit_id: S.unit, term: $('#e-term').value,
        title: title, exam_type: $('#e-type').value, level: $('#e-level').value,
        course_id: cid, course_name: cname,
        exam_date: $('#e-date').value || null, start_time: $('#e-time').value.trim(),
        place: $('#e-place').value.trim(), students_per_committee: num($('#e-cap').value) || 20,
        notes: $('#e-notes').value.trim()
      };
      var r = e ? await q('gc_exams').update(payload).eq('id', e.id) : await q('gc_exams').insert(payload).select().single();
      if (r.error) { toast('تعذّر الحفظ: ' + r.error.message, true); return; }
      await loadExams();
      closeDrawer();
      toast(e ? 'تم تحديث الامتحان' : 'تم إنشاء الامتحان');
      if (e) { go('exam', e.id); } else { go('exam', r.data.id); }
    });
  }

  async function deleteExam(id) {
    var e = S.exams.filter(function (x) { return x.id === id; })[0];
    if (!e || !confirmBox('حذف «' + e.title + '» وكل لجانه وطلابه نهائيًا؟')) return;
    var r = await q('gc_exams').delete().eq('id', id);
    if (r.error) { toast('تعذّر الحذف: ' + r.error.message, true); return; }
    await loadExams();
    toast('تم حذف الامتحان');
    go('exams');
  }

  /* ---------------- exam detail ---------------- */
  var X = { exam: null, committees: [], members: [], cstudents: [] };

  async function loadExamDetail(examId) {
    var er = await q('gc_exams').select('*').eq('id', examId).maybeSingle();
    if (er.error || !er.data) { toast('لم يُعثر على الامتحان', true); go('exams'); return false; }
    X.exam = er.data;
    var cr = await q('gc_committees').select('*').eq('exam_id', examId).order('sort').order('name');
    X.committees = cr.data || [];
    var ids = X.committees.map(function (c) { return c.id; });
    X.members = []; X.cstudents = [];
    if (ids.length) {
      var mr = await q('gc_committee_members').select('*').in('committee_id', ids).order('sort');
      X.members = mr.data || [];
      var sr = await q('gc_committee_students').select('*').in('committee_id', ids).order('sort');
      X.cstudents = sr.data || [];
    }
    return true;
  }

  async function renderExam(examId) {
    var ok = await loadExamDetail(examId);
    if (!ok) return;
    var e = X.exam;
    $('#page-title').textContent = e.title;
    $('#page-sub').textContent = (EXAM_TYPES[e.exam_type]) + ' — ' + (e.level || '') + (e.exam_date ? ' — ' + e.exam_date : '');
    $('#page-actions').innerHTML =
      '<button class="btn btn-ghost btn-sm" data-act="exam-back">رجوع</button>' +
      '<button class="btn btn-ghost btn-sm" data-act="exam-edit" data-id="' + e.id + '">تعديل البيانات</button>' +
      '<button class="btn btn-ghost btn-sm" data-act="exam-distribute">توزيع الطلاب</button>' +
      '<button class="btn btn-gold btn-sm" data-act="exam-add-committee">إضافة لجنة</button>' +
      '<button class="btn btn-ghost btn-sm" data-act="exam-print-all">طباعة الكشوف</button>' +
      '<button class="btn btn-gold btn-sm" data-act="exam-print-summary">الكشف العام</button>';

    var info = '<div class="card" style="margin-bottom:18px">' +
      '<div style="display:flex;flex-wrap:wrap;gap:10px 26px;font-size:13.5px">' +
        '<span>المقرر: <b>' + esc(e.course_name || '—') + '</b></span>' +
        '<span>الفرقة: <b>' + esc(e.level || '—') + '</b></span>' +
        '<span>التاريخ: <b>' + esc(arShort(e.exam_date)) + '</b></span>' +
        '<span>الوقت: <b>' + esc(e.start_time || '—') + '</b></span>' +
        '<span>المكان: <b>' + esc(e.place || '—') + '</b></span>' +
        '<span>اللجان: <b class="mono">' + X.committees.length + '</b></span>' +
        '<span>الطلاب الموزعون: <b class="mono">' + X.cstudents.length + '</b></span>' +
      '</div>' +
      (e.notes ? '<p class="hint" style="margin:12px 0 0;color:var(--muted);font-size:13px">' + nl2br(e.notes) + '</p>' : '') +
      '</div>';

    var comms = X.committees.map(function (c) {
      var mem = X.members.filter(function (m) { return m.committee_id === c.id; });
      var stu = X.cstudents.filter(function (s) { return s.committee_id === c.id; }).sort(function (a, b) {
        return String(a.seat_no || '').localeCompare(String(b.seat_no || ''), 'en', { numeric: true });
      });
      return '<div class="committee" data-cid="' + c.id + '">' +
        '<div class="committee-h"><div><h4>' + esc(c.name) + '</h4>' +
          '<div class="cell-sub">' + esc([c.day_date, c.start_time, c.place].filter(Boolean).join(' — ') || 'بدون تفاصيل') + '</div></div>' +
          '<div class="row-actions">' +
            '<button class="icon-btn" data-act="com-edit" data-id="' + c.id + '" title="تعديل اللجنة">✎</button>' +
            '<button class="icon-btn" data-act="com-print" data-id="' + c.id + '" title="طباعة كشف اللجنة">🖨</button>' +
            '<button class="icon-btn danger" data-act="com-del" data-id="' + c.id + '" title="حذف اللجنة">🗑</button>' +
          '</div></div>' +
        '<div class="committee-b">' +
          '<div><div class="mini-h">أعضاء اللجنة <button class="btn btn-ghost btn-sm" data-act="mem-add" data-id="' + c.id + '" style="margin-inline-start:auto">إضافة عضو</button></div>' +
            '<div class="members">' + (mem.length ? mem.map(function (m) {
              return '<span class="member">' + esc(m.name) + ' <span class="role">' + esc(m.role) + '</span>' +
                '<span class="rm" data-act="mem-del" data-id="' + m.id + '" title="حذف">✕</span></span>';
            }).join('') : '<span class="cell-sub">لم يُضف أعضاء بعد.</span>') + '</div></div>' +
          '<div><div class="mini-h">الطلاب (' + stu.length + ') ' +
            '<button class="btn btn-ghost btn-sm" data-act="stu-add" data-id="' + c.id + '" style="margin-inline-start:auto">+ طلاب</button></div>' +
            (stu.length ? '<div class="tbl-wrap"><table class="tbl"><thead><tr><th>م</th><th>الاسم</th><th>رقم الجلوس</th><th></th></tr></thead><tbody>' +
              stu.map(function (s, i) {
                return '<tr><td class="mono">' + (i + 1) + '</td><td>' + esc(s.name) + '</td><td class="mono">' + esc(s.seat_no || '—') + '</td>' +
                  '<td><div class="row-actions"><button class="icon-btn danger" data-act="cstu-del" data-id="' + s.id + '" title="حذف">✕</button></div></td></tr>';
              }).join('') + '</tbody></table></div>'
              : '<p class="cell-sub">لم يُوزَّع طلاب على هذه اللجنة.</p>') +
          '</div>' +
        '</div></div>';
    }).join('');

    $('#view').innerHTML = info + (X.committees.length ? comms :
      '<div class="empty"><div class="big">▣</div><h4>لا توجد لجان بعد</h4>' +
      '<p>أضف اللجان يدويًا، أو وزّع طلاب الفرقة تلقائيًا على عدد اللجان.</p>' +
      '<button class="btn btn-gold btn-sm" data-act="exam-distribute">توزيع الطلاب على اللجان</button></div>');
  }
  VIEWS.exam = renderExam;

  /* ---------------- committees: add / edit / distribute ---------------- */
  function openCommitteeEditor(id) {
    var c = id ? X.committees.filter(function (x) { return x.id === id; })[0] : null;
    var n = X.committees.length + 1;
    var body = '<div class="form-grid">' +
      '<label class="fld full"><span>اسم اللجنة (اختر من القائمة أو اكتب اسمًا جديدًا)</span>' +
        '<input id="k-name" list="committee-names" value="' + esc(c ? c.name : 'اللجنة ' + (ORDINALS[n - 1] || n)) + '">' +
        '<datalist id="committee-names">' + (S.committeeNames || []).map(function (x) { return '<option value="' + esc(x.name) + '"></option>'; }).join('') + '</datalist></label>' +
      '<label class="fld"><span>التاريخ</span><input id="k-date" type="date" value="' + esc(c && c.day_date ? c.day_date : (X.exam.exam_date || '')) + '"></label>' +
      '<label class="fld"><span>الوقت</span><input id="k-time" value="' + esc(c ? c.start_time : (X.exam.start_time || '')) + '"></label>' +
      '<label class="fld full"><span>المكان</span><input id="k-place" value="' + esc(c ? c.place : (X.exam.place || '')) + '"></label>' +
      '</div>';
    var foot = '<button class="btn btn-gold" id="k-save">حفظ</button><button class="btn btn-ghost" id="k-cancel">إلغاء</button>';
    openDrawer(c ? 'تعديل اللجنة' : 'لجنة جديدة', body, foot);
    $('#k-cancel').addEventListener('click', closeDrawer);
    $('#k-save').addEventListener('click', async function () {
      var payload = {
        exam_id: X.exam.id, name: $('#k-name').value.trim() || 'لجنة',
        day_date: $('#k-date').value || null, start_time: $('#k-time').value.trim(),
        place: $('#k-place').value.trim(), sort: c ? c.sort : X.committees.length
      };
      var r = c ? await q('gc_committees').update(payload).eq('id', c.id) : await q('gc_committees').insert(payload);
      if (r.error) { toast('تعذّر الحفظ: ' + r.error.message, true); return; }
      var known = (S.committeeNames || []).some(function (x) { return x.name.trim() === payload.name; });
      if (!known && payload.name) {
        var ins = await q('gc_committee_names').insert({ name: payload.name, sort: (S.committeeNames || []).length + 1 });
        if (!ins.error) await loadCommitteeNames();
      }
      closeDrawer(); toast('تم الحفظ');
      renderExam(X.exam.id);
    });
  }

  async function deleteCommittee(id) {
    var c = X.committees.filter(function (x) { return x.id === id; })[0];
    if (!c || !confirmBox('حذف «' + c.name + '» وطلابها وأعضائها؟')) return;
    var r = await q('gc_committees').delete().eq('id', id);
    if (r.error) { toast('تعذّر الحذف: ' + r.error.message, true); return; }
    toast('تم حذف اللجنة');
    renderExam(X.exam.id);
  }

  function openDistribute() {
    var pool = S.students.filter(function (s) { return s.level === X.exam.level && s.active !== false; });
    if (!pool.length) {
      toast('لا يوجد طلاب مسجلون في ' + X.exam.level + '. أضفهم من صفحة الطلاب أولًا.', true);
      return;
    }
    var cap = X.exam.students_per_committee || 20;
    var suggested = Math.max(1, Math.ceil(pool.length / cap));
    var body = '<p class="hint" style="color:var(--muted);font-size:13.5px;line-height:1.8">' +
      'عدد الطلاب المسجلين في <b>' + esc(X.exam.level) + '</b>: <b>' + pool.length + '</b>. ' +
      'سيتم توزيعهم بالترتيب (حسب رقم الجلوس) على عدد اللجان الذي تحدده.</p>' +
      '<div class="form-grid">' +
        '<label class="fld"><span>عدد اللجان</span><input id="d-n" type="number" min="1" value="' + suggested + '"></label>' +
        '<label class="fld"><span>طلاب لكل لجنة (تقريبي)</span><input id="d-cap" type="number" min="1" value="' + Math.ceil(pool.length / suggested) + '"></label>' +
        '<label class="fld full" style="display:flex;flex-direction:row;align-items:center;gap:8px">' +
          '<input id="d-clear" type="checkbox" checked style="width:auto"><span>حذف اللجان والطلاب الحاليين قبل التوزيع</span></label>' +
      '</div>';
    var foot = '<button class="btn btn-gold" id="d-go">توزيع</button><button class="btn btn-ghost" id="d-cancel">إلغاء</button>';
    openDrawer('توزيع الطلاب على اللجان', body, foot);
    $('#d-cancel').addEventListener('click', closeDrawer);
    $('#d-go').addEventListener('click', async function () {
      var n = Math.max(1, num($('#d-n').value));
      var clear = $('#d-clear').checked;
      var btn = $('#d-go'); btn.disabled = true; btn.textContent = 'جارٍ التوزيع…';
      try {
        if (clear) {
          await q('gc_committee_students').delete().in('committee_id', X.committees.map(function (c) { return c.id; }).concat(['00000000-0000-0000-0000-000000000000']));
          await q('gc_committees').delete().eq('exam_id', X.exam.id);
        }
        var existing = clear ? [] : X.committees;
        var toCreate = Math.max(0, n - existing.length);
        var base = existing.length;
        for (var i = 0; i < toCreate; i++) {
          var idx = base + i;
          await q('gc_committees').insert({
            exam_id: X.exam.id, name: 'اللجنة ' + (ORDINALS[idx] || (idx + 1)),
            day_date: X.exam.exam_date || null, start_time: X.exam.start_time || '',
            place: X.exam.place || '', sort: idx
          });
        }
        var cr = await q('gc_committees').select('*').eq('exam_id', X.exam.id).order('sort');
        var comms = cr.data || [];
        var per = Math.ceil(pool.length / comms.length);
        var rows = [];
        pool.sort(function (a, b) { return String(a.seat_no || '').localeCompare(String(b.seat_no || ''), 'en', { numeric: true }); });
        pool.forEach(function (s, i) {
          var ci = Math.min(comms.length - 1, Math.floor(i / per));
          rows.push({ committee_id: comms[ci].id, student_id: s.id, name: s.name, seat_no: s.seat_no || '', sort: i });
        });
        if (rows.length) {
          var ins = await q('gc_committee_students').insert(rows);
          if (ins.error) throw ins.error;
        }
        closeDrawer(); toast('تم توزيع ' + rows.length + ' طالبًا على ' + comms.length + ' لجنة');
        renderExam(X.exam.id);
      } catch (ex) {
        toast('تعذّر التوزيع: ' + (ex.message || ex), true);
        btn.disabled = false; btn.textContent = 'توزيع';
      }
    });
  }

  function openMemberPicker(committeeId) {
    var pool = unitMembers('exams');
    if (!pool.length) {
      toast('مفيش أعضاء مسجّلين في الوحدة دي أو مش مسموح لهم بالتشكيلات — حدّد العضوية من «أعضاء القسم»', true);
      return;
    }
    var body = '<label class="fld"><span>العضو</span><select id="m-staff">' +
      pool.map(function (s) {
        return '<option value="' + s.id + '">' + esc(memberLabel(s)) + '</option>';
      }).join('') + '</select></label>' +
      '<label class="fld"><span>الدور في اللجنة</span><select id="m-role">' +
        MEMBER_ROLES.map(function (r) { return '<option>' + esc(r) + '</option>'; }).join('') +
      '</select></label>' +
      '<label class="fld"><span>عدد الجلسات</span><input id="m-sessions" type="number" min="0" value="0"></label>' +
      '<label class="fld"><span>أو اكتب اسمًا غير مسجل</span><input id="m-free" placeholder="الاسم والدرجة العلمية"></label>';
    var foot = '<button class="btn btn-gold" id="m-save">إضافة</button><button class="btn btn-ghost" id="m-cancel">إلغاء</button>';
    openDrawer('إضافة عضو للجنة', body, foot);
    $('#m-cancel').addEventListener('click', closeDrawer);
    $('#m-save').addEventListener('click', async function () {
      var free = $('#m-free').value.trim();
      var sid = $('#m-staff').value;
      var st = S.members.filter(function (s) { return s.id === sid; })[0] || {};
      var payload = {
        committee_id: committeeId,
        staff_id: free ? null : sid,
        name: free || (st.name || ''),
        title: free ? '' : (st.title || ''),
        role: $('#m-role').value,
        sessions: num($('#m-sessions').value) || 0,
        sort: X.members.filter(function (m) { return m.committee_id === committeeId; }).length
      };
      if (!payload.name) { toast('اختر عضوًا', true); return; }
      var r = await q('gc_committee_members').insert(payload);
      if (r.error) { toast('تعذّر الإضافة: ' + r.error.message, true); return; }
      closeDrawer(); toast('تمت إضافة العضو');
      renderExam(X.exam.id);
    });
  }

  function openStudentPicker(committeeId) {
    var pool = S.students.filter(function (s) { return s.level === X.exam.level && s.active !== false; });
    var assigned = {};
    X.cstudents.forEach(function (s) { if (s.student_id) assigned[s.student_id] = true; });
    var body = '<input class="search" id="s-q" placeholder="ابحث بالاسم أو رقم الجلوس…">' +
      '<div id="s-list" style="max-height:52vh;overflow:auto;margin-top:10px">' +
      pool.map(function (s) {
        return '<label style="display:flex;gap:10px;align-items:center;padding:8px 6px;border-bottom:1px solid var(--line-soft)">' +
          '<input type="checkbox" class="s-ck" value="' + s.id + '"' + (assigned[s.id] ? ' checked disabled' : '') + ' style="width:auto">' +
          '<span>' + esc(s.name) + '</span>' +
          '<span class="cell-sub mono" style="margin-inline-start:auto">' + esc(s.seat_no || '') + '</span>' +
          (assigned[s.id] ? '<span class="badge b-soft">موزَّع</span>' : '') + '</label>';
      }).join('') + '</div>';
    var foot = '<button class="btn btn-gold" id="s-save">إضافة المحددين</button><button class="btn btn-ghost" id="s-cancel">إلغاء</button>';
    openDrawer('إضافة طلاب للجنة', body, foot);
    $('#s-q').addEventListener('input', function () {
      var v = this.value.trim();
      $$('#s-list label').forEach(function (l) { l.style.display = l.textContent.indexOf(v) > -1 ? '' : 'none'; });
    });
    $('#s-cancel').addEventListener('click', closeDrawer);
    $('#s-save').addEventListener('click', async function () {
      var ids = $$('.s-ck:checked:not([disabled])').map(function (c) { return c.value; });
      if (!ids.length) { toast('لم تحدد طلابًا', true); return; }
      var rows = ids.map(function (id, i) {
        var s = S.students.filter(function (x) { return x.id === id; })[0];
        return { committee_id: committeeId, student_id: id, name: s.name, seat_no: s.seat_no || '', sort: i };
      });
      var r = await q('gc_committee_students').insert(rows);
      if (r.error) { toast('تعذّرت الإضافة: ' + r.error.message, true); return; }
      closeDrawer(); toast('تمت إضافة ' + rows.length + ' طالبًا');
      renderExam(X.exam.id);
    });
  }

  /* ---------------- exam printouts ---------------- */
  function examInfoTable(extra) {
    var e = X.exam;
    return '<table class="p-info"><tr>' +
      '<td class="k">المقرر</td><td>' + esc(e.course_name || '—') + '</td>' +
      '<td class="k">الفرقة</td><td>' + esc(e.level || '—') + '</td></tr><tr>' +
      '<td class="k">نوع الامتحان</td><td>' + esc(EXAM_TYPES[e.exam_type]) + '</td>' +
      '<td class="k">التاريخ</td><td>' + esc(e.exam_date || '—') + '</td></tr><tr>' +
      '<td class="k">الوقت</td><td>' + esc(e.start_time || '—') + '</td>' +
      '<td class="k">المكان</td><td>' + esc(e.place || '—') + '</td></tr>' +
      (extra ? extra : '') + '</table>';
  }

  function officialHeader(subjectLine, examType) {
    var s = S.settings || {};
    if (examType === 'correctors') {
      return printHead() +
        '<div class="p-title">بيان</div>' +
        '<div class="p-sub">بتشكيل لجان المصححين وواضعي الأسئلة لمواد القسم</div>' +
        '<div class="p-sub">' + esc(subjectLine) + '</div>';
    }
    if (examType === 'subject') {
      return printHead() +
        '<div class="p-title">تشكيل لجنة المادة</div>' +
        '<div class="p-sub">' + esc(subjectLine) + '</div>';
    }
    return printHead() +
      '<div class="p-sub" style="font-weight:700">' + esc(s.office || 'مكتب وكيل الكلية لشئون التعليم والطلاب') + '</div>' +
      '<div class="p-sub">قــــرار (        ) بتاريخ   /   / 20   م</div>' +
      '<div class="p-sub">بشأن ' + esc(subjectLine) + '</div>' +
      '<div class="p-note" style="text-align:justify;font-size:11.5px;line-height:1.9">' + esc(s.decision_preamble || '') + '</div>' +
      '<div class="p-title" style="margin:6px 0">قـــررنــــا</div>' +
      '<div class="p-note"><b>مادة (1):</b> ' + esc(s.decision_article || '') + '</div>';
  }

  function committeeSheet(c) {
    var mem = X.members.filter(function (m) { return m.committee_id === c.id; });
    var stu = X.cstudents.filter(function (s) { return s.committee_id === c.id; }).sort(function (a, b) {
      return String(a.seat_no || '').localeCompare(String(b.seat_no || ''), 'en', { numeric: true });
    });
    var s = S.settings;
    var head = officialHeader(X.exam.title + ' — ' + (X.exam.level || '') + (X.exam.term ? ' — الترم ' + X.exam.term : ''), X.exam.exam_type) +
      '<div class="p-title">كشف لجنة ' + esc(EXAM_TYPES[X.exam.exam_type] || '') + '</div>' +
      '<div class="p-sub">' + esc(c.name) + '</div>';
    var info = examInfoTable('<tr><td class="k">اللجنة</td><td>' + esc(c.name) + '</td>' +
      '<td class="k">عدد الطلاب</td><td>' + stu.length + '</td></tr>');
    var members = '<table class="p-tbl"><thead><tr><th style="width:40px">م</th><th>الاسم</th><th style="width:140px">الدرجة العلمية</th><th style="width:120px">الدور</th><th style="width:80px">عدد الجلسات</th><th style="width:110px">التوقيع</th></tr></thead><tbody>' +
      (mem.length ? mem.map(function (m, i) {
        return '<tr><td class="c">' + (i + 1) + '</td><td>' + esc(m.name) + '</td><td>' + esc(m.title || '') + '</td><td>' + esc(m.role) + '</td>' +
          '<td class="c">' + (m.sessions ? num(m.sessions) : '') + '</td><td></td></tr>';
      }).join('') : '<tr><td class="c">1</td><td></td><td></td><td></td><td></td><td></td></tr>') +
      '</tbody></table>';
    var students = '<table class="p-tbl"><thead><tr><th style="width:38px">م</th><th>اسم الطالب</th><th style="width:90px">رقم الجلوس</th>' +
      (X.exam.exam_type === 'oral' || X.exam.exam_type === 'practical' ? '<th style="width:80px">الدرجة</th>' : '') +
      '<th style="width:120px">توقيع الطالب</th></tr></thead><tbody>' +
      (stu.length ? stu.map(function (x, i) {
        return '<tr><td class="c">' + (i + 1) + '</td><td>' + esc(x.name) + '</td><td class="c">' + esc(x.seat_no || '') + '</td>' +
          (X.exam.exam_type === 'oral' || X.exam.exam_type === 'practical' ? '<td></td>' : '') + '<td></td></tr>';
      }).join('') : '<tr><td colspan="4" class="c">لا يوجد طلاب</td></tr>') +
      '</tbody></table>';
    return '<div class="p-doc">' + head + info + members + students +
      '<div class="p-sign">' +
        '<div><div class="ln">رئيس اللجنة</div></div>' +
        '<div><div class="ln">عضو اللجنة</div></div>' +
        '<div><div class="ln">' + esc(s.head_title || 'رئيس القسم') + '</div><div>' + esc(s.head_name || '') + '</div></div>' +
      '</div>' +
      '<div class="p-foot"><span>' + esc(s.department || '') + '</span><span>عدد الطلاب: ' + stu.length + '</span></div>' +
      '</div>';
  }

  function printCommittee(id) {
    var c = X.committees.filter(function (x) { return x.id === id; })[0];
    if (!c) return;
    doPrint(committeeSheet(c));
  }

  function printAllCommittees() {
    if (!X.committees.length) { toast('لا توجد لجان لطباعتها', true); return; }
    doPrint(X.committees.map(function (c) { return committeeSheet(c); }).join('<div class="p-break"></div>'));
  }

  function printSummary() {
    var e = X.exam, s = S.settings;
    var rows = X.committees.map(function (c, i) {
      var mem = X.members.filter(function (m) { return m.committee_id === c.id; });
      var chair = mem.filter(function (m) { return m.role === 'رئيس اللجنة'; })[0] || mem[0];
      var others = mem.filter(function (m) { return m !== chair; }).map(function (m) { return m.name; }).join('، ');
      var n = X.cstudents.filter(function (x) { return x.committee_id === c.id; }).length;
      return '<tr><td class="c">' + (i + 1) + '</td><td>' + esc(c.name) + '</td>' +
        '<td>' + esc(chair ? chair.name : '—') + '</td><td>' + esc(others || '—') + '</td>' +
        '<td class="c">' + esc(c.day_date || e.exam_date || '') + '</td><td class="c">' + esc(c.start_time || e.start_time || '') + '</td>' +
        '<td>' + esc(c.place || e.place || '') + '</td><td class="c">' + n + '</td></tr>';
    }).join('');
    var html = '<div class="p-doc">' + printHead() +
      '<div class="p-title">كشف عام بتشكيل لجان الامتحان ' + esc(EXAM_TYPES[e.exam_type]) + '</div>' +
      '<div class="p-sub">' + esc(e.title) + ' — ' + esc(e.level || '') + '</div>' +
      examInfoTable() +
      '<table class="p-tbl"><thead><tr><th style="width:34px">م</th><th>اللجنة</th><th>رئيس اللجنة</th><th>الأعضاء</th>' +
      '<th style="width:80px">التاريخ</th><th style="width:60px">الوقت</th><th style="width:100px">المكان</th><th style="width:52px">عدد الطلاب</th></tr></thead>' +
      '<tbody>' + (rows || '<tr><td colspan="8" class="c">لا توجد لجان</td></tr>') + '</tbody></table>' +
      '<div class="p-sign"><div><div class="ln">' + esc(s.head_title || 'رئيس مجلس القسم') + '</div><div>' + esc(s.head_name || '') + '</div></div></div>' +
      '<div class="p-foot"><span>' + esc(s.department || '') + '</span><span>عدد اللجان: ' + X.committees.length + ' — عدد الطلاب: ' + X.cstudents.length + '</span></div>' +
      '</div>';
    doPrint(html);
  }

  function exportCommitteesCSV() {
    var rows = [['اللجنة', 'الاسم', 'رقم الجلوس', 'الأعضاء']];
    X.committees.forEach(function (c) {
      var mem = X.members.filter(function (m) { return m.committee_id === c.id; }).map(function (m) { return m.name + ' (' + m.role + ')'; }).join(' | ');
      var stu = X.cstudents.filter(function (s) { return s.committee_id === c.id; });
      if (!stu.length) rows.push([c.name, '', '', mem]);
      stu.forEach(function (s) { rows.push([c.name, s.name, s.seat_no || '', mem]); });
    });
    download('تشكيل-اللجان-' + (X.exam.exam_date || '') + '.csv', 'text/csv;charset=utf-8', toCSV(rows));
    toast('تم التصدير');
  }

  /* ---------------- students ---------------- */
  function renderStudents() {
    var qq = S.studQuery.trim();
    var pool = S.students.filter(function (s) {
      return s.level === S.studLevel && (!qq || s.name.indexOf(qq) > -1 || String(s.seat_no || '').indexOf(qq) > -1);
    });
    var counts = {};
    S.students.forEach(function (s) { counts[s.level] = (counts[s.level] || 0) + 1; });
    var html = '<div class="toolbar">' +
      '<select class="mini" id="st-level">' + LEVELS.map(function (l) {
        return '<option value="' + esc(l) + '"' + (S.studLevel === l ? ' selected' : '') + '>' + esc(l) + ' (' + (counts[l] || 0) + ')</option>';
      }).join('') + '</select>' +
      '<input class="search grow" id="st-q" placeholder="ابحث بالاسم أو رقم الجلوس…" value="' + esc(S.studQuery) + '">' +
      '<button class="btn btn-ghost btn-sm" data-act="st-csv">تصدير Excel</button>' +
      '<button class="btn btn-gold btn-sm" data-act="st-add">+ إضافة طلاب</button>' +
      '</div>';
    if (!pool.length) {
      html += '<div class="empty"><div class="big">◍</div><h4>لا يوجد طلاب في ' + esc(S.studLevel) + '</h4>' +
        '<p>أضف القائمة مرة واحدة (اسم في كل سطر) ثم استخدمها في توزيع لجان الامتحانات.</p>' +
        '<button class="btn btn-gold btn-sm" data-act="st-add">إضافة طلاب</button></div>';
    } else {
      html += '<div class="card" style="padding:0;overflow:hidden"><div class="tbl-wrap"><table class="tbl"><thead><tr>' +
        '<th style="width:50px">م</th><th>الاسم</th><th style="width:130px">رقم الجلوس</th><th style="width:110px">المجموعة</th><th style="width:90px"></th>' +
        '</tr></thead><tbody>' + pool.map(function (s, i) {
          return '<tr><td class="mono">' + (i + 1) + '</td><td>' + esc(s.name) + '</td>' +
            '<td class="mono">' + esc(s.seat_no || '—') + '</td><td>' + esc(s.section || '—') + '</td>' +
            '<td><div class="row-actions"><button class="icon-btn" data-act="st-edit" data-id="' + s.id + '" title="تعديل">✎</button>' +
            '<button class="icon-btn danger" data-act="st-del" data-id="' + s.id + '" title="حذف">🗑</button></div></td></tr>';
        }).join('') + '</tbody></table></div></div>';
    }
    $('#view').innerHTML = html;
    $('#st-level').addEventListener('change', function () { S.studLevel = this.value; renderStudents(); });
    $('#st-q').addEventListener('input', function () {
      S.studQuery = this.value;
      clearTimeout(renderStudents._t);
      renderStudents._t = setTimeout(function () { renderStudents(); $('#st-q').focus(); }, 250);
    });
  }
  VIEWS.students = renderStudents;

  function openStudentAdd() {
    var body = '<p class="hint" style="color:var(--muted);font-size:13px;line-height:1.8">اكتب الأسماء، اسم في كل سطر. ' +
      'يمكنك إضافة رقم الجلوس بعد الاسم بفاصلة: <span class="mono">أحمد محمد, 101</span>. ' +
      'إن لم تكتب أرقام جلوس سيتم ترقيمهم تلقائيًا من الرقم الذي تحدده.</p>' +
      '<div class="form-grid">' +
        '<label class="fld"><span>الفرقة</span><select id="sa-level">' +
          LEVELS.map(function (l) { return '<option' + (l === S.studLevel ? ' selected' : '') + '>' + esc(l) + '</option>'; }).join('') +
        '</select></label>' +
        '<label class="fld"><span>بداية الترقيم التلقائي</span><input id="sa-start" type="number" min="1" value="' + ((S.students.filter(function (s) { return s.level === S.studLevel; }).length) + 1) + '"></label>' +
        '<label class="fld full"><span>الأسماء</span><textarea id="sa-names" style="min-height:200px" placeholder="اسم الطالب في كل سطر…"></textarea></label>' +
      '</div>';
    var foot = '<button class="btn btn-gold" id="sa-save">إضافة</button><button class="btn btn-ghost" id="sa-cancel">إلغاء</button>';
    openDrawer('إضافة طلاب', body, foot);
    $('#sa-cancel').addEventListener('click', closeDrawer);
    $('#sa-save').addEventListener('click', async function () {
      var level = $('#sa-level').value;
      var start = num($('#sa-start').value) || 1;
      var lines = $('#sa-names').value.split('\n').map(function (l) { return l.trim(); }).filter(Boolean);
      if (!lines.length) { toast('لم تكتب أسماء', true); return; }
      var rows = lines.map(function (line, i) {
        var parts = line.split(/[,،\t]/).map(function (p) { return p.trim(); });
        var name = parts[0];
        var seat = parts[1] || String(start + i);
        return { level: level, name: name, seat_no: seat, active: true };
      });
      var r = await q('gc_students').insert(rows);
      if (r.error) { toast('تعذّرت الإضافة: ' + r.error.message, true); return; }
      await loadStudents();
      closeDrawer(); toast('تمت إضافة ' + rows.length + ' طالبًا');
      S.studLevel = level; renderStudents();
    });
  }

  function openStudentEdit(id) {
    var s = S.students.filter(function (x) { return x.id === id; })[0];
    if (!s) return;
    var body = '<div class="form-grid">' +
      '<label class="fld full"><span>الاسم</span><input id="se-name" value="' + esc(s.name) + '"></label>' +
      '<label class="fld"><span>رقم الجلوس</span><input id="se-seat" value="' + esc(s.seat_no || '') + '"></label>' +
      '<label class="fld"><span>المجموعة</span><input id="se-sec" value="' + esc(s.section || '') + '"></label>' +
      '<label class="fld full"><span>الفرقة</span><select id="se-level">' +
        LEVELS.map(function (l) { return '<option' + (l === s.level ? ' selected' : '') + '>' + esc(l) + '</option>'; }).join('') +
      '</select></label></div>';
    var foot = '<button class="btn btn-gold" id="se-save">حفظ</button><button class="btn btn-ghost" id="se-cancel">إلغاء</button>';
    openDrawer('تعديل بيانات الطالب', body, foot);
    $('#se-cancel').addEventListener('click', closeDrawer);
    $('#se-save').addEventListener('click', async function () {
      var r = await q('gc_students').update({
        name: $('#se-name').value.trim(), seat_no: $('#se-seat').value.trim(),
        section: $('#se-sec').value.trim(), level: $('#se-level').value
      }).eq('id', id);
      if (r.error) { toast('تعذّر الحفظ: ' + r.error.message, true); return; }
      await loadStudents(); closeDrawer(); toast('تم الحفظ'); renderStudents();
    });
  }

  async function deleteStudent(id) {
    var s = S.students.filter(function (x) { return x.id === id; })[0];
    if (!s || !confirmBox('حذف الطالب «' + s.name + '»؟')) return;
    var r = await q('gc_students').delete().eq('id', id);
    if (r.error) { toast('تعذّر الحذف: ' + r.error.message, true); return; }
    await loadStudents(); toast('تم الحذف'); renderStudents();
  }

  function exportStudentsCSV() {
    var rows = [['الفرقة', 'الاسم', 'رقم الجلوس', 'المجموعة']];
    S.students.forEach(function (s) { rows.push([s.level, s.name, s.seat_no, s.section]); });
    download('قوائم-الطلاب.csv', 'text/csv;charset=utf-8', toCSV(rows));
    toast('تم التصدير');
  }

  /* ---------------- staff ---------------- */
  function renderStaff() {
    var html = '<div class="toolbar">' +
      '<span class="hint" style="color:var(--muted);font-size:13px">' + S.staff.length + ' عضو</span><span class="grow"></span>' +
      '<button class="btn btn-gold btn-sm" data-act="sf-new">+ عضو جديد</button></div>';
    if (!S.staff.length) {
      html += '<div class="empty"><div class="big">✦</div><h4>لا يوجد أعضاء مسجلون</h4>' +
        '<p>سجّل أعضاء هيئة التدريس والهيئة المعاونة مرة واحدة، ثم اخترهم عند تكوين لجان الامتحانات.</p>' +
        '<button class="btn btn-gold btn-sm" data-act="sf-new">إضافة عضو</button></div>';
    } else {
      html += '<div class="card" style="padding:0;overflow:hidden"><div class="tbl-wrap"><table class="tbl"><thead><tr>' +
        '<th style="width:50px">م</th><th>الاسم</th><th>الدرجة العلمية</th><th>الصفة</th><th>الهاتف</th><th style="width:90px"></th>' +
        '</tr></thead><tbody>' + S.staff.map(function (s, i) {
          return '<tr><td class="mono">' + (i + 1) + '</td><td class="cell-main">' + esc(s.name) + '</td>' +
            '<td>' + esc(s.title || '—') + '</td><td>' + esc(s.role || '—') + '</td>' +
            '<td class="mono">' + esc(s.phone || '—') + '</td>' +
            '<td><div class="row-actions"><button class="icon-btn" data-act="sf-edit" data-id="' + s.id + '" title="تعديل">✎</button>' +
            '<button class="icon-btn danger" data-act="sf-del" data-id="' + s.id + '" title="حذف">🗑</button></div></td></tr>';
        }).join('') + '</tbody></table></div></div>';
    }
    $('#view').innerHTML = html;
  }
  VIEWS.staff = renderStaff;

  function openStaffEditor(id) {
    var s = id ? S.staff.filter(function (x) { return x.id === id; })[0] : null;
    var body = '<div class="form-grid">' +
      '<label class="fld full"><span>الاسم</span><input id="sf-name" value="' + esc(s ? s.name : '') + '" placeholder="أ.د / د. / م. اسم العضو"></label>' +
      '<label class="fld"><span>الدرجة العلمية</span><input id="sf-title" value="' + esc(s ? s.title : '') + '" placeholder="أستاذ / أستاذ مساعد / مدرس / معيد"></label>' +
      '<label class="fld"><span>الصفة</span><input id="sf-role" value="' + esc(s ? s.role : '') + '" placeholder="رئيس القسم / مقرر اللجنة العلمية"></label>' +
      '<label class="fld full"><span>الهاتف</span><input id="sf-phone" value="' + esc(s ? s.phone : '') + '"></label></div>';
    var foot = '<button class="btn btn-gold" id="sf-save">حفظ</button><button class="btn btn-ghost" id="sf-cancel">إلغاء</button>';
    openDrawer(s ? 'تعديل عضو' : 'عضو جديد', body, foot);
    $('#sf-cancel').addEventListener('click', closeDrawer);
    $('#sf-save').addEventListener('click', async function () {
      var payload = {
        name: $('#sf-name').value.trim(), title: $('#sf-title').value.trim(),
        role: $('#sf-role').value.trim(), phone: $('#sf-phone').value.trim()
      };
      if (!payload.name) { toast('اكتب اسم العضو', true); return; }
      var r = s ? await q('gc_staff').update(payload).eq('id', s.id) : await q('gc_staff').insert(payload);
      if (r.error) { toast('تعذّر الحفظ: ' + r.error.message, true); return; }
      await loadStaff(); closeDrawer(); toast('تم الحفظ'); renderStaff();
    });
  }

  async function deleteStaff(id) {
    var s = S.staff.filter(function (x) { return x.id === id; })[0];
    if (!s || !confirmBox('حذف «' + s.name + '» من قائمة الأعضاء؟')) return;
    var r = await q('gc_staff').delete().eq('id', id);
    if (r.error) { toast('تعذّر الحذف: ' + r.error.message, true); return; }
    await loadStaff(); toast('تم الحذف'); renderStaff();
  }

  /* ---------------- settings / account ---------------- */
  async function renderSettings() {
    var me = S.me || {};
    var isAdmin = me.role === 'admin';
    var st = S.settings;
    var html = '<div class="grid-2">' +
      '<div class="card"><div class="card-h"><h3>بيانات الحساب</h3></div>' +
        '<div class="form-grid">' +
          '<label class="fld"><span>الاسم المعروض</span><input id="me-name" value="' + esc(me.display_name || '') + '"></label>' +
          '<label class="fld"><span>اسم المستخدم</span><input value="' + esc(me.username || '') + '" disabled></label>' +
          '<label class="fld full"><span>البريد/المعرّف</span><input value="' + esc(S.email || '') + '" disabled></label>' +
        '</div>' +
        '<button class="btn btn-gold btn-sm" id="me-save" style="margin-top:12px">حفظ الاسم</button>' +
      '</div>' +
      '<div class="card"><div class="card-h"><h3>تغيير كلمة المرور</h3></div>' +
        '<div class="form-grid">' +
          '<label class="fld full"><span>كلمة المرور الجديدة</span><input id="pw-new" type="password" autocomplete="new-password"></label>' +
          '<label class="fld full"><span>تأكيد كلمة المرور</span><input id="pw-new2" type="password" autocomplete="new-password"></label>' +
        '</div>' +
        '<button class="btn btn-gold btn-sm" id="pw-save" style="margin-top:12px">تغيير كلمة المرور</button>' +
        '<p class="hint" style="font-size:12px;color:var(--muted);margin-top:10px">8 أحرف على الأقل.</p>' +
      '</div>' +
    '</div>';

    if (isAdmin) {
      html += '<div class="card" style="margin-top:18px"><div class="card-h"><h3>ترويسة المطبوعات</h3>' +
        '<span class="hint">تظهر أعلى كل كشف وخطة تُطبع من الموقع</span></div>' +
        '<div class="form-grid">' +
          '<label class="fld"><span>الجامعة</span><input id="set-univ" value="' + esc(st.university || '') + '"></label>' +
          '<label class="fld"><span>الكلية</span><input id="set-fac" value="' + esc(st.faculty || '') + '"></label>' +
          '<label class="fld full"><span>القسم</span><input id="set-dept" value="' + esc(st.department || '') + '"></label>' +
          '<label class="fld"><span>اسم رئيس القسم</span><input id="set-head" value="' + esc(st.head_name || '') + '" placeholder="أ.د/ ..."></label>' +
          '<label class="fld"><span>الصفة</span><input id="set-headtitle" value="' + esc(st.head_title || '') + '"></label>' +
          '<label class="fld"><span>وكيل الكلية لشئون التعليم والطلاب</span><input id="set-vice" value="' + esc(st.vice_dean || '') + '"></label>' +
          '<label class="fld"><span>عميد الكلية</span><input id="set-dean" value="' + esc(st.dean || '') + '"></label>' +
        '</div>' +
        '<button class="btn btn-gold btn-sm" id="set-save" style="margin-top:12px">حفظ الترويسة</button></div>';

      html += '<div class="card" style="margin-top:18px"><div class="card-h"><h3>حسابات الموقع</h3>' +
        '<span class="hint">لإضافة أعضاء المجلس بحساباتهم لاحقًا</span></div>' +
        '<div id="users-box"><p class="cell-sub">جارٍ التحميل…</p></div>' +
        '<div class="form-grid" style="margin-top:16px">' +
          '<label class="fld"><span>الاسم</span><input id="u-name" placeholder="د/ ..."></label>' +
          '<label class="fld"><span>اسم المستخدم</span><input id="u-user" placeholder="مثال: amany"></label>' +
          '<label class="fld"><span>البريد</span><input id="u-email" placeholder="name@council.local"></label>' +
          '<label class="fld"><span>كلمة المرور المؤقتة</span><input id="u-pass" placeholder="8 أحرف على الأقل"></label>' +
          '<label class="fld full"><span>الصلاحية</span><select id="u-role"><option value="member">عضو</option><option value="admin">مدير</option></select></label>' +
        '</div>' +
        '<button class="btn btn-gold btn-sm" id="u-add" style="margin-top:12px">إضافة حساب</button></div>';
    }
    $('#view').innerHTML = html;

    $('#me-save').addEventListener('click', async function () {
      var r = await q('gc_users').update({ display_name: $('#me-name').value.trim() }).eq('id', S.me.id);
      if (r.error) { toast('تعذّر الحفظ', true); return; }
      S.me.display_name = $('#me-name').value.trim();
      $('#who-name').textContent = S.me.display_name;
      toast('تم حفظ الاسم');
    });

    $('#pw-save').addEventListener('click', async function () {
      var a = $('#pw-new').value, b = $('#pw-new2').value;
      if (a.length < 8) { toast('كلمة المرور قصيرة (8 أحرف على الأقل)', true); return; }
      if (a !== b) { toast('كلمتا المرور غير متطابقتين', true); return; }
      var r = await sb.auth.updateUser({ password: a });
      if (r.error) { toast('تعذّر التغيير: ' + r.error.message, true); return; }
      $('#pw-new').value = ''; $('#pw-new2').value = '';
      toast('تم تغيير كلمة المرور');
    });

    if (isAdmin) {
      $('#set-save').addEventListener('click', async function () {
        var rows = [
          { key: 'university', value: $('#set-univ').value.trim() },
          { key: 'faculty', value: $('#set-fac').value.trim() },
          { key: 'department', value: $('#set-dept').value.trim() },
          { key: 'head_name', value: $('#set-head').value.trim() },
          { key: 'head_title', value: $('#set-headtitle').value.trim() },
          { key: 'vice_dean', value: $('#set-vice').value.trim() },
          { key: 'dean', value: $('#set-dean').value.trim() }
        ];
        var r = await q('gc_settings').upsert(rows);
        if (r.error) { toast('تعذّر الحفظ: ' + r.error.message, true); return; }
        await loadSettings(); applyBrand(); toast('تم حفظ الترويسة');
      });

      $('#u-add').addEventListener('click', async function () {
        var email = $('#u-email').value.trim(), user = $('#u-user').value.trim();
        var name = $('#u-name').value.trim(), pass = $('#u-pass').value;
        if (!email || !user || !pass) { toast('املأ البريد واسم المستخدم وكلمة المرور', true); return; }
        if (pass.length < 8) { toast('كلمة المرور قصيرة', true); return; }
        var r = await sb.rpc('gc_admin_create_user', {
          p_email: email, p_password: pass, p_username: user, p_name: name, p_role: $('#u-role').value
        });
        if (r.error) { toast('تعذّرت الإضافة: ' + r.error.message, true); return; }
        if (r.data && r.data.ok === false) { toast('تعذّرت الإضافة: ' + r.data.error, true); return; }
        toast('تم إنشاء الحساب');
        ['#u-name', '#u-user', '#u-email', '#u-pass'].forEach(function (s) { $(s).value = ''; });
        loadUsersBox();
      });

      loadUsersBox();
    }
  }
  VIEWS.settings = renderSettings;

  async function loadUsersBox() {
    var r = await q('gc_users').select('*').order('created_at');
    var box = $('#users-box');
    if (!box) return;
    if (r.error) { box.innerHTML = '<p class="cell-sub">تعذّر تحميل الحسابات.</p>'; return; }
    box.innerHTML = '<div class="tbl-wrap"><table class="tbl"><thead><tr><th>الاسم</th><th>اسم المستخدم</th><th>الصلاحية</th></tr></thead><tbody>' +
      (r.data || []).map(function (u) {
        return '<tr><td class="cell-main">' + esc(u.display_name || '—') + '</td><td class="mono">' + esc(u.username || '—') + '</td>' +
          '<td><span class="badge ' + (u.role === 'admin' ? 'b-practical' : 'b-soft') + '">' + (u.role === 'admin' ? 'مدير' : 'عضو') + '</span></td></tr>';
      }).join('') + '</tbody></table></div>';
  }

  /* ---------------- global actions ---------------- */
  document.addEventListener('click', function (e) {
    var t = e.target.closest('[data-act]');
    if (!t) return;
    var a = t.dataset.act, id = t.dataset.id;
    switch (a) {
      case 'exam-new': openExamEditor(null); break;
      case 'exam-open': go('exam', id); break;
      case 'exam-edit': openExamEditor(id); break;
      case 'exam-del': deleteExam(id); break;
      case 'exam-back': go('exams'); break;
      case 'exam-distribute': openDistribute(); break;
      case 'exam-add-committee': openCommitteeEditor(null); break;
      case 'exam-add': {
        var oc = S.courses.filter(function (x) { return x.id === t.dataset.oid; })[0];
        var tp = t.dataset.type;
        if (oc) {
          (async function () {
            var exId = await ensureExamFor(oc, tp);
            if (!exId) return;
            await renderExam(exId);
            openCommitteeEditor(null);
          })();
        }
        break;
      }
      case 'exam-print-all': printAllCommittees(); break;
      case 'exam-print-summary': printSummary(); break;
      case 'com-edit': openCommitteeEditor(id); break;
      case 'com-del': deleteCommittee(id); break;
      case 'com-print': printCommittee(id); break;
      case 'mem-add': openMemberPicker(id); break;
      case 'mem-del': removeMember(id); break;
      case 'stu-add': openStudentPicker(id); break;
      case 'cstu-del': removeCommitteeStudent(id); break;
      case 'st-add': openStudentAdd(); break;
      case 'st-edit': openStudentEdit(id); break;
      case 'st-del': deleteStudent(id); break;
      case 'st-csv': exportStudentsCSV(); break;
      case 'sf-new': openStaffEditor(null); break;
      case 'sf-edit': openStaffEditor(id); break;
      case 'sf-del': deleteStaff(id); break;
    }
  });

  async function removeMember(id) {
    if (!confirmBox('حذف هذا العضو من اللجنة؟')) return;
    var r = await q('gc_committee_members').delete().eq('id', id);
    if (r.error) { toast('تعذّر الحذف', true); return; }
    renderExam(X.exam.id);
  }
  async function removeCommitteeStudent(id) {
    var r = await q('gc_committee_students').delete().eq('id', id);
    if (r.error) { toast('تعذّر الحذف', true); return; }
    renderExam(X.exam.id);
  }

  /* ================================================================
     PART 5 — DOCX writer + official forms + minutes + members
     ================================================================ */
  var CRC_TABLE = (function () {
    var t = new Uint32Array(256);
    for (var n = 0; n < 256; n++) { var c = n; for (var k = 0; k < 8; k++) c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1); t[n] = c >>> 0; }
    return t;
  })();
  function crc32(buf) { var c = 0xFFFFFFFF; for (var i = 0; i < buf.length; i++) c = CRC_TABLE[(c ^ buf[i]) & 0xFF] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; }
  function enc(str) { return new TextEncoder().encode(str); }
  function zipStore(files) {
    var chunks = [], central = [], offset = 0;
    files.forEach(function (f) {
      var nameB = enc(f.name), data = f.data, crc = crc32(data), n = data.length;
      var lh = new Uint8Array(30 + nameB.length), dv = new DataView(lh.buffer);
      dv.setUint32(0, 0x04034b50, true); dv.setUint16(4, 20, true); dv.setUint16(6, 0x0800, true);
      dv.setUint32(14, crc, true); dv.setUint32(18, n, true); dv.setUint32(22, n, true);
      dv.setUint16(26, nameB.length, true);
      lh.set(nameB, 30);
      chunks.push(lh, data);
      var ch = new Uint8Array(46 + nameB.length), cv = new DataView(ch.buffer);
      cv.setUint32(0, 0x02014b50, true); cv.setUint16(4, 20, true); cv.setUint16(6, 20, true);
      cv.setUint16(8, 0x0800, true);
      cv.setUint32(16, crc, true); cv.setUint32(20, n, true); cv.setUint32(24, n, true);
      cv.setUint16(28, nameB.length, true); cv.setUint32(42, offset, true);
      ch.set(nameB, 46);
      central.push(ch);
      offset += lh.length + n;
    });
    var cdSize = central.reduce(function (a, c) { return a + c.length; }, 0);
    var eocd = new Uint8Array(22), ev = new DataView(eocd.buffer);
    ev.setUint32(0, 0x06054b50, true); ev.setUint16(8, files.length, true); ev.setUint16(10, files.length, true);
    ev.setUint32(12, cdSize, true); ev.setUint32(16, offset, true);
    return new Blob(chunks.concat(central, [eocd]), { type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' });
  }
  function xesc(t) { return String(t == null ? '' : t).replace(/[&<>]/g, function (c) { return ({ '&': '&amp;', '<': '&lt;', '>': '&gt;' })[c]; }); }
  function wRun(text, o) {
    o = o || {};
    var rpr = '<w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/><w:rtl/>' +
      (o.b ? '<w:b/><w:bCs/>' : '') + (o.u ? '<w:u w:val="single"/>' : '') +
      '<w:sz w:val="' + (o.sz || 24) + '"/><w:szCs w:val="' + (o.sz || 24) + '"/></w:rPr>';
    return String(text == null ? '' : text).split('\n').map(function (line, i) {
      return (i ? '<w:r><w:br/></w:r>' : '') + '<w:r>' + rpr + '<w:t xml:space="preserve">' + xesc(line) + '</w:t></w:r>';
    }).join('');
  }
  function wP(text, o) {
    o = o || {};
    var ppr = '<w:pPr><w:bidi/><w:jc w:val="' + (o.align || 'right') + '"/>' +
      (o.space ? '<w:spacing w:before="' + o.space + '" w:after="' + o.space + '"/>' : '<w:spacing w:before="40" w:after="40"/>') + '</w:pPr>';
    return '<w:p>' + ppr + (text === '' ? '' : wRun(text, o)) + '</w:p>';
  }
  function wCell(cell, w) {
    var c = (typeof cell === 'object' && cell !== null) ? cell : { t: cell };
    var tcpr = '<w:tcPr><w:tcW w:w="' + (w || 1200) + '" w:type="dxa"/>' +
      (c.span ? '<w:gridSpan w:val="' + c.span + '"/>' : '') + '<w:vAlign w:val="center"/></w:tcPr>';
    return '<w:tc>' + tcpr + wP(c.t == null ? '' : c.t, { b: c.b, sz: c.sz || 20, align: c.align || 'center' }) + '</w:tc>';
  }
  function wTable(rows, widths, opts) {
    opts = opts || {};
    var total = widths.reduce(function (a, b) { return a + b; }, 0);
    var grid = widths.map(function (w) { return '<w:gridCol w:w="' + w + '"/>'; }).join('');
    var borders = '<w:tblBorders><w:top w:val="single" w:sz="8" w:color="000000"/><w:left w:val="single" w:sz="8" w:color="000000"/>' +
      '<w:bottom w:val="single" w:sz="8" w:color="000000"/><w:right w:val="single" w:sz="8" w:color="000000"/>' +
      '<w:insideH w:val="single" w:sz="4" w:color="000000"/><w:insideV w:val="single" w:sz="4" w:color="000000"/></w:tblBorders>';
    var body = rows.map(function (r, ri) {
      var isHead = opts.headerRows && ri < opts.headerRows;
      var cells = r.map(function (c, ci) {
        var cell = (typeof c === 'object' && c !== null) ? c : { t: c };
        if (isHead && cell.b === undefined) cell.b = true;
        return wCell(cell, widths[ci] || 1200);
      }).join('');
      return '<w:tr>' + cells + '</w:tr>';
    }).join('');
    return '<w:tbl><w:tblPr><w:bidiVisual/><w:tblW w:w="' + total + '" w:type="dxa"/>' + borders +
      '<w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>' + grid + '</w:tblGrid>' + body + '</w:tbl>' + wP('');
  }
  function buildDocx(bodyXml, landscape) {
    var sect = landscape
      ? '<w:sectPr><w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/><w:pgMar w:top="850" w:right="850" w:bottom="850" w:left="850" w:header="400" w:footer="400" w:gutter="0"/><w:bidi/></w:sectPr>'
      : '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134" w:header="708" w:footer="708" w:gutter="0"/><w:bidi/></w:sectPr>';
    var doc = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>' + bodyXml + sect + '</w:body></w:document>';
    var styles = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:docDefaults><w:rPrDefault><w:rPr>' +
      '<w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/><w:sz w:val="24"/><w:szCs w:val="24"/><w:rtl/></w:rPr></w:rPrDefault>' +
      '<w:pPrDefault><w:pPr><w:bidi/><w:spacing w:after="60"/></w:pPr></w:pPrDefault></w:docDefaults>' +
      '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>';
    var ct = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
      '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>';
    var rels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>';
    var drels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>';
    return zipStore([
      { name: '[Content_Types].xml', data: enc(ct) },
      { name: '_rels/.rels', data: enc(rels) },
      { name: 'word/document.xml', data: enc(doc) },
      { name: 'word/styles.xml', data: enc(styles) },
      { name: 'word/_rels/document.xml.rels', data: enc(drels) }
    ]);
  }
  function buildPlanDocx() {
    var rows = planFiltered();
    if (!rows.length) return null;
    var ay = academicYear();
    var out = '';
    rows.forEach(function (c, idx) {
      if (idx) out += '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
      var termTxt = c.term ? ('الفصل الدراسي ' + c.term) : '';
      out += docHeaderXml('تشكيل الخطة الدراسية مقرر ' + (c.name || '') + (c.level ? ' — ' + c.level : '') + ' — ' + termTxt + ' ' + ay);
      var th = String(c.theory_teacher || '').split(/[،,؛;]/).map(function (x) { return x.trim(); }).filter(Boolean);
      var pr = String(c.practical_teacher || '').split(/[،,؛;]/).map(function (x) { return x.trim(); }).filter(Boolean);
      var n = Math.max(1, th.length, pr.length);
      var body = [];
      for (var i = 0; i < n; i++) {
        body.push([
          { t: i === 0 ? (c.level || '') : '', b: i === 0 },
          { t: i === 0 ? (c.professor || '') : '' },
          { t: th[i] || '' },
          { t: pr[i] || '' },
          { t: i === 0 ? num(c.hours_theory) : '' },
          { t: i === 0 ? num(c.hours_practical) : '' }
        ]);
      }
      var head = [{ t: 'المستوى', b: true }, { t: 'أستاذ المادة', b: true }, { t: 'القائم بالتدريس — نظري', b: true },
        { t: 'القائم بالتدريس — عملي', b: true }, { t: 'ساعات نظري', b: true }, { t: 'ساعات عملي', b: true }];
      out += wTable([head].concat(body), [1100, 1700, 2100, 2100, 1000, 1000], { headerRows: 1 });
      out += signBlockXml(false);
    });
    return buildDocx(out, false);
  }

  function saveDocx(name, blob) {
    var a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = name;
    document.body.appendChild(a); a.click();
    setTimeout(function () { URL.revokeObjectURL(a.href); a.remove(); }, 2000);
  }

  function docHeaderXml(subtitle) {
    var s = S.settings;
    var row = '<w:tbl><w:tblPr><w:tblW w:w="10000" w:type="dxa"/><w:tblBorders><w:top w:val="none" w:sz="0"/><w:left w:val="none" w:sz="0"/><w:bottom w:val="single" w:sz="12" w:color="0A4A3B"/><w:right w:val="none" w:sz="0"/><w:insideH w:val="none" w:sz="0"/><w:insideV w:val="none" w:sz="0"/></w:tblBorders></w:tblPr>' +
      '<w:tblGrid><w:gridCol w:w="3333"/><w:gridCol w:w="3333"/><w:gridCol w:w="3334"/></w:tblGrid><w:tr>' +
      wCell({ t: s.university || 'جامعة طنطا', b: true, sz: 22 }, 3333) +
      wCell({ t: s.faculty || 'كلية علوم الرياضة', b: true, sz: 22 }, 3333) +
      wCell({ t: 'قسم: ' + String(s.department || '').replace(/^قسم\s*/, ''), b: true, sz: 20 }, 3334) +
      '</w:tr></w:tbl>';
    return row + wP(subtitle || '', { align: 'center', b: true, sz: 24, space: 120 });
  }
  function signBlockXml(extra) {
    var s = S.settings;
    var head = '<w:tbl><w:tblPr><w:tblW w:w="10000" w:type="dxa"/><w:tblBorders><w:top w:val="none" w:sz="0"/><w:left w:val="none" w:sz="0"/><w:bottom w:val="none" w:sz="0"/><w:right w:val="none" w:sz="0"/><w:insideH w:val="none" w:sz="0"/><w:insideV w:val="none" w:sz="0"/></w:tblBorders></w:tblPr>' +
      '<w:tblGrid><w:gridCol w:w="3333"/><w:gridCol w:w="3333"/><w:gridCol w:w="3334"/></w:tblGrid>';
    var rows = '<w:tr>' +
      wCell({ t: 'رئيس القسم', b: true, sz: 18 }, 3333) +
      wCell({ t: 'وكيل الكلية لشئون التعليم والطلاب', b: true, sz: 18 }, 3333) +
      wCell({ t: 'يعتمد،، عميد الكلية', b: true, sz: 18 }, 3334) + '</w:tr><w:tr>' +
      wCell({ t: 'أ.د/ ' + (s.head_name || ''), sz: 20 }, 3333) +
      wCell({ t: (s.vice_dean || ''), sz: 20 }, 3333) +
      wCell({ t: (s.dean || ''), sz: 20 }, 3334) + '</w:tr>';
    if (extra) {
      rows += '<w:tr>' + wCell({ t: '', sz: 18 }, 3333) +
        wCell({ t: 'نائب رئيس الجامعة لشئون التعليم والطلاب', b: true, sz: 18 }, 3333) +
        wCell({ t: 'رئيس الجامعة', b: true, sz: 18 }, 3334) + '</w:tr><w:tr>' +
        wCell({ t: '', sz: 18 }, 3333) + wCell({ t: 'أ.د/', sz: 20 }, 3333) + wCell({ t: 'أ.د/', sz: 20 }, 3334) + '</w:tr>';
    }
    return wP('', {}) + head + rows + '</w:tbl>';
  }

  /* ---------------- official forms ---------------- */
  var FORM_TYPES = {
    plan: 'الخطة الدراسية للفصل الدراسي',
    oral: 'بيان بتشكيل لجان الممتحنين — الشفوي',
    practical: 'بيان بتشكيل لجان الممتحنين — العملي',
    correctors: 'بيان بتشكيل لجان المصححين وواضعي الأسئلة',
    subject: 'بيان بتشكيل لجنة المادة / الأسئلة'
  };
  var F = { type: 'plan', term: 'الأول' };

  function examMembers() {
    return S.members.filter(function (m) { return m.can_exams !== false && m.active !== false; });
  }
  function memberLabel(m) { return (m.title ? m.title + '/ ' : '') + m.name; }

  function unitMembers(kind) {
    var ids = S.memberships.filter(function (x) { return x.unit_id === S.unit; }).map(function (x) { return x.member_id; });
    var pool = S.members.filter(function (m) {
      return m.active !== false && ids.indexOf(m.id) > -1;
    });
    if (kind === 'exams') pool = pool.filter(function (m) { return m.can_exams !== false; });
    if (kind === 'plan') pool = pool.filter(function (m) { return m.can_plan !== false; });
    return pool;
  }
  function membersNotice(kind) {
    if (unitMembers(kind).length) return '';
    return '<div class="card" style="border-color:rgba(168,65,47,.35);background:rgba(168,65,47,.05);margin-bottom:14px">' +
      '<p style="margin:0;font-size:13.5px;color:#8a3a2c"><b>مفيش أعضاء مسجّلين في الوحدة دي.</b> ' +
      'روح لـ«أعضاء القسم» وحدّد عضوية كل عضو في الوحدة (ومنها صلاحيته)، وبعدها هتظهر أسماؤهم هنا للاختيار.</p></div>';
  }

  function refreshMembersDl(kind) {
    var dl = document.getElementById('members-dl');
    if (!dl) return;
    dl.innerHTML = unitMembers(kind).map(function (m) {
      return '<option value="' + esc(memberLabel(m)) + '">';
    }).join('');
  }

  function currentForm() {
    return S.forms.find(function (f) { return f.unit_id === S.unit && f.form_type === F.type && f.term === F.term; });
  }
  function formRows() {
    var f = currentForm();
    var courses = S.courses.filter(function (c) { return c.unit_id === S.unit && c.term === F.term; });
    if (f && f.gc_form_rows && f.gc_form_rows.length) {
      return f.gc_form_rows.slice().sort(function (a, b) { return a.sort - b.sort; });
    }
    return courses.map(function (c, i) {
      return { id: 'new-' + i, level: c.level, course_name: c.name, names: [], extra: { teacher: c.professor || '' }, sort: i };
    });
  }

  function renderForms() {
    var courses = S.courses.filter(function (c) { return c.unit_id === S.unit && c.term === F.term; });
    var rows = formRows();
    var maxNames = F.type === 'practical' ? 5 : 6;
    var html = membersNotice('exams') + '<div class="toolbar">' +
      '<select class="mini" id="f-type">' + Object.keys(FORM_TYPES).map(function (k) {
        return '<option value="' + k + '"' + (F.type === k ? ' selected' : '') + '>' + esc(FORM_TYPES[k]) + '</option>';
      }).join('') + '</select>' +
      '<select class="mini" id="f-term">' + TERMS.map(function (t) {
        return '<option value="' + t + '"' + (F.term === t ? ' selected' : '') + '>الترم ' + esc(t) + '</option>';
      }).join('') + '</select>' +
      '<span class="grow"></span>' +
      '<button class="btn btn-ghost btn-sm" data-act="form-print">طباعة</button>' +
      '<button class="btn btn-ghost btn-sm" data-act="form-save">حفظ</button>' +
      '<button class="btn btn-gold btn-sm" data-act="form-word">تصدير Word</button>' +
      '</div>';

    html += '<div class="card"><div class="card-h"><h3>' + esc(FORM_TYPES[F.type]) + '</h3>' +
      '<span class="hint">' + esc(unitName(S.unit)) + ' — الترم ' + esc(F.term) + ' — ' + academicYear() + '</span></div>';

    if (!rows.length) {
      html += '<div class="empty"><div class="big">▤</div><h4>لا توجد مواد في هذا الترم</h4>' +
        '<p>أضف مواد الخطة الدراسية أولًا، وستظهر تلقائيًا في النموذج.</p>' +
        '<button class="btn btn-gold btn-sm" data-act="plan-new">إضافة مقرر</button></div></div>';
      $('#view').innerHTML = html;
      wireForms(); return;
    }

    var mergeN = (F.type === 'practical') ? 5 : 6;
    if (F.type === 'oral' || F.type === 'practical' || F.type === 'correctors') {
      html += '<div class="tbl-wrap"><table class="tbl"><thead><tr>' +
        '<th rowspan="2" style="width:40px">م</th><th rowspan="2">المستوى / الفرقة</th><th rowspan="2">المادة</th>' +
        (F.type === 'correctors' ? '<th rowspan="2">واضعي الأسئلة</th>' : '') +
        '<th colspan="' + mergeN + '">' + (F.type === 'correctors' ? 'أسماء السادة المصححين' : 'أسماء السادة الممتحنين') + '</th></tr><tr>' +
        Array.from({ length: mergeN }, function (_, i) { return '<th>' + (i + 1) + '</th>'; }).join('') + '</tr></thead><tbody>';
    } else {
    html += '<div class="tbl-wrap"><table class="tbl"><thead><tr>' +
      '<th style="width:40px">م</th><th>المستوى / الفرقة</th><th>المادة</th>';
    if (F.type === 'plan') {
      html += '<th>أستاذ المقرر</th><th>القائم بالنظري</th><th>القائم بالتطبيقي</th><th>عدد الشعب</th>';
    } else if (F.type === 'subject') {
      html += '<th>أستاذ المادة</th><th>وكيل الكلية</th><th>رئيس الكنترول</th>';
    }
    html += '</tr></thead><tbody>';
    }

    rows.forEach(function (r, idx) {
      html += '<tr data-row="' + idx + '"><td class="mono">' + (idx + 1) + '</td>' +
        '<td>' + esc(r.level || '') + '</td><td class="cell-main">' + esc(r.course_name || '') + '</td>';
      var nm = r.names || [];
      if (F.type === 'plan') {
        var ex = r.extra || {};
        html += '<td><input class="mini f-in" data-k="professor" value="' + esc(ex.professor || '') + '" list="members-dl" style="width:100%"></td>' +
          '<td><input class="mini f-in" data-k="theory" value="' + esc(ex.theory || '') + '" list="members-dl" style="width:100%"></td>' +
          '<td><input class="mini f-in" data-k="practical" value="' + esc(ex.practical || '') + '" list="members-dl" style="width:100%"></td>' +
          '<td><input class="mini f-in mono" data-k="sections" type="number" min="1" value="' + num(ex.sections || 1) + '" style="width:64px"></td>';
      } else if (F.type === 'correctors') {
        html += '<td><input class="mini f-in" data-k="planner" value="' + esc((r.extra || {}).planner || '') + '" list="members-dl" style="width:100%"></td>';
        for (var c = 0; c < 6; c++) html += '<td><input class="mini f-name" data-n="' + c + '" value="' + esc(nm[c] || '') + '" list="members-dl" style="width:100%"></td>';
      } else if (F.type === 'subject') {
        var sx = r.extra || {};
        html += '<td><input class="mini f-in" data-k="teacher" value="' + esc(sx.teacher || '') + '" list="members-dl" style="width:100%"></td>' +
          '<td><input class="mini f-in" data-k="vice" value="' + esc(sx.vice || S.settings.vice_dean || '') + '" style="width:100%"></td>' +
          '<td><input class="mini f-in" data-k="control" value="' + esc(sx.control || '') + '" list="members-dl" style="width:100%"></td>';
      } else {
        for (var k = 0; k < maxNames; k++) html += '<td><input class="mini f-name" data-n="' + k + '" value="' + esc(nm[k] || '') + '" list="members-dl" style="width:100%"></td>';
      }
      html += '</tr>';
    });
    html += '</tbody></table></div>' +
      '<p class="hint" style="margin-top:10px;font-size:12.5px;color:var(--muted)">' +
      'قوائم الأسماء مقتصرة على الأعضاء المسموح لهم بالظهور في تشكيلات الامتحانات. عدد المواد: ' + rows.length + '</p></div>';
    $('#view').innerHTML = html;
    refreshMembersDl('exams');
    wireForms();
  }
  VIEWS.forms = renderForms;

  function wireForms() {
    var t = $('#f-type'), tm = $('#f-term');
    if (t) t.addEventListener('change', function () { F.type = this.value; renderForms(); });
    if (tm) tm.addEventListener('change', function () { F.term = this.value; renderForms(); });
  }

  function collectFormRows() {
    var out = [];
    $$('#view tr[data-row]').forEach(function (tr, idx) {
      var cells = $$('.f-in', tr);
      var extra = {}, names = [];
      cells.forEach(function (inp) { extra[inp.dataset.k] = inp.value.trim(); });
      $$('.f-name', tr).forEach(function (inp) { names.push(inp.value.trim()); });
      out.push({
        level: tr.children[1].textContent.trim(),
        course_name: tr.children[2].textContent.trim(),
        names: names.filter(Boolean),
        extra: extra,
        sort: idx
      });
    });
    return out;
  }

  async function saveForm() {
    var rows = collectFormRows();
    var f = currentForm();
    var payload = { unit_id: S.unit, form_type: F.type, term: F.term, academic_year: academicYear() };
    var res;
    if (f) res = await q('gc_forms').update(payload).eq('id', f.id).select().single();
    else res = await q('gc_forms').insert(payload).select().single();
    if (res.error) { toast('تعذّر الحفظ: ' + res.error.message, true); return; }
    var fid = res.data.id;
    await q('gc_form_rows').delete().eq('form_id', fid);
    if (rows.length) {
      var ins = await q('gc_form_rows').insert(rows.map(function (r) {
        return { form_id: fid, level: r.level, course_name: r.course_name, names: r.names, extra: r.extra, sort: r.sort };
      }));
      if (ins.error) { toast('تعذّر حفظ الصفوف: ' + ins.error.message, true); return; }
    }
    await loadForms();
    toast('تم حفظ النموذج');
  }

  function formTitleXml() {
    var t = FORM_TYPES[F.type];
    if (F.type === 'plan') {
      return 'الخطة الدراسية للفصل الدراسي ' + F.term + ' للعام الجامعي ' + academicYear() + ' — وحدة (' + unitName(S.unit) + ')';
    }
    var tail = F.type === 'subject' ? '' : ' للفصل الدراسي ' + F.term + ' (' + academicYear() + ')';
    return t.replace('—', '') + ' لمواد القسم' + tail;
  }

  function usedNameCols(rows, maxN) {
    var m = 0;
    rows.forEach(function (r) {
      var n = (r.names || []).filter(function (x) { return x && String(x).trim(); }).length;
      if (n > m) m = n;
    });
    return Math.max(3, Math.min(maxN, m || 3));
  }

  function buildFormDocx() {
    var rows = collectFormRows();
    var body = docHeaderXml(formTitleXml());
    if (F.type === 'plan') {
      var head = [{ t: 'م' }, { t: 'المستوى / الفرقة' }, { t: 'المادة' }, { t: 'أستاذ المقرر' }, { t: 'القائم بتدريس النظري' }, { t: 'القائم بتدريس التطبيقي' }, { t: 'عدد الشعب' }];
      var data = rows.map(function (r, i) {
        var e = r.extra || {};
        return [String(i + 1), r.level, r.course_name, e.professor || '', e.theory || '', e.practical || '', String(e.sections || 1)];
      });
      body += wTable([head].concat(data), [600, 2200, 2600, 2200, 2200, 2200, 1000], { headerRows: 1 });
      body += signBlockXml(true);
      return buildDocx(body, true);
    }
    if (F.type === 'correctors') {
      var cn = usedNameCols(rows, 6);
      var h2 = [{ t: 'م' }, { t: 'الفرقة / المستوى' }, { t: 'المادة' }, { t: 'واضعي الأسئلة' }, { t: 'أسماء السادة المصححين', span: cn }];
      var h2b = [{ t: '' }, { t: '' }, { t: '' }, { t: '' }];
      for (var i = 1; i <= cn; i++) h2b.push({ t: String(i) });
      var d2 = rows.map(function (r, i) {
        var e = r.extra || {};
        var arr = [String(i + 1), r.level, r.course_name, e.planner || ''];
        for (var c = 0; c < cn; c++) arr.push((r.names || [])[c] || '');
        return arr;
      });
      var w2 = [500, 1700, 2200, 2000];
      for (var wi = 0; wi < cn; wi++) w2.push(Math.floor(3600 / cn));
      body += wTable([h2, h2b].concat(d2), w2, { headerRows: 2 });
      body += signBlockXml(false);
      return buildDocx(body, true);
    }
    if (F.type === 'subject') {
      var h3 = [{ t: 'م' }, { t: 'الفرقة / المستوى' }, { t: 'المادة' }, { t: 'أستاذ المادة' }, { t: 'وكيل الكلية' }, { t: 'رئيس الكنترول' }];
      var d3 = rows.map(function (r, i) {
        var e = r.extra || {};
        return [String(i + 1), r.level, r.course_name, e.teacher || '', e.vice || S.settings.vice_dean || '', e.control || ''];
      });
      body += wTable([h3].concat(d3), [600, 2200, 2800, 2400, 2400, 2200], { headerRows: 1 });
      body += signBlockXml(false);
      return buildDocx(body, true);
    }
    var maxN = usedNameCols(rows, F.type === 'practical' ? 5 : 6);
    var h4 = [{ t: 'م' }, { t: 'الفرقة / المستوى' }, { t: 'المادة' }, { t: 'أسماء السادة الممتحنين', span: maxN }];
    var h4b = [{ t: '' }, { t: '' }, { t: '' }];
    for (var nn = 1; nn <= maxN; nn++) h4b.push({ t: String(nn) });
    var d4 = rows.map(function (r, i) {
      var arr = [String(i + 1), r.level, r.course_name];
      for (var c = 0; c < maxN; c++) arr.push((r.names || [])[c] || '');
      return arr;
    });
    var widths = [500, 1800, 2300];
    for (var w = 0; w < maxN; w++) widths.push(Math.floor(5400 / maxN));
    body += wTable([h4, h4b].concat(d4), widths, { headerRows: 2 });
    body += signBlockXml(false);
    return buildDocx(body, true);
  }

  function exportFormWord() {
    saveDocx('نموذج-' + F.type + '-' + F.term + '.docx', buildFormDocx());
    toast('تم تصدير ملف Word');
  }

  /* ---------------- minutes ---------------- */
  var M = { editing: null };
  function renderMinutes() {
    var list = (S.minutes || []).filter(function (m) { return !m.unit_id || m.unit_id === S.unit; })
      .sort(function (a, b) { return String(b.session_date).localeCompare(String(a.session_date)); });
    var html = '<div class="toolbar"><span class="hint" style="color:var(--muted);font-size:13px">' + list.length + ' محضر</span>' +
      '<span class="grow"></span><button class="btn btn-gold btn-sm" data-act="min-new">+ محضر جديد</button></div>';
    if (!list.length) {
      html += '<div class="empty"><div class="big">✒</div><h4>لا توجد محاضر بعد</h4>' +
        '<p>أنشئ محضر جلسة: التاريخ والحضور والموضوعات والقرارات، ويُطبع أو يُصدَّر Word بشكل رسمي.</p>' +
        '<button class="btn btn-gold btn-sm" data-act="min-new">إنشاء محضر</button></div>';
    } else {
      html += '<div class="card" style="padding:0;overflow:hidden"><div class="tbl-wrap"><table class="tbl"><thead><tr>' +
        '<th>الجلسة</th><th>التاريخ</th><th>المكان</th><th>الموضوعات</th><th>الحضور</th><th></th></tr></thead><tbody>' +
        list.map(function (m) {
          return '<tr><td class="cell-main">' + esc(m.session_no || 'جلسة') + '</td>' +
            '<td>' + esc(arShort(m.session_date)) + '</td><td>' + esc(m.place || '—') + '</td>' +
            '<td class="mono">' + (m.topics || []).length + '</td><td class="mono">' + (m.attendees || []).length + '</td>' +
            '<td><div class="row-actions">' +
            '<button class="icon-btn" data-act="min-edit" data-id="' + m.id + '" title="تعديل">✎</button>' +
            '<button class="icon-btn" data-act="min-word" data-id="' + m.id + '" title="تصدير Word">⤓</button>' +
            '<button class="icon-btn" data-act="min-print" data-id="' + m.id + '" title="طباعة">🖨</button>' +
            '<button class="icon-btn danger" data-act="min-del" data-id="' + m.id + '" title="حذف">🗑</button>' +
            '</div></td></tr>';
        }).join('') + '</tbody></table></div></div>';
    }
    $('#view').innerHTML = html;
  }
  VIEWS.minutes = renderMinutes;

  function openMinuteEditor(id) {
    var m = id ? (S.minutes || []).find(function (x) { return x.id === id; }) : null;
    var att = m ? (m.attendees || []) : [];
    var topics = m ? (m.topics || []) : [{ title: '', body: '', decision: '' }];
    var body = '<div class="form-grid">' +
      '<label class="fld"><span>رقم الجلسة</span><input id="mn-no" value="' + esc(m ? m.session_no : '') + '" placeholder="مثال: الجلسة رقم (٣)"></label>' +
      '<label class="fld"><span>التاريخ</span><input id="mn-date" type="date" value="' + esc(m && m.session_date ? m.session_date : isoDate()) + '"></label>' +
      '<label class="fld"><span>الوقت</span><input id="mn-time" value="' + esc(m ? m.session_time : '') + '" placeholder="11:00 ص"></label>' +
      '<label class="fld"><span>المكان</span><input id="mn-place" value="' + esc(m ? m.place : '') + '" placeholder="قاعة مجلس القسم"></label>' +
      '</div>' +
      '<div class="fld"><span>الحضور (من قائمة الأعضاء)</span><div style="max-height:190px;overflow:auto;border:1px solid var(--line-soft);border-radius:10px;padding:8px">' +
      S.members.map(function (mb) {
        var on = att.indexOf(mb.id) > -1;
        return '<label style="display:flex;gap:8px;align-items:center;padding:4px 2px"><input type="checkbox" class="mn-att" value="' + mb.id + '"' + (on ? ' checked' : '') + ' style="width:auto">' +
          '<span>' + esc(memberLabel(mb)) + '</span></label>';
      }).join('') + '</div></div>' +
      '<div class="fld"><span>الموضوعات</span><div id="mn-topics">' +
      topics.map(function (t) {
        return '<div class="topic-row" style="border:1px solid var(--line-soft);border-radius:10px;padding:8px;margin-bottom:8px">' +
          '<input class="mini t-title" placeholder="عنوان الموضوع" value="' + esc(t.title || '') + '" style="width:100%;margin-bottom:6px">' +
          '<textarea class="t-body" placeholder="المناقشة" style="width:100%;min-height:56px;margin-bottom:6px">' + esc(t.body || '') + '</textarea>' +
          '<input class="mini t-dec" placeholder="القرار / التوصية" value="' + esc(t.decision || '') + '" style="width:100%">' +
          '<button type="button" class="btn btn-ghost btn-sm t-rm" style="margin-top:6px">حذف الموضوع</button></div>';
      }).join('') + '</div>' +
      '<button type="button" class="btn btn-ghost btn-sm" id="mn-add-topic">+ موضوع</button></div>' +
      '<label class="fld"><span>ملاحظات</span><textarea id="mn-notes" style="min-height:60px">' + esc(m ? m.notes : '') + '</textarea></label>';
    var foot = '<button class="btn btn-gold" id="mn-save">حفظ</button><button class="btn btn-ghost" id="mn-cancel">إلغاء</button>';
    openDrawer(m ? 'تعديل المحضر' : 'محضر جديد', body, foot);
    $('#mn-cancel').addEventListener('click', closeDrawer);
    $('#mn-add-topic').addEventListener('click', function () {
      $('#mn-topics').insertAdjacentHTML('beforeend',
        '<div class="topic-row" style="border:1px solid var(--line-soft);border-radius:10px;padding:8px;margin-bottom:8px">' +
        '<input class="mini t-title" placeholder="عنوان الموضوع" style="width:100%;margin-bottom:6px">' +
        '<textarea class="t-body" placeholder="المناقشة" style="width:100%;min-height:56px;margin-bottom:6px"></textarea>' +
        '<input class="mini t-dec" placeholder="القرار / التوصية" style="width:100%">' +
        '<button type="button" class="btn btn-ghost btn-sm t-rm" style="margin-top:6px">حذف الموضوع</button></div>');
      bindTopicRemove();
    });
    bindTopicRemove();
    function bindTopicRemove() {
      $$('.t-rm').forEach(function (b) { b.onclick = function () { b.closest('.topic-row').remove(); }; });
    }
    $('#mn-save').addEventListener('click', async function () {
      var payload = {
        unit_id: S.unit, session_no: $('#mn-no').value.trim(), session_date: $('#mn-date').value || null,
        session_time: $('#mn-time').value.trim(), place: $('#mn-place').value.trim(),
        attendees: $$('.mn-att:checked').map(function (c) { return c.value; }),
        topics: $$('.topic-row').map(function (r) {
          return { title: $('.t-title', r).value.trim(), body: $('.t-body', r).value.trim(), decision: $('.t-dec', r).value.trim() };
        }).filter(function (t) { return t.title || t.body; }),
        notes: $('#mn-notes').value.trim()
      };
      var r = m ? await q('gc_minutes').update(payload).eq('id', m.id) : await q('gc_minutes').insert(payload);
      if (r.error) { toast('تعذّر الحفظ: ' + r.error.message, true); return; }
      await loadMinutes();
      closeDrawer(); toast('تم حفظ المحضر'); renderMinutes();
    });
  }

  async function loadMinutes() {
    var r = await q('gc_minutes').select('*').order('session_date', { ascending: false });
    if (r.error) { S.minutes = []; return; }
    S.minutes = r.data || [];
  }

  function buildMinuteDocx(m) {
    var s = S.settings;
    var att = (m.attendees || []).map(function (id) {
      var mb = S.members.find(function (x) { return x.id === id; });
      return mb ? memberLabel(mb) : '';
    }).filter(Boolean);
    var body = docHeaderXml('محضر ' + (m.session_no || 'جلسة') + ' لمجلس قسم ' + (s.department || ''));
    body += wP('بتاريخ ' + arShort(m.session_date) + (m.session_time ? ' — الساعة ' + m.session_time : '') + (m.place ? ' — ' + m.place : ''), { align: 'center', sz: 22 });
    body += wP('الحضور:', { b: true, sz: 22, space: 80 });
    body += wP(att.length ? att.map(function (a, i) { return (i + 1) + '. ' + a; }).join('\n') : '—', { sz: 20 });
    body += wP('', {});
    (m.topics || []).forEach(function (t, i) {
      body += wP('الموضوع ' + (i + 1) + ': ' + (t.title || ''), { b: true, sz: 22, space: 60 });
      if (t.body) body += wP(t.body, { sz: 20 });
      if (t.decision) body += wP('القرار: ' + t.decision, { sz: 20, b: false });
    });
    if (m.notes) body += wP('ملاحظات: ' + m.notes, { sz: 20 });
    body += signBlockXml(false);
    return buildDocx(body, false);
  }

  /* ---------------- members ---------------- */
  function renderMembers() {
    var html = '<div class="toolbar"><span class="hint" style="color:var(--muted);font-size:13px">' + S.members.length + ' عضو</span>' +
      '<span class="grow"></span><button class="btn btn-gold btn-sm" data-act="mb-new">+ عضو</button></div>' +
      '<div class="card" style="padding:0;overflow:hidden"><div class="tbl-wrap"><table class="tbl"><thead><tr>' +
      '<th style="width:44px">م</th><th>الاسم</th><th>اللقب</th><th>الوحدات والصلاحية</th><th>الخطة</th><th>التشكيلات</th><th></th></tr></thead><tbody>' +
      S.members.map(function (m, i) {
        var ms = S.memberships.filter(function (x) { return x.member_id === m.id; });
        return '<tr><td class="mono">' + (i + 1) + '</td><td class="cell-main">' + esc(m.name) + '</td><td>' + esc(m.title || '') + '</td>' +
          '<td>' + (ms.length ? ms.map(function (x) {
            var role = { admin: 'أدمن وحدة', editor: 'يعدّل', viewer: 'يشوف' }[x.role] || x.role;
            return '<span class="badge b-soft" style="margin-inline-end:4px">' + esc(unitName(x.unit_id)) + ' — ' + role + '</span>';
          }).join('') : '<span class="cell-sub">غير معيَّن</span>') + '</td>' +
          '<td>' + (m.can_plan === false ? '✕' : '✓') + '</td><td>' + (m.can_exams === false ? '✕' : '✓') + '</td>' +
          '<td><div class="row-actions"><button class="icon-btn" data-act="mb-edit" data-id="' + m.id + '" title="تعديل">✎</button></div></td></tr>';
      }).join('') + '</tbody></table></div></div>';
    $('#view').innerHTML = html;
  }
  VIEWS.members = renderMembers;

  function openMemberEditor(id) {
    var m = id ? S.members.find(function (x) { return x.id === id; }) : null;
    var ms = m ? S.memberships.filter(function (x) { return x.member_id === m.id; }) : [];
    var body = '<div class="form-grid">' +
      '<label class="fld"><span>الاسم</span><input id="mb-name" value="' + esc(m ? m.name : '') + '"></label>' +
      '<label class="fld"><span>اللقب</span><input id="mb-title" value="' + esc(m ? m.title : '') + '" placeholder="أ.د / أ.م.د / د / كابتن"></label>' +
      '</div>' +
      '<div class="fld"><span>يظهر في</span>' +
      '<label style="display:flex;gap:8px;align-items:center"><input type="checkbox" id="mb-plan"' + (!m || m.can_plan !== false ? ' checked' : '') + ' style="width:auto"> الخطة الدراسية</label>' +
      '<label style="display:flex;gap:8px;align-items:center"><input type="checkbox" id="mb-exams"' + (!m || m.can_exams !== false ? ' checked' : '') + ' style="width:auto"> تشكيلات الامتحانات</label></div>' +
      '<div class="fld"><span>العضوية في الوحدات</span><div id="mb-units">' +
      S.units.map(function (u) {
        var cur = ms.find(function (x) { return x.unit_id === u.id; });
        return '<div style="display:flex;gap:8px;align-items:center;padding:4px 0">' +
          '<label style="display:flex;gap:8px;align-items:center;flex:1"><input type="checkbox" class="mb-ck" value="' + u.id + '"' + (cur ? ' checked' : '') + ' style="width:auto"> ' + esc(u.name) + '</label>' +
          '<select class="mini mb-role" data-unit="' + u.id + '">' +
          ['viewer', 'editor', 'admin'].map(function (r) {
            var lbl = { viewer: 'يشوف', editor: 'يعدّل', admin: 'أدمن وحدة' }[r];
            return '<option value="' + r + '"' + (cur && cur.role === r ? ' selected' : '') + '>' + lbl + '</option>';
          }).join('') + '</select></div>';
      }).join('') + '</div></div>';
    var foot = '<button class="btn btn-gold" id="mb-save">حفظ</button><button class="btn btn-ghost" id="mb-cancel">إلغاء</button>' +
      (m ? '<button class="btn btn-danger" id="mb-del" style="margin-inline-start:auto">حذف</button>' : '');
    openDrawer(m ? 'تعديل عضو' : 'عضو جديد', body, foot);
    $('#mb-cancel').addEventListener('click', closeDrawer);
    if (m) $('#mb-del').addEventListener('click', async function () {
      if (!confirmBox('حذف «' + m.name + '»؟')) return;
      var r = await q('gc_members').delete().eq('id', m.id);
      if (r.error) { toast('تعذّر الحذف', true); return; }
      await loadMembers(); closeDrawer(); renderMembers(); toast('تم الحذف');
    });
    $('#mb-save').addEventListener('click', async function () {
      var payload = {
        name: $('#mb-name').value.trim(), title: $('#mb-title').value.trim(),
        can_plan: $('#mb-plan').checked, can_exams: $('#mb-exams').checked
      };
      if (!payload.name) { toast('اكتب الاسم', true); return; }
      var r = m ? await q('gc_members').update(payload).eq('id', m.id).select().single()
                : await q('gc_members').insert(payload).select().single();
      if (r.error) { toast('تعذّر الحفظ: ' + r.error.message, true); return; }
      var mid = r.data.id;
      await q('gc_memberships').delete().eq('member_id', mid);
      var rows = [];
      $$('.mb-ck:checked').forEach(function (c) {
        var role = $('.mb-role[data-unit="' + c.value + '"]').value;
        rows.push({ member_id: mid, unit_id: c.value, role: role });
      });
      if (rows.length) await q('gc_memberships').insert(rows);
      await loadMembers();
      closeDrawer(); renderMembers(); toast('تم الحفظ');
    });
  }

  /* ---------------- action wiring (v2) ---------------- */
  document.addEventListener('click', function (e) {
    var t = e.target.closest('[data-act]');
    if (!t) return;
    var a = t.dataset.act, id = t.dataset.id;
    switch (a) {
      case 'form-save': saveForm(); break;
      case 'form-word': exportFormWord(); break;
      case 'form-print': printForm(); break;
      case 'min-new': openMinuteEditor(null); break;
      case 'min-edit': openMinuteEditor(id); break;
      case 'min-del': deleteMinute(id); break;
      case 'min-word': {
        var mm = (S.minutes || []).find(function (x) { return x.id === id; });
        if (mm) saveDocx('محضر-' + (mm.session_date || '') + '.docx', buildMinuteDocx(mm));
        break;
      }
      case 'min-print': {
        var mp = (S.minutes || []).find(function (x) { return x.id === id; });
        if (mp) printMinute(mp);
        break;
      }
      case 'mb-new': openMemberEditor(null); break;
      case 'mb-edit': openMemberEditor(id); break;
    }
  });

  async function deleteMinute(id) {
    if (!confirmBox('حذف المحضر؟')) return;
    var r = await q('gc_minutes').delete().eq('id', id);
    if (r.error) { toast('تعذّر الحذف', true); return; }
    await loadMinutes(); renderMinutes(); toast('تم الحذف');
  }

  function printForm() {
    var rows = collectFormRows();
    var s = S.settings;
    var head = '<div class="p-head"><div class="u">' + esc(s.university || '') + '</div><div class="f">' + esc(s.faculty || '') + '</div>' +
      '<div class="d">' + esc(s.department || '') + '</div></div>' +
      '<div class="p-title">' + esc(formTitleXml()) + '</div>';
    var tbl = '';
   مجلس قسم الجمباز والتمرينات والتعبير الحركي والعروض الرياضية
   Core: config, helpers, auth, routing, dashboard
   ================================================================ */
(function () {
  'use strict';

  var SB_URL = 'https://qsaygcxbxpznyylhmdou.supabase.co';
  var SB_KEY = 'sb_publishable_6VuUvs-uAh1dORIwG9-5zg_hvZiLcgw';
  var sb = window.supabase.createClient(SB_URL, SB_KEY, {
    auth: { persistSession: true, autoRefreshToken: true, detectSessionInUrl: false }
  });

  var LEVELS = ['الفرقة الأولى', 'الفرقة الثانية', 'الفرقة الثالثة', 'الفرقة الرابعة', 'دراسات عليا'];
  var TERMS = ['الأول', 'الثاني', 'الصيفي'];
  var EXAM_TYPES = {
    oral: 'شفوي',
    practical: 'تطبيقي / عملي',
    written: 'تحريري',
    correctors: 'المصححين وواضعي الأسئلة',
    subject: 'لجنة المادة (كنترول)'
  };
  var MEMBER_ROLES = ['رئيس اللجنة', 'عضو', 'مقرر اللجنة', 'ممتحن', 'ممتحن خارجي', 'مرافق', 'واضع الأسئلة', 'مصحح',
    'أستاذ المادة', 'رئيس الكنترول', 'وكيل الكلية', 'رئيس عام الامتحانات', 'نائب رئيس عام الامتحانات'];

  var S = {
    me: null,          // gc_users row
    email: '',
    settings: {},
    courses: [],
    staff: [],
    students: [],
    exams: [],
    units: [],
    members: [],
    memberships: [],
    forms: [],
    minutes: [],
    unit: null,
    view: 'dashboard',
    param: null,
    planLevel: 'all',
    planTerm: 'all',
    planQuery: '',
    studLevel: LEVELS[0],
    studQuery: ''
  };

  var VIEWS = {};

  /* ---------------- helpers ---------------- */
  function $(sel, root) { return (root || document).querySelector(sel); }
  function $$(sel, root) { return Array.prototype.slice.call((root || document).querySelectorAll(sel)); }
  function esc(s) {
    return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) {
      return ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c];
    });
  }
  function nl2br(s) { return esc(s).replace(/\n/g, '<br>'); }
  function toast(msg, isErr) {
    var t = $('#toast');
    t.textContent = msg;
    t.className = 'toast' + (isErr ? ' err' : '');
    t.hidden = false;
    clearTimeout(toast._t);
    toast._t = setTimeout(function () { t.hidden = true; }, 2600);
  }
  function arDate(d) {
    if (!d) return '';
    var dt = (d instanceof Date) ? d : new Date(d);
    if (isNaN(dt)) return String(d);
    try {
      return dt.toLocaleDateString('ar-EG', { weekday: 'long', day: 'numeric', month: 'long', year: 'numeric' });
    } catch (e) { return dt.toISOString().slice(0, 10); }
  }
  function isoDate(d) {
    var dt = d ? new Date(d) : new Date();
    return dt.getFullYear() + '-' + String(dt.getMonth() + 1).padStart(2, '0') + '-' + String(dt.getDate()).padStart(2, '0');
  }
  function num(n) { return (n == null || n === '') ? 0 : Number(n); }
  function sortBy(arr, key) {
    return arr.slice().sort(function (a, b) {
      var x = a[key], y = b[key];
      if (x == null) x = ''; if (y == null) y = '';
      return String(x).localeCompare(String(y), 'ar');
    });
  }
  function download(name, mime, content) {
    var blob = new Blob([content], { type: mime });
    var a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = name;
    document.body.appendChild(a); a.click();
    setTimeout(function () { URL.revokeObjectURL(a.href); a.remove(); }, 1500);
  }
  function csvCell(v) {
    var s = String(v == null ? '' : v).replace(/"/g, '""');
    return '"' + s + '"';
  }
  function toCSV(rows) {
    return '\uFEFF' + rows.map(function (r) { return r.map(csvCell).join(','); }).join('\r\n');
  }
  function wordDoc(title, innerHtml) {
    return '<html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w="urn:schemas-microsoft-com:office:word" xmlns="http://www.w3.org/TR/REC-html40">' +
      '<head><meta charset="utf-8"><title>' + esc(title) + '</title>' +
      '<style>body{font-family:"Arial",sans-serif;direction:rtl}table{border-collapse:collapse;width:100%}' +
      'td,th{border:1px solid #444;padding:5px;font-size:11pt}th{background:#eee}' +
      'h1{font-size:14pt;text-align:center}h2{font-size:12pt}h3{font-size:11pt}</style></head><body dir="rtl">' +
      innerHtml + '</body></html>';
  }
  function confirmBox(msg) { return window.confirm(msg); }

  /* ---------------- data access ---------------- */
  function q(table) { return sb.from(table); }

  async function loadSettings() {
    var r = await q('gc_settings').select('key,value');
    if (r.error) throw r.error;
    var o = {};
    (r.data || []).forEach(function (row) { o[row.key] = row.value; });
    S.settings = o;
  }
  async function loadCourses() {
    var r = await q('gc_courses').select('*').order('sort');
    if (r.error) throw r.error;
    var r2 = await q('gc_course_units').select('*').order('sort');
    if (r2.error) throw r2.error;
    S.courseMasters = r.data || [];
    S.offerings = r2.data || [];
    var byId = {};
    S.courseMasters.forEach(function (c) { byId[c.id] = c; });
    S.courses = S.offerings.map(function (o) {
      var m = byId[o.course_id] || {};
      var row = {};
      Object.keys(m).forEach(function (k) { row[k] = m[k]; });
      Object.keys(o).forEach(function (k) { if (o[k] !== null && o[k] !== undefined) row[k] = o[k]; });
      row.id = o.id;
      row.course_id = o.course_id;
      return row;
    });
  }
  async function loadCommitteeNames() {
    var r = await q('gc_committee_names').select('*').order('sort');
    S.committeeNames = (r.error ? [] : (r.data || []));
  }
  async function loadStaff() {
    var r = await q('gc_staff').select('*').order('sort').order('name');
    if (r.error) throw r.error;
    S.staff = r.data || [];
  }
  async function loadStudents() {
    var r = await q('gc_students').select('*').order('level').order('seat_no').order('name');
    if (r.error) throw r.error;
    S.students = r.data || [];
  }
  async function loadExams() {
    var r = await q('gc_exams').select('*,gc_committees(id)').order('created_at', { ascending: false });
    if (r.error) throw r.error;
    var rc = await q('gc_committees').select('*');
    S.committees = rc.error ? [] : (rc.data || []);
    var rm = await q('gc_committee_members').select('*');
    S.cmembers = rm.error ? [] : (rm.data || []);
    S.exams = (r.data || []).map(function (e) {
      e.committee_count = (e.gc_committees || []).length;
      delete e.gc_committees;
      return e;
    });
  }
  async function loadUnits() {
    var r = await q('gc_units').select('*').order('sort');
    if (r.error) throw r.error;
    S.units = r.data || [];
  }
  async function loadMembers() {
    var r = await q('gc_members').select('*').order('sort');
    if (r.error) throw r.error;
    S.members = r.data || [];
    var m = await q('gc_memberships').select('*');
    S.memberships = m.data || [];
  }
  async function loadForms() {
    var r = await q('gc_forms').select('*,gc_form_rows(*)').order('created_at', { ascending: false });
    if (r.error) throw r.error;
    S.forms = r.data || [];
  }
  async function loadAll() {
    await Promise.all([loadSettings(), loadCourses(), loadStaff(), loadStudents(), loadExams(), loadUnits(), loadMembers(), loadForms(), loadMinutes(), loadCommitteeNames()]);
    var allowed = myUnitIds();
    if (!S.unit || allowed.indexOf(S.unit) === -1) {
      var vu = visibleUnits();
      S.unit = vu.length ? vu[0].id : (allowed.length ? allowed[0] : (S.units.length ? S.units[0].id : null));
    }
  }
  function myUnitIds() {
    if (S.me && S.me.role === 'admin') return S.units.map(function (u) { return u.id; });
    var ids = S.memberships.filter(function (m) {
      var mem = S.members.find(function (x) { return x.id === m.member_id; });
      return mem && mem.user_id === S.me.id;
    }).map(function (m) { return m.unit_id; });
    return ids;
  }
  function visibleUnits() {
    var ids = myUnitIds();
    return S.units.filter(function (u) { return ids.indexOf(u.id) > -1; });
  }
  function unitName(id) { var u = S.units.find(function (x) { return x.id === id; }); return u ? u.name : '—'; }
  function arShort(d) {
    if (!d) return '—';
    var dt = new Date(d + 'T00:00:00');
    if (isNaN(dt)) return String(d);
    try { return dt.toLocaleDateString('ar-EG', { day: 'numeric', month: 'long', year: 'numeric' }); } catch (e) { return String(d); }
  }

  /* ---------------- auth ---------------- */
  async function resolveEmail(userInput) {
    var v = (userInput || '').trim();
    if (v.indexOf('@') > -1) return v;
    var r = await sb.rpc('gc_login_email', { p_username: v });
    if (r.error) throw r.error;
    return r.data || null;
  }

  async function doLogin(e) {
    e.preventDefault();
    var btn = $('#login-btn'), err = $('#login-err');
    var u = $('#login-user').value, p = $('#login-pass').value;
    err.hidden = true;
    if (!u || !p) return;
    btn.disabled = true; btn.textContent = 'جارٍ الدخول…';
    try {
      var email = await resolveEmail(u);
      if (!email) throw new Error('bad_user');
      var res = await sb.auth.signInWithPassword({ email: email, password: p });
      if (res.error) throw res.error;
      await boot();
    } catch (ex) {
      err.textContent = (ex && (ex.message === 'bad_user' || ex.message === 'Invalid login credentials'))
        ? 'اسم المستخدم أو كلمة المرور غير صحيحة'
        : 'تعذّر الدخول. تأكد من البيانات وحاول مرة أخرى.';
      err.hidden = false;
    } finally {
      btn.disabled = false; btn.textContent = 'دخول';
    }
  }

  async function loadMe() {
    var sess = await sb.auth.getSession();
    if (!sess.data.session) return null;
    S.email = sess.data.session.user.email || '';
    var r = await q('gc_users').select('*').eq('id', sess.data.session.user.id).maybeSingle();
    if (r.error) throw r.error;
    S.me = r.data;
    return S.me;
  }

  function recoveryMode() {
    var h = location.hash || '';
    return h.indexOf('type=recovery') > -1 && h.indexOf('access_token') > -1;
  }

  function showSetPassword() {
    $('#app').hidden = true;
    var wrap = $('#login');
    wrap.hidden = false;
    var card = wrap.querySelector('.login-card') || wrap.firstElementChild || wrap;
    card.innerHTML = '<h1 style="font-size:20px;margin:0 0 6px">تعيين كلمة المرور</h1>' +
      '<p style="font-size:13px;color:#666;margin:0 0 14px">اكتب كلمة مرور جديدة لحسابك، وبعدها تدخل بيها في أي وقت.</p>' +
      '<form id="sp-form" style="display:grid;gap:10px">' +
        '<label style="display:grid;gap:4px;font-size:13px"><span>كلمة المرور الجديدة</span>' +
          '<input id="sp-pass" type="password" minlength="6" required autocomplete="new-password" placeholder="6 أحرف على الأقل" style="padding:9px;border:1px solid #ccc;border-radius:8px"></label>' +
        '<label style="display:grid;gap:4px;font-size:13px"><span>تأكيد كلمة المرور</span>' +
          '<input id="sp-pass2" type="password" minlength="6" required autocomplete="new-password" style="padding:9px;border:1px solid #ccc;border-radius:8px"></label>' +
        '<button type="submit" id="sp-btn" style="padding:11px;border:0;border-radius:9px;background:#0a4a3b;color:#fff;font-weight:700;cursor:pointer">حفظ كلمة المرور</button>' +
        '<p id="sp-err" style="color:#a8412f;font-size:13px;margin:0" hidden></p>' +
      '</form>';
    $('#sp-form').addEventListener('submit', async function (ev) {
      ev.preventDefault();
      var p1 = $('#sp-pass').value, p2 = $('#sp-pass2').value, err = $('#sp-err');
      err.hidden = true;
      if (p1.length < 6) { err.textContent = 'كلمة المرور 6 أحرف على الأقل'; err.hidden = false; return; }
      if (p1 !== p2) { err.textContent = 'كلمتا المرور غير متطابقتين'; err.hidden = false; return; }
      var btn = $('#sp-btn'); btn.disabled = true; btn.textContent = 'جارٍ الحفظ…';
      var r = await sb.auth.updateUser({ password: p1 });
      btn.disabled = false; btn.textContent = 'حفظ كلمة المرور';
      if (r.error) { err.textContent = 'تعذّر الحفظ: ' + r.error.message; err.hidden = false; return; }
      history.replaceState(null, '', location.pathname);
      await boot();
    });
  }

  async function boot() {
    if (recoveryMode()) { showSetPassword(); return; }
    var me = await loadMe();
    if (!me) { showLogin(); return; }
    $('#login').hidden = true;
    $('#app').hidden = false;
    $('#who-name').textContent = me.display_name || me.username || 'مستخدم';
    $('#who-role').textContent = me.role === 'admin' ? 'مدير النظام' : 'عضو';
    await loadAll();
    applyBrand();
    renderUnitSwitcher();
    go('dashboard');
  }

  function showLogin() {
    $('#app').hidden = true;
    $('#login').hidden = false;
  }

  function renderUnitSwitcher() {
    var us = visibleUnits();
    var host = document.getElementById('unit-switch');
    if (!host) return;
    if (us.length <= 1) { host.innerHTML = '<span class="unit-single">' + esc(us.length ? us[0].name : '') + '</span>'; return; }
    host.innerHTML = '<select id="unit-select" class="unit-select">' +
      us.map(function (u) { return '<option value="' + u.id + '"' + (u.id === S.unit ? ' selected' : '') + '>' + esc(u.name) + '</option>'; }).join('') +
      '</select>';
    document.getElementById('unit-select').addEventListener('change', function () {
      S.unit = this.value; S.planLevel = 'all';
      go(S.view === 'exam' ? 'exams' : S.view);
    });
    var dl = document.getElementById('members-dl');
    if (dl) dl.innerHTML = unitMembers('plan').map(function (m) { return '<option value="' + esc((m.title ? m.title + '/ ' : '') + m.name) + '">'; }).join('');
  }

  function applyBrand() {
    var s = S.settings;
    if (s.department) $('#brand-dept').textContent = s.department.replace('قسم ', '');
    document.title = (s.council ? s.council + ' — ' : '') + (s.department || 'مجلس القسم');
  }

  async function logout() {
    await sb.auth.signOut();
    S.me = null;
    showLogin();
  }

  /* ---------------- router ---------------- */
  var TITLES = {
    dashboard: ['الرئيسية', 'نظرة سريعة على أعمال المجلس'],
    plan: ['الخطة الدراسية', 'كتابة وإدارة مقررات الأقسام والفرق المختلفة'],
    exams: ['تشكيلات الامتحانات', 'اللجان الشفوية والعملية والتحريرية وتوزيع الطلاب'],
    students: ['الطلاب', 'قوائم الطلاب المستخدمة في توزيع اللجان'],
    staff: ['أعضاء اللجان', 'أعضاء هيئة التدريس والهيئة المعاونة'],
    settings: ['الحساب والإعدادات', 'بيانات الحساب وترويسة المطبوعات'],
    forms: ['النماذج الرسمية', 'نماذج الخطة وتشكيل لجان الممتحنين والمصححين'],
    minutes: ['محاضر مجلس القسم', 'إنشاء وطباعة محاضر الجلسات'],
    members: ['أعضاء القسم', 'قائمة الأعضاء وعضويتهم في الوحدات وصلاحياتهم']
  };

  function go(view, param) {
    S.view = view; S.param = param || null;
    $$('.nav-item').forEach(function (b) { b.classList.toggle('active', b.dataset.view === view); });
    var t = TITLES[view] || ['', ''];
    $('#page-title').textContent = t[0];
    $('#page-sub').textContent = t[1];
    $('#page-actions').innerHTML = '';
    var v = $('#view');
    v.innerHTML = '<div class="card"><p style="color:var(--muted)">جارٍ التحميل…</p></div>';
    var fn = VIEWS[view];
    if (fn) fn(param);
    window.scrollTo({ top: 0, behavior: 'smooth' });
  }

  /* ---------------- dashboard ---------------- */
  function renderDashboard() {
    var s = S.settings;
    var courses = S.courses.length;
    var exams = S.exams.length;
    var committees = S.exams.reduce(function (a, e) { return a + (e.committee_count || 0); }, 0);
    var students = S.students.length;
    var staff = S.staff.length;
    var recent = S.exams.slice(0, 5);
    var html = '' +
      '<div class="stats">' +
        stat('▤', courses, 'مقرر في الخطة') +
        stat('▣', exams, 'امتحان مُشكَّل') +
        stat('◍', committees, 'لجنة امتحان') +
        stat('✦', students, 'طالب مسجَّل') +
      '</div>' +
      '<div class="grid-2">' +
        '<div class="card">' +
          '<div class="card-h"><h3>أحدث تشكيلات الامتحانات</h3>' +
          '<button class="btn btn-ghost btn-sm" data-act="new-exam">+ امتحان جديد</button></div>' +
          (recent.length ? '<div class="tbl-wrap"><table class="tbl"><thead><tr><th>الامتحان</th><th>النوع</th><th>الفرقة</th><th>التاريخ</th><th>اللجان</th></tr></thead><tbody>' +
            recent.map(function (e) {
              return '<tr data-act="open-exam" data-id="' + e.id + '" style="cursor:pointer">' +
                '<td><span class="cell-main">' + esc(e.title) + '</span><div class="cell-sub">' + esc(e.course_name || '') + '</div></td>' +
                '<td><span class="badge b-' + e.exam_type + '">' + EXAM_TYPES[e.exam_type] + '</span></td>' +
                '<td>' + esc(e.level || '—') + '</td>' +
                '<td>' + esc(arShort(e.exam_date)) + '</td>' +
                '<td class="mono">' + (e.committee_count || 0) + '</td></tr>';
            }).join('') + '</tbody></table></div>'
            : '<div class="empty"><div class="big">▣</div><h4>لا توجد امتحانات بعد</h4><p>ابدأ بإنشاء تشكيل لجان امتحان شفوي أو عملي أو تحريري.</p><button class="btn btn-gold btn-sm" data-act="new-exam">إنشاء امتحان</button></div>') +
        '</div>' +
        '<div class="card">' +
          '<div class="card-h"><h3>الخطة الدراسية</h3><button class="btn btn-ghost btn-sm" data-act="go-plan">عرض الكل</button></div>' +
          (courses ? levelSummary() : '<div class="empty"><div class="big">▤</div><h4>الخطة الدراسية فارغة</h4><p>أضف أول مقرر بكوده وساعاته وأهدافه.</p><button class="btn btn-gold btn-sm" data-act="new-course">إضافة مقرر</button></div>') +
        '</div>' +
      '</div>' +
      '<div class="card" style="margin-top:18px">' +
        '<div class="card-h"><h3>اختصارات</h3><span class="hint">' + esc(arDate(new Date())) + '</span></div>' +
        '<div style="display:flex;gap:10px;flex-wrap:wrap">' +
          '<button class="btn btn-ghost" data-act="new-course">+ مقرر جديد</button>' +
          '<button class="btn btn-ghost" data-act="new-exam">+ امتحان جديد</button>' +
          '<button class="btn btn-ghost" data-act="print-plan">طباعة الخطة الدراسية</button>' +
          '<button class="btn btn-ghost" data-act="go-students">قوائم الطلاب</button>' +
        '</div>' +
      '</div>';
    $('#view').innerHTML = html;
  }

  function stat(ico, n, label) {
    return '<div class="stat"><span class="ico">' + ico + '</span><b class="mono">' + n + '</b><span>' + label + '</span></div>';
  }

  function levelSummary() {
    var byLevel = {};
    S.courses.forEach(function (c) {
      byLevel[c.level] = byLevel[c.level] || { n: 0, th: 0, pr: 0 };
      byLevel[c.level].n++;
      byLevel[c.level].th += num(c.hours_theory);
      byLevel[c.level].pr += num(c.hours_practical);
    });
    var rows = LEVELS.filter(function (l) { return byLevel[l]; }).map(function (l) {
      var b = byLevel[l];
      return '<tr><td class="cell-main">' + esc(l) + '</td><td class="mono">' + b.n + '</td>' +
        '<td class="mono">' + b.th + '</td><td class="mono">' + b.pr + '</td></tr>';
    }).join('');
    return '<div class="tbl-wrap"><table class="tbl"><thead><tr><th>الفرقة</th><th>عدد المقررات</th><th>ساعات نظري</th><th>ساعات عملي</th></tr></thead><tbody>' + rows + '</tbody></table></div>';
  }

  VIEWS.dashboard = renderDashboard;

  /* ---------------- wire up ---------------- */
  $('#login-form').addEventListener('submit', doLogin);
  $('#logout-btn').addEventListener('click', logout);
  $('#nav').addEventListener('click', function (e) {
    var b = e.target.closest('.nav-item');
    if (b) go(b.dataset.view);
  });
  document.addEventListener('click', function (e) {
    var t = e.target.closest('[data-act]');
    if (!t) return;
    var act = t.dataset.act;
    if (act === 'go-plan') go('plan');
    if (act === 'go-students') go('students');
    if (act === 'new-exam') openExamEditor(null);
    if (act === 'new-course') openCourseEditor(null);
    if (act === 'open-exam') go('exam', t.dataset.id);
    if (act === 'print-plan') printPlan(S.planLevel);
  });

  sb.auth.onAuthStateChange(function (evt) {
    if (evt === 'SIGNED_OUT') showLogin();
  });

  boot().catch(function (err) {
    console.error(err);
    showLogin();
    var e = $('#login-err');
    if (e) { e.textContent = 'تعذّر تحميل البيانات. حدّث الصفحة وحاول مرة أخرى.'; e.hidden = false; }
  });

  /* ================================================================
     PART 2 — الخطة الدراسية
     ================================================================ */

  /* ---------------- drawer helpers ---------------- */
  function openDrawer(title, bodyHtml, footHtml) {
    $('#drawer-title').textContent = title;
    $('#drawer-body').innerHTML = bodyHtml;
    $('#drawer-foot').innerHTML = footHtml || '';
    $('#drawer').hidden = false;
    document.body.style.overflow = 'hidden';
  }
  function closeDrawer() {
    $('#drawer').hidden = true;
    $('#drawer-body').innerHTML = '';
    $('#drawer-foot').innerHTML = '';
    document.body.style.overflow = '';
  }
  $('#drawer-close').addEventListener('click', closeDrawer);
  $('#drawer').addEventListener('click', function (e) {
    if (e.target.id === 'drawer') closeDrawer();
  });
  document.addEventListener('keydown', function (e) {
    if (e.key === 'Escape' && !$('#drawer').hidden) closeDrawer();
  });

  function academicYear() {
    var d = new Date(), y = d.getFullYear();
    var start = d.getMonth() >= 8 ? y : y - 1;
    return '\u200E' + start + ' - ' + (start + 1) + '\u200E';
  }

  /* ---------------- term switch (data-driven, never inferred from code) ---------------- */
  function unitTerms() {
    var seen = {}, out = [];
    S.courses.forEach(function (c) {
      if (c.unit_id !== S.unit || !c.term) return;
      if (seen[c.term]) return;
      seen[c.term] = 1; out.push(c.term);
    });
    out.sort(function (a, b) {
      var ia = TERMS.indexOf(a), ib = TERMS.indexOf(b);
      if (ia < 0) ia = 99; if (ib < 0) ib = 99;
      return ia - ib;
    });
    return out.length ? out : TERMS.slice(0, 2);
  }

  function termKey(kind) { return kind === 'exams' ? 'examTerm' : 'planTerm'; }

  function currentTerm(kind) {
    var list = unitTerms();
    var key = termKey(kind);
    var t = S[key] || '';
    if (!t) { try { t = sessionStorage.getItem('council:' + key) || ''; } catch (e) { t = ''; } }
    if (list.indexOf(t) < 0) t = list[0];
    S[key] = t;
    return t;
  }

  function setTerm(kind, term) {
    var key = termKey(kind);
    S[key] = term;
    try { sessionStorage.setItem('council:' + key, term); } catch (e) {}
  }

  function termTabs(kind) {
    var cur = currentTerm(kind);
    var act = kind === 'exams' ? 'exam-term-set' : 'plan-term-set';
    return '<div class="term-tabs">' + unitTerms().map(function (t) {
      return '<button type="button" class="term-tab' + (t === cur ? ' is-on' : '') + '" data-act="' + act + '" data-term="' + esc(t) + '">الفصل الدراسي ' + esc(t) + '</button>';
    }).join('') + '</div>';
  }

  /* ---------------- plan view ---------------- */
  function planFiltered() {
    var qq = S.planQuery.trim();
    return S.courses.filter(function (c) {
      if (c.unit_id !== S.unit) return false;
      if (S.planLevel !== 'all' && c.level !== S.planLevel) return false;
      if (c.term !== currentTerm('plan')) return false;
      if (qq && (c.name + ' ' + (c.code || '') + ' ' + (c.objectives || '')).indexOf(qq) === -1) return false;
      return true;
    });
  }

  function teacherOptions(sel) {
    var pool = unitMembers('plan');
    var cur = String(sel || '').trim();
    var list = pool.map(function (m) {
      var label = (m.title ? m.title + '/ ' : '') + m.name;
      return '<option value="' + esc(label) + '"' + (cur === label ? ' selected' : '') + '>' + esc(label) + '</option>';
    }).join('');
    var known = pool.some(function (m) { return ((m.title ? m.title + '/ ' : '') + m.name) === cur; });
    return '<option value="">— بدون —</option>' + list + (cur && !known ? '<option value="' + esc(cur) + '" selected>' + esc(cur) + '</option>' : '');
  }

  function splitNames(v) {
    return String(v || '').split(/[\u060C,\u061B;]/).map(function (x) { return x.trim(); }).filter(Boolean);
  }

  function memberLabelOf(m) { return (m.title ? m.title + '/ ' : '') + m.name; }

  function multiBlock(role, label, value) {
    var names = splitNames(value);
    var pool = unitMembers('plan').map(memberLabelOf);
    var chips = names.map(function (n) {
      return '<li class="cc-chip"><span class="cc-chip-n">' + esc(n) + '</span>' +
        '<button type="button" class="chip-x" data-act="plan-del-teacher" data-name="' + esc(n) + '">حذف</button></li>';
    }).join('');
    var opts = pool.map(function (l) { return '<option value="' + esc(l) + '">' + esc(l) + '</option>'; }).join('');
    return '<div class="cc-fld cc-multi" data-role="' + role + '">' +
      '<span class="cc-lbl">' + esc(label) + '</span>' +
      '<ul class="cc-chips">' + chips + '</ul>' +
      '<p class="cc-none"' + (names.length ? ' hidden' : '') + '>لم يُضف أحد بعد.</p>' +
      '<div class="cc-add">' +
        '<select class="cc-pick"><option value="">— اختر عضوًا —</option>' + opts + '</select>' +
        '<button type="button" class="btn btn-ghost btn-sm" data-act="plan-add-teacher">+ إضافة عضو</button>' +
      '</div></div>';
  }

  function planCard(c) {
    return '<div class="cc-card" data-id="' + c.id + '">' +
      '<div class="cc-head"><b>' + esc(c.name) + '</b>' +
        '<div class="cc-meta mono">' + esc(c.code || '') + (c.code ? ' · ' : '') + esc(c.level || '') + ' · الترم ' + esc(c.term || '') + '</div></div>' +
      '<label class="cc-fld"><span>أستاذ المادة</span><select data-f="professor">' + teacherOptions(c.professor) + '</select></label>' +
      multiBlock('theory_teacher', 'القائم بالتدريس — نظري', c.theory_teacher) +
      multiBlock('practical_teacher', 'القائم بالتدريس — تطبيقي', c.practical_teacher) +
      '<div class="cc-actions">' +
        '<button class="btn btn-gold" data-act="plan-save-teachers">حفظ</button>' +
        '<button class="btn btn-ghost" data-act="plan-edit" data-id="' + c.id + '">تعديل بيانات المقرر</button>' +
      '</div></div>';
  }

  function renderPlan() {
    var rows = planFiltered().slice().sort(function (a, b) {
      var li = LEVELS.indexOf(a.level) - LEVELS.indexOf(b.level);
      if (li) return li;
      return String(a.code || a.name).localeCompare(String(b.code || b.name), 'ar');
    });
    var html = termTabs('plan') + membersNotice('plan');
    html += '<details class="plan-tools"><summary>بحث وتصدير</summary><div class="toolbar">' +
        '<input class="search grow" id="plan-q" placeholder="ابحث باسم المقرر أو الكود…" value="' + esc(S.planQuery) + '">' +
        '<button class="btn btn-ghost btn-sm" data-act="plan-csv">تصدير Excel</button>' +
        '<button class="btn btn-ghost btn-sm" data-act="plan-word">تصدير Word</button>' +
        '<button class="btn btn-ghost btn-sm" data-act="plan-word-form">تشكيل الخطة (Word)</button>' +
        '<button class="btn btn-ghost btn-sm" data-act="plan-print">طباعة</button>' +
        '<button class="btn btn-ghost btn-sm" data-act="plan-import">استيراد جماعي</button>' +
        '<button class="btn btn-ghost btn-sm" data-act="plan-new">+ مقرر جديد</button>' +
      '</div></details>';

    if (!rows.length) {
      html += '<div class="empty"><div class="big">▤</div><h4>لا توجد مقررات</h4>' +
        '<p>أضف أول مقرر بكوده وساعاته وأهدافه ومحتواه.</p>' +
        '<button class="btn btn-gold btn-sm" data-act="plan-new">إضافة مقرر</button></div>';
    } else {
      var groups = {};
      rows.forEach(function (c) { (groups[c.level] = groups[c.level] || []).push(c); });
      LEVELS.forEach(function (lv) {
        if (!groups[lv]) return;
        html += '<div class="cc-group"><h3 class="cc-group-h">' + esc(lv) + ' <span class="mono">(' + groups[lv].length + ')</span></h3>' +
          groups[lv].map(planCard).join('') + '</div>';
      });
    }
    $('#view').innerHTML = html;
    refreshMembersDl('plan');
    var qEl = $('#plan-q');
    if (qEl) qEl.addEventListener('input', function () {
      S.planQuery = this.value;
      clearTimeout(renderPlan._t);
      renderPlan._t = setTimeout(function () { renderPlan(); var q2 = $('#plan-q'); if (q2) { q2.focus(); q2.setSelectionRange(q2.value.length, q2.value.length); } }, 300);
    });

  }
  VIEWS.plan = renderPlan;

  /* ---------------- course editor ---------------- */
  function assessRows(list) {
    var rows = (list && list.length) ? list : [{ m: 'أعمال السنة', w: 20 }, { m: 'الامتحان العملي', w: 30 }, { m: 'الامتحان التحريري', w: 50 }];
    return rows.map(function (r) {
      return '<div class="assess-row"><input class="a-m" value="' + esc(r.m || '') + '" placeholder="بند التقييم">' +
        '<input class="a-w mono" type="number" min="0" max="100" value="' + num(r.w) + '" placeholder="%">' +
        '<button type="button" class="icon-btn danger a-rm" title="حذف">✕</button></div>';
    }).join('');
  }

  function cardNames(card, role) {
    var box = card.querySelector('.cc-multi[data-role="' + role + '"]');
    if (!box) return [];
    return [].slice.call(box.querySelectorAll('.cc-chip .cc-chip-n')).map(function (x) { return x.textContent.trim(); }).filter(Boolean);
  }

  function addTeacherFromCard(btn) {
    var box = btn.closest('.cc-multi');
    if (!box) return;
    var pick = box.querySelector('.cc-pick');
    var name = (pick.value || '').trim();
    if (!name) { toast('اختر عضوًا من القائمة الأول', true); return; }
    var have = [].slice.call(box.querySelectorAll('.cc-chip .cc-chip-n')).map(function (x) { return x.textContent.trim(); });
    if (have.indexOf(name) >= 0) { toast('العضو ده مضاف بالفعل', true); pick.value = ''; return; }
    var li = document.createElement('li');
    li.className = 'cc-chip';
    var sp = document.createElement('span');
    sp.className = 'cc-chip-n';
    sp.textContent = name;
    var bx = document.createElement('button');
    bx.type = 'button';
    bx.className = 'chip-x';
    bx.setAttribute('data-act', 'plan-del-teacher');
    bx.textContent = 'حذف';
    li.appendChild(sp); li.appendChild(bx);
    box.querySelector('.cc-chips').appendChild(li);
    var none = box.querySelector('.cc-none');
    if (none) none.hidden = true;
    pick.value = '';
    pick.focus();
  }

  function delTeacherFromCard(btn) {
    var li = btn.closest('.cc-chip');
    if (!li) return;
    var box = li.closest('.cc-multi');
    li.remove();
    if (box) {
      var left = box.querySelectorAll('.cc-chip').length;
      var none = box.querySelector('.cc-none');
      if (none) none.hidden = left > 0;
    }
  }

  async function saveTeachersFromCard(btn) {
    var card = btn.closest('.cc-card');
    if (!card) return;
    var payload = {
      professor: card.querySelector('[data-f=professor]').value,
      theory_teacher: cardNames(card, 'theory_teacher').join('، '),
      practical_teacher: cardNames(card, 'practical_teacher').join('، ')
    };
    btn.disabled = true; btn.textContent = 'جارٍ الحفظ…';
    var r = await q('gc_course_units').update(payload).eq('id', card.dataset.id);
    btn.disabled = false; btn.textContent = 'حفظ';
    if (r.error) { toast('تعذّر الحفظ: ' + r.error.message, true); return; }
    toast('تم حفظ الدكاترة');
    btn.textContent = 'تم الحفظ ✓';
    setTimeout(function () { btn.textContent = 'حفظ'; }, 2000);
  }

  function openTeachers(id) {
    var c = S.courses.filter(function (x) { return x.id === id; })[0];
    if (!c) return;
    var pool = unitMembers('plan');
    function opts(sel, multi) {
      var cur = multi ? splitNames(sel) : [String(sel || '').trim()].filter(Boolean);
      return (multi ? '' : '<option value="">— بدون —</option>') + pool.map(function (m) {
        var label = (m.title ? m.title + '/ ' : '') + m.name;
        return '<option value="' + esc(label) + '"' + (cur.indexOf(label) >= 0 ? ' selected' : '') + '>' + esc(label) + '</option>';
      }).join('');
    }
    var body = '<p class="hint" style="font-size:13px;margin:0 0 12px">اختر من أعضاء الوحدة: ' + esc(unitName(S.unit)) + ' — المقرر: <b>' + esc(c.name) + '</b> (' + esc(c.level || '') + ')</p>' +
      '<div class="form-grid">' +
        '<label class="fld full"><span>أستاذ المادة</span><select id="t-prof">' + opts(c.professor) + '</select></label>' +
        '<label class="fld full"><span>القائم بتدريس النظري (يمكن اختيار أكثر من عضو)</span><select id="t-th" multiple size="5">' + opts(c.theory_teacher, true) + '</select></label>' +
        '<label class="fld full"><span>القائم بتدريس التطبيقي (يمكن اختيار أكثر من عضو)</span><select id="t-pr" multiple size="5">' + opts(c.practical_teacher, true) + '</select></label>' +
        '<label class="fld"><span>عدد الشعب</span><input id="t-sec" type="number" min="1" value="' + num(c.sections || 1) + '"></label>' +
      '</div>' +
      '<p class="hint" style="font-size:12.5px;color:var(--muted);margin-top:8px">لو المقرر له أكتر من قائم بالتدريس، اكتب الأسماء مفصولة بفاصلة من «تعديل بيانات المقرر».</p>';
    var foot = '<button class="btn btn-gold" id="t-save">حفظ</button><button class="btn btn-ghost" id="t-cancel">إلغاء</button>';
    openDrawer('تحديد الدكاترة', body, foot);
    $('#t-cancel').addEventListener('click', closeDrawer);
    $('#t-save').addEventListener('click', async function () {
      var payload = {
        professor: $('#t-prof').value,
        theory_teacher: [].slice.call($('#t-th').selectedOptions).map(function (o) { return o.value; }).filter(Boolean).join('، '),
        practical_teacher: [].slice.call($('#t-pr').selectedOptions).map(function (o) { return o.value; }).filter(Boolean).join('، '),
        sections: num($('#t-sec').value) || 1
      };
      var btn = $('#t-save'); btn.disabled = true; btn.textContent = 'جارٍ الحفظ…';
      var r = await q('gc_course_units').update(payload).eq('id', c.id);
      btn.disabled = false; btn.textContent = 'حفظ';
      if (r.error) { toast('تعذّر الحفظ: ' + r.error.message, true); return; }
      await loadCourses();
      closeDrawer(); toast('تم تحديد الدكاترة');
      renderPlan();
    });
  }

  function openCourseEditor(id) {
    var c = id ? S.courses.filter(function (x) { return x.id === id; })[0] : null;
    var lv = c ? c.level : (S.planLevel !== 'all' ? S.planLevel : LEVELS[0]);
    var body = '' +
      '<div class="form-grid">' +
        '<label class="fld"><span>الفرقة</span><select id="c-level">' +
          LEVELS.map(function (l) { return '<option' + (l === lv ? ' selected' : '') + '>' + esc(l) + '</option>'; }).join('') +
        '</select></label>' +
        '<label class="fld"><span>الترم</span><select id="c-term">' +
          TERMS.map(function (t) { return '<option' + (c && c.term === t ? ' selected' : '') + '>الترم ' + esc(t) + '</option>'; }).join('') +
        '</select></label>' +
        '<label class="fld"><span>كود الجامعة</span><input id="c-ucode" value="' + esc(c ? c.uni_code : '') + '" placeholder="05"></label>' +
        '<label class="fld"><span>كود الكلية</span><input id="c-fcode" value="' + esc(c ? c.fac_code : '') + '" placeholder="11"></label>' +
        '<label class="fld"><span>كود القسم</span><input id="c-dcode" value="' + esc(c ? c.dept_code : '') + '" placeholder="08"></label>' +
        '<label class="fld"><span>كود المقرر</span><input id="c-code" value="' + esc(c ? c.code : '') + '" placeholder="مثال: 05-11-08121 ز"></label>' +
        '<label class="fld"><span>اسم المقرر</span><input id="c-name" value="' + esc(c ? c.name : '') + '" placeholder="اسم المقرر"></label>' +
        '<label class="fld"><span>ساعات نظري</span><input id="c-th" type="number" min="0" value="' + num(c ? c.hours_theory : 2) + '"></label>' +
        '<label class="fld"><span>ساعات عملي</span><input id="c-pr" type="number" min="0" value="' + num(c ? c.hours_practical : 2) + '"></label>' +
        '<label class="fld"><span>الساعات المعتمدة</span><input id="c-cr" type="number" min="0" step="0.5" value="' + num(c ? c.credits : 3) + '"></label>' +
        '<label class="fld"><span>الدرجة العظمى / النهاية الصغرى</span><input id="c-grades" value="' + esc(c ? c.grades : '100 / 50') + '"></label>' +
        '<label class="fld"><span>أستاذ المقرر</span><input id="c-prof" list="members-list" value="' + esc(c ? c.professor : '') + '"></label>' +
        '<label class="fld"><span>القائم بتدريس النظري</span><input id="c-th-t" list="members-list" value="' + esc(c ? c.theory_teacher : '') + '"></label>' +
        '<label class="fld"><span>القائم بتدريس التطبيقي</span><input id="c-pr-t" list="members-list" value="' + esc(c ? c.practical_teacher : '') + '"></label>' +
        '<label class="fld"><span>عدد الشعب</span><input id="c-sec" type="number" min="1" value="' + num(c ? c.sections : 1) + '"></label>' +
        '<label class="fld full"><span>أهداف المقرر</span><textarea id="c-obj" placeholder="الأهداف التعليمية للمقرر…">' + esc(c ? c.objectives : '') + '</textarea></label>' +
        '<label class="fld full"><span>محتوى المقرر (المفردات)</span><textarea id="c-content" placeholder="موضوعات المقرر أسبوعًا بأسبوع أو بالوحدات…" style="min-height:120px">' + esc(c ? c.content : '') + '</textarea></label>' +
        '<div class="fld full"><span>طرق التقييم وتوزيع الدرجات</span><div id="c-assess">' + assessRows(c ? c.assessment : null) + '</div>' +
          '<div><button type="button" class="btn btn-ghost btn-sm" id="c-add-assess" style="margin-top:6px">+ إضافة بند</button>' +
          '<span class="hint" id="c-assess-total" style="margin-inline-start:10px;font-size:12px;color:var(--muted)"></span></div></div>' +
        '<label class="fld full"><span>المراجع</span><textarea id="c-refs" placeholder="المراجع الأساسية والمساندة…">' + esc(c ? c.references_text : '') + '</textarea></label>' +
        '<label class="fld full"><span>ملاحظات</span><textarea id="c-notes" style="min-height:64px">' + esc(c ? c.notes : '') + '</textarea></label>' +
      '</div>';

    var foot = '<button class="btn btn-gold" id="c-save">حفظ</button>' +
      '<button class="btn btn-ghost" id="c-cancel">إلغاء</button>' +
      (c ? '<button class="btn btn-danger" id="c-del" style="margin-inline-start:auto">حذف المقرر</button>' : '');

    openDrawer(c ? 'تعديل مقرر' : 'مقرر جديد', body, foot);
    updateAssessTotal();

    $('#c-add-assess').addEventListener('click', function () {
      $('#c-assess').insertAdjacentHTML('beforeend',
        '<div class="assess-row"><input class="a-m" placeholder="بند التقييم">' +
        '<input class="a-w mono" type="number" min="0" max="100" value="0">' +
        '<button type="button" class="icon-btn danger a-rm" title="حذف">✕</button></div>');
      bindAssess();
    });
    bindAssess();
    $('#c-cancel').addEventListener('click', closeDrawer);
    $('#c-save').addEventListener('click', function () { saveCourse(c ? c.id : null); });
    if (c) $('#c-del').addEventListener('click', function () { deleteCourse(c); });
  }

  function bindAssess() {
    $$('#c-assess .a-rm').forEach(function (b) {
      b.onclick = function () { b.closest('.assess-row').remove(); updateAssessTotal(); };
    });
    $$('#c-assess .a-w').forEach(function (i) { i.oninput = updateAssessTotal; });
    updateAssessTotal();
  }
  function updateAssessTotal() {
    var t = $$('#c-assess .a-w').reduce(function (a, i) { return a + num(i.value); }, 0);
    var el = $('#c-assess-total');
    if (el) el.textContent = 'الإجمالي: ' + t + '%' + (t === 100 ? ' ✓' : '');
  }
  function readAssess() {
    return $$('#c-assess .assess-row').map(function (r) {
      return { m: $('.a-m', r).value.trim(), w: num($('.a-w', r).value) };
    }).filter(function (x) { return x.m; });
  }

  async function saveCourse(id) {
    var name = $('#c-name').value.trim();
    if (!name) { toast('اكتب اسم المقرر', true); return; }
    var cur = id ? S.courses.filter(function (x) { return x.id === id; })[0] : null;
    var master = {
      code: $('#c-code').value.trim(),
      uni_code: $('#c-ucode').value.trim(),
      fac_code: $('#c-fcode').value.trim(),
      dept_code: $('#c-dcode').value.trim(),
      name: name,
      hours_theory: num($('#c-th').value),
      hours_practical: num($('#c-pr').value),
      credits: num($('#c-cr').value),
      grades: $('#c-grades').value.trim(),
      objectives: $('#c-obj').value.trim(),
      content: $('#c-content').value.trim(),
      references_text: $('#c-refs').value.trim(),
      assessment: readAssess(),
      notes: $('#c-notes').value.trim()
    };
    var offering = {
      unit_id: S.unit,
      level: $('#c-level').value,
      term: $('#c-term').value.replace('الترم ', ''),
      professor: $('#c-prof').value.trim(),
      theory_teacher: $('#c-th-t').value.trim(),
      practical_teacher: $('#c-pr-t').value.trim(),
      sections: num($('#c-sec').value) || 1
    };
    var btn = $('#c-save'); btn.disabled = true; btn.textContent = 'جارٍ الحفظ…';
    var r;
    if (cur && cur.course_id) {
      r = await q('gc_courses').update(master).eq('id', cur.course_id);
      if (!r.error) r = await q('gc_course_units').update(offering).eq('id', cur.id);
    } else {
      var ins = await q('gc_courses').insert(master).select('id').single();
      if (ins.error) { r = ins; }
      else { offering.course_id = ins.data.id; r = await q('gc_course_units').insert(offering); }
    }
    btn.disabled = false; btn.textContent = 'حفظ';
    if (r.error) { toast('تعذّر الحفظ: ' + r.error.message, true); return; }
    await loadCourses();
    closeDrawer();
    toast(id ? 'تم تحديث المقرر' : 'تمت إضافة المقرر');
    if (S.view === 'plan') renderPlan(); else if (S.view === 'dashboard') renderDashboard();
  }

  async function deleteCourse(c) {
    if (!confirmBox('حذف المقرر «' + c.name + '» من خطة الوحدة دي؟')) return;
    var r = await q('gc_course_units').delete().eq('id', c.id);
    if (r.error) { toast('تعذّر الحذف: ' + r.error.message, true); return; }
    var others = S.courses.filter(function (x) { return x.course_id && x.course_id === c.course_id && x.id !== c.id; });
    if (c.course_id && !others.length) await q('gc_courses').delete().eq('id', c.course_id);
    await loadCourses();
    closeDrawer();
    toast('تم حذف المقرر');
    renderPlan();
  }

  /* ---------------- plan print / export ---------------- */
  function printHead() {
    var s = S.settings;
    return '<div class="p-head">' +
      '<div class="u">' + esc(s.university || '') + '</div>' +
      '<div class="f">' + esc(s.faculty || '') + '</div>' +
      '<div class="d">' + esc(s.department || '') + '</div>' +
      '</div>';
  }

  function printPlan(level) {
    var rows = S.courses.filter(function (c) { return level && level !== 'all' ? c.level === level : true; });
    if (!rows.length) { toast('لا توجد مقررات لطباعتها', true); return; }
    rows = rows.slice().sort(function (a, b) {
      var li = LEVELS.indexOf(a.level) - LEVELS.indexOf(b.level);
      if (li) return li;
      return String(a.code).localeCompare(String(b.code));
    });
    var title = (level && level !== 'all') ? 'الخطة الدراسية — ' + level : 'الخطة الدراسية لمقررات القسم';
    var summary = '<table class="p-tbl"><thead><tr><th>م</th><th>كود الجامعة</th><th>كود الكلية</th><th>كود القسم</th><th>كود المقرر</th><th>اسم المقرر</th><th>الفرقة</th><th>الترم</th><th>معتمد</th><th>نظري</th><th>عملي</th><th>الدرجة</th></tr></thead><tbody>' +
      rows.map(function (c, i) {
        return '<tr><td class="c">' + (i + 1) + '</td><td class="c">' + esc(c.uni_code || '—') + '</td><td class="c">' + esc(c.fac_code || '—') +
          '</td><td class="c">' + esc(c.dept_code || '—') + '</td><td class="c">' + esc(c.code || '—') + '</td><td>' + esc(c.name) + '</td>' +
          '<td>' + esc(c.level) + '</td><td class="c">' + esc(c.term || '') + '</td><td class="c">' + num(c.credits) + '</td><td class="c">' + num(c.hours_theory) + '</td>' +
          '<td class="c">' + num(c.hours_practical) + '</td><td class="c">' + esc(c.grades || '') + '</td></tr>';
      }).join('') + '</tbody></table>';

    var details = rows.map(function (c) {
      var ass = (c.assessment || []).map(function (a) { return esc(a.m) + ' (' + num(a.w) + '%)'; }).join(' — ');
      return '<div class="p-course">' +
        '<h4>' + esc(c.code ? '[' + c.code + '] ' : '') + esc(c.name) + ' — ' + esc(c.level) + ' — الترم ' + esc(c.term || '') + '</h4>' +
        '<div class="kv"><b>الساعات:</b> نظري ' + num(c.hours_theory) + ' — عملي ' + num(c.hours_practical) + ' — معتمدة ' + num(c.credits) + '</div>' +
        (c.objectives ? '<div class="kv"><b>أهداف المقرر:</b> ' + nl2br(c.objectives) + '</div>' : '') +
        (c.content ? '<div class="kv"><b>محتوى المقرر:</b> ' + nl2br(c.content) + '</div>' : '') +
        (ass ? '<div class="kv"><b>طرق التقييم:</b> ' + ass + '</div>' : '') +
        (c.grades ? '<div class="kv"><b>الدرجات:</b> ' + esc(c.grades) + '</div>' : '') +
        (c.references_text ? '<div class="kv"><b>المراجع:</b> ' + nl2br(c.references_text) + '</div>' : '') +
        '</div>';
    }).join('');

    var s = S.settings;
    var html = '<div class="p-doc">' + printHead() +
      '<div class="p-title">' + esc(title) + '</div>' +
      '<div class="p-sub">العام الجامعي ' + academicYear() + '</div>' +
      summary +
      '<div class="p-break"></div>' + printHead() +
      '<div class="p-title">تفصيل المقررات</div>' +
      details +
      '<div class="p-sign"><div><div class="ln">' + esc(s.head_title || 'رئيس مجلس القسم') + '</div><div>' + esc(s.head_name || '') + '</div></div></div>' +
      '<div class="p-foot"><span>' + esc(s.department || '') + '</span><span>طُبع بتاريخ ' + arDate(new Date()) + '</span></div>' +
      '</div>';
    doPrint(html);
  }

  function doPrint(html) {
    $('#print-root').innerHTML = html;
    setTimeout(function () { window.print(); }, 120);
  }

  function exportPlanCSV() {
    var rows = [['كود الجامعة', 'كود الكلية', 'كود القسم', 'الكود', 'اسم المقرر', 'الفرقة', 'الترم', 'ساعات نظري', 'ساعات عملي', 'معتمدة', 'الدرجات', 'أهداف المقرر', 'المحتوى', 'طرق التقييم', 'المراجع']];
    planFiltered().forEach(function (c) {
      rows.push([c.uni_code || '', c.fac_code || '', c.dept_code || '', c.code, c.name, c.level, c.term, c.hours_theory, c.hours_practical, c.credits, c.grades,
        c.objectives, c.content, (c.assessment || []).map(function (a) { return a.m + ' ' + a.w + '%'; }).join(' | '), c.references_text]);
    });
    download('الخطة-الدراسية.csv', 'text/csv;charset=utf-8', toCSV(rows));
    toast('تم تصدير ملف Excel');
  }

  function exportPlanWord() {
    var rows = planFiltered();
    if (!rows.length) { toast('لا توجد بيانات للتصدير', true); return; }
    var inner = printHead().replace(/class="[^"]*"/g, '') +
      '<h1>الخطة الدراسية — العام الجامعي ' + academicYear() + '</h1>' +
      '<table><thead><tr><th>م</th><th>كود الجامعة</th><th>كود الكلية</th><th>كود القسم</th><th>الكود</th><th>المقرر</th><th>الفرقة</th><th>الترم</th><th>معتمد</th><th>نظري</th><th>عملي</th><th>الدرجة</th></tr></thead><tbody>' +
      rows.map(function (c, i) {
        return '<tr><td>' + (i + 1) + '</td><td>' + esc(c.uni_code || '') + '</td><td>' + esc(c.fac_code || '') + '</td><td>' + esc(c.dept_code || '') +
          '</td><td>' + esc(c.code) + '</td><td>' + esc(c.name) + '</td><td>' + esc(c.level) + '</td><td>' + esc(c.term) +
          '</td><td>' + num(c.credits) + '</td><td>' + num(c.hours_theory) + '</td><td>' + num(c.hours_practical) + '</td><td>' + esc(c.grades) + '</td></tr>';
      }).join('') + '</tbody></table>' +
      rows.map(function (c) {
        return '<h2>' + esc(c.name) + '</h2><p><b>الكود:</b> ' + esc(c.code) + ' — <b>الفرقة:</b> ' + esc(c.level) + ' — <b>الترم:</b> ' + esc(c.term) +
          ' — <b>نظري:</b> ' + num(c.hours_theory) + ' — <b>عملي:</b> ' + num(c.hours_practical) + '</p>' +
          (c.objectives ? '<p><b>الأهداف:</b> ' + nl2br(c.objectives) + '</p>' : '') +
          (c.content ? '<p><b>المحتوى:</b> ' + nl2br(c.content) + '</p>' : '') +
          (c.references_text ? '<p><b>المراجع:</b> ' + nl2br(c.references_text) + '</p>' : '');
      }).join('');
    download('الخطة-الدراسية.doc', 'application/msword;charset=utf-8', wordDoc('الخطة الدراسية', inner));
    toast('تم تصدير ملف Word');
  }


  /* ---------------- codes + bulk import ---------------- */
  function fullCode(c) {
    var parts = [c.uni_code, c.fac_code, c.dept_code].filter(function (x) { return x && String(x).trim(); });
    return (parts.length ? parts.join('-') + ' · ' : '') + (c.code || '');
  }

  var BI = { rows: null };

  function biSplit(line) {
    if (line.indexOf('\t') > -1) return line.split('\t');
    if (line.indexOf('|') > -1) return line.split('|');
    if (line.indexOf(';') > -1) return line.split(';');
    return line.split(',');
  }
  function biLevel(v) {
    var t = String(v || '').replace(/\u0640/g, '').trim();
    if (!t) return '';
    if (LEVELS.indexOf(t) > -1) return t;
    if (/دراسات/.test(t)) return 'دراسات عليا';
    if (/أول|اول/.test(t) || t === '1') return 'الفرقة الأولى';
    if (/ثان/.test(t) || t === '2') return 'الفرقة الثانية';
    if (/ثالث/.test(t) || t === '3') return 'الفرقة الثالثة';
    if (/رابع/.test(t) || t === '4') return 'الفرقة الرابعة';
    return '';
  }
  function biTerm(v) {
    var t = String(v || '').trim();
    if (!t) return '';
    if (TERMS.indexOf(t) > -1) return t;
    if (/صيف/.test(t) || t === '3') return 'الصيفي';
    if (/ثان|2/.test(t)) return 'الثاني';
    if (/أول|اول|1/.test(t)) return 'الأول';
    return '';
  }
  function biNum(v) {
    var t = String(v || '').replace(/[٠-٩]/g, function (d) { return String('٠١٢٣٤٥٦٧٨٩'.indexOf(d)); }).replace(/[^\d.\-]/g, '');
    if (!t) return null;
    var n = Number(t);
    return isNaN(n) ? null : n;
  }
  function biUnit(v) {
    var t = String(v || '').trim();
    if (!t) return '';
    var u = S.units.filter(function (x) { return x.name.trim() === t; })[0];
    if (u) return u.id;
    var loose = S.units.filter(function (x) {
      var a = x.name.replace(/\s/g, ''), b = t.replace(/\s/g, '');
      return a.indexOf(b) > -1 || b.indexOf(a) > -1;
    })[0];
    return loose ? loose.id : '';
  }

  function parseBulk(text) {
    var lines = String(text || '').split(/\r?\n/).filter(function (l) { return l.trim(); });
    var out = [], seen = {}, existing = {};
    S.courses.forEach(function (c) {
      if (c.code) existing[c.unit_id + '|' + String(c.code).trim()] = true;
      existing[c.unit_id + '|name:' + String(c.name || '').trim()] = true;
    });
    lines.forEach(function (line, idx) {
      var cells = biSplit(line).map(function (x) { return x.trim(); });
      if (cells.length >= 12 && (/^م$/.test(cells[0]) || /^\d+$/.test(cells[0]))) cells.shift();
      if (/اسم\s*المقرر/.test(line) && /الوحدة|الفرقة|الترم/.test(line)) return;
      var r = {
        line: idx + 1,
        uni: cells[0] || '', fac: cells[1] || '', dept: cells[2] || '', code: cells[3] || '',
        name: cells[4] || '', credits: biNum(cells[5]), th: biNum(cells[6]), pr: biNum(cells[7]),
        term: biTerm(cells[8]), level: biLevel(cells[9]), unit: '', units: [],
        unitRaw: cells[10] || '', errs: []
      };
      var uNames = String(cells[10] || '').split(/[+\/،,]/).map(function (x) { return x.trim(); }).filter(Boolean);
      if (!uNames.length) { r.units = [S.unit]; r.unit = S.unit; r.unitNote = 'الوحدة الحالية'; }
      else {
        var bad = [];
        uNames.forEach(function (n) { var uid = biUnit(n); if (uid) { if (r.units.indexOf(uid) < 0) r.units.push(uid); } else bad.push(n); });
        r.unit = r.units[0] || '';
        if (bad.length) r.errs.push('وحدة غير معروفة: ' + bad.join('، '));
      }
      if (!r.name) r.errs.push('اسم المقرر ناقص');
      if (!r.code) r.errs.push('كود المقرر ناقص');
      if (!r.level) r.errs.push('الفرقة غير واضحة');
      if (!r.term) {
        if (String(cells[8] || '').trim()) r.errs.push('الترم غير واضح: ' + cells[8]);
        else r.errs.push('الترم ناقص — اكتبه في عمود الترم');
      }
      if (r.credits === null) r.errs.push('الساعات المعتمدة غير صحيحة');
      if (r.th === null) r.errs.push('ساعات النظري غير صحيحة');
      if (r.pr === null) r.errs.push('ساعات التطبيقي غير صحيحة');
      if (r.code) {
        var k1 = r.unit + '|' + r.code;
        if (existing[k1]) r.errs.push('الكود ده متسجل بالفعل في الوحدة');
        else if (seen[k1]) r.errs.push('مكرر في نفس اللصق');
        else seen[k1] = true;
      }
      if (r.name && existing[r.unit + '|name:' + r.name]) r.errs.push('نفس اسم المقرر متسجل بالفعل');
      out.push(r);
    });
    return out;
  }

  function renderBulkPreview() {
    var rows = BI.rows || [];
    var ok = rows.filter(function (r) { return !r.errs.length; }).length;
    var t1 = rows.filter(function (r) { return r.term === 'الأول'; }).length;
    var html = '<p class="hint" style="font-size:13px;margin:0 0 8px">إجمالي ' + rows.length +
      ' صف — جاهز للحفظ: <b>' + ok + '</b> — فيه مشكلة: <b style="color:#a8412f">' + (rows.length - ok) + '</b>' +
      ' — ترم أول: <b>' + t1 + '</b> — ترم تاني: <b>' + (ok - t1) + '</b>' +
      '<br>مقررات الترم الأول بتتحفظ بس مش بتظهر في خطة الترم التاني.</p>' +
      '<div class="tbl-wrap" style="max-height:320px;overflow:auto"><table class="tbl" style="font-size:12px"><thead><tr>' +
      '<th style="width:26px">#</th><th style="width:64px">الحالة</th><th>الكود</th><th>اسم المقرر</th><th style="width:74px">معتمد/نظري/عملي</th><th style="width:60px">الترم</th><th style="width:74px">الفرقة</th><th>ملاحظة</th>' +
      '</tr></thead><tbody>' + rows.map(function (r) {
        var good = !r.errs.length;
        return '<tr>' +
          '<td class="mono">' + r.line + '</td>' +
          '<td>' + (good ? '<span class="badge b-oral">جاهز</span>' : '<span class="badge" style="background:rgba(168,65,47,.12);color:#a8412f">مشكلة</span>') + '</td>' +
          '<td class="mono">' + esc(r.code || '—') + '</td>' +
          '<td>' + esc(r.name || '—') + '<div class="cell-sub">' + esc((r.units || []).map(unitName).join(' + ')) + (r.unitNote ? ' (' + r.unitNote + ')' : '') + '</div></td>' +
          '<td class="mono">' + (r.credits === null ? '—' : num(r.credits)) + '/' + (r.th === null ? '—' : num(r.th)) + '/' + (r.pr === null ? '—' : num(r.pr)) + '</td>' +
          '<td>' + esc(r.term || '—') + (r.termNote ? '<div class="cell-sub">(' + r.termNote + ')</div>' : '') + '</td>' +
          '<td>' + esc(String(r.level || '—').replace('الفرقة ', '')) + '</td>' +
          '<td style="font-size:11.5px;color:#a8412f">' + esc(r.errs.join(' — ')) + '</td></tr>';
      }).join('') + '</tbody></table></div>';
    $('#bi-out').innerHTML = html;
  }

  function openBulkImport() {
    BI.rows = null;
    var body = '<p class="hint" style="font-size:13px;margin:0 0 10px;line-height:1.9">' +
      'الصق الصفوف من Excel أو CSV أو نص مفصول بتاب. الترتيب: ' +
      '<b>كود الجامعة | كود الكلية | كود القسم | الكود | اسم المقرر | معتمد | نظري | تطبيقي | الترم | الفرقة | الوحدة</b>' +
      '<br>لو نسخت الصفوف بالعمود «م» في الأول هيتشال لوحده. الوحدة لو فاضية تتسجل على الوحدة الحالية (' + esc(unitName(S.unit)) + '). الترم لازم يكون مكتوب في العمود — مفيش استخراج تلقائي من الكود.</p>' +
      '<textarea id="bi-text" style="width:100%;min-height:170px;font-family:monospace;font-size:12.5px" placeholder="05\t11\t08\t05-11-08121 ز\tجمباز فني (1)\t2\t1\t2\tالثاني\tالفرقة الأولى\tجمباز بنات"></textarea>' +
      '<div style="margin-top:10px"><button class="btn btn-ghost btn-sm" id="bi-preview">معاينة</button></div>' +
      '<div id="bi-out" style="margin-top:12px"></div>';
    var foot = '<button class="btn btn-gold" id="bi-save">حفظ الصفوف الجاهزة</button>' +
      '<button class="btn btn-ghost" id="bi-cancel">إلغاء</button>';
    openDrawer('استيراد جماعي للمقررات', body, foot);
    $('#bi-cancel').addEventListener('click', closeDrawer);
    $('#bi-preview').addEventListener('click', function () {
      var txt = $('#bi-text').value;
      if (!txt.trim()) { toast('الصق الصفوف الأول', true); return; }
      BI.rows = parseBulk(txt);
      if (!BI.rows.length) { toast('مفيش صفوف مفهومة في اللصق', true); return; }
      renderBulkPreview();
    });
    $('#bi-save').addEventListener('click', saveBulk);
  }

  async function saveBulk() {
    if (!BI.rows || !BI.rows.length) { toast('اعمل معاينة الأول', true); return; }
    var ready = BI.rows.filter(function (r) { return !r.errs.length; });
    if (!ready.length) { toast('مفيش صفوف جاهزة للحفظ — صلّح اللي فيه مشاكل', true); return; }
    var btn = $('#bi-save'); btn.disabled = true; btn.textContent = 'جارٍ الحفظ…';
    var masters = ready.map(function (r, i) {
      return {
        level: r.level, term: r.term, code: r.code,
        uni_code: r.uni, fac_code: r.fac, dept_code: r.dept,
        name: r.name, credits: r.credits, hours_theory: r.th, hours_practical: r.pr,
        grades: '100 / 50', assessment: [], sort: i
      };
    });
    var res = await q('gc_courses').insert(masters).select('id,name');
    if (res.error) { btn.disabled = false; btn.textContent = 'حفظ الصفوف الجاهزة'; toast('تعذّر الحفظ: ' + res.error.message, true); return; }
    var idByName = {};
    (res.data || []).forEach(function (m) { idByName[m.name] = m.id; });
    var offers = [];
    ready.forEach(function (r, i) {
      var cid = idByName[r.name];
      if (!cid) return;
      (r.units && r.units.length ? r.units : [r.unit]).forEach(function (uid) {
        offers.push({ course_id: cid, unit_id: uid, level: r.level, term: r.term, sections: 1, sort: i });
      });
    });
    var res2 = offers.length ? await q('gc_course_units').insert(offers) : { error: null };
    btn.disabled = false; btn.textContent = 'حفظ الصفوف الجاهزة';
    if (res2.error) { toast('اتحفظت المقررات لكن الربط بالوحدات فشل: ' + res2.error.message, true); return; }
    await loadCourses();
    closeDrawer();
    toast('تم حفظ ' + ready.length + ' مقررًا في ' + offers.length + ' وحدة');
    renderPlan();
  }

  document.addEventListener('click', function (e) {
    var t = e.target.closest('[data-act]');
    if (!t) return;
    var a = t.dataset.act;
    if (a === 'plan-new') openCourseEditor(null);
    if (a === 'plan-edit') openCourseEditor(t.dataset.id);
    if (a === 'plan-teachers') openTeachers(t.dataset.id);
    if (a === 'plan-save-teachers') saveTeachersFromCard(t);
    if (a === 'plan-term-set') { setTerm('plan', t.dataset.term); renderPlan(); return; }
    if (a === 'exam-term-set') { setTerm('exams', t.dataset.term); renderExams(); return; }
    if (a === 'plan-add-teacher') { addTeacherFromCard(t); return; }
    if (a === 'plan-del-teacher') { delTeacherFromCard(t); return; }
    if (a === 'plan-del') {
      var c = S.courses.filter(function (x) { return x.id === t.dataset.id; })[0];
      if (c) deleteCourse(c);
    }
    if (a === 'plan-print') printPlan(S.planLevel);
    if (a === 'plan-csv') exportPlanCSV();
    if (a === 'plan-word') exportPlanWord();
    if (a === 'plan-word-form') {
      var blob = buildPlanDocx();
      if (!blob) { toast('لا توجد مقررات للتصدير', true); return; }
      saveDocx('تشكيل-الخطة-الدراسية.docx', blob);
      toast('تم تصدير نموذج تشكيل الخطة');
    }
    if (a === 'plan-import') openBulkImport();
  });

  /* ================================================================
     PART 3 — تشكيلات الامتحانات
     ================================================================ */
  var ORDINALS = ['الأولى', 'الثانية', 'الثالثة', 'الرابعة', 'الخامسة', 'السادسة', 'السابعة', 'الثامنة', 'التاسعة', 'العاشرة',
    'الحادية عشرة', 'الثانية عشرة', 'الثالثة عشرة', 'الرابعة عشرة', 'الخامسة عشرة'];

  var FORMATION_TYPES = ['oral', 'practical', 'correctors', 'subject'];

  function examFor(c, type) {
    var cid = c.course_id || c.id;
    return S.exams.filter(function (e) {
      return e.unit_id === S.unit && e.exam_type === type && e.course_id === cid && e.level === c.level;
    })[0];
  }

  async function ensureExamFor(c, type) {
    var ex = examFor(c, type);
    if (ex) return ex.id;
    var r = await q('gc_exams').insert({
      unit_id: S.unit, term: c.term, title: c.name + ' — ' + EXAM_TYPES[type], exam_type: type,
      level: c.level, course_id: c.course_id || c.id, course_name: c.name,
      students_per_committee: 20, notes: ''
    }).select('id').single();
    if (r.error) { toast('تعذّر الإنشاء: ' + r.error.message, true); return null; }
    await loadExams();
    return r.data.id;
  }

  function examCourseCard(c) {
    var body = FORMATION_TYPES.map(function (t) {
      var ex = examFor(c, t);
      var comms = ex ? (S.committees || []).filter(function (k) { return k.exam_id === ex.id; }) : [];
      var list = comms.length
        ? '<ul class="ex-comm-list">' + comms.map(function (k) {
            var n = (S.cmembers || []).filter(function (m) { return m.committee_id === k.id; }).length;
            return '<li><button class="link-btn" data-act="exam-open" data-id="' + ex.id + '">' + esc(k.name) + '</button>' +
              ' <span class="mono">(' + n + ' عضو)</span></li>';
          }).join('') + '</ul>'
        : '<div class="ex-empty">لا توجد لجان بعد</div>';
      return '<div class="ex-type">' +
        '<div class="ex-type-h">' + esc(EXAM_TYPES[t]) + '</div>' + list +
        '<button class="btn btn-ghost btn-sm ex-add" data-act="exam-add" data-oid="' + c.id + '" data-type="' + t + '">إضافة لجنة</button>' +
        '</div>';
    }).join('');
    return '<div class="cc-card ex-course"><div class="cc-head"><b>' + esc(c.name) + '</b>' +
      '<div class="cc-meta mono">' + esc(c.code || '') + (c.code ? ' · ' : '') + esc(c.level || '') + ' · الترم ' + esc(c.term || '') + '</div></div>' +
      body + '</div>';
  }

  function renderExams() {
    var rows = S.courses.filter(function (c) { return c.unit_id === S.unit && c.term === currentTerm('exams'); }).slice().sort(function (a, b) {
      var li = LEVELS.indexOf(a.level) - LEVELS.indexOf(b.level);
      if (li) return li;
      return String(a.code || a.name).localeCompare(String(b.code || b.name), 'ar');
    });
    var html = termTabs('exams') + membersNotice('exams');
    if (!rows.length) {
      html += '<div class="empty"><div class="big">▣</div><h4>لا توجد مقررات في هذا الفصل</h4>' +
        '<p>مفيش مقررات مسجّلة للوحتك في الفصل الدراسي ده.</p></div>';
      $('#view').innerHTML = html;
      return;
    }
    var groups = {};
    rows.forEach(function (c) { (groups[c.level] = groups[c.level] || []).push(c); });
    LEVELS.forEach(function (lv) {
      if (!groups[lv]) return;
      html += '<div class="cc-group"><h3 class="cc-group-h">' + esc(lv) + ' <span class="mono">(' + groups[lv].length + ')</span></h3>' +
        groups[lv].map(examCourseCard).join('') + '</div>';
    });
    $('#view').innerHTML = html;
  }
  VIEWS.exams = renderExams;

  function openExamEditor(id) {
    var e = id ? S.exams.filter(function (x) { return x.id === id; })[0] : null;
    var lv = e ? e.level : LEVELS[0];
    function courseOpts(level, sel) {
      return '<option value="">— بدون ربط بمقرر —</option>' +
        S.courses.filter(function (c) { return c.level === level && c.unit_id === S.unit; }).map(function (c) {
          return '<option value="' + (c.course_id || c.id) + '"' + (sel === (c.course_id || c.id) ? ' selected' : '') + '>' + esc((c.code ? c.code + ' — ' : '') + c.name) + '</option>';
        }).join('');
    }
    var body = '<div class="form-grid">' +
      '<label class="fld full"><span>عنوان الامتحان</span><input id="e-title" value="' + esc(e ? e.title : '') + '" placeholder="مثال: امتحان نهاية الفصل — شفوي"></label>' +
      '<label class="fld"><span>نوع الامتحان</span><select id="e-type">' +
        Object.keys(EXAM_TYPES).map(function (k) { return '<option value="' + k + '"' + (e && e.exam_type === k ? ' selected' : '') + '>' + EXAM_TYPES[k] + '</option>'; }).join('') +
      '</select></label>' +
      '<label class="fld"><span>الفرقة</span><select id="e-level">' +
        LEVELS.map(function (l) { return '<option' + (l === lv ? ' selected' : '') + '>' + esc(l) + '</option>'; }).join('') +
      '</select></label>' +
      '<label class="fld full"><span>المقرر</span><select id="e-course">' + courseOpts(lv, e ? e.course_id : null) + '</select></label>' +
      '<label class="fld"><span>التاريخ</span><input id="e-date" type="date" value="' + esc(e && e.exam_date ? e.exam_date : isoDate()) + '"></label>' +
      '<label class="fld"><span>الوقت</span><input id="e-time" value="' + esc(e ? e.start_time : '') + '" placeholder="مثال: 10:00 ص"></label>' +
      '<label class="fld"><span>المكان</span><input id="e-place" value="' + esc(e ? e.place : '') + '" placeholder="مثال: صالة الجمباز"></label>' +
      '<label class="fld"><span>عدد الطلاب في اللجنة</span><input id="e-cap" type="number" min="1" value="' + num(e ? e.students_per_committee : 20) + '"></label>' +
      '<label class="fld"><span>الترم</span><select id="e-term">' + TERMS.map(function (t) { return '<option' + (e && e.term === t ? ' selected' : '') + '>' + esc(t) + '</option>'; }).join('') + '</select></label>' +
      '<label class="fld full"><span>ملاحظات</span><textarea id="e-notes" style="min-height:70px">' + esc(e ? e.notes : '') + '</textarea></label>' +
      '</div>';
    var foot = '<button class="btn btn-gold" id="e-save">حفظ</button><button class="btn btn-ghost" id="e-cancel">إلغاء</button>';
    openDrawer(e ? 'تعديل بيانات الامتحان' : 'امتحان جديد', body, foot);

    $('#e-level').addEventListener('change', function () {
      $('#e-course').innerHTML = courseOpts(this.value, null);
    });
    $('#e-cancel').addEventListener('click', closeDrawer);
    $('#e-save').addEventListener('click', async function () {
      var title = $('#e-title').value.trim();
      if (!title) { toast('اكتب عنوان الامتحان', true); return; }
      var cid = $('#e-course').value || null;
      var cname = '';
      if (cid) { var cc = S.courses.filter(function (x) { return (x.course_id || x.id) === cid; })[0]; cname = cc ? cc.name : ''; }
      var payload = {
        unit_id: S.unit, term: $('#e-term').value,
        title: title, exam_type: $('#e-type').value, level: $('#e-level').value,
        course_id: cid, course_name: cname,
        exam_date: $('#e-date').value || null, start_time: $('#e-time').value.trim(),
        place: $('#e-place').value.trim(), students_per_committee: num($('#e-cap').value) || 20,
        notes: $('#e-notes').value.trim()
      };
      var r = e ? await q('gc_exams').update(payload).eq('id', e.id) : await q('gc_exams').insert(payload).select().single();
      if (r.error) { toast('تعذّر الحفظ: ' + r.error.message, true); return; }
      await loadExams();
      closeDrawer();
      toast(e ? 'تم تحديث الامتحان' : 'تم إنشاء الامتحان');
      if (e) { go('exam', e.id); } else { go('exam', r.data.id); }
    });
  }

  async function deleteExam(id) {
    var e = S.exams.filter(function (x) { return x.id === id; })[0];
    if (!e || !confirmBox('حذف «' + e.title + '» وكل لجانه وطلابه نهائيًا؟')) return;
    var r = await q('gc_exams').delete().eq('id', id);
    if (r.error) { toast('تعذّر الحذف: ' + r.error.message, true); return; }
    await loadExams();
    toast('تم حذف الامتحان');
    go('exams');
  }

  /* ---------------- exam detail ---------------- */
  var X = { exam: null, committees: [], members: [], cstudents: [] };

  async function loadExamDetail(examId) {
    var er = await q('gc_exams').select('*').eq('id', examId).maybeSingle();
    if (er.error || !er.data) { toast('لم يُعثر على الامتحان', true); go('exams'); return false; }
    X.exam = er.data;
    var cr = await q('gc_committees').select('*').eq('exam_id', examId).order('sort').order('name');
    X.committees = cr.data || [];
    var ids = X.committees.map(function (c) { return c.id; });
    X.members = []; X.cstudents = [];
    if (ids.length) {
      var mr = await q('gc_committee_members').select('*').in('committee_id', ids).order('sort');
      X.members = mr.data || [];
      var sr = await q('gc_committee_students').select('*').in('committee_id', ids).order('sort');
      X.cstudents = sr.data || [];
    }
    return true;
  }

  async function renderExam(examId) {
    var ok = await loadExamDetail(examId);
    if (!ok) return;
    var e = X.exam;
    $('#page-title').textContent = e.title;
    $('#page-sub').textContent = (EXAM_TYPES[e.exam_type]) + ' — ' + (e.level || '') + (e.exam_date ? ' — ' + e.exam_date : '');
    $('#page-actions').innerHTML =
      '<button class="btn btn-ghost btn-sm" data-act="exam-back">رجوع</button>' +
      '<button class="btn btn-ghost btn-sm" data-act="exam-edit" data-id="' + e.id + '">تعديل البيانات</button>' +
      '<button class="btn btn-ghost btn-sm" data-act="exam-distribute">توزيع الطلاب</button>' +
      '<button class="btn btn-gold btn-sm" data-act="exam-add-committee">إضافة لجنة</button>' +
      '<button class="btn btn-ghost btn-sm" data-act="exam-print-all">طباعة الكشوف</button>' +
      '<button class="btn btn-gold btn-sm" data-act="exam-print-summary">الكشف العام</button>';

    var info = '<div class="card" style="margin-bottom:18px">' +
      '<div style="display:flex;flex-wrap:wrap;gap:10px 26px;font-size:13.5px">' +
        '<span>المقرر: <b>' + esc(e.course_name || '—') + '</b></span>' +
        '<span>الفرقة: <b>' + esc(e.level || '—') + '</b></span>' +
        '<span>التاريخ: <b>' + esc(arShort(e.exam_date)) + '</b></span>' +
        '<span>الوقت: <b>' + esc(e.start_time || '—') + '</b></span>' +
        '<span>المكان: <b>' + esc(e.place || '—') + '</b></span>' +
        '<span>اللجان: <b class="mono">' + X.committees.length + '</b></span>' +
        '<span>الطلاب الموزعون: <b class="mono">' + X.cstudents.length + '</b></span>' +
      '</div>' +
      (e.notes ? '<p class="hint" style="margin:12px 0 0;color:var(--muted);font-size:13px">' + nl2br(e.notes) + '</p>' : '') +
      '</div>';

    var comms = X.committees.map(function (c) {
      var mem = X.members.filter(function (m) { return m.committee_id === c.id; });
      var stu = X.cstudents.filter(function (s) { return s.committee_id === c.id; }).sort(function (a, b) {
        return String(a.seat_no || '').localeCompare(String(b.seat_no || ''), 'en', { numeric: true });
      });
      return '<div class="committee" data-cid="' + c.id + '">' +
        '<div class="committee-h"><div><h4>' + esc(c.name) + '</h4>' +
          '<div class="cell-sub">' + esc([c.day_date, c.start_time, c.place].filter(Boolean).join(' — ') || 'بدون تفاصيل') + '</div></div>' +
          '<div class="row-actions">' +
            '<button class="icon-btn" data-act="com-edit" data-id="' + c.id + '" title="تعديل اللجنة">✎</button>' +
            '<button class="icon-btn" data-act="com-print" data-id="' + c.id + '" title="طباعة كشف اللجنة">🖨</button>' +
            '<button class="icon-btn danger" data-act="com-del" data-id="' + c.id + '" title="حذف اللجنة">🗑</button>' +
          '</div></div>' +
        '<div class="committee-b">' +
          '<div><div class="mini-h">أعضاء اللجنة <button class="btn btn-ghost btn-sm" data-act="mem-add" data-id="' + c.id + '" style="margin-inline-start:auto">إضافة عضو</button></div>' +
            '<div class="members">' + (mem.length ? mem.map(function (m) {
              return '<span class="member">' + esc(m.name) + ' <span class="role">' + esc(m.role) + '</span>' +
                '<span class="rm" data-act="mem-del" data-id="' + m.id + '" title="حذف">✕</span></span>';
            }).join('') : '<span class="cell-sub">لم يُضف أعضاء بعد.</span>') + '</div></div>' +
          '<div><div class="mini-h">الطلاب (' + stu.length + ') ' +
            '<button class="btn btn-ghost btn-sm" data-act="stu-add" data-id="' + c.id + '" style="margin-inline-start:auto">+ طلاب</button></div>' +
            (stu.length ? '<div class="tbl-wrap"><table class="tbl"><thead><tr><th>م</th><th>الاسم</th><th>رقم الجلوس</th><th></th></tr></thead><tbody>' +
              stu.map(function (s, i) {
                return '<tr><td class="mono">' + (i + 1) + '</td><td>' + esc(s.name) + '</td><td class="mono">' + esc(s.seat_no || '—') + '</td>' +
                  '<td><div class="row-actions"><button class="icon-btn danger" data-act="cstu-del" data-id="' + s.id + '" title="حذف">✕</button></div></td></tr>';
              }).join('') + '</tbody></table></div>'
              : '<p class="cell-sub">لم يُوزَّع طلاب على هذه اللجنة.</p>') +
          '</div>' +
        '</div></div>';
    }).join('');

    $('#view').innerHTML = info + (X.committees.length ? comms :
      '<div class="empty"><div class="big">▣</div><h4>لا توجد لجان بعد</h4>' +
      '<p>أضف اللجان يدويًا، أو وزّع طلاب الفرقة تلقائيًا على عدد اللجان.</p>' +
      '<button class="btn btn-gold btn-sm" data-act="exam-distribute">توزيع الطلاب على اللجان</button></div>');
  }
  VIEWS.exam = renderExam;

  /* ---------------- committees: add / edit / distribute ---------------- */
  function openCommitteeEditor(id) {
    var c = id ? X.committees.filter(function (x) { return x.id === id; })[0] : null;
    var n = X.committees.length + 1;
    var body = '<div class="form-grid">' +
      '<label class="fld full"><span>اسم اللجنة (اختر من القائمة أو اكتب اسمًا جديدًا)</span>' +
        '<input id="k-name" list="committee-names" value="' + esc(c ? c.name : 'اللجنة ' + (ORDINALS[n - 1] || n)) + '">' +
        '<datalist id="committee-names">' + (S.committeeNames || []).map(function (x) { return '<option value="' + esc(x.name) + '"></option>'; }).join('') + '</datalist></label>' +
      '<label class="fld"><span>التاريخ</span><input id="k-date" type="date" value="' + esc(c && c.day_date ? c.day_date : (X.exam.exam_date || '')) + '"></label>' +
      '<label class="fld"><span>الوقت</span><input id="k-time" value="' + esc(c ? c.start_time : (X.exam.start_time || '')) + '"></label>' +
      '<label class="fld full"><span>المكان</span><input id="k-place" value="' + esc(c ? c.place : (X.exam.place || '')) + '"></label>' +
      '</div>';
    var foot = '<button class="btn btn-gold" id="k-save">حفظ</button><button class="btn btn-ghost" id="k-cancel">إلغاء</button>';
    openDrawer(c ? 'تعديل اللجنة' : 'لجنة جديدة', body, foot);
    $('#k-cancel').addEventListener('click', closeDrawer);
    $('#k-save').addEventListener('click', async function () {
      var payload = {
        exam_id: X.exam.id, name: $('#k-name').value.trim() || 'لجنة',
        day_date: $('#k-date').value || null, start_time: $('#k-time').value.trim(),
        place: $('#k-place').value.trim(), sort: c ? c.sort : X.committees.length
      };
      var r = c ? await q('gc_committees').update(payload).eq('id', c.id) : await q('gc_committees').insert(payload);
      if (r.error) { toast('تعذّر الحفظ: ' + r.error.message, true); return; }
      var known = (S.committeeNames || []).some(function (x) { return x.name.trim() === payload.name; });
      if (!known && payload.name) {
        var ins = await q('gc_committee_names').insert({ name: payload.name, sort: (S.committeeNames || []).length + 1 });
        if (!ins.error) await loadCommitteeNames();
      }
      closeDrawer(); toast('تم الحفظ');
      renderExam(X.exam.id);
    });
  }

  async function deleteCommittee(id) {
    var c = X.committees.filter(function (x) { return x.id === id; })[0];
    if (!c || !confirmBox('حذف «' + c.name + '» وطلابها وأعضائها؟')) return;
    var r = await q('gc_committees').delete().eq('id', id);
    if (r.error) { toast('تعذّر الحذف: ' + r.error.message, true); return; }
    toast('تم حذف اللجنة');
    renderExam(X.exam.id);
  }

  function openDistribute() {
    var pool = S.students.filter(function (s) { return s.level === X.exam.level && s.active !== false; });
    if (!pool.length) {
      toast('لا يوجد طلاب مسجلون في ' + X.exam.level + '. أضفهم من صفحة الطلاب أولًا.', true);
      return;
    }
    var cap = X.exam.students_per_committee || 20;
    var suggested = Math.max(1, Math.ceil(pool.length / cap));
    var body = '<p class="hint" style="color:var(--muted);font-size:13.5px;line-height:1.8">' +
      'عدد الطلاب المسجلين في <b>' + esc(X.exam.level) + '</b>: <b>' + pool.length + '</b>. ' +
      'سيتم توزيعهم بالترتيب (حسب رقم الجلوس) على عدد اللجان الذي تحدده.</p>' +
      '<div class="form-grid">' +
        '<label class="fld"><span>عدد اللجان</span><input id="d-n" type="number" min="1" value="' + suggested + '"></label>' +
        '<label class="fld"><span>طلاب لكل لجنة (تقريبي)</span><input id="d-cap" type="number" min="1" value="' + Math.ceil(pool.length / suggested) + '"></label>' +
        '<label class="fld full" style="display:flex;flex-direction:row;align-items:center;gap:8px">' +
          '<input id="d-clear" type="checkbox" checked style="width:auto"><span>حذف اللجان والطلاب الحاليين قبل التوزيع</span></label>' +
      '</div>';
    var foot = '<button class="btn btn-gold" id="d-go">توزيع</button><button class="btn btn-ghost" id="d-cancel">إلغاء</button>';
    openDrawer('توزيع الطلاب على اللجان', body, foot);
    $('#d-cancel').addEventListener('click', closeDrawer);
    $('#d-go').addEventListener('click', async function () {
      var n = Math.max(1, num($('#d-n').value));
      var clear = $('#d-clear').checked;
      var btn = $('#d-go'); btn.disabled = true; btn.textContent = 'جارٍ التوزيع…';
      try {
        if (clear) {
          await q('gc_committee_students').delete().in('committee_id', X.committees.map(function (c) { return c.id; }).concat(['00000000-0000-0000-0000-000000000000']));
          await q('gc_committees').delete().eq('exam_id', X.exam.id);
        }
        var existing = clear ? [] : X.committees;
        var toCreate = Math.max(0, n - existing.length);
        var base = existing.length;
        for (var i = 0; i < toCreate; i++) {
          var idx = base + i;
          await q('gc_committees').insert({
            exam_id: X.exam.id, name: 'اللجنة ' + (ORDINALS[idx] || (idx + 1)),
            day_date: X.exam.exam_date || null, start_time: X.exam.start_time || '',
            place: X.exam.place || '', sort: idx
          });
        }
        var cr = await q('gc_committees').select('*').eq('exam_id', X.exam.id).order('sort');
        var comms = cr.data || [];
        var per = Math.ceil(pool.length / comms.length);
        var rows = [];
        pool.sort(function (a, b) { return String(a.seat_no || '').localeCompare(String(b.seat_no || ''), 'en', { numeric: true }); });
        pool.forEach(function (s, i) {
          var ci = Math.min(comms.length - 1, Math.floor(i / per));
          rows.push({ committee_id: comms[ci].id, student_id: s.id, name: s.name, seat_no: s.seat_no || '', sort: i });
        });
        if (rows.length) {
          var ins = await q('gc_committee_students').insert(rows);
          if (ins.error) throw ins.error;
        }
        closeDrawer(); toast('تم توزيع ' + rows.length + ' طالبًا على ' + comms.length + ' لجنة');
        renderExam(X.exam.id);
      } catch (ex) {
        toast('تعذّر التوزيع: ' + (ex.message || ex), true);
        btn.disabled = false; btn.textContent = 'توزيع';
      }
    });
  }

  function openMemberPicker(committeeId) {
    var pool = unitMembers('exams');
    if (!pool.length) {
      toast('مفيش أعضاء مسجّلين في الوحدة دي أو مش مسموح لهم بالتشكيلات — حدّد العضوية من «أعضاء القسم»', true);
      return;
    }
    var body = '<label class="fld"><span>العضو</span><select id="m-staff">' +
      pool.map(function (s) {
        return '<option value="' + s.id + '">' + esc(memberLabel(s)) + '</option>';
      }).join('') + '</select></label>' +
      '<label class="fld"><span>الدور في اللجنة</span><select id="m-role">' +
        MEMBER_ROLES.map(function (r) { return '<option>' + esc(r) + '</option>'; }).join('') +
      '</select></label>' +
      '<label class="fld"><span>عدد الجلسات</span><input id="m-sessions" type="number" min="0" value="0"></label>' +
      '<label class="fld"><span>أو اكتب اسمًا غير مسجل</span><input id="m-free" placeholder="الاسم والدرجة العلمية"></label>';
    var foot = '<button class="btn btn-gold" id="m-save">إضافة</button><button class="btn btn-ghost" id="m-cancel">إلغاء</button>';
    openDrawer('إضافة عضو للجنة', body, foot);
    $('#m-cancel').addEventListener('click', closeDrawer);
    $('#m-save').addEventListener('click', async function () {
      var free = $('#m-free').value.trim();
      var sid = $('#m-staff').value;
      var st = S.members.filter(function (s) { return s.id === sid; })[0] || {};
      var payload = {
        committee_id: committeeId,
        staff_id: free ? null : sid,
        name: free || (st.name || ''),
        title: free ? '' : (st.title || ''),
        role: $('#m-role').value,
        sessions: num($('#m-sessions').value) || 0,
        sort: X.members.filter(function (m) { return m.committee_id === committeeId; }).length
      };
      if (!payload.name) { toast('اختر عضوًا', true); return; }
      var r = await q('gc_committee_members').insert(payload);
      if (r.error) { toast('تعذّر الإضافة: ' + r.error.message, true); return; }
      closeDrawer(); toast('تمت إضافة العضو');
      renderExam(X.exam.id);
    });
  }

  function openStudentPicker(committeeId) {
    var pool = S.students.filter(function (s) { return s.level === X.exam.level && s.active !== false; });
    var assigned = {};
    X.cstudents.forEach(function (s) { if (s.student_id) assigned[s.student_id] = true; });
    var body = '<input class="search" id="s-q" placeholder="ابحث بالاسم أو رقم الجلوس…">' +
      '<div id="s-list" style="max-height:52vh;overflow:auto;margin-top:10px">' +
      pool.map(function (s) {
        return '<label style="display:flex;gap:10px;align-items:center;padding:8px 6px;border-bottom:1px solid var(--line-soft)">' +
          '<input type="checkbox" class="s-ck" value="' + s.id + '"' + (assigned[s.id] ? ' checked disabled' : '') + ' style="width:auto">' +
          '<span>' + esc(s.name) + '</span>' +
          '<span class="cell-sub mono" style="margin-inline-start:auto">' + esc(s.seat_no || '') + '</span>' +
          (assigned[s.id] ? '<span class="badge b-soft">موزَّع</span>' : '') + '</label>';
      }).join('') + '</div>';
    var foot = '<button class="btn btn-gold" id="s-save">إضافة المحددين</button><button class="btn btn-ghost" id="s-cancel">إلغاء</button>';
    openDrawer('إضافة طلاب للجنة', body, foot);
    $('#s-q').addEventListener('input', function () {
      var v = this.value.trim();
      $$('#s-list label').forEach(function (l) { l.style.display = l.textContent.indexOf(v) > -1 ? '' : 'none'; });
    });
    $('#s-cancel').addEventListener('click', closeDrawer);
    $('#s-save').addEventListener('click', async function () {
      var ids = $$('.s-ck:checked:not([disabled])').map(function (c) { return c.value; });
      if (!ids.length) { toast('لم تحدد طلابًا', true); return; }
      var rows = ids.map(function (id, i) {
        var s = S.students.filter(function (x) { return x.id === id; })[0];
        return { committee_id: committeeId, student_id: id, name: s.name, seat_no: s.seat_no || '', sort: i };
      });
      var r = await q('gc_committee_students').insert(rows);
      if (r.error) { toast('تعذّرت الإضافة: ' + r.error.message, true); return; }
      closeDrawer(); toast('تمت إضافة ' + rows.length + ' طالبًا');
      renderExam(X.exam.id);
    });
  }

  /* ---------------- exam printouts ---------------- */
  function examInfoTable(extra) {
    var e = X.exam;
    return '<table class="p-info"><tr>' +
      '<td class="k">المقرر</td><td>' + esc(e.course_name || '—') + '</td>' +
      '<td class="k">الفرقة</td><td>' + esc(e.level || '—') + '</td></tr><tr>' +
      '<td class="k">نوع الامتحان</td><td>' + esc(EXAM_TYPES[e.exam_type]) + '</td>' +
      '<td class="k">التاريخ</td><td>' + esc(e.exam_date || '—') + '</td></tr><tr>' +
      '<td class="k">الوقت</td><td>' + esc(e.start_time || '—') + '</td>' +
      '<td class="k">المكان</td><td>' + esc(e.place || '—') + '</td></tr>' +
      (extra ? extra : '') + '</table>';
  }

  function officialHeader(subjectLine, examType) {
    var s = S.settings || {};
    if (examType === 'correctors') {
      return printHead() +
        '<div class="p-title">بيان</div>' +
        '<div class="p-sub">بتشكيل لجان المصححين وواضعي الأسئلة لمواد القسم</div>' +
        '<div class="p-sub">' + esc(subjectLine) + '</div>';
    }
    if (examType === 'subject') {
      return printHead() +
        '<div class="p-title">تشكيل لجنة المادة</div>' +
        '<div class="p-sub">' + esc(subjectLine) + '</div>';
    }
    return printHead() +
      '<div class="p-sub" style="font-weight:700">' + esc(s.office || 'مكتب وكيل الكلية لشئون التعليم والطلاب') + '</div>' +
      '<div class="p-sub">قــــرار (        ) بتاريخ   /   / 20   م</div>' +
      '<div class="p-sub">بشأن ' + esc(subjectLine) + '</div>' +
      '<div class="p-note" style="text-align:justify;font-size:11.5px;line-height:1.9">' + esc(s.decision_preamble || '') + '</div>' +
      '<div class="p-title" style="margin:6px 0">قـــررنــــا</div>' +
      '<div class="p-note"><b>مادة (1):</b> ' + esc(s.decision_article || '') + '</div>';
  }

  function committeeSheet(c) {
    var mem = X.members.filter(function (m) { return m.committee_id === c.id; });
    var stu = X.cstudents.filter(function (s) { return s.committee_id === c.id; }).sort(function (a, b) {
      return String(a.seat_no || '').localeCompare(String(b.seat_no || ''), 'en', { numeric: true });
    });
    var s = S.settings;
    var head = officialHeader(X.exam.title + ' — ' + (X.exam.level || '') + (X.exam.term ? ' — الترم ' + X.exam.term : ''), X.exam.exam_type) +
      '<div class="p-title">كشف لجنة ' + esc(EXAM_TYPES[X.exam.exam_type] || '') + '</div>' +
      '<div class="p-sub">' + esc(c.name) + '</div>';
    var info = examInfoTable('<tr><td class="k">اللجنة</td><td>' + esc(c.name) + '</td>' +
      '<td class="k">عدد الطلاب</td><td>' + stu.length + '</td></tr>');
    var members = '<table class="p-tbl"><thead><tr><th style="width:40px">م</th><th>الاسم</th><th style="width:140px">الدرجة العلمية</th><th style="width:120px">الدور</th><th style="width:80px">عدد الجلسات</th><th style="width:110px">التوقيع</th></tr></thead><tbody>' +
      (mem.length ? mem.map(function (m, i) {
        return '<tr><td class="c">' + (i + 1) + '</td><td>' + esc(m.name) + '</td><td>' + esc(m.title || '') + '</td><td>' + esc(m.role) + '</td>' +
          '<td class="c">' + (m.sessions ? num(m.sessions) : '') + '</td><td></td></tr>';
      }).join('') : '<tr><td class="c">1</td><td></td><td></td><td></td><td></td><td></td></tr>') +
      '</tbody></table>';
    var students = '<table class="p-tbl"><thead><tr><th style="width:38px">م</th><th>اسم الطالب</th><th style="width:90px">رقم الجلوس</th>' +
      (X.exam.exam_type === 'oral' || X.exam.exam_type === 'practical' ? '<th style="width:80px">الدرجة</th>' : '') +
      '<th style="width:120px">توقيع الطالب</th></tr></thead><tbody>' +
      (stu.length ? stu.map(function (x, i) {
        return '<tr><td class="c">' + (i + 1) + '</td><td>' + esc(x.name) + '</td><td class="c">' + esc(x.seat_no || '') + '</td>' +
          (X.exam.exam_type === 'oral' || X.exam.exam_type === 'practical' ? '<td></td>' : '') + '<td></td></tr>';
      }).join('') : '<tr><td colspan="4" class="c">لا يوجد طلاب</td></tr>') +
      '</tbody></table>';
    return '<div class="p-doc">' + head + info + members + students +
      '<div class="p-sign">' +
        '<div><div class="ln">رئيس اللجنة</div></div>' +
        '<div><div class="ln">عضو اللجنة</div></div>' +
        '<div><div class="ln">' + esc(s.head_title || 'رئيس القسم') + '</div><div>' + esc(s.head_name || '') + '</div></div>' +
      '</div>' +
      '<div class="p-foot"><span>' + esc(s.department || '') + '</span><span>عدد الطلاب: ' + stu.length + '</span></div>' +
      '</div>';
  }

  function printCommittee(id) {
    var c = X.committees.filter(function (x) { return x.id === id; })[0];
    if (!c) return;
    doPrint(committeeSheet(c));
  }

  function printAllCommittees() {
    if (!X.committees.length) { toast('لا توجد لجان لطباعتها', true); return; }
    doPrint(X.committees.map(function (c) { return committeeSheet(c); }).join('<div class="p-break"></div>'));
  }

  function printSummary() {
    var e = X.exam, s = S.settings;
    var rows = X.committees.map(function (c, i) {
      var mem = X.members.filter(function (m) { return m.committee_id === c.id; });
      var chair = mem.filter(function (m) { return m.role === 'رئيس اللجنة'; })[0] || mem[0];
      var others = mem.filter(function (m) { return m !== chair; }).map(function (m) { return m.name; }).join('، ');
      var n = X.cstudents.filter(function (x) { return x.committee_id === c.id; }).length;
      return '<tr><td class="c">' + (i + 1) + '</td><td>' + esc(c.name) + '</td>' +
        '<td>' + esc(chair ? chair.name : '—') + '</td><td>' + esc(others || '—') + '</td>' +
        '<td class="c">' + esc(c.day_date || e.exam_date || '') + '</td><td class="c">' + esc(c.start_time || e.start_time || '') + '</td>' +
        '<td>' + esc(c.place || e.place || '') + '</td><td class="c">' + n + '</td></tr>';
    }).join('');
    var html = '<div class="p-doc">' + printHead() +
      '<div class="p-title">كشف عام بتشكيل لجان الامتحان ' + esc(EXAM_TYPES[e.exam_type]) + '</div>' +
      '<div class="p-sub">' + esc(e.title) + ' — ' + esc(e.level || '') + '</div>' +
      examInfoTable() +
      '<table class="p-tbl"><thead><tr><th style="width:34px">م</th><th>اللجنة</th><th>رئيس اللجنة</th><th>الأعضاء</th>' +
      '<th style="width:80px">التاريخ</th><th style="width:60px">الوقت</th><th style="width:100px">المكان</th><th style="width:52px">عدد الطلاب</th></tr></thead>' +
      '<tbody>' + (rows || '<tr><td colspan="8" class="c">لا توجد لجان</td></tr>') + '</tbody></table>' +
      '<div class="p-sign"><div><div class="ln">' + esc(s.head_title || 'رئيس مجلس القسم') + '</div><div>' + esc(s.head_name || '') + '</div></div></div>' +
      '<div class="p-foot"><span>' + esc(s.department || '') + '</span><span>عدد اللجان: ' + X.committees.length + ' — عدد الطلاب: ' + X.cstudents.length + '</span></div>' +
      '</div>';
    doPrint(html);
  }

  function exportCommitteesCSV() {
    var rows = [['اللجنة', 'الاسم', 'رقم الجلوس', 'الأعضاء']];
    X.committees.forEach(function (c) {
      var mem = X.members.filter(function (m) { return m.committee_id === c.id; }).map(function (m) { return m.name + ' (' + m.role + ')'; }).join(' | ');
      var stu = X.cstudents.filter(function (s) { return s.committee_id === c.id; });
      if (!stu.length) rows.push([c.name, '', '', mem]);
      stu.forEach(function (s) { rows.push([c.name, s.name, s.seat_no || '', mem]); });
    });
    download('تشكيل-اللجان-' + (X.exam.exam_date || '') + '.csv', 'text/csv;charset=utf-8', toCSV(rows));
    toast('تم التصدير');
  }

  /* ---------------- students ---------------- */
  function renderStudents() {
    var qq = S.studQuery.trim();
    var pool = S.students.filter(function (s) {
      return s.level === S.studLevel && (!qq || s.name.indexOf(qq) > -1 || String(s.seat_no || '').indexOf(qq) > -1);
    });
    var counts = {};
    S.students.forEach(function (s) { counts[s.level] = (counts[s.level] || 0) + 1; });
    var html = '<div class="toolbar">' +
      '<select class="mini" id="st-level">' + LEVELS.map(function (l) {
        return '<option value="' + esc(l) + '"' + (S.studLevel === l ? ' selected' : '') + '>' + esc(l) + ' (' + (counts[l] || 0) + ')</option>';
      }).join('') + '</select>' +
      '<input class="search grow" id="st-q" placeholder="ابحث بالاسم أو رقم الجلوس…" value="' + esc(S.studQuery) + '">' +
      '<button class="btn btn-ghost btn-sm" data-act="st-csv">تصدير Excel</button>' +
      '<button class="btn btn-gold btn-sm" data-act="st-add">+ إضافة طلاب</button>' +
      '</div>';
    if (!pool.length) {
      html += '<div class="empty"><div class="big">◍</div><h4>لا يوجد طلاب في ' + esc(S.studLevel) + '</h4>' +
        '<p>أضف القائمة مرة واحدة (اسم في كل سطر) ثم استخدمها في توزيع لجان الامتحانات.</p>' +
        '<button class="btn btn-gold btn-sm" data-act="st-add">إضافة طلاب</button></div>';
    } else {
      html += '<div class="card" style="padding:0;overflow:hidden"><div class="tbl-wrap"><table class="tbl"><thead><tr>' +
        '<th style="width:50px">م</th><th>الاسم</th><th style="width:130px">رقم الجلوس</th><th style="width:110px">المجموعة</th><th style="width:90px"></th>' +
        '</tr></thead><tbody>' + pool.map(function (s, i) {
          return '<tr><td class="mono">' + (i + 1) + '</td><td>' + esc(s.name) + '</td>' +
            '<td class="mono">' + esc(s.seat_no || '—') + '</td><td>' + esc(s.section || '—') + '</td>' +
            '<td><div class="row-actions"><button class="icon-btn" data-act="st-edit" data-id="' + s.id + '" title="تعديل">✎</button>' +
            '<button class="icon-btn danger" data-act="st-del" data-id="' + s.id + '" title="حذف">🗑</button></div></td></tr>';
        }).join('') + '</tbody></table></div></div>';
    }
    $('#view').innerHTML = html;
    $('#st-level').addEventListener('change', function () { S.studLevel = this.value; renderStudents(); });
    $('#st-q').addEventListener('input', function () {
      S.studQuery = this.value;
      clearTimeout(renderStudents._t);
      renderStudents._t = setTimeout(function () { renderStudents(); $('#st-q').focus(); }, 250);
    });
  }
  VIEWS.students = renderStudents;

  function openStudentAdd() {
    var body = '<p class="hint" style="color:var(--muted);font-size:13px;line-height:1.8">اكتب الأسماء، اسم في كل سطر. ' +
      'يمكنك إضافة رقم الجلوس بعد الاسم بفاصلة: <span class="mono">أحمد محمد, 101</span>. ' +
      'إن لم تكتب أرقام جلوس سيتم ترقيمهم تلقائيًا من الرقم الذي تحدده.</p>' +
      '<div class="form-grid">' +
        '<label class="fld"><span>الفرقة</span><select id="sa-level">' +
          LEVELS.map(function (l) { return '<option' + (l === S.studLevel ? ' selected' : '') + '>' + esc(l) + '</option>'; }).join('') +
        '</select></label>' +
        '<label class="fld"><span>بداية الترقيم التلقائي</span><input id="sa-start" type="number" min="1" value="' + ((S.students.filter(function (s) { return s.level === S.studLevel; }).length) + 1) + '"></label>' +
        '<label class="fld full"><span>الأسماء</span><textarea id="sa-names" style="min-height:200px" placeholder="اسم الطالب في كل سطر…"></textarea></label>' +
      '</div>';
    var foot = '<button class="btn btn-gold" id="sa-save">إضافة</button><button class="btn btn-ghost" id="sa-cancel">إلغاء</button>';
    openDrawer('إضافة طلاب', body, foot);
    $('#sa-cancel').addEventListener('click', closeDrawer);
    $('#sa-save').addEventListener('click', async function () {
      var level = $('#sa-level').value;
      var start = num($('#sa-start').value) || 1;
      var lines = $('#sa-names').value.split('\n').map(function (l) { return l.trim(); }).filter(Boolean);
      if (!lines.length) { toast('لم تكتب أسماء', true); return; }
      var rows = lines.map(function (line, i) {
        var parts = line.split(/[,،\t]/).map(function (p) { return p.trim(); });
        var name = parts[0];
        var seat = parts[1] || String(start + i);
        return { level: level, name: name, seat_no: seat, active: true };
      });
      var r = await q('gc_students').insert(rows);
      if (r.error) { toast('تعذّرت الإضافة: ' + r.error.message, true); return; }
      await loadStudents();
      closeDrawer(); toast('تمت إضافة ' + rows.length + ' طالبًا');
      S.studLevel = level; renderStudents();
    });
  }

  function openStudentEdit(id) {
    var s = S.students.filter(function (x) { return x.id === id; })[0];
    if (!s) return;
    var body = '<div class="form-grid">' +
      '<label class="fld full"><span>الاسم</span><input id="se-name" value="' + esc(s.name) + '"></label>' +
      '<label class="fld"><span>رقم الجلوس</span><input id="se-seat" value="' + esc(s.seat_no || '') + '"></label>' +
      '<label class="fld"><span>المجموعة</span><input id="se-sec" value="' + esc(s.section || '') + '"></label>' +
      '<label class="fld full"><span>الفرقة</span><select id="se-level">' +
        LEVELS.map(function (l) { return '<option' + (l === s.level ? ' selected' : '') + '>' + esc(l) + '</option>'; }).join('') +
      '</select></label></div>';
    var foot = '<button class="btn btn-gold" id="se-save">حفظ</button><button class="btn btn-ghost" id="se-cancel">إلغاء</button>';
    openDrawer('تعديل بيانات الطالب', body, foot);
    $('#se-cancel').addEventListener('click', closeDrawer);
    $('#se-save').addEventListener('click', async function () {
      var r = await q('gc_students').update({
        name: $('#se-name').value.trim(), seat_no: $('#se-seat').value.trim(),
        section: $('#se-sec').value.trim(), level: $('#se-level').value
      }).eq('id', id);
      if (r.error) { toast('تعذّر الحفظ: ' + r.error.message, true); return; }
      await loadStudents(); closeDrawer(); toast('تم الحفظ'); renderStudents();
    });
  }

  async function deleteStudent(id) {
    var s = S.students.filter(function (x) { return x.id === id; })[0];
    if (!s || !confirmBox('حذف الطالب «' + s.name + '»؟')) return;
    var r = await q('gc_students').delete().eq('id', id);
    if (r.error) { toast('تعذّر الحذف: ' + r.error.message, true); return; }
    await loadStudents(); toast('تم الحذف'); renderStudents();
  }

  function exportStudentsCSV() {
    var rows = [['الفرقة', 'الاسم', 'رقم الجلوس', 'المجموعة']];
    S.students.forEach(function (s) { rows.push([s.level, s.name, s.seat_no, s.section]); });
    download('قوائم-الطلاب.csv', 'text/csv;charset=utf-8', toCSV(rows));
    toast('تم التصدير');
  }

  /* ---------------- staff ---------------- */
  function renderStaff() {
    var html = '<div class="toolbar">' +
      '<span class="hint" style="color:var(--muted);font-size:13px">' + S.staff.length + ' عضو</span><span class="grow"></span>' +
      '<button class="btn btn-gold btn-sm" data-act="sf-new">+ عضو جديد</button></div>';
    if (!S.staff.length) {
      html += '<div class="empty"><div class="big">✦</div><h4>لا يوجد أعضاء مسجلون</h4>' +
        '<p>سجّل أعضاء هيئة التدريس والهيئة المعاونة مرة واحدة، ثم اخترهم عند تكوين لجان الامتحانات.</p>' +
        '<button class="btn btn-gold btn-sm" data-act="sf-new">إضافة عضو</button></div>';
    } else {
      html += '<div class="card" style="padding:0;overflow:hidden"><div class="tbl-wrap"><table class="tbl"><thead><tr>' +
        '<th style="width:50px">م</th><th>الاسم</th><th>الدرجة العلمية</th><th>الصفة</th><th>الهاتف</th><th style="width:90px"></th>' +
        '</tr></thead><tbody>' + S.staff.map(function (s, i) {
          return '<tr><td class="mono">' + (i + 1) + '</td><td class="cell-main">' + esc(s.name) + '</td>' +
            '<td>' + esc(s.title || '—') + '</td><td>' + esc(s.role || '—') + '</td>' +
            '<td class="mono">' + esc(s.phone || '—') + '</td>' +
            '<td><div class="row-actions"><button class="icon-btn" data-act="sf-edit" data-id="' + s.id + '" title="تعديل">✎</button>' +
            '<button class="icon-btn danger" data-act="sf-del" data-id="' + s.id + '" title="حذف">🗑</button></div></td></tr>';
        }).join('') + '</tbody></table></div></div>';
    }
    $('#view').innerHTML = html;
  }
  VIEWS.staff = renderStaff;

  function openStaffEditor(id) {
    var s = id ? S.staff.filter(function (x) { return x.id === id; })[0] : null;
    var body = '<div class="form-grid">' +
      '<label class="fld full"><span>الاسم</span><input id="sf-name" value="' + esc(s ? s.name : '') + '" placeholder="أ.د / د. / م. اسم العضو"></label>' +
      '<label class="fld"><span>الدرجة العلمية</span><input id="sf-title" value="' + esc(s ? s.title : '') + '" placeholder="أستاذ / أستاذ مساعد / مدرس / معيد"></label>' +
      '<label class="fld"><span>الصفة</span><input id="sf-role" value="' + esc(s ? s.role : '') + '" placeholder="رئيس القسم / مقرر اللجنة العلمية"></label>' +
      '<label class="fld full"><span>الهاتف</span><input id="sf-phone" value="' + esc(s ? s.phone : '') + '"></label></div>';
    var foot = '<button class="btn btn-gold" id="sf-save">حفظ</button><button class="btn btn-ghost" id="sf-cancel">إلغاء</button>';
    openDrawer(s ? 'تعديل عضو' : 'عضو جديد', body, foot);
    $('#sf-cancel').addEventListener('click', closeDrawer);
    $('#sf-save').addEventListener('click', async function () {
      var payload = {
        name: $('#sf-name').value.trim(), title: $('#sf-title').value.trim(),
        role: $('#sf-role').value.trim(), phone: $('#sf-phone').value.trim()
      };
      if (!payload.name) { toast('اكتب اسم العضو', true); return; }
      var r = s ? await q('gc_staff').update(payload).eq('id', s.id) : await q('gc_staff').insert(payload);
      if (r.error) { toast('تعذّر الحفظ: ' + r.error.message, true); return; }
      await loadStaff(); closeDrawer(); toast('تم الحفظ'); renderStaff();
    });
  }

  async function deleteStaff(id) {
    var s = S.staff.filter(function (x) { return x.id === id; })[0];
    if (!s || !confirmBox('حذف «' + s.name + '» من قائمة الأعضاء؟')) return;
    var r = await q('gc_staff').delete().eq('id', id);
    if (r.error) { toast('تعذّر الحذف: ' + r.error.message, true); return; }
    await loadStaff(); toast('تم الحذف'); renderStaff();
  }

  /* ---------------- settings / account ---------------- */
  async function renderSettings() {
    var me = S.me || {};
    var isAdmin = me.role === 'admin';
    var st = S.settings;
    var html = '<div class="grid-2">' +
      '<div class="card"><div class="card-h"><h3>بيانات الحساب</h3></div>' +
        '<div class="form-grid">' +
          '<label class="fld"><span>الاسم المعروض</span><input id="me-name" value="' + esc(me.display_name || '') + '"></label>' +
          '<label class="fld"><span>اسم المستخدم</span><input value="' + esc(me.username || '') + '" disabled></label>' +
          '<label class="fld full"><span>البريد/المعرّف</span><input value="' + esc(S.email || '') + '" disabled></label>' +
        '</div>' +
        '<button class="btn btn-gold btn-sm" id="me-save" style="margin-top:12px">حفظ الاسم</button>' +
      '</div>' +
      '<div class="card"><div class="card-h"><h3>تغيير كلمة المرور</h3></div>' +
        '<div class="form-grid">' +
          '<label class="fld full"><span>كلمة المرور الجديدة</span><input id="pw-new" type="password" autocomplete="new-password"></label>' +
          '<label class="fld full"><span>تأكيد كلمة المرور</span><input id="pw-new2" type="password" autocomplete="new-password"></label>' +
        '</div>' +
        '<button class="btn btn-gold btn-sm" id="pw-save" style="margin-top:12px">تغيير كلمة المرور</button>' +
        '<p class="hint" style="font-size:12px;color:var(--muted);margin-top:10px">8 أحرف على الأقل.</p>' +
      '</div>' +
    '</div>';

    if (isAdmin) {
      html += '<div class="card" style="margin-top:18px"><div class="card-h"><h3>ترويسة المطبوعات</h3>' +
        '<span class="hint">تظهر أعلى كل كشف وخطة تُطبع من الموقع</span></div>' +
        '<div class="form-grid">' +
          '<label class="fld"><span>الجامعة</span><input id="set-univ" value="' + esc(st.university || '') + '"></label>' +
          '<label class="fld"><span>الكلية</span><input id="set-fac" value="' + esc(st.faculty || '') + '"></label>' +
          '<label class="fld full"><span>القسم</span><input id="set-dept" value="' + esc(st.department || '') + '"></label>' +
          '<label class="fld"><span>اسم رئيس القسم</span><input id="set-head" value="' + esc(st.head_name || '') + '" placeholder="أ.د/ ..."></label>' +
          '<label class="fld"><span>الصفة</span><input id="set-headtitle" value="' + esc(st.head_title || '') + '"></label>' +
          '<label class="fld"><span>وكيل الكلية لشئون التعليم والطلاب</span><input id="set-vice" value="' + esc(st.vice_dean || '') + '"></label>' +
          '<label class="fld"><span>عميد الكلية</span><input id="set-dean" value="' + esc(st.dean || '') + '"></label>' +
        '</div>' +
        '<button class="btn btn-gold btn-sm" id="set-save" style="margin-top:12px">حفظ الترويسة</button></div>';

      html += '<div class="card" style="margin-top:18px"><div class="card-h"><h3>حسابات الموقع</h3>' +
        '<span class="hint">لإضافة أعضاء المجلس بحساباتهم لاحقًا</span></div>' +
        '<div id="users-box"><p class="cell-sub">جارٍ التحميل…</p></div>' +
        '<div class="form-grid" style="margin-top:16px">' +
          '<label class="fld"><span>الاسم</span><input id="u-name" placeholder="د/ ..."></label>' +
          '<label class="fld"><span>اسم المستخدم</span><input id="u-user" placeholder="مثال: amany"></label>' +
          '<label class="fld"><span>البريد</span><input id="u-email" placeholder="name@council.local"></label>' +
          '<label class="fld"><span>كلمة المرور المؤقتة</span><input id="u-pass" placeholder="8 أحرف على الأقل"></label>' +
          '<label class="fld full"><span>الصلاحية</span><select id="u-role"><option value="member">عضو</option><option value="admin">مدير</option></select></label>' +
        '</div>' +
        '<button class="btn btn-gold btn-sm" id="u-add" style="margin-top:12px">إضافة حساب</button></div>';
    }
    $('#view').innerHTML = html;

    $('#me-save').addEventListener('click', async function () {
      var r = await q('gc_users').update({ display_name: $('#me-name').value.trim() }).eq('id', S.me.id);
      if (r.error) { toast('تعذّر الحفظ', true); return; }
      S.me.display_name = $('#me-name').value.trim();
      $('#who-name').textContent = S.me.display_name;
      toast('تم حفظ الاسم');
    });

    $('#pw-save').addEventListener('click', async function () {
      var a = $('#pw-new').value, b = $('#pw-new2').value;
      if (a.length < 8) { toast('كلمة المرور قصيرة (8 أحرف على الأقل)', true); return; }
      if (a !== b) { toast('كلمتا المرور غير متطابقتين', true); return; }
      var r = await sb.auth.updateUser({ password: a });
      if (r.error) { toast('تعذّر التغيير: ' + r.error.message, true); return; }
      $('#pw-new').value = ''; $('#pw-new2').value = '';
      toast('تم تغيير كلمة المرور');
    });

    if (isAdmin) {
      $('#set-save').addEventListener('click', async function () {
        var rows = [
          { key: 'university', value: $('#set-univ').value.trim() },
          { key: 'faculty', value: $('#set-fac').value.trim() },
          { key: 'department', value: $('#set-dept').value.trim() },
          { key: 'head_name', value: $('#set-head').value.trim() },
          { key: 'head_title', value: $('#set-headtitle').value.trim() },
          { key: 'vice_dean', value: $('#set-vice').value.trim() },
          { key: 'dean', value: $('#set-dean').value.trim() }
        ];
        var r = await q('gc_settings').upsert(rows);
        if (r.error) { toast('تعذّر الحفظ: ' + r.error.message, true); return; }
        await loadSettings(); applyBrand(); toast('تم حفظ الترويسة');
      });

      $('#u-add').addEventListener('click', async function () {
        var email = $('#u-email').value.trim(), user = $('#u-user').value.trim();
        var name = $('#u-name').value.trim(), pass = $('#u-pass').value;
        if (!email || !user || !pass) { toast('املأ البريد واسم المستخدم وكلمة المرور', true); return; }
        if (pass.length < 8) { toast('كلمة المرور قصيرة', true); return; }
        var r = await sb.rpc('gc_admin_create_user', {
          p_email: email, p_password: pass, p_username: user, p_name: name, p_role: $('#u-role').value
        });
        if (r.error) { toast('تعذّرت الإضافة: ' + r.error.message, true); return; }
        if (r.data && r.data.ok === false) { toast('تعذّرت الإضافة: ' + r.data.error, true); return; }
        toast('تم إنشاء الحساب');
        ['#u-name', '#u-user', '#u-email', '#u-pass'].forEach(function (s) { $(s).value = ''; });
        loadUsersBox();
      });

      loadUsersBox();
    }
  }
  VIEWS.settings = renderSettings;

  async function loadUsersBox() {
    var r = await q('gc_users').select('*').order('created_at');
    var box = $('#users-box');
    if (!box) return;
    if (r.error) { box.innerHTML = '<p class="cell-sub">تعذّر تحميل الحسابات.</p>'; return; }
    box.innerHTML = '<div class="tbl-wrap"><table class="tbl"><thead><tr><th>الاسم</th><th>اسم المستخدم</th><th>الصلاحية</th></tr></thead><tbody>' +
      (r.data || []).map(function (u) {
        return '<tr><td class="cell-main">' + esc(u.display_name || '—') + '</td><td class="mono">' + esc(u.username || '—') + '</td>' +
          '<td><span class="badge ' + (u.role === 'admin' ? 'b-practical' : 'b-soft') + '">' + (u.role === 'admin' ? 'مدير' : 'عضو') + '</span></td></tr>';
      }).join('') + '</tbody></table></div>';
  }

  /* ---------------- global actions ---------------- */
  document.addEventListener('click', function (e) {
    var t = e.target.closest('[data-act]');
    if (!t) return;
    var a = t.dataset.act, id = t.dataset.id;
    switch (a) {
      case 'exam-new': openExamEditor(null); break;
      case 'exam-open': go('exam', id); break;
      case 'exam-edit': openExamEditor(id); break;
      case 'exam-del': deleteExam(id); break;
      case 'exam-back': go('exams'); break;
      case 'exam-distribute': openDistribute(); break;
      case 'exam-add-committee': openCommitteeEditor(null); break;
      case 'exam-add': {
        var oc = S.courses.filter(function (x) { return x.id === t.dataset.oid; })[0];
        var tp = t.dataset.type;
        if (oc) {
          (async function () {
            var exId = await ensureExamFor(oc, tp);
            if (!exId) return;
            await renderExam(exId);
            openCommitteeEditor(null);
          })();
        }
        break;
      }
      case 'exam-print-all': printAllCommittees(); break;
      case 'exam-print-summary': printSummary(); break;
      case 'com-edit': openCommitteeEditor(id); break;
      case 'com-del': deleteCommittee(id); break;
      case 'com-print': printCommittee(id); break;
      case 'mem-add': openMemberPicker(id); break;
      case 'mem-del': removeMember(id); break;
      case 'stu-add': openStudentPicker(id); break;
      case 'cstu-del': removeCommitteeStudent(id); break;
      case 'st-add': openStudentAdd(); break;
      case 'st-edit': openStudentEdit(id); break;
      case 'st-del': deleteStudent(id); break;
      case 'st-csv': exportStudentsCSV(); break;
      case 'sf-new': openStaffEditor(null); break;
      case 'sf-edit': openStaffEditor(id); break;
      case 'sf-del': deleteStaff(id); break;
    }
  });

  async function removeMember(id) {
    if (!confirmBox('حذف هذا العضو من اللجنة؟')) return;
    var r = await q('gc_committee_members').delete().eq('id', id);
    if (r.error) { toast('تعذّر الحذف', true); return; }
    renderExam(X.exam.id);
  }
  async function removeCommitteeStudent(id) {
    var r = await q('gc_committee_students').delete().eq('id', id);
    if (r.error) { toast('تعذّر الحذف', true); return; }
    renderExam(X.exam.id);
  }

  /* ================================================================
     PART 5 — DOCX writer + official forms + minutes + members
     ================================================================ */
  var CRC_TABLE = (function () {
    var t = new Uint32Array(256);
    for (var n = 0; n < 256; n++) { var c = n; for (var k = 0; k < 8; k++) c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1); t[n] = c >>> 0; }
    return t;
  })();
  function crc32(buf) { var c = 0xFFFFFFFF; for (var i = 0; i < buf.length; i++) c = CRC_TABLE[(c ^ buf[i]) & 0xFF] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; }
  function enc(str) { return new TextEncoder().encode(str); }
  function zipStore(files) {
    var chunks = [], central = [], offset = 0;
    files.forEach(function (f) {
      var nameB = enc(f.name), data = f.data, crc = crc32(data), n = data.length;
      var lh = new Uint8Array(30 + nameB.length), dv = new DataView(lh.buffer);
      dv.setUint32(0, 0x04034b50, true); dv.setUint16(4, 20, true); dv.setUint16(6, 0x0800, true);
      dv.setUint32(14, crc, true); dv.setUint32(18, n, true); dv.setUint32(22, n, true);
      dv.setUint16(26, nameB.length, true);
      lh.set(nameB, 30);
      chunks.push(lh, data);
      var ch = new Uint8Array(46 + nameB.length), cv = new DataView(ch.buffer);
      cv.setUint32(0, 0x02014b50, true); cv.setUint16(4, 20, true); cv.setUint16(6, 20, true);
      cv.setUint16(8, 0x0800, true);
      cv.setUint32(16, crc, true); cv.setUint32(20, n, true); cv.setUint32(24, n, true);
      cv.setUint16(28, nameB.length, true); cv.setUint32(42, offset, true);
      ch.set(nameB, 46);
      central.push(ch);
      offset += lh.length + n;
    });
    var cdSize = central.reduce(function (a, c) { return a + c.length; }, 0);
    var eocd = new Uint8Array(22), ev = new DataView(eocd.buffer);
    ev.setUint32(0, 0x06054b50, true); ev.setUint16(8, files.length, true); ev.setUint16(10, files.length, true);
    ev.setUint32(12, cdSize, true); ev.setUint32(16, offset, true);
    return new Blob(chunks.concat(central, [eocd]), { type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' });
  }
  function xesc(t) { return String(t == null ? '' : t).replace(/[&<>]/g, function (c) { return ({ '&': '&amp;', '<': '&lt;', '>': '&gt;' })[c]; }); }
  function wRun(text, o) {
    o = o || {};
    var rpr = '<w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/><w:rtl/>' +
      (o.b ? '<w:b/><w:bCs/>' : '') + (o.u ? '<w:u w:val="single"/>' : '') +
      '<w:sz w:val="' + (o.sz || 24) + '"/><w:szCs w:val="' + (o.sz || 24) + '"/></w:rPr>';
    return String(text == null ? '' : text).split('\n').map(function (line, i) {
      return (i ? '<w:r><w:br/></w:r>' : '') + '<w:r>' + rpr + '<w:t xml:space="preserve">' + xesc(line) + '</w:t></w:r>';
    }).join('');
  }
  function wP(text, o) {
    o = o || {};
    var ppr = '<w:pPr><w:bidi/><w:jc w:val="' + (o.align || 'right') + '"/>' +
      (o.space ? '<w:spacing w:before="' + o.space + '" w:after="' + o.space + '"/>' : '<w:spacing w:before="40" w:after="40"/>') + '</w:pPr>';
    return '<w:p>' + ppr + (text === '' ? '' : wRun(text, o)) + '</w:p>';
  }
  function wCell(cell, w) {
    var c = (typeof cell === 'object' && cell !== null) ? cell : { t: cell };
    var tcpr = '<w:tcPr><w:tcW w:w="' + (w || 1200) + '" w:type="dxa"/>' +
      (c.span ? '<w:gridSpan w:val="' + c.span + '"/>' : '') + '<w:vAlign w:val="center"/></w:tcPr>';
    return '<w:tc>' + tcpr + wP(c.t == null ? '' : c.t, { b: c.b, sz: c.sz || 20, align: c.align || 'center' }) + '</w:tc>';
  }
  function wTable(rows, widths, opts) {
    opts = opts || {};
    var total = widths.reduce(function (a, b) { return a + b; }, 0);
    var grid = widths.map(function (w) { return '<w:gridCol w:w="' + w + '"/>'; }).join('');
    var borders = '<w:tblBorders><w:top w:val="single" w:sz="8" w:color="000000"/><w:left w:val="single" w:sz="8" w:color="000000"/>' +
      '<w:bottom w:val="single" w:sz="8" w:color="000000"/><w:right w:val="single" w:sz="8" w:color="000000"/>' +
      '<w:insideH w:val="single" w:sz="4" w:color="000000"/><w:insideV w:val="single" w:sz="4" w:color="000000"/></w:tblBorders>';
    var body = rows.map(function (r, ri) {
      var isHead = opts.headerRows && ri < opts.headerRows;
      var cells = r.map(function (c, ci) {
        var cell = (typeof c === 'object' && c !== null) ? c : { t: c };
        if (isHead && cell.b === undefined) cell.b = true;
        return wCell(cell, widths[ci] || 1200);
      }).join('');
      return '<w:tr>' + cells + '</w:tr>';
    }).join('');
    return '<w:tbl><w:tblPr><w:bidiVisual/><w:tblW w:w="' + total + '" w:type="dxa"/>' + borders +
      '<w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>' + grid + '</w:tblGrid>' + body + '</w:tbl>' + wP('');
  }
  function buildDocx(bodyXml, landscape) {
    var sect = landscape
      ? '<w:sectPr><w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/><w:pgMar w:top="850" w:right="850" w:bottom="850" w:left="850" w:header="400" w:footer="400" w:gutter="0"/><w:bidi/></w:sectPr>'
      : '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134" w:header="708" w:footer="708" w:gutter="0"/><w:bidi/></w:sectPr>';
    var doc = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>' + bodyXml + sect + '</w:body></w:document>';
    var styles = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:docDefaults><w:rPrDefault><w:rPr>' +
      '<w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/><w:sz w:val="24"/><w:szCs w:val="24"/><w:rtl/></w:rPr></w:rPrDefault>' +
      '<w:pPrDefault><w:pPr><w:bidi/><w:spacing w:after="60"/></w:pPr></w:pPrDefault></w:docDefaults>' +
      '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>';
    var ct = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
      '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>';
    var rels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>';
    var drels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>';
    return zipStore([
      { name: '[Content_Types].xml', data: enc(ct) },
      { name: '_rels/.rels', data: enc(rels) },
      { name: 'word/document.xml', data: enc(doc) },
      { name: 'word/styles.xml', data: enc(styles) },
      { name: 'word/_rels/document.xml.rels', data: enc(drels) }
    ]);
  }
  function buildPlanDocx() {
    var rows = planFiltered();
    if (!rows.length) return null;
    var ay = academicYear();
    var out = '';
    rows.forEach(function (c, idx) {
      if (idx) out += '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
      var termTxt = c.term ? ('الفصل الدراسي ' + c.term) : '';
      out += docHeaderXml('تشكيل الخطة الدراسية مقرر ' + (c.name || '') + (c.level ? ' — ' + c.level : '') + ' — ' + termTxt + ' ' + ay);
      var th = String(c.theory_teacher || '').split(/[،,؛;]/).map(function (x) { return x.trim(); }).filter(Boolean);
      var pr = String(c.practical_teacher || '').split(/[،,؛;]/).map(function (x) { return x.trim(); }).filter(Boolean);
      var n = Math.max(1, th.length, pr.length);
      var body = [];
      for (var i = 0; i < n; i++) {
        body.push([
          { t: i === 0 ? (c.level || '') : '', b: i === 0 },
          { t: i === 0 ? (c.professor || '') : '' },
          { t: th[i] || '' },
          { t: pr[i] || '' },
          { t: i === 0 ? num(c.hours_theory) : '' },
          { t: i === 0 ? num(c.hours_practical) : '' }
        ]);
      }
      var head = [{ t: 'المستوى', b: true }, { t: 'أستاذ المادة', b: true }, { t: 'القائم بالتدريس — نظري', b: true },
        { t: 'القائم بالتدريس — عملي', b: true }, { t: 'ساعات نظري', b: true }, { t: 'ساعات عملي', b: true }];
      out += wTable([head].concat(body), [1100, 1700, 2100, 2100, 1000, 1000], { headerRows: 1 });
      out += signBlockXml(false);
    });
    return buildDocx(out, false);
  }

  function saveDocx(name, blob) {
    var a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = name;
    document.body.appendChild(a); a.click();
    setTimeout(function () { URL.revokeObjectURL(a.href); a.remove(); }, 2000);
  }

  function docHeaderXml(subtitle) {
    var s = S.settings;
    var row = '<w:tbl><w:tblPr><w:tblW w:w="10000" w:type="dxa"/><w:tblBorders><w:top w:val="none" w:sz="0"/><w:left w:val="none" w:sz="0"/><w:bottom w:val="single" w:sz="12" w:color="0A4A3B"/><w:right w:val="none" w:sz="0"/><w:insideH w:val="none" w:sz="0"/><w:insideV w:val="none" w:sz="0"/></w:tblBorders></w:tblPr>' +
      '<w:tblGrid><w:gridCol w:w="3333"/><w:gridCol w:w="3333"/><w:gridCol w:w="3334"/></w:tblGrid><w:tr>' +
      wCell({ t: s.university || 'جامعة طنطا', b: true, sz: 22 }, 3333) +
      wCell({ t: s.faculty || 'كلية علوم الرياضة', b: true, sz: 22 }, 3333) +
      wCell({ t: 'قسم: ' + String(s.department || '').replace(/^قسم\s*/, ''), b: true, sz: 20 }, 3334) +
      '</w:tr></w:tbl>';
    return row + wP(subtitle || '', { align: 'center', b: true, sz: 24, space: 120 });
  }
  function signBlockXml(extra) {
    var s = S.settings;
    var head = '<w:tbl><w:tblPr><w:tblW w:w="10000" w:type="dxa"/><w:tblBorders><w:top w:val="none" w:sz="0"/><w:left w:val="none" w:sz="0"/><w:bottom w:val="none" w:sz="0"/><w:right w:val="none" w:sz="0"/><w:insideH w:val="none" w:sz="0"/><w:insideV w:val="none" w:sz="0"/></w:tblBorders></w:tblPr>' +
      '<w:tblGrid><w:gridCol w:w="3333"/><w:gridCol w:w="3333"/><w:gridCol w:w="3334"/></w:tblGrid>';
    var rows = '<w:tr>' +
      wCell({ t: 'رئيس القسم', b: true, sz: 18 }, 3333) +
      wCell({ t: 'وكيل الكلية لشئون التعليم والطلاب', b: true, sz: 18 }, 3333) +
      wCell({ t: 'يعتمد،، عميد الكلية', b: true, sz: 18 }, 3334) + '</w:tr><w:tr>' +
      wCell({ t: 'أ.د/ ' + (s.head_name || ''), sz: 20 }, 3333) +
      wCell({ t: (s.vice_dean || ''), sz: 20 }, 3333) +
      wCell({ t: (s.dean || ''), sz: 20 }, 3334) + '</w:tr>';
    if (extra) {
      rows += '<w:tr>' + wCell({ t: '', sz: 18 }, 3333) +
        wCell({ t: 'نائب رئيس الجامعة لشئون التعليم والطلاب', b: true, sz: 18 }, 3333) +
        wCell({ t: 'رئيس الجامعة', b: true, sz: 18 }, 3334) + '</w:tr><w:tr>' +
        wCell({ t: '', sz: 18 }, 3333) + wCell({ t: 'أ.د/', sz: 20 }, 3333) + wCell({ t: 'أ.د/', sz: 20 }, 3334) + '</w:tr>';
    }
    return wP('', {}) + head + rows + '</w:tbl>';
  }

  /* ---------------- official forms ---------------- */
  var FORM_TYPES = {
    plan: 'الخطة الدراسية للفصل الدراسي',
    oral: 'بيان بتشكيل لجان الممتحنين — الشفوي',
    practical: 'بيان بتشكيل لجان الممتحنين — العملي',
    correctors: 'بيان بتشكيل لجان المصححين وواضعي الأسئلة',
    subject: 'بيان بتشكيل لجنة المادة / الأسئلة'
  };
  var F = { type: 'plan', term: 'الأول' };

  function examMembers() {
    return S.members.filter(function (m) { return m.can_exams !== false && m.active !== false; });
  }
  function memberLabel(m) { return (m.title ? m.title + '/ ' : '') + m.name; }

  function unitMembers(kind) {
    var ids = S.memberships.filter(function (x) { return x.unit_id === S.unit; }).map(function (x) { return x.member_id; });
    var pool = S.members.filter(function (m) {
      return m.active !== false && ids.indexOf(m.id) > -1;
    });
    if (kind === 'exams') pool = pool.filter(function (m) { return m.can_exams !== false; });
    if (kind === 'plan') pool = pool.filter(function (m) { return m.can_plan !== false; });
    return pool;
  }
  function membersNotice(kind) {
    if (unitMembers(kind).length) return '';
    return '<div class="card" style="border-color:rgba(168,65,47,.35);background:rgba(168,65,47,.05);margin-bottom:14px">' +
      '<p style="margin:0;font-size:13.5px;color:#8a3a2c"><b>مفيش أعضاء مسجّلين في الوحدة دي.</b> ' +
      'روح لـ«أعضاء القسم» وحدّد عضوية كل عضو في الوحدة (ومنها صلاحيته)، وبعدها هتظهر أسماؤهم هنا للاختيار.</p></div>';
  }

  function refreshMembersDl(kind) {
    var dl = document.getElementById('members-dl');
    if (!dl) return;
    dl.innerHTML = unitMembers(kind).map(function (m) {
      return '<option value="' + esc(memberLabel(m)) + '">';
    }).join('');
  }

  function currentForm() {
    return S.forms.find(function (f) { return f.unit_id === S.unit && f.form_type === F.type && f.term === F.term; });
  }
  function formRows() {
    var f = currentForm();
    var courses = S.courses.filter(function (c) { return c.unit_id === S.unit && c.term === F.term; });
    if (f && f.gc_form_rows && f.gc_form_rows.length) {
      return f.gc_form_rows.slice().sort(function (a, b) { return a.sort - b.sort; });
    }
    return courses.map(function (c, i) {
      return { id: 'new-' + i, level: c.level, course_name: c.name, names: [], extra: { teacher: c.professor || '' }, sort: i };
    });
  }

  function renderForms() {
    var courses = S.courses.filter(function (c) { return c.unit_id === S.unit && c.term === F.term; });
    var rows = formRows();
    var maxNames = F.type === 'practical' ? 5 : 6;
    var html = membersNotice('exams') + '<div class="toolbar">' +
      '<select class="mini" id="f-type">' + Object.keys(FORM_TYPES).map(function (k) {
        return '<option value="' + k + '"' + (F.type === k ? ' selected' : '') + '>' + esc(FORM_TYPES[k]) + '</option>';
      }).join('') + '</select>' +
      '<select class="mini" id="f-term">' + TERMS.map(function (t) {
        return '<option value="' + t + '"' + (F.term === t ? ' selected' : '') + '>الترم ' + esc(t) + '</option>';
      }).join('') + '</select>' +
      '<span class="grow"></span>' +
      '<button class="btn btn-ghost btn-sm" data-act="form-print">طباعة</button>' +
      '<button class="btn btn-ghost btn-sm" data-act="form-save">حفظ</button>' +
      '<button class="btn btn-gold btn-sm" data-act="form-word">تصدير Word</button>' +
      '</div>';

    html += '<div class="card"><div class="card-h"><h3>' + esc(FORM_TYPES[F.type]) + '</h3>' +
      '<span class="hint">' + esc(unitName(S.unit)) + ' — الترم ' + esc(F.term) + ' — ' + academicYear() + '</span></div>';

    if (!rows.length) {
      html += '<div class="empty"><div class="big">▤</div><h4>لا توجد مواد في هذا الترم</h4>' +
        '<p>أضف مواد الخطة الدراسية أولًا، وستظهر تلقائيًا في النموذج.</p>' +
        '<button class="btn btn-gold btn-sm" data-act="plan-new">إضافة مقرر</button></div></div>';
      $('#view').innerHTML = html;
      wireForms(); return;
    }

    var mergeN = (F.type === 'practical') ? 5 : 6;
    if (F.type === 'oral' || F.type === 'practical' || F.type === 'correctors') {
      html += '<div class="tbl-wrap"><table class="tbl"><thead><tr>' +
        '<th rowspan="2" style="width:40px">م</th><th rowspan="2">المستوى / الفرقة</th><th rowspan="2">المادة</th>' +
        (F.type === 'correctors' ? '<th rowspan="2">واضعي الأسئلة</th>' : '') +
        '<th colspan="' + mergeN + '">' + (F.type === 'correctors' ? 'أسماء السادة المصححين' : 'أسماء السادة الممتحنين') + '</th></tr><tr>' +
        Array.from({ length: mergeN }, function (_, i) { return '<th>' + (i + 1) + '</th>'; }).join('') + '</tr></thead><tbody>';
    } else {
    html += '<div class="tbl-wrap"><table class="tbl"><thead><tr>' +
      '<th style="width:40px">م</th><th>المستوى / الفرقة</th><th>المادة</th>';
    if (F.type === 'plan') {
      html += '<th>أستاذ المقرر</th><th>القائم بالنظري</th><th>القائم بالتطبيقي</th><th>عدد الشعب</th>';
    } else if (F.type === 'subject') {
      html += '<th>أستاذ المادة</th><th>وكيل الكلية</th><th>رئيس الكنترول</th>';
    }
    html += '</tr></thead><tbody>';
    }

    rows.forEach(function (r, idx) {
      html += '<tr data-row="' + idx + '"><td class="mono">' + (idx + 1) + '</td>' +
        '<td>' + esc(r.level || '') + '</td><td class="cell-main">' + esc(r.course_name || '') + '</td>';
      var nm = r.names || [];
      if (F.type === 'plan') {
        var ex = r.extra || {};
        html += '<td><input class="mini f-in" data-k="professor" value="' + esc(ex.professor || '') + '" list="members-dl" style="width:100%"></td>' +
          '<td><input class="mini f-in" data-k="theory" value="' + esc(ex.theory || '') + '" list="members-dl" style="width:100%"></td>' +
          '<td><input class="mini f-in" data-k="practical" value="' + esc(ex.practical || '') + '" list="members-dl" style="width:100%"></td>' +
          '<td><input class="mini f-in mono" data-k="sections" type="number" min="1" value="' + num(ex.sections || 1) + '" style="width:64px"></td>';
      } else if (F.type === 'correctors') {
        html += '<td><input class="mini f-in" data-k="planner" value="' + esc((r.extra || {}).planner || '') + '" list="members-dl" style="width:100%"></td>';
        for (var c = 0; c < 6; c++) html += '<td><input class="mini f-name" data-n="' + c + '" value="' + esc(nm[c] || '') + '" list="members-dl" style="width:100%"></td>';
      } else if (F.type === 'subject') {
        var sx = r.extra || {};
        html += '<td><input class="mini f-in" data-k="teacher" value="' + esc(sx.teacher || '') + '" list="members-dl" style="width:100%"></td>' +
          '<td><input class="mini f-in" data-k="vice" value="' + esc(sx.vice || S.settings.vice_dean || '') + '" style="width:100%"></td>' +
          '<td><input class="mini f-in" data-k="control" value="' + esc(sx.control || '') + '" list="members-dl" style="width:100%"></td>';
      } else {
        for (var k = 0; k < maxNames; k++) html += '<td><input class="mini f-name" data-n="' + k + '" value="' + esc(nm[k] || '') + '" list="members-dl" style="width:100%"></td>';
      }
      html += '</tr>';
    });
    html += '</tbody></table></div>' +
      '<p class="hint" style="margin-top:10px;font-size:12.5px;color:var(--muted)">' +
      'قوائم الأسماء مقتصرة على الأعضاء المسموح لهم بالظهور في تشكيلات الامتحانات. عدد المواد: ' + rows.length + '</p></div>';
    $('#view').innerHTML = html;
    refreshMembersDl('exams');
    wireForms();
  }
  VIEWS.forms = renderForms;

  function wireForms() {
    var t = $('#f-type'), tm = $('#f-term');
    if (t) t.addEventListener('change', function () { F.type = this.value; renderForms(); });
    if (tm) tm.addEventListener('change', function () { F.term = this.value; renderForms(); });
  }

  function collectFormRows() {
    var out = [];
    $$('#view tr[data-row]').forEach(function (tr, idx) {
      var cells = $$('.f-in', tr);
      var extra = {}, names = [];
      cells.forEach(function (inp) { extra[inp.dataset.k] = inp.value.trim(); });
      $$('.f-name', tr).forEach(function (inp) { names.push(inp.value.trim()); });
      out.push({
        level: tr.children[1].textContent.trim(),
        course_name: tr.children[2].textContent.trim(),
        names: names.filter(Boolean),
        extra: extra,
        sort: idx
      });
    });
    return out;
  }

  async function saveForm() {
    var rows = collectFormRows();
    var f = currentForm();
    var payload = { unit_id: S.unit, form_type: F.type, term: F.term, academic_year: academicYear() };
    var res;
    if (f) res = await q('gc_forms').update(payload).eq('id', f.id).select().single();
    else res = await q('gc_forms').insert(payload).select().single();
    if (res.error) { toast('تعذّر الحفظ: ' + res.error.message, true); return; }
    var fid = res.data.id;
    await q('gc_form_rows').delete().eq('form_id', fid);
    if (rows.length) {
      var ins = await q('gc_form_rows').insert(rows.map(function (r) {
        return { form_id: fid, level: r.level, course_name: r.course_name, names: r.names, extra: r.extra, sort: r.sort };
      }));
      if (ins.error) { toast('تعذّر حفظ الصفوف: ' + ins.error.message, true); return; }
    }
    await loadForms();
    toast('تم حفظ النموذج');
  }

  function formTitleXml() {
    var t = FORM_TYPES[F.type];
    if (F.type === 'plan') {
      return 'الخطة الدراسية للفصل الدراسي ' + F.term + ' للعام الجامعي ' + academicYear() + ' — وحدة (' + unitName(S.unit) + ')';
    }
    var tail = F.type === 'subject' ? '' : ' للفصل الدراسي ' + F.term + ' (' + academicYear() + ')';
    return t.replace('—', '') + ' لمواد القسم' + tail;
  }

  function usedNameCols(rows, maxN) {
    var m = 0;
    rows.forEach(function (r) {
      var n = (r.names || []).filter(function (x) { return x && String(x).trim(); }).length;
      if (n > m) m = n;
    });
    return Math.max(3, Math.min(maxN, m || 3));
  }

  function buildFormDocx() {
    var rows = collectFormRows();
    var body = docHeaderXml(formTitleXml());
    if (F.type === 'plan') {
      var head = [{ t: 'م' }, { t: 'المستوى / الفرقة' }, { t: 'المادة' }, { t: 'أستاذ المقرر' }, { t: 'القائم بتدريس النظري' }, { t: 'القائم بتدريس التطبيقي' }, { t: 'عدد الشعب' }];
      var data = rows.map(function (r, i) {
        var e = r.extra || {};
        return [String(i + 1), r.level, r.course_name, e.professor || '', e.theory || '', e.practical || '', String(e.sections || 1)];
      });
      body += wTable([head].concat(data), [600, 2200, 2600, 2200, 2200, 2200, 1000], { headerRows: 1 });
      body += signBlockXml(true);
      return buildDocx(body, true);
    }
    if (F.type === 'correctors') {
      var cn = usedNameCols(rows, 6);
      var h2 = [{ t: 'م' }, { t: 'الفرقة / المستوى' }, { t: 'المادة' }, { t: 'واضعي الأسئلة' }, { t: 'أسماء السادة المصححين', span: cn }];
      var h2b = [{ t: '' }, { t: '' }, { t: '' }, { t: '' }];
      for (var i = 1; i <= cn; i++) h2b.push({ t: String(i) });
      var d2 = rows.map(function (r, i) {
        var e = r.extra || {};
        var arr = [String(i + 1), r.level, r.course_name, e.planner || ''];
        for (var c = 0; c < cn; c++) arr.push((r.names || [])[c] || '');
        return arr;
      });
      var w2 = [500, 1700, 2200, 2000];
      for (var wi = 0; wi < cn; wi++) w2.push(Math.floor(3600 / cn));
      body += wTable([h2, h2b].concat(d2), w2, { headerRows: 2 });
      body += signBlockXml(false);
      return buildDocx(body, true);
    }
    if (F.type === 'subject') {
      var h3 = [{ t: 'م' }, { t: 'الفرقة / المستوى' }, { t: 'المادة' }, { t: 'أستاذ المادة' }, { t: 'وكيل الكلية' }, { t: 'رئيس الكنترول' }];
      var d3 = rows.map(function (r, i) {
        var e = r.extra || {};
        return [String(i + 1), r.level, r.course_name, e.teacher || '', e.vice || S.settings.vice_dean || '', e.control || ''];
      });
      body += wTable([h3].concat(d3), [600, 2200, 2800, 2400, 2400, 2200], { headerRows: 1 });
      body += signBlockXml(false);
      return buildDocx(body, true);
    }
    var maxN = usedNameCols(rows, F.type === 'practical' ? 5 : 6);
    var h4 = [{ t: 'م' }, { t: 'الفرقة / المستوى' }, { t: 'المادة' }, { t: 'أسماء السادة الممتحنين', span: maxN }];
    var h4b = [{ t: '' }, { t: '' }, { t: '' }];
    for (var nn = 1; nn <= maxN; nn++) h4b.push({ t: String(nn) });
    var d4 = rows.map(function (r, i) {
      var arr = [String(i + 1), r.level, r.course_name];
      for (var c = 0; c < maxN; c++) arr.push((r.names || [])[c] || '');
      return arr;
    });
    var widths = [500, 1800, 2300];
    for (var w = 0; w < maxN; w++) widths.push(Math.floor(5400 / maxN));
    body += wTable([h4, h4b].concat(d4), widths, { headerRows: 2 });
    body += signBlockXml(false);
    return buildDocx(body, true);
  }

  function exportFormWord() {
    saveDocx('نموذج-' + F.type + '-' + F.term + '.docx', buildFormDocx());
    toast('تم تصدير ملف Word');
  }

  /* ---------------- minutes ---------------- */
  var M = { editing: null };
  function renderMinutes() {
    var list = (S.minutes || []).filter(function (m) { return !m.unit_id || m.unit_id === S.unit; })
      .sort(function (a, b) { return String(b.session_date).localeCompare(String(a.session_date)); });
    var html = '<div class="toolbar"><span class="hint" style="color:var(--muted);font-size:13px">' + list.length + ' محضر</span>' +
      '<span class="grow"></span><button class="btn btn-gold btn-sm" data-act="min-new">+ محضر جديد</button></div>';
    if (!list.length) {
      html += '<div class="empty"><div class="big">✒</div><h4>لا توجد محاضر بعد</h4>' +
        '<p>أنشئ محضر جلسة: التاريخ والحضور والموضوعات والقرارات، ويُطبع أو يُصدَّر Word بشكل رسمي.</p>' +
        '<button class="btn btn-gold btn-sm" data-act="min-new">إنشاء محضر</button></div>';
    } else {
      html += '<div class="card" style="padding:0;overflow:hidden"><div class="tbl-wrap"><table class="tbl"><thead><tr>' +
        '<th>الجلسة</th><th>التاريخ</th><th>المكان</th><th>الموضوعات</th><th>الحضور</th><th></th></tr></thead><tbody>' +
        list.map(function (m) {
          return '<tr><td class="cell-main">' + esc(m.session_no || 'جلسة') + '</td>' +
            '<td>' + esc(arShort(m.session_date)) + '</td><td>' + esc(m.place || '—') + '</td>' +
            '<td class="mono">' + (m.topics || []).length + '</td><td class="mono">' + (m.attendees || []).length + '</td>' +
            '<td><div class="row-actions">' +
            '<button class="icon-btn" data-act="min-edit" data-id="' + m.id + '" title="تعديل">✎</button>' +
            '<button class="icon-btn" data-act="min-word" data-id="' + m.id + '" title="تصدير Word">⤓</button>' +
            '<button class="icon-btn" data-act="min-print" data-id="' + m.id + '" title="طباعة">🖨</button>' +
            '<button class="icon-btn danger" data-act="min-del" data-id="' + m.id + '" title="حذف">🗑</button>' +
            '</div></td></tr>';
        }).join('') + '</tbody></table></div></div>';
    }
    $('#view').innerHTML = html;
  }
  VIEWS.minutes = renderMinutes;

  function openMinuteEditor(id) {
    var m = id ? (S.minutes || []).find(function (x) { return x.id === id; }) : null;
    var att = m ? (m.attendees || []) : [];
    var topics = m ? (m.topics || []) : [{ title: '', body: '', decision: '' }];
    var body = '<div class="form-grid">' +
      '<label class="fld"><span>رقم الجلسة</span><input id="mn-no" value="' + esc(m ? m.session_no : '') + '" placeholder="مثال: الجلسة رقم (٣)"></label>' +
      '<label class="fld"><span>التاريخ</span><input id="mn-date" type="date" value="' + esc(m && m.session_date ? m.session_date : isoDate()) + '"></label>' +
      '<label class="fld"><span>الوقت</span><input id="mn-time" value="' + esc(m ? m.session_time : '') + '" placeholder="11:00 ص"></label>' +
      '<label class="fld"><span>المكان</span><input id="mn-place" value="' + esc(m ? m.place : '') + '" placeholder="قاعة مجلس القسم"></label>' +
      '</div>' +
      '<div class="fld"><span>الحضور (من قائمة الأعضاء)</span><div style="max-height:190px;overflow:auto;border:1px solid var(--line-soft);border-radius:10px;padding:8px">' +
      S.members.map(function (mb) {
        var on = att.indexOf(mb.id) > -1;
        return '<label style="display:flex;gap:8px;align-items:center;padding:4px 2px"><input type="checkbox" class="mn-att" value="' + mb.id + '"' + (on ? ' checked' : '') + ' style="width:auto">' +
          '<span>' + esc(memberLabel(mb)) + '</span></label>';
      }).join('') + '</div></div>' +
      '<div class="fld"><span>الموضوعات</span><div id="mn-topics">' +
      topics.map(function (t) {
        return '<div class="topic-row" style="border:1px solid var(--line-soft);border-radius:10px;padding:8px;margin-bottom:8px">' +
          '<input class="mini t-title" placeholder="عنوان الموضوع" value="' + esc(t.title || '') + '" style="width:100%;margin-bottom:6px">' +
          '<textarea class="t-body" placeholder="المناقشة" style="width:100%;min-height:56px;margin-bottom:6px">' + esc(t.body || '') + '</textarea>' +
          '<input class="mini t-dec" placeholder="القرار / التوصية" value="' + esc(t.decision || '') + '" style="width:100%">' +
          '<button type="button" class="btn btn-ghost btn-sm t-rm" style="margin-top:6px">حذف الموضوع</button></div>';
      }).join('') + '</div>' +
      '<button type="button" class="btn btn-ghost btn-sm" id="mn-add-topic">+ موضوع</button></div>' +
      '<label class="fld"><span>ملاحظات</span><textarea id="mn-notes" style="min-height:60px">' + esc(m ? m.notes : '') + '</textarea></label>';
    var foot = '<button class="btn btn-gold" id="mn-save">حفظ</button><button class="btn btn-ghost" id="mn-cancel">إلغاء</button>';
    openDrawer(m ? 'تعديل المحضر' : 'محضر جديد', body, foot);
    $('#mn-cancel').addEventListener('click', closeDrawer);
    $('#mn-add-topic').addEventListener('click', function () {
      $('#mn-topics').insertAdjacentHTML('beforeend',
        '<div class="topic-row" style="border:1px solid var(--line-soft);border-radius:10px;padding:8px;margin-bottom:8px">' +
        '<input class="mini t-title" placeholder="عنوان الموضوع" style="width:100%;margin-bottom:6px">' +
        '<textarea class="t-body" placeholder="المناقشة" style="width:100%;min-height:56px;margin-bottom:6px"></textarea>' +
        '<input class="mini t-dec" placeholder="القرار / التوصية" style="width:100%">' +
        '<button type="button" class="btn btn-ghost btn-sm t-rm" style="margin-top:6px">حذف الموضوع</button></div>');
      bindTopicRemove();
    });
    bindTopicRemove();
    function bindTopicRemove() {
      $$('.t-rm').forEach(function (b) { b.onclick = function () { b.closest('.topic-row').remove(); }; });
    }
    $('#mn-save').addEventListener('click', async function () {
      var payload = {
        unit_id: S.unit, session_no: $('#mn-no').value.trim(), session_date: $('#mn-date').value || null,
        session_time: $('#mn-time').value.trim(), place: $('#mn-place').value.trim(),
        attendees: $$('.mn-att:checked').map(function (c) { return c.value; }),
        topics: $$('.topic-row').map(function (r) {
          return { title: $('.t-title', r).value.trim(), body: $('.t-body', r).value.trim(), decision: $('.t-dec', r).value.trim() };
        }).filter(function (t) { return t.title || t.body; }),
        notes: $('#mn-notes').value.trim()
      };
      var r = m ? await q('gc_minutes').update(payload).eq('id', m.id) : await q('gc_minutes').insert(payload);
      if (r.error) { toast('تعذّر الحفظ: ' + r.error.message, true); return; }
      await loadMinutes();
      closeDrawer(); toast('تم حفظ المحضر'); renderMinutes();
    });
  }

  async function loadMinutes() {
    var r = await q('gc_minutes').select('*').order('session_date', { ascending: false });
    if (r.error) { S.minutes = []; return; }
    S.minutes = r.data || [];
  }

  function buildMinuteDocx(m) {
    var s = S.settings;
    var att = (m.attendees || []).map(function (id) {
      var mb = S.members.find(function (x) { return x.id === id; });
      return mb ? memberLabel(mb) : '';
    }).filter(Boolean);
    var body = docHeaderXml('محضر ' + (m.session_no || 'جلسة') + ' لمجلس قسم ' + (s.department || ''));
    body += wP('بتاريخ ' + arShort(m.session_date) + (m.session_time ? ' — الساعة ' + m.session_time : '') + (m.place ? ' — ' + m.place : ''), { align: 'center', sz: 22 });
    body += wP('الحضور:', { b: true, sz: 22, space: 80 });
    body += wP(att.length ? att.map(function (a, i) { return (i + 1) + '. ' + a; }).join('\n') : '—', { sz: 20 });
    body += wP('', {});
    (m.topics || []).forEach(function (t, i) {
      body += wP('الموضوع ' + (i + 1) + ': ' + (t.title || ''), { b: true, sz: 22, space: 60 });
      if (t.body) body += wP(t.body, { sz: 20 });
      if (t.decision) body += wP('القرار: ' + t.decision, { sz: 20, b: false });
    });
    if (m.notes) body += wP('ملاحظات: ' + m.notes, { sz: 20 });
    body += signBlockXml(false);
    return buildDocx(body, false);
  }

  /* ---------------- members ---------------- */
  function renderMembers() {
    var html = '<div class="toolbar"><span class="hint" style="color:var(--muted);font-size:13px">' + S.members.length + ' عضو</span>' +
      '<span class="grow"></span><button class="btn btn-gold btn-sm" data-act="mb-new">+ عضو</button></div>' +
      '<div class="card" style="padding:0;overflow:hidden"><div class="tbl-wrap"><table class="tbl"><thead><tr>' +
      '<th style="width:44px">م</th><th>الاسم</th><th>اللقب</th><th>الوحدات والصلاحية</th><th>الخطة</th><th>التشكيلات</th><th></th></tr></thead><tbody>' +
      S.members.map(function (m, i) {
        var ms = S.memberships.filter(function (x) { return x.member_id === m.id; });
        return '<tr><td class="mono">' + (i + 1) + '</td><td class="cell-main">' + esc(m.name) + '</td><td>' + esc(m.title || '') + '</td>' +
          '<td>' + (ms.length ? ms.map(function (x) {
            var role = { admin: 'أدمن وحدة', editor: 'يعدّل', viewer: 'يشوف' }[x.role] || x.role;
            return '<span class="badge b-soft" style="margin-inline-end:4px">' + esc(unitName(x.unit_id)) + ' — ' + role + '</span>';
          }).join('') : '<span class="cell-sub">غير معيَّن</span>') + '</td>' +
          '<td>' + (m.can_plan === false ? '✕' : '✓') + '</td><td>' + (m.can_exams === false ? '✕' : '✓') + '</td>' +
          '<td><div class="row-actions"><button class="icon-btn" data-act="mb-edit" data-id="' + m.id + '" title="تعديل">✎</button></div></td></tr>';
      }).join('') + '</tbody></table></div></div>';
    $('#view').innerHTML = html;
  }
  VIEWS.members = renderMembers;

  function openMemberEditor(id) {
    var m = id ? S.members.find(function (x) { return x.id === id; }) : null;
    var ms = m ? S.memberships.filter(function (x) { return x.member_id === m.id; }) : [];
    var body = '<div class="form-grid">' +
      '<label class="fld"><span>الاسم</span><input id="mb-name" value="' + esc(m ? m.name : '') + '"></label>' +
      '<label class="fld"><span>اللقب</span><input id="mb-title" value="' + esc(m ? m.title : '') + '" placeholder="أ.د / أ.م.د / د / كابتن"></label>' +
      '</div>' +
      '<div class="fld"><span>يظهر في</span>' +
      '<label style="display:flex;gap:8px;align-items:center"><input type="checkbox" id="mb-plan"' + (!m || m.can_plan !== false ? ' checked' : '') + ' style="width:auto"> الخطة الدراسية</label>' +
      '<label style="display:flex;gap:8px;align-items:center"><input type="checkbox" id="mb-exams"' + (!m || m.can_exams !== false ? ' checked' : '') + ' style="width:auto"> تشكيلات الامتحانات</label></div>' +
      '<div class="fld"><span>العضوية في الوحدات</span><div id="mb-units">' +
      S.units.map(function (u) {
        var cur = ms.find(function (x) { return x.unit_id === u.id; });
        return '<div style="display:flex;gap:8px;align-items:center;padding:4px 0">' +
          '<label style="display:flex;gap:8px;align-items:center;flex:1"><input type="checkbox" class="mb-ck" value="' + u.id + '"' + (cur ? ' checked' : '') + ' style="width:auto"> ' + esc(u.name) + '</label>' +
          '<select class="mini mb-role" data-unit="' + u.id + '">' +
          ['viewer', 'editor', 'admin'].map(function (r) {
            var lbl = { viewer: 'يشوف', editor: 'يعدّل', admin: 'أدمن وحدة' }[r];
            return '<option value="' + r + '"' + (cur && cur.role === r ? ' selected' : '') + '>' + lbl + '</option>';
          }).join('') + '</select></div>';
      }).join('') + '</div></div>';
    var foot = '<button class="btn btn-gold" id="mb-save">حفظ</button><button class="btn btn-ghost" id="mb-cancel">إلغاء</button>' +
      (m ? '<button class="btn btn-danger" id="mb-del" style="margin-inline-start:auto">حذف</button>' : '');
    openDrawer(m ? 'تعديل عضو' : 'عضو جديد', body, foot);
    $('#mb-cancel').addEventListener('click', closeDrawer);
    if (m) $('#mb-del').addEventListener('click', async function () {
      if (!confirmBox('حذف «' + m.name + '»؟')) return;
      var r = await q('gc_members').delete().eq('id', m.id);
      if (r.error) { toast('تعذّر الحذف', true); return; }
      await loadMembers(); closeDrawer(); renderMembers(); toast('تم الحذف');
    });
    $('#mb-save').addEventListener('click', async function () {
      var payload = {
        name: $('#mb-name').value.trim(), title: $('#mb-title').value.trim(),
        can_plan: $('#mb-plan').checked, can_exams: $('#mb-exams').checked
      };
      if (!payload.name) { toast('اكتب الاسم', true); return; }
      var r = m ? await q('gc_members').update(payload).eq('id', m.id).select().single()
                : await q('gc_members').insert(payload).select().single();
      if (r.error) { toast('تعذّر الحفظ: ' + r.error.message, true); return; }
      var mid = r.data.id;
      await q('gc_memberships').delete().eq('member_id', mid);
      var rows = [];
      $$('.mb-ck:checked').forEach(function (c) {
        var role = $('.mb-role[data-unit="' + c.value + '"]').value;
        rows.push({ member_id: mid, unit_id: c.value, role: role });
      });
      if (rows.length) await q('gc_memberships').insert(rows);
      await loadMembers();
      closeDrawer(); renderMembers(); toast('تم الحفظ');
    });
  }

  /* ---------------- action wiring (v2) ---------------- */
  document.addEventListener('click', function (e) {
    var t = e.target.closest('[data-act]');
    if (!t) return;
    var a = t.dataset.act, id = t.dataset.id;
    switch (a) {
      case 'form-save': saveForm(); break;
      case 'form-word': exportFormWord(); break;
      case 'form-print': printForm(); break;
      case 'min-new': openMinuteEditor(null); break;
      case 'min-edit': openMinuteEditor(id); break;
      case 'min-del': deleteMinute(id); break;
      case 'min-word': {
        var mm = (S.minutes || []).find(function (x) { return x.id === id; });
        if (mm) saveDocx('محضر-' + (mm.session_date || '') + '.docx', buildMinuteDocx(mm));
        break;
      }
      case 'min-print': {
        var mp = (S.minutes || []).find(function (x) { return x.id === id; });
        if (mp) printMinute(mp);
        break;
      }
      case 'mb-new': openMemberEditor(null); break;
      case 'mb-edit': openMemberEditor(id); break;
    }
  });

  async function deleteMinute(id) {
    if (!confirmBox('حذف المحضر؟')) return;
    var r = await q('gc_minutes').delete().eq('id', id);
    if (r.error) { toast('تعذّر الحذف', true); return; }
    await loadMinutes(); renderMinutes(); toast('تم الحذف');
  }

  function printForm() {
    var rows = collectFormRows();
    var s = S.settings;
    var head = '<div class="p-head"><div class="u">' + esc(s.university || '') + '</div><div class="f">' + esc(s.faculty || '') + '</div>' +
      '<div class="d">' + esc(s.department || '') + '</div></div>' +
      '<div class="p-title">' + esc(formTitleXml()) + '</div>';
    var tbl = '';
    if (F.type === 'plan') {
      tbl = '<table class="p-tbl"><thead><tr><th>م</th><th>المستوى/الفرقة</th><th>المادة</th><th>أستاذ المقرر</th><th>القائم بالنظري</th><th>القائم بالتطبيقي</th><th>عدد الشعب</th></tr></thead><tbody>' +
        rows.map(function (r, i) { var e = r.extra || {}; return '<tr><td class="c">' + (i + 1) + '</td><td>' + esc(r.level) + '</td><td>' + esc(r.course_name) + '</td><td>' + esc(e.professor || '') + '</td><td>' + esc(e.theory || '') + '</td><td>' + esc(e.practical || '') + '</td><td class="c">' + num(e.sections || 1) + '</td></tr>'; }).join('') + '</tbody></table>';
    } else if (F.type === 'subject') {
      tbl = '<table class="p-tbl"><thead><tr><th>م</th><th>الفرقة</th><th>المادة</th><th>أستاذ المادة</th><th>وكيل الكلية</th><th>رئيس الكنترول</th></tr></thead><tbody>' +
        rows.map(function (r, i) { var e = r.extra || {}; return '<tr><td class="c">' + (i + 1) + '</td><td>' + esc(r.level) + '</td><td>' + esc(r.course_name) + '</td><td>' + esc(e.teacher || '') + '</td><td>' + esc(e.vice || '') + '</td><td>' + esc(e.control || '') + '</td></tr>'; }).join('') + '</tbody></table>';
    } else {
      var n = usedNameCols(rows, F.type === 'practical' ? 5 : 6);
      var spanTitle = F.type === 'correctors' ? 'أسماء السادة المصححين' : 'أسماء السادة الممتحنين';
      var h0 = '<tr><th rowspan="2">م</th><th rowspan="2">الفرقة / المستوى</th><th rowspan="2">المادة</th>' +
        (F.type === 'correctors' ? '<th rowspan="2">واضعي الأسئلة</th>' : '') +
        '<th colspan="' + n + '">' + spanTitle + '</th></tr>';
      var h = '<tr>' + Array.from({ length: n }, function (_, i) { return '<th>' + (i + 1) + '</th>'; }).join('') + '</tr>';
      tbl = '<table class="p-tbl"><thead>' + h0 + h + '</thead><tbody>' +
        rows.map(function (r, i) {
          var e = r.extra || {};
          return '<tr><td class="c">' + (i + 1) + '</td><td>' + esc(r.level) + '</td><td>' + esc(r.course_name) + '</td>' +
            (F.type === 'correctors' ? '<td>' + esc(e.planner || '') + '</td>' : '') +
            Array.from({ length: n }, function (_, c) { return '<td>' + esc((r.names || [])[c] || '') + '</td>'; }).join('') + '</tr>';
        }).join('') + '</tbody></table>';
    }
    doPrint('<div class="p-doc">' + head + tbl + signBlockHtml() + '</div>');
  }

  function signBlockHtml() {
    var s = S.settings;
    return '<div class="p-sign">' +
      '<div><div class="ln">رئيس القسم<br>' + esc(s.department || '') + '</div><div>أ.د/ ' + esc(s.head_name || '') + '</div></div>' +
      '<div><div class="ln">وكيل الكلية لشئون التعليم والطلاب</div><div>' + esc(S.settings.vice_dean || '') + '</div></div>' +
      '<div><div class="ln">يعتمد،، عميد الكلية</div><div>' + esc(S.settings.dean || '') + '</div></div></div>';
  }

  function printMinute(m) {
    var s = S.settings;
    var att = (m.attendees || []).map(function (id) {
      var mb = S.members.find(function (x) { return x.id === id; });
      return mb ? memberLabel(mb) : '';
    }).filter(Boolean);
    var html = '<div class="p-doc">' + printHead() +
      '<div class="p-title">محضر ' + esc(m.session_no || 'جلسة') + '</div>' +
      '<div class="p-sub">' + esc(arShort(m.session_date)) + (m.session_time ? ' — ' + esc(m.session_time) : '') + (m.place ? ' — ' + esc(m.place) : '') + '</div>' +
      '<p class="p-note"><b>الحضور:</b> ' + (att.length ? esc(att.join('، ')) : '—') + '</p>' +
      (m.topics || []).map(function (t, i) {
        return '<p class="p-note"><b>الموضوع ' + (i + 1) + ': ' + esc(t.title || '') + '</b><br>' + nl2br(t.body || '') +
          (t.decision ? '<br><b>القرار:</b> ' + esc(t.decision) : '') + '</p>';
      }).join('') +
      (m.notes ? '<p class="p-note"><b>ملاحظات:</b> ' + nl2br(m.notes) + '</p>' : '') +
      signBlockHtml() + '</div>';
    doPrint(html);
  }
})();
