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
  var EXAM_TYPES = { oral: 'شفوي', practical: 'عملي', written: 'تحريري' };
  var MEMBER_ROLES = ['رئيس اللجنة', 'عضو', 'مقرر اللجنة', 'ممتحن خارجي'];

  var S = {
    me: null,          // gc_users row
    email: '',
    settings: {},
    courses: [],
    staff: [],
    students: [],
    exams: [],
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
    var r = await q('gc_courses').select('*').order('level').order('sort');
    if (r.error) throw r.error;
    S.courses = r.data || [];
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
    S.exams = (r.data || []).map(function (e) {
      e.committee_count = (e.gc_committees || []).length;
      delete e.gc_committees;
      return e;
    });
  }
  async function loadAll() {
    await Promise.all([loadSettings(), loadCourses(), loadStaff(), loadStudents(), loadExams()]);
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

  async function boot() {
    var me = await loadMe();
    if (!me) { showLogin(); return; }
    $('#login').hidden = true;
    $('#app').hidden = false;
    $('#who-name').textContent = me.display_name || me.username || 'مستخدم';
    $('#who-role').textContent = me.role === 'admin' ? 'مدير النظام' : 'عضو';
    await loadAll();
    applyBrand();
    go('dashboard');
  }

  function showLogin() {
    $('#app').hidden = true;
    $('#login').hidden = false;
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
    settings: ['الحساب والإعدادات', 'بيانات الحساب وترويسة المطبوعات']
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
                '<td class="mono">' + esc(e.exam_date || '—') + '</td>' +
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
    return start + ' / ' + (start + 1);
  }

  /* ---------------- plan view ---------------- */
  function planFiltered() {
    var qq = S.planQuery.trim();
    return S.courses.filter(function (c) {
      if (S.planLevel !== 'all' && c.level !== S.planLevel) return false;
      if (S.planTerm !== 'all' && c.term !== S.planTerm) return false;
      if (qq && (c.name + ' ' + (c.code || '') + ' ' + (c.objectives || '')).indexOf(qq) === -1) return false;
      return true;
    });
  }

  function renderPlan() {
    var rows = planFiltered();
    var html = '' +
      '<div class="toolbar">' +
        '<select class="mini" id="plan-level">' +
          '<option value="all">كل الفرق</option>' +
          LEVELS.map(function (l) { return '<option value="' + esc(l) + '"' + (S.planLevel === l ? ' selected' : '') + '>' + esc(l) + '</option>'; }).join('') +
        '</select>' +
        '<select class="mini" id="plan-term">' +
          '<option value="all">كل الترمات</option>' +
          TERMS.map(function (t) { return '<option value="' + esc(t) + '"' + (S.planTerm === t ? ' selected' : '') + '>الترم ' + esc(t) + '</option>'; }).join('') +
        '</select>' +
        '<input class="search grow" id="plan-q" placeholder="ابحث باسم المقرر أو الكود…" value="' + esc(S.planQuery) + '">' +
        '<button class="btn btn-ghost btn-sm" data-act="plan-csv">تصدير Excel</button>' +
        '<button class="btn btn-ghost btn-sm" data-act="plan-word">تصدير Word</button>' +
        '<button class="btn btn-ghost btn-sm" data-act="plan-print">طباعة</button>' +
        '<button class="btn btn-gold btn-sm" data-act="plan-new">+ مقرر جديد</button>' +
      '</div>';

    if (!rows.length) {
      html += '<div class="empty"><div class="big">▤</div><h4>لا توجد مقررات</h4>' +
        '<p>' + (S.courses.length ? 'لا توجد مقررات مطابقة للبحث.' : 'أضف أول مقرر بكوده وساعاته وأهدافه ومحتواه.') + '</p>' +
        '<button class="btn btn-gold btn-sm" data-act="plan-new">إضافة مقرر</button></div>';
    } else {
      html += '<div class="card" style="padding:0;overflow:hidden"><div class="tbl-wrap"><table class="tbl"><thead><tr>' +
        '<th>كود المقرر</th><th>اسم المقرر</th><th>الفرقة</th><th>الترم</th><th>نظري</th><th>عملي</th><th>الدرجات</th><th></th>' +
        '</tr></thead><tbody>' +
        rows.map(function (c) {
          return '<tr>' +
            '<td class="mono">' + esc(c.code || '—') + '</td>' +
            '<td><span class="cell-main">' + esc(c.name) + '</span>' +
              (c.objectives ? '<div class="cell-sub">' + esc(c.objectives.slice(0, 70)) + (c.objectives.length > 70 ? '…' : '') + '</div>' : '') + '</td>' +
            '<td>' + esc(c.level) + '</td>' +
            '<td>' + esc(c.term || '—') + '</td>' +
            '<td class="mono">' + num(c.hours_theory) + '</td>' +
            '<td class="mono">' + num(c.hours_practical) + '</td>' +
            '<td class="mono">' + esc(c.grades || '—') + '</td>' +
            '<td><div class="row-actions">' +
              '<button class="icon-btn" data-act="plan-edit" data-id="' + c.id + '" title="تعديل">✎</button>' +
              '<button class="icon-btn danger" data-act="plan-del" data-id="' + c.id + '" title="حذف">🗑</button>' +
            '</div></td></tr>';
        }).join('') +
        '</tbody></table></div></div>' +
        '<p class="hint" style="margin-top:10px;color:var(--muted);font-size:12.5px">' +
          rows.length + ' مقرر — إجمالي الساعات: نظري ' +
          rows.reduce(function (a, c) { return a + num(c.hours_theory); }, 0) + ' / عملي ' +
          rows.reduce(function (a, c) { return a + num(c.hours_practical); }, 0) + '</p>';
    }
    $('#view').innerHTML = html;

    $('#plan-level').addEventListener('change', function () { S.planLevel = this.value; renderPlan(); });
    $('#plan-term').addEventListener('change', function () { S.planTerm = this.value; renderPlan(); });
    $('#plan-q').addEventListener('input', function () {
      S.planQuery = this.value;
      clearTimeout(renderPlan._t);
      renderPlan._t = setTimeout(function () { renderPlan(); $('#plan-q').focus(); }, 250);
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
        '<label class="fld"><span>كود المقرر</span><input id="c-code" value="' + esc(c ? c.code : '') + '" placeholder="مثال: GYM 101"></label>' +
        '<label class="fld"><span>اسم المقرر</span><input id="c-name" value="' + esc(c ? c.name : '') + '" placeholder="اسم المقرر"></label>' +
        '<label class="fld"><span>ساعات نظري</span><input id="c-th" type="number" min="0" value="' + num(c ? c.hours_theory : 2) + '"></label>' +
        '<label class="fld"><span>ساعات عملي</span><input id="c-pr" type="number" min="0" value="' + num(c ? c.hours_practical : 2) + '"></label>' +
        '<label class="fld"><span>الساعات المعتمدة</span><input id="c-cr" type="number" min="0" step="0.5" value="' + num(c ? c.credits : 3) + '"></label>' +
        '<label class="fld"><span>الدرجة العظمى / النهاية الصغرى</span><input id="c-grades" value="' + esc(c ? c.grades : '100 / 50') + '"></label>' +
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
    var payload = {
      level: $('#c-level').value,
      term: $('#c-term').value.replace('الترم ', ''),
      code: $('#c-code').value.trim(),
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
    var btn = $('#c-save'); btn.disabled = true; btn.textContent = 'جارٍ الحفظ…';
    var r = id ? await q('gc_courses').update(payload).eq('id', id) : await q('gc_courses').insert(payload);
    btn.disabled = false; btn.textContent = 'حفظ';
    if (r.error) { toast('تعذّر الحفظ: ' + r.error.message, true); return; }
    await loadCourses();
    closeDrawer();
    toast(id ? 'تم تحديث المقرر' : 'تمت إضافة المقرر');
    if (S.view === 'plan') renderPlan(); else if (S.view === 'dashboard') renderDashboard();
  }

  async function deleteCourse(c) {
    if (!confirmBox('حذف المقرر «' + c.name + '» نهائيًا؟')) return;
    var r = await q('gc_courses').delete().eq('id', c.id);
    if (r.error) { toast('تعذّر الحذف: ' + r.error.message, true); return; }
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
    var summary = '<table class="p-tbl"><thead><tr><th>م</th><th>كود المقرر</th><th>اسم المقرر</th><th>الفرقة</th><th>الترم</th><th>نظري</th><th>عملي</th><th>الدرجة</th></tr></thead><tbody>' +
      rows.map(function (c, i) {
        return '<tr><td class="c">' + (i + 1) + '</td><td class="c">' + esc(c.code || '—') + '</td><td>' + esc(c.name) + '</td>' +
          '<td>' + esc(c.level) + '</td><td class="c">' + esc(c.term || '') + '</td><td class="c">' + num(c.hours_theory) + '</td>' +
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
    var rows = [['كود المقرر', 'اسم المقرر', 'الفرقة', 'الترم', 'ساعات نظري', 'ساعات عملي', 'معتمدة', 'الدرجات', 'أهداف المقرر', 'المحتوى', 'طرق التقييم', 'المراجع']];
    planFiltered().forEach(function (c) {
      rows.push([c.code, c.name, c.level, c.term, c.hours_theory, c.hours_practical, c.credits, c.grades,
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
      '<table><thead><tr><th>م</th><th>الكود</th><th>المقرر</th><th>الفرقة</th><th>الترم</th><th>نظري</th><th>عملي</th><th>الدرجة</th></tr></thead><tbody>' +
      rows.map(function (c, i) {
        return '<tr><td>' + (i + 1) + '</td><td>' + esc(c.code) + '</td><td>' + esc(c.name) + '</td><td>' + esc(c.level) + '</td><td>' + esc(c.term) +
          '</td><td>' + num(c.hours_theory) + '</td><td>' + num(c.hours_practical) + '</td><td>' + esc(c.grades) + '</td></tr>';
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

  document.addEventListener('click', function (e) {
    var t = e.target.closest('[data-act]');
    if (!t) return;
    var a = t.dataset.act;
    if (a === 'plan-new') openCourseEditor(null);
    if (a === 'plan-edit') openCourseEditor(t.dataset.id);
    if (a === 'plan-del') {
      var c = S.courses.filter(function (x) { return x.id === t.dataset.id; })[0];
      if (c) deleteCourse(c);
    }
    if (a === 'plan-print') printPlan(S.planLevel);
    if (a === 'plan-csv') exportPlanCSV();
    if (a === 'plan-word') exportPlanWord();
  });

  /* ================================================================
     PART 3 — تشكيلات الامتحانات
     ================================================================ */
  var ORDINALS = ['الأولى', 'الثانية', 'الثالثة', 'الرابعة', 'الخامسة', 'السادسة', 'السابعة', 'الثامنة', 'التاسعة', 'العاشرة',
    'الحادية عشرة', 'الثانية عشرة', 'الثالثة عشرة', 'الرابعة عشرة', 'الخامسة عشرة'];

  function renderExams() {
    var list = S.exams.slice().sort(function (a, b) { return String(b.created_at).localeCompare(String(a.created_at)); });
    var html = '<div class="toolbar">' +
      '<span class="hint" style="color:var(--muted);font-size:13px">' + list.length + ' امتحان</span>' +
      '<span class="grow"></span>' +
      '<button class="btn btn-gold btn-sm" data-act="exam-new">+ امتحان جديد</button></div>';
    if (!list.length) {
      html += '<div class="empty"><div class="big">▣</div><h4>لا توجد تشكيلات امتحانات</h4>' +
        '<p>أنشئ امتحانًا شفويًا أو عمليًا أو تحريريًا، ثم وزّع الطلاب على اللجان وأضف أعضاء كل لجنة.</p>' +
        '<button class="btn btn-gold btn-sm" data-act="exam-new">إنشاء امتحان</button></div>';
    } else {
      html += '<div class="exam-list">' + list.map(function (e) {
        return '<div class="exam-card" data-act="exam-open" data-id="' + e.id + '">' +
          '<div class="top"><h4>' + esc(e.title) + '</h4><span class="badge b-' + e.exam_type + '">' + EXAM_TYPES[e.exam_type] + '</span></div>' +
          '<div class="cell-sub">' + esc(e.course_name || '—') + '</div>' +
          '<div class="meta">' +
            '<span>الفرقة: <b>' + esc(e.level || '—') + '</b></span>' +
            '<span>التاريخ: <b class="mono">' + esc(e.exam_date || '—') + '</b></span>' +
            '<span>اللجان: <b class="mono">' + (e.committee_count || 0) + '</b></span>' +
          '</div>' +
          '<div class="row-actions" style="margin-top:12px">' +
            '<button class="icon-btn" data-act="exam-edit" data-id="' + e.id + '" title="تعديل">✎</button>' +
            '<button class="icon-btn danger" data-act="exam-del" data-id="' + e.id + '" title="حذف">🗑</button>' +
          '</div></div>';
      }).join('') + '</div>';
    }
    $('#view').innerHTML = html;
  }
  VIEWS.exams = renderExams;

  function openExamEditor(id) {
    var e = id ? S.exams.filter(function (x) { return x.id === id; })[0] : null;
    var lv = e ? e.level : LEVELS[0];
    function courseOpts(level, sel) {
      return '<option value="">— بدون ربط بمقرر —</option>' +
        S.courses.filter(function (c) { return c.level === level; }).map(function (c) {
          return '<option value="' + c.id + '"' + (sel === c.id ? ' selected' : '') + '>' + esc((c.code ? c.code + ' — ' : '') + c.name) + '</option>';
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
      if (cid) { var cc = S.courses.filter(function (x) { return x.id === cid; })[0]; cname = cc ? cc.name : ''; }
      var payload = {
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
      '<button class="btn btn-ghost btn-sm" data-act="exam-add-committee">+ لجنة</button>' +
      '<button class="btn btn-ghost btn-sm" data-act="exam-print-all">طباعة الكشوف</button>' +
      '<button class="btn btn-gold btn-sm" data-act="exam-print-summary">الكشف العام</button>';

    var info = '<div class="card" style="margin-bottom:18px">' +
      '<div style="display:flex;flex-wrap:wrap;gap:10px 26px;font-size:13.5px">' +
        '<span>المقرر: <b>' + esc(e.course_name || '—') + '</b></span>' +
        '<span>الفرقة: <b>' + esc(e.level || '—') + '</b></span>' +
        '<span>التاريخ: <b class="mono">' + esc(e.exam_date || '—') + '</b></span>' +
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
          '<div><div class="mini-h">أعضاء اللجنة <button class="btn btn-ghost btn-sm" data-act="mem-add" data-id="' + c.id + '" style="margin-inline-start:auto">+ عضو</button></div>' +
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
      '<label class="fld full"><span>اسم اللجنة</span><input id="k-name" value="' + esc(c ? c.name : 'اللجنة ' + (ORDINALS[n - 1] || n)) + '"></label>' +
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
    if (!S.staff.length) {
      toast('أضف أعضاء هيئة التدريس أولًا من صفحة «أعضاء اللجان»', true);
      return;
    }
    var body = '<label class="fld"><span>العضو</span><select id="m-staff">' +
      S.staff.map(function (s) {
        return '<option value="' + s.id + '">' + esc(s.name + (s.title ? ' — ' + s.title : '')) + '</option>';
      }).join('') + '</select></label>' +
      '<label class="fld"><span>الدور في اللجنة</span><select id="m-role">' +
        MEMBER_ROLES.map(function (r) { return '<option>' + esc(r) + '</option>'; }).join('') +
      '</select></label>' +
      '<label class="fld"><span>أو اكتب اسمًا غير مسجل</span><input id="m-free" placeholder="الاسم والدرجة العلمية"></label>';
    var foot = '<button class="btn btn-gold" id="m-save">إضافة</button><button class="btn btn-ghost" id="m-cancel">إلغاء</button>';
    openDrawer('إضافة عضو للجنة', body, foot);
    $('#m-cancel').addEventListener('click', closeDrawer);
    $('#m-save').addEventListener('click', async function () {
      var free = $('#m-free').value.trim();
      var sid = $('#m-staff').value;
      var st = S.staff.filter(function (s) { return s.id === sid; })[0] || {};
      var payload = {
        committee_id: committeeId,
        staff_id: free ? null : sid,
        name: free || st.name || '',
        title: free ? '' : (st.title || ''),
        role: $('#m-role').value,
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

  function committeeSheet(c) {
    var mem = X.members.filter(function (m) { return m.committee_id === c.id; });
    var stu = X.cstudents.filter(function (s) { return s.committee_id === c.id; }).sort(function (a, b) {
      return String(a.seat_no || '').localeCompare(String(b.seat_no || ''), 'en', { numeric: true });
    });
    var s = S.settings;
    var head = printHead() +
      '<div class="p-title">كشف لجنة امتحان ' + esc(EXAM_TYPES[X.exam.exam_type]) + '</div>' +
      '<div class="p-sub">' + esc(X.exam.title) + '</div>';
    var info = examInfoTable('<tr><td class="k">اللجنة</td><td>' + esc(c.name) + '</td>' +
      '<td class="k">عدد الطلاب</td><td>' + stu.length + '</td></tr>');
    var members = '<table class="p-tbl"><thead><tr><th style="width:40px">م</th><th>الاسم</th><th style="width:150px">الدرجة العلمية</th><th style="width:130px">الدور</th><th style="width:120px">التوقيع</th></tr></thead><tbody>' +
      (mem.length ? mem.map(function (m, i) {
        return '<tr><td class="c">' + (i + 1) + '</td><td>' + esc(m.name) + '</td><td>' + esc(m.title || '') + '</td><td>' + esc(m.role) + '</td><td></td></tr>';
      }).join('') : '<tr><td class="c">1</td><td></td><td></td><td></td><td></td></tr>') +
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
          { key: 'head_title', value: $('#set-headtitle').value.trim() }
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
})();
