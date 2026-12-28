/**
 * موقع كويز المذاكرة — Study Quiz
 * 1) افتح الشيت > Extensions > Apps Script (ده السيرفر بس، شكل الموقع في index.html)
 * 2) امسح اللي في Code.gs والصق الملف ده كله واحفظ
 * 3) أول مرة: Deploy > New deployment > Web app
 *    تعديل على موقع شغال: Deploy > Manage deployments > Edit > Version: New version
 *    Execute as: Me      Who has access: Anyone
 */
var ADMIN_NAME = 'Yehia';
var SHEET_URL = ''; // سيبها فاضية لو فتحت السكريبت من جوه الشيت
var ADMIN_PHONE = '01155102419'; // أول باسورد للأدمن هو نفس الرقم، غيّره من صفحة "حسابي"

/* الموقع نفسه بقى على جيت هاب، والسكريبت ده بيانات بس */
function doGet() {
  return HtmlService.createHtmlOutput('<p dir="rtl" style="font-family:sans-serif;text-align:center">افتح كويز المذاكرة من لينك الموقع.</p>').setTitle('كويز المذاكرة');
}
function doPost(e) {
  var out;
  try {
    var q = JSON.parse(e.postData.contents);
    out = api(String(q.name), q.token, q.arg);
  } catch (err) {
    out = { err: 'server', detail: String(err && err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/* الدالة الوحيدة اللي المتصفح يقدر يناديها. أي دالة آخرها _ مقفولة عليه */
function api(name, token, arg) {
  var readOnly = name === 'boot' || name === 'browse' || name === 'getQuiz' || name === 'users' || name === 'userDetail' || name === 'suggest';
  var lock = LockService.getScriptLock();
  if (!readOnly) lock.waitLock(25000);
  try {
    ROWS_ = null;
    SHEET_ = null;
    setup_(lock, readOnly);
    if (name === 'signup') return ok_(withBoot_(signup_(arg)));
    if (name === 'login') return ok_(withBoot_(login_(arg)));
    var user = auth_(token);
    if (!user) return { err: 'auth' };
    var actions = {
      boot: boot_, logout: logout_, createSubject: createSubject_, saveDoc: saveDoc_,
      saveQuiz: saveQuiz_, deleteQuiz: deleteQuiz_, publish: publish_, browse: browse_,
      getQuiz: getQuiz_, saveProgress: saveProgress_, logResult: logResult_, password: password_,
      users: users_, deleteUser: deleteUser_, resetPassword: resetPassword_,
      editSubject: editSubject_, deleteSubject: deleteSubject_, suggest: suggest_, userDetail: userDetail_, editUser: editUser_
    };
    if (!actions.hasOwnProperty(name)) return { err: 'bad' };
    return ok_(actions[name](user, arg, token));
  } catch (e) {
    return { err: e && e.code ? e.code : 'server', detail: String(e && e.message || e) };
  } finally {
    if (!readOnly) SpreadsheetApp.flush();
    lock.releaseLock();
  }
}
/* الدخول بيرجّع البيانات معاه، طلب واحد بدل اتنين */
function withBoot_(s) { s.boot = boot_(auth_(s.token)); return s; }
function ok_(data) { return { data: data === undefined ? null : data }; }
function fail_(code) { var e = new Error(code); e.code = code; throw e; }

/* ---------- التخزين: كل صف مفتاح ووقت وبيانات مقسومة على خلايا ---------- */
var ROWS_ = null, SHEET_ = null;
function book_() {
  if (SHEET_URL) return SpreadsheetApp.openByUrl(SHEET_URL);
  var active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) return active;
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('SHEET_ID');
  if (id) return SpreadsheetApp.openById(id);
  var created = SpreadsheetApp.create('بيانات كويز المذاكرة');
  props.setProperty('SHEET_ID', created.getId());
  return created;
}
function tab_(name, header) {
  var ss = book_();
  var sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); sh.appendRow(header); sh.setFrozenRows(1); }
  return sh;
}
function db_() { return SHEET_ || (SHEET_ = tab_('DB', ['key', 'updated', 'data'])); }
function rows_() { return ROWS_ || (ROWS_ = db_().getDataRange().getValues()); }
function find_(key) {
  var rows = rows_();
  for (var i = 1; i < rows.length; i++) if (String(rows[i][0]) === key) return i;
  return -1;
}
function join_(cells) { return cells.map(function (c) { return String(c).slice(1); }).join(''); }
function get_(key) {
  var row = find_(key);
  return row < 0 ? null : JSON.parse(join_(rows_()[row].slice(2)));
}
function list_(prefix) {
  var rows = rows_(), out = [];
  for (var i = 1; i < rows.length; i++) {
    var key = String(rows[i][0]);
    if (key.indexOf(prefix) === 0) out.push({ key: key, value: JSON.parse(join_(rows[i].slice(2))) });
  }
  return out;
}
function put_(key, value) {
  var sh = db_(), rows = rows_(), row = find_(key);
  if (value === null) {
    if (row > 0) { sh.deleteRow(row + 1); rows.splice(row, 1); }
    return;
  }
  var text = JSON.stringify(value), cells = [key, new Date()];
  for (var p = 0; p < text.length; p += 40000) cells.push('~' + text.substr(p, 40000));
  var width = rows[0].length, need = Math.max(cells.length, width);
  if (need > sh.getMaxColumns()) sh.insertColumnsAfter(sh.getMaxColumns(), need - sh.getMaxColumns());
  while (cells.length < need) cells.push('');
  if (row < 0) row = rows.length;
  sh.getRange(row + 1, 1, 1, need).setValues([cells]);
  rows[row] = cells;
  if (need > width) rows.forEach(function (r) { while (r.length < need) r.push(''); });
}

/* ---------- الحسابات ---------- */
function id_() { return Utilities.getUuid().replace(/-/g, '').slice(0, 16); }
function sha_(text) {
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, text, Utilities.Charset.UTF_8));
}
function hash_(password, salt) {
  var h = password;
  for (var i = 0; i < 200; i++) h = sha_(salt + h);
  return h;
}
function phone_(v) {
  return String(v || '').replace(/[٠-٩]/g, function (d) { return '٠١٢٣٤٥٦٧٨٩'.indexOf(d); }).replace(/[^\d]/g, '');
}
function newUser_(phone, name, password, role, subjects) {
  var salt = id_(), user = { id: id_(), phone: phone, name: name, salt: salt, hash: hash_(password, salt), role: role, pv: 1 };
  put_('U:' + phone, user);
  put_('D:' + user.id, { subjects: subjects, saved: [], notes: {} });
  return user;
}
function session_(user) {
  var token = id_() + id_() + id_();
  put_('S:' + sha_(token), { phone: user.phone, pv: user.pv });
  return { token: token };
}
function signup_(a) {
  var phone = phone_(a.phone), name = String(a.name || '').trim().slice(0, 40), pass = String(a.password || '');
  if (phone.length < 8 || phone.length > 15) fail_('phone');
  if (!name) fail_('name');
  if (pass.length < 6) fail_('short');
  if (get_('U:' + phone)) fail_('exists');
  return session_(newUser_(phone, name, pass, 'user', []));
}
function login_(a) {
  var phone = phone_(a.phone), cache = CacheService.getScriptCache(), tries = Number(cache.get('try' + phone) || 0);
  if (tries >= 8) fail_('locked');
  var user = get_('U:' + phone);
  if (!user || hash_(String(a.password || ''), user.salt) !== user.hash) {
    cache.put('try' + phone, String(tries + 1), 900);
    fail_('wrong');
  }
  cache.remove('try' + phone);
  return session_(user);
}
function auth_(token) {
  if (!token) return null;
  var s = get_('S:' + sha_(String(token)));
  if (!s) return null;
  var user = get_('U:' + s.phone);
  return user && user.pv === s.pv ? user : null;
}
function logout_(user, a, token) { put_('S:' + sha_(token), null); }
function password_(user, a) {
  if (hash_(String(a.old || ''), user.salt) !== user.hash) fail_('wrong');
  if (String(a.next || '').length < 6) fail_('short');
  user.hash = hash_(String(a.next), user.salt);
  user.pv++;
  put_('U:' + user.phone, user);
  return session_(user);
}
function admin_(user) { if (user.role !== 'admin') fail_('forbidden'); }
function users_(user) {
  admin_(user);
  var quizzes = list_('Q:');
  var users = list_('U:').map(function (r) {
    var u = r.value;
    return { id: u.id, phone: u.phone, name: u.name, role: u.role,
      quizzes: quizzes.filter(function (q) { return q.value.owner === u.id; }).length };
  });
  return { users: users, subjects: subjects_() };
}
function findUser_(id) {
  var found = list_('U:').filter(function (r) { return r.value.id === id; })[0];
  if (!found) fail_('missing');
  return found.value;
}
function deleteUser_(user, id) {
  admin_(user);
  var target = findUser_(id);
  if (target.role === 'admin') fail_('forbidden');
  list_('Q:').forEach(function (r) { if (r.value.owner === id) put_(r.key, null); });
  list_('P:' + id + ':').forEach(function (r) { put_(r.key, null); });
  put_('D:' + id, null);
  put_('U:' + target.phone, null);
}
function resetPassword_(user, id) {
  admin_(user);
  var target = findUser_(id);
  var temp = id_().slice(0, 8);
  target.hash = hash_(temp, target.salt);
  target.pv++;
  put_('U:' + target.phone, target);
  return temp;
}

/* ---------- صلاحيات الأدمن ---------- */
function rename_(u, name) {
  u.name = name;
  put_('U:' + u.phone, u);
  list_('Q:').forEach(function (r) {
    if (r.value.owner === u.id) { r.value.author = name; put_(r.key, r.value); }
  });
}
function userDetail_(user, id) {
  admin_(user);
  var u = findUser_(id), doc = get_('D:' + id) || { subjects: [] };
  var sh = book_().getSheetByName('النتائج'), results = [];
  if (sh) results = sh.getDataRange().getValues().slice(1)
    .filter(function (r) { return String(r[0]).indexOf(id + '-') === 0; }).slice(-30).reverse()
    .map(function (r) { return { quiz: String(r[4]), mode: String(r[5]), score: r[6], total: r[7] }; });
  return { id: u.id, name: u.name, phone: u.phone, role: u.role, results: results,
    subjects: subjects_().filter(function (s) { return doc.subjects.indexOf(s.id) >= 0; }),
    quizzes: list_('Q:').filter(function (r) { return r.value.owner === id; })
      .map(function (r) { return { id: r.value.id, title: r.value.title, count: r.value.questions.length }; }) };
}
function editUser_(user, a) {
  admin_(user);
  var u = findUser_(a.id), name = String(a.name || '').trim().slice(0, 40), phone = phone_(a.phone), old = u.phone;
  if (!name) fail_('name');
  if (phone.length < 8 || phone.length > 15) fail_('phone');
  if (phone !== old) {
    if (old === ADMIN_PHONE) fail_('forbidden');
    if (get_('U:' + phone)) fail_('exists');
    put_('U:' + old, null);
    u.phone = phone;
    u.pv++;
  }
  rename_(u, name);
}

/* ---------- المواد ---------- */
function norm_(s) {
  return String(s || '').toLowerCase().replace(/[أإآ]/g, 'ا').replace(/ة/g, 'ه').replace(/ى/g, 'ي').replace(/[^a-z0-9ء-ي]+/g, '');
}
function subjects_() { return list_('J:').map(function (r) { return r.value; }); }
/* اقتراح "هل تقصد دي؟": بيرجّع 3 مواد شبه اللي اتكتب بس، مش كل المواد */
function similarity_(typed, subject) {
  var q = norm_(typed), n = norm_(subject.name);
  var codes = String(subject.code || '').split('/').map(norm_).filter(String);
  if (n === q || codes.indexOf(q) >= 0) return 4;
  if (q.length >= 3 && (n.indexOf(q) >= 0 || (n.length >= 3 && q.indexOf(n) >= 0))) return 3;
  if (q.length >= 4 && /[0-9]/.test(q) && codes.some(function (c) { return c.indexOf(q) >= 0; })) return 3;
  if (q.length >= 5 && distance_(q, n) <= Math.max(1, Math.floor(n.length / 5))) return 2;
  var common = ['introduction', 'intro', 'engineering', 'and', 'the', 'مقدمه', 'مقدمة', 'هندسه', 'هندسة'].map(norm_);
  var words = function (s) {
    return String(s).split(/[\s,&\/-]+/).map(norm_).filter(function (w) { return w.length >= 4 && common.indexOf(w) < 0; });
  };
  var theirs = words(subject.name);
  return words(typed).some(function (w) {
    return theirs.some(function (x) { return x.indexOf(w) === 0 || w.indexOf(x) === 0 || distance_(w, x) <= 1; });
  }) ? 1 : 0;
}
function distance_(a, b) {
  var row = [], i, j;
  for (j = 0; j <= b.length; j++) row[j] = j;
  for (i = 1; i <= a.length; i++) {
    var diag = row[0];
    row[0] = i;
    for (j = 1; j <= b.length; j++) {
      var up = row[j];
      row[j] = Math.min(up + 1, row[j - 1] + 1, diag + (a.charAt(i - 1) === b.charAt(j - 1) ? 0 : 1));
      diag = up;
    }
  }
  return row[b.length];
}
function suggest_(user, a) {
  var typed = String(a && a.q || '').slice(0, 100);
  if (norm_(typed).length < 2) return [];
  return subjects_().map(function (s) { return { s: s, rank: similarity_(typed, s) }; })
    .filter(function (x) { return x.rank > 0; })
    .sort(function (x, y) { return y.rank - x.rank; })
    .slice(0, 3)
    .map(function (x) { return { id: x.s.id, name: x.s.name, code: x.s.code, icon: x.s.icon }; });
}
function createSubject_(user, a) {
  var name = String(a.name || '').trim().slice(0, 100);
  if (!norm_(name)) fail_('name');
  var subject = subjects_().filter(function (s) { return norm_(s.name) === norm_(name); })[0];
  if (!subject) {
    subject = { id: 's' + id_(), name: name, code: String(a.code || '').trim().slice(0, 60), icon: String(a.icon || '📘').slice(0, 8), note: '' };
    put_('J:' + subject.id, subject);
  }
  var doc = get_('D:' + user.id);
  if (doc.subjects.indexOf(subject.id) < 0) { doc.subjects.push(subject.id); put_('D:' + user.id, doc); }
  return subject;
}
function editSubject_(user, a) {
  admin_(user);
  var s = get_('J:' + a.id), name = String(a.name || '').trim().slice(0, 100);
  if (!s || !norm_(name)) fail_('name');
  s.name = name;
  put_('J:' + s.id, s);
}
function deleteSubject_(user, id) {
  admin_(user);
  if (list_('Q:').some(function (r) { return r.value.sid === id; })) fail_('notempty');
  put_('J:' + id, null);
}
function saveDoc_(user, a) {
  var strings = function (v) { return (Array.isArray(v) ? v : []).slice(0, 500).map(String); };
  var notes = {};
  Object.keys(a.notes || {}).slice(0, 200).forEach(function (k) { notes[k] = String(a.notes[k]).slice(0, 2000); });
  var s = a.settings || {};
  var settings = { confirm: s.confirm === true, shuffle: s.shuffle !== false, auto: s.auto === true, timer: s.timer !== false };
  var cards = {};
  Object.keys(a.cards || {}).slice(0, 200).forEach(function (k) {
    var c = a.cards[k] || {};
    cards[k] = { color: String(c.color || '').slice(0, 7), teacher: String(c.teacher || '').slice(0, 60) };
  });
  put_('D:' + user.id, { cards: cards, archived: strings(a.archived), subjects: strings(a.subjects), saved: strings(a.saved), notes: notes, settings: settings });
}

/* ---------- الكويزات ---------- */
function clean_(q) {
  var str = function (v) { return v === undefined || v === null ? '' : String(v); };
  if (!q || !Array.isArray(q.questions) || !q.questions.length || q.questions.length > 300) fail_('quiz');
  return q.questions.map(function (x) {
    var base = { section: str(x.section), question: str(x.question), hint: str(x.hint), explanation: str(x.explanation) };
    if (x.type === 'essay') {
      base.type = 'essay';
      base.steps = (Array.isArray(x.steps) ? x.steps : []).map(str);
      base.final = str(x.final);
      return base;
    }
    if (!Array.isArray(x.options) || x.options.length < 2 || x.options.length > 8) fail_('quiz');
    base.options = x.options.map(str);
    base.correct = Number(x.correct);
    if (!(base.correct >= 0 && base.correct < base.options.length && base.correct % 1 === 0)) fail_('quiz');
    return base;
  });
}
function saveQuiz_(user, a) {
  var id = String(a.id || '');
  if (!/^c[a-z0-9]{6,40}$/.test(id)) fail_('quiz');
  var old = get_('Q:' + id);
  if (old && old.owner !== user.id && user.role !== 'admin') fail_('forbidden');
  if (!get_('J:' + a.sid)) fail_('missing');
  var quiz = { id: id, sid: String(a.sid), owner: old ? old.owner : user.id, author: old ? old.author : user.name,
    title: String(a.title || 'Quiz').slice(0, 200), public: old ? old.public : false, questions: clean_(a) };
  if (JSON.stringify(quiz).length > 400000) fail_('big');
  put_('Q:' + id, quiz);
  return quiz;
}
function mine_(user, id) {
  var quiz = get_('Q:' + id);
  if (!quiz) fail_('missing');
  if (quiz.owner !== user.id && user.role !== 'admin') fail_('forbidden');
  return quiz;
}
function deleteQuiz_(user, id) {
  var owner = mine_(user, id).owner;
  put_('Q:' + id, null);
  put_('P:' + owner + ':' + id + ':study', null);
  put_('P:' + owner + ':' + id + ':exam', null);
}
function publish_(user, a) {
  var quiz = mine_(user, a.id);
  quiz.public = !!a.public;
  put_('Q:' + quiz.id, quiz);
}
function browse_() {
  var byId = {};
  subjects_().forEach(function (s) { byId[s.id] = s; });
  return list_('Q:').filter(function (r) { return r.value.public; }).map(function (r) {
    var q = r.value, s = byId[q.sid] || {};
    return { id: q.id, sid: q.sid, title: q.title, author: q.author, owner: q.owner, count: q.questions.length,
      subject: s.name || '', code: s.code || '', icon: s.icon || '📘' };
  }).reverse();
}
function getQuiz_(user, id) {
  var q = get_('Q:' + id);
  if (!q || (!q.public && q.owner !== user.id && user.role !== 'admin')) fail_('missing');
  return { quiz: q, subject: get_('J:' + q.sid) };
}

/* ---------- التقدم والنتايج ---------- */
function saveProgress_(user, batch) {
  batch.slice(0, 50).forEach(function (item) {
    if (!/^[a-z0-9-]{3,60}:(study|exam)$/.test(item[0])) fail_('bad');
    if (item[1] !== null && String(item[1]).length > 100000) fail_('big');
    put_('P:' + user.id + ':' + item[0], item[1] === null ? null : JSON.parse(item[1]));
  });
}
function logResult_(user, r) {
  var sh = tab_('النتائج', ['id', 'التاريخ', 'الطالب', 'المادة', 'الكويز', 'النوع', 'الدرجة', 'من']);
  var safe = function (v) { v = String(v).slice(0, 200); return /^[=+\-@]/.test(v) ? "'" + v : v; };
  var key = safe(user.id + '-' + r.id);
  var values = [key, new Date(), safe(user.name), safe(r.subject), safe(r.quiz), safe(r.mode), Number(r.score), Number(r.total)];
  var ids = sh.getRange(1, 1, sh.getLastRow(), 1).getValues(), row = sh.getLastRow() + 1;
  for (var i = 1; i < ids.length; i++) if (ids[i][0] === key) { row = i + 1; break; }
  sh.getRange(row, 1, 1, values.length).setValues([values]);
}

/* كل واحد بياخد مواده هو بس */
function own_(doc, quizzes) {
  var ids = doc.subjects.concat(quizzes.map(function (q) { return q.sid; }));
  return subjects_().filter(function (s) { return ids.indexOf(s.id) >= 0; });
}
function boot_(user) {
  var doc = get_('D:' + user.id), quizzes = [], progress = {};
  list_('Q:').forEach(function (r) {
    var q = r.value;
    if (q.owner === user.id || (q.public && doc.saved.indexOf(q.id) >= 0)) quizzes.push(q);
  });
  list_('P:' + user.id + ':').forEach(function (r) { progress[r.key.split(':').slice(2).join(':')] = r.value; });
  return { me: { id: user.id, name: user.name, phone: user.phone, role: user.role },
    doc: doc, subjects: own_(doc, quizzes), quizzes: quizzes, progress: progress };
}

/* أول تشغيل: يعمل المواد وحساب الأدمن، وينقل بيانات النسخة اللي فاتت لو موجودة */
function setup_(lock, readOnly) {
  var boss = get_('U:' + ADMIN_PHONE);
  if (boss) {
    if (boss.name === 'Admin') {
      if (readOnly) lock.waitLock(25000);
      ROWS_ = null;
      rename_(get_('U:' + ADMIN_PHONE), ADMIN_NAME);
    }
    return;
  }
  if (readOnly) lock.waitLock(25000);
  ROWS_ = null;
  if (get_('U:' + ADMIN_PHONE)) return;
  SEED.forEach(function (s) { put_('J:' + s.id, s); });
  var old = {}, sheet = book_().getSheetByName('DATA');
  if (sheet) sheet.getDataRange().getValues().slice(1).forEach(function (r) {
    if (r[0]) old[r[0]] = JSON.parse(join_(r.slice(2)));
  });
  var mine = old.subjects || SEED;
  mine.forEach(function (s) { put_('J:' + s.id, s); });
  var admin = newUser_(ADMIN_PHONE, ADMIN_NAME, ADMIN_PHONE, 'admin', mine.map(function (s) { return s.id; }));
  Object.keys(old).forEach(function (key) {
    if (key.indexOf('q:') === 0) {
      var q = old[key];
      q.owner = admin.id; q.author = admin.name; q.public = false;
      put_('Q:' + q.id, q);
    } else if (key.indexOf('p:') === 0) {
      put_('P:' + admin.id + ':' + key.slice(2), old[key]);
    }
  });
}

var SEED = [
{id:"s1",name:"Economics & Sustainable Development",code:"LRA 201 / 212",icon:"📈",note:"مادة اقتصاد. المصطلحات بالإنجليزي والشرح بالعربي المصري. ركّز على المقارنات وفخاخ الامتحان والمسائل الصغيرة."},
{id:"s2",name:"Safety and Risk Management",code:"LRA 113 / LRA 208 / IME 111",icon:"🦺",note:"مادة سلامة وإدارة مخاطر. ركّز على التعريفات وأنواع المخاطر وخطوات تقييمها وأسئلة المواقف."},
{id:"s3",name:"Mathematics 3",code:"MTH 211",icon:"📐",note:"مادة رياضيات. الأسئلة أغلبها مسائل، والحل خطوة خطوة زي نموذج الامتحان. اكتب كل المعادلات بـ LaTeX وراجع كل حل بنفسك."},
{id:"s4",name:"Introduction to Electrical Engineering",code:"ECE 211",icon:"⚡",note:"مادة دوائر وهندسة كهربية. ركّز على المسائل بالوحدات والقوانين المستخدمة في كل خطوة، والمعادلات بـ LaTeX."},
{id:"s5",name:"Intro to Energy, Environmental & Chemical Engineering",code:"CPE 211",icon:"🧪",note:"مادة هندسة كيميائية وطاقة وبيئة. ركّز على المفاهيم ومسائل الاتزان والوحدات، والمعادلات بـ LaTeX."},
{id:"s6",name:"Computer Programming",code:"CSE 211",icon:"💻",note:"مادة برمجة. حط أي كود بين ثلاث علامات backtick. ركّز على أسئلة توقع الناتج واكتشاف الغلط وكتابة كود خطوة خطوة."},
{id:"s7",name:"Introduction to Mechanical Engineering",code:"IME 211",icon:"⚙️",note:"مادة هندسة ميكانيكية. ركّز على المفاهيم والمسائل بالوحدات خطوة خطوة، والمعادلات بـ LaTeX."}
];