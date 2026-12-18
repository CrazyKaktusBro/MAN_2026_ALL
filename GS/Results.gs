// Results.gs — таблиці «результати», імена та журі (перевіряючі). Лежить у тому ж проєкті Apps Script, що й Code.gs.
//
// Структура: olympiads/<Олімпіада>/<Область>/<Район>/<клас>/Реєстр/результати
//            (якщо в області немає папок районів — те саме всередині папки області)
// Стовпці:   Код учня | Завдання 1 (бали) … Завдання N (бали) | Сума | Перевіряючий | Статус | ПІБ
//
// Запуск вручну:
//   buildResults() — створити/оновити таблиці «результати» в усіх районах і класах
//   fillNames()    — підтягнути імена в останній стовпець (робити ПІСЛЯ перевірки)

var RES_NAME = 'результати';

function classFolders_(of) {
  var out = [], it = of.getFolders();
  while (it.hasNext()) {
    var f = it.next(), m = f.getName().trim().match(/^0*(\d+)/);
    if (m) out.push({ k: m[1], f: f });
  }
  out.sort(function (a, b) { return a.k - b.k; });
  return out;
}

function leafLabel_(l) { return l.region + (l.district ? ' / ' + l.district : ''); }

function getResults_(kf) {
  var rf = sub_(kf, 'Реєстр', true), it = rf.getFilesByType(MimeType.GOOGLE_SHEETS), file = null;
  while (it.hasNext()) {
    var f = it.next();
    if (f.getName().trim().toLowerCase() === RES_NAME) { file = f; break; }
  }
  var sh;
  if (file) {
    sh = SpreadsheetApp.open(file).getSheets()[0];
  } else {
    var tf = sub_(kf, 'завдання', false), n = tf ? listPdfs_(tf).length : 0;
    if (!n) return null;
    var ss = SpreadsheetApp.create(RES_NAME);
    DriveApp.getFileById(ss.getId()).moveTo(rf);
    sh = ss.getSheets()[0];
    var head = ['Код учня'];
    for (var i = 1; i <= n; i++) head.push('Завдання ' + i + ' (бали)');
    head.push('Сума', 'Перевіряючий', 'Статус', 'ПІБ');
    sh.getRange(1, 1, 1, head.length).setValues([head]);
    sh.setFrozenRows(1);
  }
  var h = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  return { sh: sh, N: h.indexOf('Сума') - 1, nameCol: h.indexOf('ПІБ') + 1 };
}

// Додає в таблицю коди учнів, у яких є папка у «відповіді»
function syncRows_(sh, kf) {
  var af = sub_(kf, 'відповіді', false);
  if (!af) return;
  var have = {}, n = sh.getLastRow() - 1;
  if (n > 0) sh.getRange(2, 1, n, 1).getValues().forEach(function (r) { have[String(r[0])] = true; });
  var add = [], it = af.getFolders();
  while (it.hasNext()) {
    var c = it.next().getName().trim();
    if (c && !have[c]) add.push(c);
  }
  if (!add.length) return;
  add.sort();
  var r0 = sh.getLastRow() + 1, rg = sh.getRange(r0, 1, add.length, 1);
  rg.setNumberFormat('@');
  rg.setValues(add.map(function (c) { return [c]; }));
}

function buildResults() {
  var leaves = allLeaves_();
  Logger.log('Кінцевих папок (район або область без районів): ' + leaves.length);
  leaves.forEach(function (l) {
    classFolders_(l.f).forEach(function (c) {
      var tag = l.olymp + ' / ' + leafLabel_(l) + ' / ' + c.k;
      try {
        var res = getResults_(c.f);
        if (!res) { Logger.log(tag + ': у папці «завдання» немає PDF — таблицю не створено'); return; }
        syncRows_(res.sh, c.f);
        var cnt = res.sh.getLastRow() - 1;
        Logger.log(tag + ': «результати» готові, учнів: ' + cnt + (cnt < 1 ? ' (рядки з’являться після першого завантаження файлів учнями)' : ''));
      } catch (e) {
        Logger.log(tag + ': ПОМИЛКА — ' + e);
      }
    });
  });
}

// Усі коди → ПІБ з файлу «<Олімпіада>_реєстр» кінцевої папки (з усіх аркушів)
function registryMap_(olymp, of) {
  var it = of.getFilesByName(olymp + '_реєстр'), map = {}, found = false;
  while (it.hasNext()) {
    found = true;
    SpreadsheetApp.open(it.next()).getSheets().forEach(function (sh) {
      var n = sh.getLastRow() - 1;
      if (n > 0) sh.getRange(2, 1, n, 2).getValues().forEach(function (r) { if (r[0]) map[String(r[0])] = String(r[1]); });
    });
  }
  return found ? map : null;
}

function fillNames() {
  allLeaves_().forEach(function (l) {
    var map = registryMap_(l.olymp, l.f), tag = l.olymp + ' / ' + leafLabel_(l);
    if (!map) { Logger.log(tag + ': файл «' + l.olymp + '_реєстр» не знайдено в цій папці'); return; }
    classFolders_(l.f).forEach(function (c) {
      var res = getResults_(c.f);
      if (!res) { Logger.log(tag + ' / ' + c.k + ': немає таблиці «результати» (спершу запустіть buildResults)'); return; }
      var m = res.sh.getLastRow() - 1;
      if (m < 1) { Logger.log(tag + ' / ' + c.k + ': у «результати» ще немає учнів'); return; }
      var codes = res.sh.getRange(2, 1, m, 1).getValues(), filled = 0;
      res.sh.getRange(2, res.nameCol, m, 1).setValues(codes.map(function (r) {
        var nm = map[String(r[0])] || '';
        if (nm) filled++;
        return [nm];
      }));
      Logger.log(tag + ' / ' + c.k + ': імена підтягнуто для ' + filled + ' з ' + m);
    });
  });
}

// ====================== ЖУРІ (перевіряючі) ======================
// Таблиці журі лежать у olympiads/<Олімпіада>/Журі/ (Google-таблиці, будь-яка кількість). Колонки:
//   Email | ПІБ | Область | Район | Клас   (порожній «Район» = усі райони області; порожній «Клас» = усі класи;
//                                           класи: «9», «9, 10», «9-11»)
// Рядки без «Області» ігноруються — журі завжди обмежене своєю областю/районом.
// Вхід: пошта → код підтвердження на цю пошту → лише роботи з папок області/району цього журі.

function juryScopes_(email) {
  var em = String(email).trim().toLowerCase(), cfg = getCtrl_(), scopes = [], name = '';
  Object.keys(cfg).forEach(function (k) {
    var o = cfg[k].name, of = findOlympFolder_(o), jf = of ? findFolderCI_(of, 'журі') : null;
    if (!jf) return;
    var it = jf.getFilesByType(MimeType.GOOGLE_SHEETS);
    while (it.hasNext()) {
      SpreadsheetApp.open(it.next()).getSheets()[0].getDataRange().getValues().forEach(function (r) {
        if (cell_(r, 0).toLowerCase() !== em || !cell_(r, 2)) return;
        scopes.push({ olymp: o, region: cell_(r, 2), district: cell_(r, 3), classes: parseClasses_(cell_(r, 4)) });
        if (!name && cell_(r, 1)) name = cell_(r, 1);
      });
    }
  });
  return { scopes: scopes, name: name };
}

// «9», «9, 10», «9-11» -> ['9','10','11']; порожньо -> [] (усі класи)
function parseClasses_(v) {
  var out = [];
  String(v || '').replace(/\s*[-–—]\s*/g, '-').split(/[,;\s]+/).forEach(function (t) {
    var m = t.match(/^(\d{1,2})-(\d{1,2})$/);
    if (m) { for (var k = +m[1]; k <= +m[2] && k <= 12; k++) if (out.indexOf(String(k)) < 0) out.push(String(k)); }
    else if (/^\d{1,2}$/.test(t) && out.indexOf(String(+t)) < 0) out.push(String(+t));
  });
  return out;
}

function classAllowed_(l, k) {
  var c = (l && l.classes) || [];
  return !c.length || c.indexOf(String(k).replace(/^0+/, '')) >= 0;
}

// Одна папка може прийти з кількох рядків журі (різні класи) — об'єднуємо класи
function mergeLeaves_(leaves) {
  var by = {}, out = [];
  leaves.forEach(function (l) {
    var m = by[l.id];
    if (!m) { by[l.id] = l; out.push(l); return; }
    m.classes = (!m.classes.length || !l.classes.length) ? [] : m.classes.concat(l.classes.filter(function (x) { return m.classes.indexOf(x) < 0; }));
  });
  return out;
}

// Кінцеві папки, доступні за областями/районами журі
function leavesFor_(scopes) {
  var out = [];
  scopes.forEach(function (s) {
    var of = findOlympFolder_(s.olymp), rf = of ? findFolderCI_(of, s.region) : null;
    if (!rf) return;
    var df = s.district ? findFolderCI_(rf, s.district) : null;
    if (df && isLeaf_(df)) { out.push({ olymp: s.olymp, region: s.region, district: s.district, id: df.getId(), classes: s.classes || [] }); return; }
    if (isLeaf_(rf)) { out.push({ olymp: s.olymp, region: s.region, district: '', id: rf.getId(), classes: s.classes || [] }); return; }
    if (s.district) return;
    var it = rf.getFolders();
    while (it.hasNext()) {
      var d = it.next();
      if (isLeaf_(d)) out.push({ olymp: s.olymp, region: s.region, district: d.getName().trim(), id: d.getId(), classes: s.classes || [] });
    }
  });
  return out;
}

function gLogin_(d) {
  var email = String(d.email || '').trim().toLowerCase();
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(email)) return json_({ ok: false, error: 'bad email' });
  var cache = CacheService.getScriptCache();
  if (cache.get('jr:' + email)) return json_({ ok: true });      // код не частіше ніж раз на хвилину
  cache.put('jr:' + email, '1', 60);
  var j = juryScopes_(email);
  if (j.scopes.length) {
    var b = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, Utilities.getUuid());
    var n = ((b[0] & 255) * 65536 + (b[1] & 255) * 256 + (b[2] & 255)) % 1000000, code = ('000000' + n).slice(-6);
    cache.put('jc:' + email, JSON.stringify({ code: code, tries: 0 }), 600);
    try {
      MailApp.sendEmail(email, 'Код підтвердження для журі МАН 2026', 'Ваш код підтвердження: ' + code + '\n\nКод діє 10 хвилин.');
    } catch (e) { console.error('jury mail: ' + e); }
  }
  return json_({ ok: true });   // відповідь однакова, чи знайдено пошту, чи ні
}

function gVerify_(d) {
  var email = String(d.email || '').trim().toLowerCase(), cache = CacheService.getScriptCache(), raw = cache.get('jc:' + email);
  if (!raw) return json_({ ok: false, error: 'bad code' });
  var c = JSON.parse(raw);
  if (c.tries >= 5) { cache.remove('jc:' + email); return json_({ ok: false, error: 'bad code' }); }
  if (String(d.code || '').trim() !== c.code) {
    c.tries++;
    cache.put('jc:' + email, JSON.stringify(c), 600);
    return json_({ ok: false, error: 'bad code' });
  }
  cache.remove('jc:' + email);
  var j = juryScopes_(email), leaves = mergeLeaves_(leavesFor_(j.scopes));
  if (!leaves.length) return json_({ ok: false, error: 'no folders' });
  var token = Utilities.getUuid().replace(/-/g, ''), name = j.name || email, olymps = [];
  leaves.forEach(function (l) { if (olymps.indexOf(l.olymp) < 0) olymps.push(l.olymp); });
  cache.put('gs:' + token, JSON.stringify({ email: email, name: name, leaves: leaves }), 21600);
  return json_({ ok: true, token: token, name: name, olymps: olymps });
}

function gSession_(d) {
  var raw = CacheService.getScriptCache().get('gs:' + String(d.token || ''));
  return raw ? JSON.parse(raw) : null;
}

function leafAllowed_(s, id) {
  for (var i = 0; i < s.leaves.length; i++) if (s.leaves[i].id === id) return s.leaves[i];
  return null;
}

function handleGrader_(d) {
  if (d.action === 'g_login') return gLogin_(d);
  if (d.action === 'g_verify') return gVerify_(d);
  var s = gSession_(d);
  if (!s) return json_({ ok: false, error: 'bad session' });
  if (d.action === 'g_classes') return gClasses_(s, String(d.olymp || ''));
  if (d.action === 'g_next') return gNext_(s, String(d.olymp || ''), String(d.only || '').replace(/^0+/, ''));
  if (d.action === 'g_file') return gFile_(s, d);
  if (d.action === 'g_save') return gSave_(s, d);
  return json_({ ok: false, error: 'bad action' });
}

function claimKey_(leafId, k, code) { return 'claim:' + leafId + ':' + k + ':' + code; }

function gClasses_(s, olymp) {
  var set = {};
  s.leaves.forEach(function (l) {
    if (l.olymp !== olymp) return;
    classFolders_(DriveApp.getFolderById(l.id)).forEach(function (c) { if (classAllowed_(l, c.k)) set[c.k] = true; });
  });
  return json_({ ok: true, list: Object.keys(set).sort(function (a, b) { return a - b; }) });
}

// Наступна неперевірена робота лише з папок цього журі. Узята робота закріплюється за ним на 30 хв.
// типи відповідей класу за номерами завдань: ['text','file','test1',…]
function typesFor_(cf, n) {
  var cache = CacheService.getScriptCache(), key = 'gt:' + cf.getId() + ':' + n, hit = cache.get(key);
  if (hit) return JSON.parse(hit);
  var tf = sub_(cf, 'завдання', false), tt = tf ? readTypes_(tf) : {}, a = [];
  for (var i = 1; i <= n; i++) a.push(tt[i] || 'file');
  cache.put(key, JSON.stringify(a), 60);
  return a;
}
function gNext_(s, olymp, only) {
  var cache = CacheService.getScriptCache(), lock = LockService.getScriptLock(), name = s.email;
  lock.waitLock(20000);
  try {
    var pick = null, remaining = 0;
    var leaves = s.leaves.filter(function (l) { return l.olymp === olymp; });
    for (var li = 0; li < leaves.length && !pick; li++) {
      var l = leaves[li], lf = DriveApp.getFolderById(l.id);
      var cl = classFolders_(lf).filter(function (c) { return (!only || c.k === only) && classAllowed_(l, c.k); });
      for (var ci = 0; ci < cl.length && !pick; ci++) {
        var c = cl[ci], res = getResults_(c.f);
        if (!res) continue;
        syncRows_(res.sh, c.f);
        var n = res.sh.getLastRow() - 1;
        if (n < 1) continue;
        var rows = res.sh.getRange(2, 1, n, res.nameCol).getValues(), af = sub_(c.f, 'відповіді', false), unchecked = 0, found = null;
        rows.forEach(function (r) {
          if (String(r[res.N + 3]) === 'перевірено') return;
          unchecked++;
          if (found) return;
          var code = String(r[0]), who = cache.get(claimKey_(l.id, c.k, code));
          if (who && who !== name) return;
          var pf = af ? sub_(af, code, false) : null;
          if (!pf || !pf.getFiles().hasNext()) return;
          found = { code: code, pf: pf };
        });
        if (found) { pick = { leaf: l, k: c.k, code: found.code, pf: found.pf, n: res.N, cf: c.f }; remaining = unchecked; }
      }
    }
    if (!pick) return json_({ ok: true, done: true });
    cache.put(claimKey_(pick.leaf.id, pick.k, pick.code), name, 1800);
    return json_({ ok: true, leaf: pick.leaf.id, label: leafLabel_(pick.leaf), klass: pick.k, code: pick.code, n: pick.n, remaining: remaining, files: listMy_(pick.pf), types: typesFor_(pick.cf, pick.n) });
  } finally {
    try { lock.releaseLock(); } catch (e0) {}
  }
}

function gFile_(s, d) {
  var l = leafAllowed_(s, String(d.leaf || ''));
  if (!l || !classAllowed_(l, d.klass)) return json_({ ok: false, error: 'forbidden' });
  var kf = findClassFolder_(DriveApp.getFolderById(l.id), d.klass), af = kf ? sub_(kf, 'відповіді', false) : null;
  var pf = af ? sub_(af, String(d.code || ''), false) : null;
  if (!pf) return json_({ ok: false, error: 'not found' });
  var it = pf.getFiles();
  while (it.hasNext()) {   // віддаємо лише файли з папки цього учня
    var f = it.next();
    if (f.getId() === d.id) return json_({ ok: true, b64: Utilities.base64Encode(f.getBlob().getBytes()) });
  }
  return json_({ ok: false, error: 'not found' });
}

function gSave_(s, d) {
  var l = leafAllowed_(s, String(d.leaf || ''));
  if (!l || !classAllowed_(l, d.klass)) return json_({ ok: false, error: 'forbidden' });
  var kf = findClassFolder_(DriveApp.getFolderById(l.id), d.klass);
  if (!kf) return json_({ ok: false, error: 'no class' });
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var res = getResults_(kf);
    if (!res) return json_({ ok: false, error: 'no results' });
    var N = res.N, sh = res.sh, scores = d.scores || [];
    if (scores.length !== N) return json_({ ok: false, error: 'bad scores' });
    var nums = scores.map(function (x) {
      var v = parseFloat(String(x).replace(',', '.'));
      return (isNaN(v) || v < 0 || v > 1000) ? null : v;
    });
    if (nums.indexOf(null) >= 0) return json_({ ok: false, error: 'bad scores' });
    var n = sh.getLastRow() - 1, codes = n > 0 ? sh.getRange(2, 1, n, 1).getValues() : [], row = 0;
    for (var i = 0; i < codes.length; i++) if (String(codes[i][0]) === String(d.code)) { row = i + 2; break; }
    if (!row) return json_({ ok: false, error: 'not found' });
    if (String(sh.getRange(row, N + 4).getValue()) === 'перевірено') return json_({ ok: false, error: 'already' });
    sh.getRange(row, 2, 1, N).setValues([nums]);
    sh.getRange(row, N + 2).setFormulaR1C1('=SUM(RC[-' + N + ']:RC[-1])');
    sh.getRange(row, N + 3, 1, 2).setValues([[s.name, 'перевірено']]);
    CacheService.getScriptCache().remove(claimKey_(l.id, String(d.klass).replace(/^0+/, ''), String(d.code)));
    return json_({ ok: true });
  } finally {
    try { lock.releaseLock(); } catch (e0) {}
  }
}

// Запустіть вручну: показує всі рядки таблиць журі й скільки папок із роботами відкрито кожному
function checkJury() {
  var cfg = getCtrl_();
  Object.keys(cfg).forEach(function (k) {
    var o = cfg[k].name, of = findOlympFolder_(o), jf = of ? findFolderCI_(of, 'журі') : null;
    if (!jf) { Logger.log(o + ': папки «Журі» немає'); return; }
    var it = jf.getFilesByType(MimeType.GOOGLE_SHEETS), cnt = 0;
    while (it.hasNext()) {
      var f = it.next();
      SpreadsheetApp.open(f).getSheets()[0].getDataRange().getValues().forEach(function (r) {
        var em = cell_(r, 0);
        if (em.indexOf('@') < 0) return;
        var reg = cell_(r, 2), dis = cell_(r, 3);
        var cls = parseClasses_(cell_(r, 4)), n = reg ? leavesFor_([{ olymp: o, region: reg, district: dis, classes: cls }]).length : 0;
        Logger.log(o + ' | ' + f.getName() + ' | ' + em + ' | ' + (reg ? reg + (dis ? ' / ' + dis : '') : 'немає області — рядок ігнорується') +
                   ' | класи: ' + (cls.length ? cls.join(', ') : 'усі') + ' → папок із роботами: ' + n + (reg && !n ? '  ⚠ перевірте назви області/району та що всередині є папки класів' : ''));
        cnt++;
      });
    }
    if (!cnt) Logger.log(o + ': у «Журі» немає жодного рядка з поштою');
  });
}


// Запустіть вручну: перевіряє, чому код підтвердження може не надходити конкретному журі.
// Впишіть пошту між лапками, збережіть і запустіть testJuryLogin.
var JURY_TEST_EMAIL = '';

function testJuryLogin() {
  var em = String(JURY_TEST_EMAIL).trim().toLowerCase();
  if (!em) { Logger.log('Впишіть пошту журі у JURY_TEST_EMAIL'); return; }
  var j = juryScopes_(em);
  Logger.log('Знайдено рядків журі для ' + em + ': ' + j.scopes.length +
             (j.scopes.length ? '' : ' — пошти немає в таблицях «Журі» (або в її рядку не заповнена «Область»)'));
  j.scopes.forEach(function (s) {
    Logger.log(' • ' + s.olymp + ' | ' + s.region + (s.district ? ' / ' + s.district : '') + ' | класи: ' + (s.classes.length ? s.classes.join(', ') : 'усі') + ' → папок із роботами: ' + leavesFor_([s]).length);
  });
  if (!j.scopes.length) return;
  try {
    MailApp.sendEmail(em, 'Тест: код журі МАН 2026', 'Це тестовий лист. Якщо ви його бачите, пошта працює.');
    Logger.log('Тестовий лист надіслано. Залишок листів на сьогодні: ' + MailApp.getRemainingDailyQuota());
  } catch (e) {
    Logger.log('ПОМИЛКА надсилання листа: ' + e);
  }
}
