// МАН_2026 — бекенд: реєстрація з кодом, вхід за кодом, видача завдань (PDF і картинки) з Google Диска.

// false — не надсилати лист із кодом (для перевірки: чи причина збою саме в пошті)
var SEND_MAIL = true;

var HEADERS = ['Час', 'Email', 'ПІБ', 'Олімпіада', 'Код', 'Область', 'Школа', 'Клас', 'Район', 'Вчитель(і)'];
var ALPHABET = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789'; // 32 символи без 0/O, 1/I

// Назва кореневої папки на Диску. Усередині — підпапки з назвами олімпіад
// (Математика, Фізика, Інформатика, Українська мова, Хімія), а в них — файли завдань (PDF або PNG/JPG/WEBP/GIF).
var ROOT_FOLDER_NAME = 'olympiads';

// ---------- Таблиця ----------
// Таблиця реєстрацій лежить у корені папки olympiads (поруч із «Управління» та папками олімпіад);
// всі реєстрації — на першому аркуші. Береться перша таблиця, у назві якої є «реєстрац».
var REG_NAME = 'МАН_2026-реєстрації';

function getSheet_() {
  var cache = CacheService.getScriptCache(), id = cache.get('regsheet'), ss = null;
  if (id) { try { ss = SpreadsheetApp.openById(id); } catch (e) { ss = null; } }
  if (!ss) {
    var folder = getRoot_(), it = folder.getFilesByType(MimeType.GOOGLE_SHEETS), file = null;
    while (it.hasNext()) {
      var f = it.next();
      if (f.getName().toLowerCase().indexOf('реєстрац') >= 0) { file = f; break; }
    }
    if (file) {
      ss = SpreadsheetApp.open(file);
    } else {
      ss = SpreadsheetApp.create(REG_NAME);
      DriveApp.getFileById(ss.getId()).moveTo(folder);
    }
    cache.put('regsheet', ss.getId(), 600);
  }
  var sh = ss.getSheets()[0];
  var head = sh.getRange(1, 1, 1, HEADERS.length).getValues()[0];
  if (head.join('|') !== HEADERS.join('|')) {
    sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
  }
  return sh;
}

function readRows_(sh) {
  var n = sh.getLastRow() - 1;
  return n > 0 ? sh.getRange(2, 1, n, HEADERS.length).getValues() : [];
}

function clean_(v) {
  v = String(v || '').trim().slice(0, 200);
  return /^[=+\-@]/.test(v) ? "'" + v : v;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// ---------- Коди ----------
function newCode_(used) {
  for (var t = 0; t < 50; t++) {
    var bytes = Utilities.computeDigest(
      Utilities.DigestAlgorithm.SHA_256,
      Utilities.getUuid() + Utilities.getUuid()
    );
    var code = '';
    for (var i = 0; i < 8; i++) code += ALPHABET.charAt((bytes[i] & 255) % 32);
    if (!used[code]) return code;
  }
  throw new Error('Не вдалося згенерувати код');
}

function findUser_(rows, code) {
  var c = String(code || '').trim().toUpperCase();
  if (c.length !== 8) return null;
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i][4]).toUpperCase() === c) return rows[i];
  }
  return null;
}

// ---------- Диск ----------
function findFolderCI_(parent, name) {   // без урахування регістру та зайвих пробілів
  var want = String(name).trim().toLowerCase(), it = parent.getFolders();
  while (it.hasNext()) { var f = it.next(); if (f.getName().trim().toLowerCase() === want) return f; }
  return null;
}

// Папка класу: «9», «9 клас», «09», «9-й» береться за номером на початку назви
function findClassFolder_(of, klass) {
  var k = String(klass).trim();
  if (!k) return null;
  var re = new RegExp('^0*' + k + '(\\D|$)'), it = of.getFolders();
  while (it.hasNext()) { var f = it.next(); if (re.test(f.getName().trim())) return f; }
  return null;
}

function findOlympFolder_(olymp) {
  return findFolderCI_(getRoot_(), olymp);
}

// Файл завдання: PDF або картинка (PNG, JPG, WEBP, GIF). Повертає MIME або null, якщо файл не підходить.
function mimeOfTask_(f) {
  var mt = f.getMimeType(), nm = f.getName().toLowerCase();
  if (mt === MimeType.PDF || /\.pdf$/.test(nm)) return 'application/pdf';
  if (/^image\/(png|jpeg|webp|gif)$/.test(mt)) return mt;
  if (/\.png$/.test(nm)) return 'image/png';
  if (/\.jpe?g$/.test(nm)) return 'image/jpeg';
  if (/\.webp$/.test(nm)) return 'image/webp';
  if (/\.gif$/.test(nm)) return 'image/gif';
  return null;
}

function listPdfs_(folder) {
  var it = folder.getFiles(), out = [];
  while (it.hasNext()) {
    var f = it.next(), mime = mimeOfTask_(f);
    if (mime) out.push({ id: f.getId(), name: f.getName(), mime: mime });
  }
  out.sort(function (a, b) { return a.name.localeCompare(b.name, undefined, { numeric: true }); });
  return out;
}

/* що скрипт бачить у папці olympiads
function debugTaskFolder() {
  var E = { olymp: 'ТЕСТ', region: 'Харківська область', district: 'Шевченківський район', klass: '9' };
  function names(f) { var a = [], it = f.getFolders(); while (it.hasNext()) a.push('[' + it.next().getName() + ']'); return a.join(' ') || '— пусто —'; }

  var root = getRoot_();
  Logger.log('Корень: ' + root.getName() + ' → ' + names(root));

  var of = findOlympFolder_(E.olymp);
  if (!of) { Logger.log('✗ Нет папки олимпиады «' + E.olymp + '»'); return; }
  Logger.log('✓ Олимпиада → ' + names(of));

  var rf = findFolderCI_(of, E.region);
  if (!rf) { Logger.log('✗ Нет папки области «' + E.region + '»'); return; }
  Logger.log('✓ Область → ' + names(rf));

  var df = E.district ? findFolderCI_(rf, E.district) : null;
  if (E.district && !df) { Logger.log('✗ Нет папки района «' + E.district + '»'); return; }
  var lf = df || rf;
  Logger.log('✓ Конечная: ' + lf.getName() + ' → ' + names(lf));

  var kf = findClassFolder_(lf, E.klass);
  if (!kf) { Logger.log('✗ Нет папки класса «' + E.klass + '» (имя должно начинаться с номера)'); return; }
  Logger.log('✓ Класс: ' + kf.getName() + ' → ' + names(kf));

  var tf = sub_(kf, 'завдання', false);
  if (!tf) { Logger.log('✗ Нет папки «завдання»'); return; }
  var it = tf.getFiles();
  while (it.hasNext()) { var f = it.next(); Logger.log('файл [' + f.getName() + '] mime=' + f.getMimeType() + ' → ' + mimeOfTask_(f)); }
}
*/

// ---------- таблиця «Управління» ----------
// Колонки: Олімпіада | Реєстрація з | Реєстрація до | Вхід з | Вхід до | Стоп
var CTRL_NAME = 'Управління';
// Список олімпіад береться з таблиці «Управління» (стовпець A). приклад для першого створення таблиці.
var DEFAULT_OLYMPS = ['Математика', 'Фізика', 'Інформатика', 'Українська мова', 'Хімія'];
var GRACE_MS = 30000;
var BIG = 8.64e15;

function getRoot_() {
  var f = findFolderCI_(DriveApp.getRootFolder(), ROOT_FOLDER_NAME);
  if (f) return f;
  var r = DriveApp.getFoldersByName(ROOT_FOLDER_NAME);   // запасний варіант: де завгодно на Диску
  if (!r.hasNext()) throw new Error('Папку "' + ROOT_FOLDER_NAME + '" не знайдено');
  return r.next();
}

//«До» без часу діє до кінця доби.
function ts_(v, end) {
  if (v === '' || v == null) return null;
  var d = v;
  if (!(d instanceof Date)) {
    var m = String(v).trim().match(/^(\d{1,2})\.(\d{1,2})\.(\d{4})(?:\s+(\d{1,2}):(\d{2}))?$/);
    if (!m) return end ? 0 : BIG;
    d = new Date(+m[3], m[2] - 1, +m[1], +(m[4] || 0), +(m[5] || 0));
  }
  var t = d.getTime();
  if (end && d.getHours() === 0 && d.getMinutes() === 0) t += 86400000;
  return t;
}

function colIdx_(head, rx, fallback) {
  for (var j = 0; j < head.length; j++) if (rx.test(String(head[j]).trim().toLowerCase())) return j;
  return fallback;
}

function todSec_(s) {
  var m = String(s || '').trim().match(/^(\d{1,2}):(\d{2})(?::(\d{2}))?\s*(am|pm)?$/i);
  if (!m) return null;
  var h = +m[1], ap = (m[4] || '').toLowerCase();
  if (ap === 'pm' && h < 12) h += 12;
  if (ap === 'am' && h === 12) h = 0;
  return h * 3600 + (+m[2]) * 60 + (+m[3] || 0);
}

// «прокторінг є» / «так»; «немає», «ні», «без…»
function needProct_(v) {
  var t = String(v || '').trim().toLowerCase();
  if (!t) return false;
  if (/(^|\s)(ні|нет|нема|немає|без|no|0|-)(\s|$)/.test(t)) return false;
  return /є|так|yes|true|1|\+|да/.test(t);
}

// Управління: Олімпіада | Реєстрація з | Реєстрація до | Вхід з | Вхід до | Старт | Фініш | Прокторінг
// Старт/Фініш — час доби (гг:хх:сс): працювати з завданнями можна лише в цьому проміжку в дні, коли відкритий вхід.
function getCtrl_() {
  var cache = CacheService.getScriptCache(), hit = cache.get('ctrl');
  if (hit) return JSON.parse(hit);
  var root = getRoot_(), it = root.getFilesByName(CTRL_NAME), ss;
  if (it.hasNext()) {
    ss = SpreadsheetApp.open(it.next());
  } else {
    ss = SpreadsheetApp.create(CTRL_NAME);
    DriveApp.getFileById(ss.getId()).moveTo(root);
    var sh0 = ss.getSheets()[0];
    sh0.getRange(1, 1, 1, 8).setValues([['Олімпіада', 'Реєстрація з', 'Реєстрація до', 'Вхід з', 'Вхід до', 'Старт', 'Фініш', 'Прокторінг']]);
    sh0.getRange(2, 1, DEFAULT_OLYMPS.length, 1).setValues(DEFAULT_OLYMPS.map(function (o) { return [o]; }));
  }
  var rng = ss.getSheets()[0].getDataRange(), vals = rng.getValues(), disp = rng.getDisplayValues(), head = vals[0] || [];
  var iRF = colIdx_(head, /^реєстрація\s*з/, 1), iRT = colIdx_(head, /^реєстрація\s*до/, 2),
      iIF = colIdx_(head, /^вхід\s*з/, 3), iIT = colIdx_(head, /^вхід\s*до/, 4),
      iS = colIdx_(head, /^старт/, 5), iE = colIdx_(head, /^фініш/, 6), iP = colIdx_(head, /^проктор/, 7), cfg = {};
  for (var i = 1; i < vals.length; i++) {
    var r = vals[i];
    if (!r[0]) continue;
    cfg[String(r[0]).trim().toLowerCase()] = {
      name: String(r[0]).trim(),
      regFrom: ts_(r[iRF], false), regTo: ts_(r[iRT], true),
      inFrom: ts_(r[iIF], false), inTo: ts_(r[iIT], true),
      tS: todSec_(disp[i][iS]), tE: todSec_(disp[i][iE]),
      proct: needProct_(r[iP])
    };
  }
  cache.put('ctrl', JSON.stringify(cfg), 10);
  return cfg;
}

function secOfDay_(ms) {
  var p = Utilities.formatDate(new Date(ms), Session.getScriptTimeZone(), 'HH:mm:ss').split(':');
  return (+p[0]) * 3600 + (+p[1]) * 60 + (+p[2]);
}

function win_(c, from, to, now) {
  if (!c) return { s: 'closed' };
  if (c[from] != null && now < c[from]) return { s: 'soon', at: c[from] };
  if (c[to] != null && now >= c[to]) return { s: 'closed' };
  var until = c[to];
  if (from === 'inFrom' && (c.tS != null || c.tE != null)) {
    var sod = secOfDay_(now), base = now - sod * 1000;
    if (c.tS != null && sod < c.tS) return { s: 'soon', at: base + c.tS * 1000 };
    if (c.tE != null) {
      if (sod >= c.tE) return { s: 'closed' };
      var fin = base + c.tE * 1000;
      until = until == null ? fin : Math.min(until, fin);
    }
  }
  return { s: 'open', until: until };
}

// ---------- Структура: olympiads/<Олімпіада>/<Область>/<Район>/ ----------
// У папці району (або області, якщо в ній немає папок районів) лежить усе:
//   <клас>/завдання, <клас>/відповіді, <клас>/Реєстр/результати та файл «<Олімпіада>_реєстр».
function isLeaf_(f) {
  var it = f.getFolders();
  while (it.hasNext()) { if (/^\s*\d/.test(it.next().getName())) return true; }
  return false;
}

function leafFolder_(olymp, region, district) {
  var of = findOlympFolder_(olymp), rf = of ? findFolderCI_(of, region) : null;
  if (!rf) return null;
  var df = district ? findFolderCI_(rf, district) : null;
  if (df) return df;
  return isLeaf_(rf) ? rf : null; 
}

function leafOf_(u) {
  var cache = CacheService.getScriptCache(), key = 'leaf:' + [u[3], u[5], u[8]].join('|'), id = cache.get(key);
  if (id) { try { var f0 = DriveApp.getFolderById(id); if (!f0.isTrashed()) return f0; } catch (e) {} }
  var f = leafFolder_(u[3], String(u[5]).trim(), String(u[8] || '').trim());
  if (f) cache.put(key, f.getId(), 120);
  return f;
}

function hasLeaf_(o, region, district) {
  var cache = CacheService.getScriptCache(), key = 'hl:' + [o, region, district].join('|'), hit = cache.get(key);
  if (hit !== null) return hit === '1';
  var ok = !!leafFolder_(o, region, district);
  cache.put(key, ok ? '1' : '0', 60);
  return ok;
}

// Усі кінцеві папки: [{olymp, region, district, f}]
function allLeaves_() {
  var out = [];
  Object.keys(getCtrl_()).forEach(function (k) {
    var o = getCtrl_()[k].name, of = findOlympFolder_(o);
    if (!of) return;
    var rit = of.getFolders();
    while (rit.hasNext()) {
      var rf = rit.next(), rn = rf.getName().trim();
      if (/^журі$/i.test(rn)) continue;
      if (isLeaf_(rf)) { out.push({ olymp: o, region: rn, district: '', f: rf }); continue; }
      var dit = rf.getFolders();
      while (dit.hasNext()) {
        var df = dit.next();
        if (isLeaf_(df)) out.push({ olymp: o, region: rn, district: df.getName().trim(), f: df });
      }
    }
  });
  return out;
}

function hasTasks_(o, region, district, klass) {
  var cache = CacheService.getScriptCache(), key = 'ht:' + [o, region, district, klass].join('|'), hit = cache.get(key);
  if (hit !== null) return hit === '1';
  var lf = leafFolder_(o, region, district), ok = false;
  if (lf) {
    if (klass) {
      var kf = findClassFolder_(lf, klass), tf = kf ? sub_(kf, 'завдання', false) : null;
      ok = !!tf && listPdfs_(tf).length > 0;
    } else ok = true;
  }
  cache.put(key, ok ? '1' : '0', 60);
  return ok;
}

function statusAll_(region, district, klass) {
  var cfg = getCtrl_(), now = Date.now(), out = {};
  Object.keys(cfg).forEach(function (k) {
    var c = cfg[k], o = c.name;
    if (region && !hasTasks_(o, String(region).trim(), String(district || '').trim(), String(klass || '').trim())) return;
    out[o] = { reg: win_(c, 'regFrom', 'regTo', now), login: win_(c, 'inFrom', 'inTo', now) };
  });
  return { ok: true, now: now, st: out };
}

// ---------- Списки областей, районів і шкіл ----------
//   «області» — один стовпець (назви областей);
//   «райони»  — Область | Район            (порожня «Область» = як у рядку вище);
//   «школи»   — Область | Район | Школа    (або двостовпцева: Область | Школа, якщо районів немає).
function rootSheet_(name) {
  var it = getRoot_().getFilesByType(MimeType.GOOGLE_SHEETS);
  while (it.hasNext()) {
    var f = it.next();
    if (f.getName().trim().toLowerCase() === name) return SpreadsheetApp.open(f).getSheets()[0].getDataRange().getValues();
  }
  return null;
}

function skipHead_(vals) {
  if (vals.length && /^(область|області|регіон|район|райони|школа|школи|region)$/i.test(String(vals[0][0]).trim())) return vals.slice(1);
  return vals;
}

function cell_(r, i) { return String(r[i] == null ? '' : r[i]).trim(); }

function getGeo_() {
  var cache = CacheService.getScriptCache(), hit = cache.get('geo');
  if (hit) return JSON.parse(hit);
  var regions = skipHead_(rootSheet_('області') || []).map(function (r) { return cell_(r, 0); }).filter(Boolean);
  var districts = {}, cur = '';
  skipHead_(rootSheet_('райони') || []).forEach(function (r) {
    var a = cell_(r, 0), b = cell_(r, 1);
    if (a) cur = a;
    if (b && cur) (districts[cur] = districts[cur] || []).push(b);
  });
  if (!regions.length) regions = Object.keys(districts);
  var out = { regions: regions, districts: districts };
  try { cache.put('geo', JSON.stringify(out), 300); } catch (e) {}
  return out;
}

function getSchoolsFor_(region, district) {
  var cache = CacheService.getScriptCache(), key = 'sch:' + region + '|' + district, hit = cache.get(key);
  if (hit) return JSON.parse(hit);
  var vals = skipHead_(rootSheet_('школи') || []);
  var three = vals.some(function (r) { return cell_(r, 2) !== ''; });
  var a = '', b = '', out = [], rl = region.toLowerCase(), dl = district.toLowerCase();
  vals.forEach(function (r) {
    var ra = cell_(r, 0), rb = three ? cell_(r, 1) : '', sc = cell_(r, three ? 2 : 1);
    if (ra) { if (ra !== a) b = ''; a = ra; }
    if (rb) b = rb;
    if (!sc || a.toLowerCase() !== rl) return;
    if (three && dl && b && b.toLowerCase() !== dl) return;
    out.push(sc);
  });
  try { cache.put(key, JSON.stringify(out), 300); } catch (e) {}
  return out;
}

/* як скрипт розпізнав таблиці «області», «райони», «школи»
function checkGeo() {
  CacheService.getScriptCache().remove('geo');
  var g = getGeo_();
  Logger.log('Областей: ' + g.regions.length + (g.regions.length ? ' (' + g.regions.slice(0, 3).join(', ') + '…)' : ' — таблицю «області» не знайдено'));
  Object.keys(g.districts).slice(0, 5).forEach(function (r) { Logger.log(r + ': районів ' + g.districts[r].length); });
  var r0 = g.regions[0];
  if (r0) { var d0 = (g.districts[r0] || [])[0] || ''; var sc = getSchoolsFor_(r0, d0); Logger.log('Школи для «' + r0 + (d0 ? ' / ' + d0 : '') + '»: ' + sc.length + (sc.length ? ' (' + sc.slice(0, 2).join(' | ') + ')' : '')); }
}
*/

// ---------- Тип відповіді на завдання ----------
// olympiads/<Олімпіада>/<клас>/завдання/<будь-яка таблиця>
// Розпізнаються такі розкладки (слова «текст»/«файл», регістр не важливий):
//   вертикально:  1 | текст      горизонтально:  1     2     3      просто список (рядок = завдання):  текст
//                 2 | файл                       текст файл  текст                                    файл
// Фоново відповідь файлом.

// Дебаг
function debugTypes() {
  var E = { olymp: 'ТЕСТ', region: 'Харківська область', district: 'Шевченківський район', klass: '9' };
  var lf = leafFolder_(E.olymp, E.region, E.district), kf = findClassFolder_(lf, E.klass), tf = sub_(kf, 'завдання', false);
  var it = tf.getFilesByType(MimeType.GOOGLE_SHEETS), names = [];
  while (it.hasNext()) names.push(it.next().getName());
  Logger.log('Таблиці в папці: ' + names.join(' | '));
  var sv = taskSheetValues_(tf);
  Logger.log('Прочитані рядки: ' + JSON.stringify(sv));
  Logger.log('Типи: ' + JSON.stringify(parseTypes_(sv)));
  Logger.log('Файли: ' + listPdfs_(tf).map(function (f, i) { return (i + 1) + '=' + f.name; }).join(', '));
}

function parseTypes_(vals) {
  var out = {}, seq = 0;
  function ty(c) {
    var t = String(c).trim().toLowerCase();
    return /^(текст|text)/.test(t) ? 'text'
    : /^(множинна-декілька|quiz-2)/.test(t) ? 'test1'
    : /^(файл|file)/.test(t) ? 'file' 
    : /^(множинна-одна|quiz-1)/.test(t) ? 'test2'
    : /^(true-false)/.test(t) ? 'tf1'
    : /^(правда-брехня)/.test(t) ? 'tf2'
    : /^(відповідність|match)/.test(t) ? 'match'
    : /^(послідовність|sequence)/.test(t) ? 'seq'
    : ''; }
  function nm(c) { var m = String(c).trim().match(/^\D{0,12}(\d{1,3})\D{0,3}$/); return m ? parseInt(m[1], 10) : 0; }
  vals.forEach(function (r, ri) {
    var tcols = [];
    r.forEach(function (c, j) { if (ty(c)) tcols.push(j); });
    if (!tcols.length) return;
    if (tcols.length === 1) {
      var j0 = tcols[0], num = 0, j;
      for (j = j0 - 1; j >= 0 && !num; j--) num = nm(r[j]);
      for (j = j0 + 1; j < r.length && !num; j++) num = nm(r[j]);
      out[num || ++seq] = ty(r[j0]);
      if (num) seq = num;
    } else {
      var prev = ri > 0 ? vals[ri - 1] : [];
      tcols.forEach(function (j, i) { out[nm(prev[j]) || i + 1] = ty(r[j]); });
    }
  });
  return out;
}

// tf - папка «завдання».
function taskSheetValues_(tf) {
  var it = tf.getFilesByType(MimeType.GOOGLE_SHEETS), best = null;
  while (it.hasNext()) {
    var f = it.next();
    if (!best || /тип|відпов|формат|answer/i.test(f.getName())) best = f;
  }
  return best ? SpreadsheetApp.open(best).getSheets()[0].getDataRange().getValues() : [];
}

function readTypes_(tf) { return parseTypes_(taskSheetValues_(tf)); }

/*Match. Format:
         A B C D
1 A    1 + + + +
2 B -> 2 + + + +
3 C    3 + + + +
4 D    4 + + + +
*/
function matchOptions_(tf, files) {
  var out = {}, bases = files.map(function (f) { return String(f.name).replace(/\.(pdf|png|jpe?g|webp|gif)$/i, '').trim().toLowerCase(); });
  var it = tf.getFilesByType(MimeType.GOOGLE_SHEETS);
  while (it.hasNext()) {
    var f = it.next(), nm0 = f.getName().trim(), t = bases.indexOf(nm0.toLowerCase()) + 1;
    if (!t) { var m = nm0.match(/^\D{0,12}0*(\d{1,3})\D{0,3}$/); if (m) t = +m[1]; }
    if (!t || out[t]) continue;
    var L = [], R = [];
    SpreadsheetApp.open(f).getSheets()[0].getDataRange().getValues().forEach(function (r, i) {
      var a = cell_(r, 0), b = cell_(r, 1);
      if (i === 0 && (/^(номер|№|#|n|питання|завдання)$/i.test(a) || /^(відповід|варіант|answer|option)/i.test(b))) return;
      if (a) L.push(a);
      if (b) R.push(b);
    });
    out[t] = { l: L, r: R };
  }
  return out;
}

// Варіанти відповідей для завдань типу «тест»: окрема Google-таблиця в папці «завдання»,
// назва якої = назва файлу завдання без розширення (.pdf/.png/.jpg…) (або номер завдання: «1», «Завдання 1»). Варіанти — у першому стовпчику, по одному в рядку.
function testOptions_(tf, files) {
  var out = {}, bases = files.map(function (f) { return String(f.name).replace(/\.(pdf|png|jpe?g|webp|gif)$/i, '').trim().toLowerCase(); });
  var it = tf.getFilesByType(MimeType.GOOGLE_SHEETS);
  while (it.hasNext()) {
    var f = it.next(), nm0 = f.getName().trim(), t = bases.indexOf(nm0.toLowerCase()) + 1;
    if (!t) { var m = nm0.match(/^\D{0,12}0*(\d{1,3})\D{0,3}$/); if (m) t = +m[1]; }
    if (!t || out[t]) continue;
    var opts = [];
    SpreadsheetApp.open(f).getSheets()[0].getDataRange().getValues().forEach(function (r, i) {
      var v = String(r[0] == null ? '' : r[0]).trim();
      if (!v || (i === 0 && /^(варіанти|варіант|відповіді|options|answers)$/i.test(v))) return;
      opts.push(v);
    });
    out[t] = opts;
  }
  return out;
}

// Окремий прапорець «можна скачати завдання» (слова: завантаження / загрузка / скачати / download) 
// «так»/«yes»/«+»/«1»/«✓» — дозволено; усе інше — ні. Немає прапорця - завантаження вимкнено.
function parseDownloads_(vals) {
  var out = {}, DL = /завантаж|загруз|скача|download/i, YES = /^(так|да|yes|y|true|1|\+|✓|✔|дозвол)/i;
  function nm(c) { var m = String(c).trim().match(/^\D{0,12}(\d{1,3})\D{0,3}$/); return m ? parseInt(m[1], 10) : 0; }
  var col = -1;
  (vals[0] || []).forEach(function (c, j) { if (col < 0 && DL.test(String(c))) col = j; });
  if (col >= 0) {
    var seq = 0;
    vals.slice(1).forEach(function (r) {
      var num = 0;
      r.forEach(function (c, j) { if (!num && j !== col) num = nm(c); });
      var t = num || ++seq;
      if (num) seq = num;
      if (YES.test(String(r[col]).trim())) out[t] = true;
    });
    return out;
  }
  var numRow = null;
  vals.forEach(function (r) { if (!numRow && r.filter(function (c) { return nm(c); }).length >= 2) numRow = r; });
  vals.forEach(function (r) {
    if (DL.test(String(r[0]))) {                       // горизонтально
      r.forEach(function (c, j) { if (j > 0 && YES.test(String(c).trim())) out[(numRow && nm(numRow[j])) || j] = true; });
    } else if (r.some(function (c) { return DL.test(String(c)); })) {   // слово в рядку завдання
      var num = 0;
      r.forEach(function (c) { if (!num) num = nm(c); });
      if (num) out[num] = true;
    }
  });
  return out;
}

function userTypes_(u) {
  var cache = CacheService.getScriptCache(), key = 'ut:' + [u[3], u[5], u[8], u[7]].join('|'), hit = cache.get(key);
  if (hit) return JSON.parse(hit);
  var of = leafOf_(u), kf = of ? findClassFolder_(of, u[7]) : null, tf = kf ? sub_(kf, 'завдання', false) : null;
  var out = tf ? readTypes_(tf) : {};
  cache.put(key, JSON.stringify(out), 20);
  return out;
}

// Текстові відповіді зберігаються як файли «<№>_текст.txt» у папці учасника
function readTexts_(folder) {
  var it = folder.getFiles(), out = {};
  while (it.hasNext()) {
    var f = it.next(), m = f.getName().match(/^(\d+)_текст\.txt$/);
    if (m) out[m[1]] = f.getBlob().getDataAsString('UTF-8');
  }
  return out;
}

// ---------- Відповіді-файли ----------
// olympiads/<Олімпіада>/<клас>/завдання/*.pdf, *.png, *.jpg, *.webp, *.gif
// olympiads/<Олімпіада>/<клас>/відповіді/<прихований код>/<№завдання>_<файл>
// olympiads/<Олімпіада>/<Олімпіада>_реєстр - таблиця: прихований код ↔ ПІБ (журі бачить лише коди)
var ALLOWED_EXT = ['pdf', 'jpg', 'jpeg', 'png', 'webp', 'heic', 'doc', 'docx', 'txt'];

function sub_(parent, name, create) {
  var f = findFolderCI_(parent, name);
  if (f) return f;
  return create ? parent.createFolder(name) : null;
}

// Реєстр: один файл на олімпіаду, окремий аркуш на кожен клас
function getRegistry_(olymp, of, klass, create) {
  var name = olymp + '_реєстр', it = of.getFilesByName(name), ss;
  if (it.hasNext()) {
    ss = SpreadsheetApp.open(it.next());
  } else if (!create) {
    return null;
  } else {
    ss = SpreadsheetApp.create(name);
    DriveApp.getFileById(ss.getId()).moveTo(of);
  }
  var k = String(klass).trim(), sh = ss.getSheetByName(k);
  if (!sh) {
    if (!create) return null;
    sh = ss.insertSheet(k);
    sh.getRange(1, 1, 1, 6).setValues([['Прихований код', 'ПІБ', 'Клас', 'Код входу', 'Надіслано', 'Прокторінг']]);
    sh.setFrozenRows(1);
    var first = ss.getSheets()[0];
    if (ss.getSheets().length > 1 && first.getLastRow() === 0) ss.deleteSheet(first); // прибрати порожній стандартний аркуш
  }
  return sh;
}

// Папка учасника. create=true — створює прихований код і папку при першому завантаженні.
function hidden_(login) {
  var secret = PropertiesService.getScriptProperties().getProperty('HID_SECRET');
  if (!secret) throw new Error('Запустіть initSecret() один раз');
  var sig = Utilities.computeHmacSha256Signature(String(login).toUpperCase(), secret), s = '';
  for (var i = 0; i < 8; i++) s += ALPHABET.charAt((sig[i] & 255) % 32);
  return s;
}

/* ВРУЧНУ ОДИН РАЗ
function initSecret() {
  var p = PropertiesService.getScriptProperties();
  if (!p.getProperty('HID_SECRET')) p.setProperty('HID_SECRET', Utilities.getUuid() + Utilities.getUuid());
  Logger.log('Секрет готовий');
}
*/

function getParticipant_(u, create) {
  var login = String(u[4]).toUpperCase(), cache = CacheService.getScriptCache(), key = 'pf:' + login, fo = null, hidden;
  var hit = cache.get(key);
  if (hit) {
    var h = JSON.parse(hit);
    try { var f0 = DriveApp.getFolderById(h.fid); if (!f0.isTrashed()) { fo = f0; hidden = h.hidden; } } catch (e) {}
  }
  if (!fo) {
    var of = leafOf_(u); if (!of) return null;
    var kf = findClassFolder_(of, u[7]); if (!kf) return null;
    hidden = hidden_(login);
    var af = sub_(kf, 'відповіді', false), it = af ? af.getFoldersByName(hidden) : null;
    if (it && it.hasNext()) fo = it.next();
    else {
      if (!create) return null;
      var lock = LockService.getScriptLock();
      lock.waitLock(30000);                       
      try {
        af = sub_(kf, 'відповіді', true);
        var it2 = af.getFoldersByName(hidden);    
        fo = it2.hasNext() ? it2.next() : af.createFolder(hidden);
      } finally { try { lock.releaseLock(); } catch (e0) {} }
    }
    cache.put(key, JSON.stringify({ fid: fo.getId(), hidden: hidden }), 21600);
  }
  var d = fo.getDescription() || '';
  var submitted = /submitted/.test(d) || !!cache.get('sub:' + login);
  var proctorDone = /proctor/.test(d) || !!cache.get('prd:' + login);
  if (submitted) cache.put('sub:' + login, '1', 21600);
  if (proctorDone) cache.put('prd:' + login, '1', 21600);
  return { folder: fo, hidden: hidden, submitted: submitted, proctorDone: proctorDone };
}

function listMy_(folder) {
  var it = folder.getFiles(), out = [];
  while (it.hasNext()) {
    var f = it.next(), m = f.getName().match(/^(\d+)_(.*)$/);
    if (m) out.push({ id: f.getId(), task: +m[1], name: m[2] });
  }
  return out;
}

function handleFiles_(d) {
  var u = findUser_(readRows_(getSheet_()), d.code);
  if (!u) return json_({ ok: false, error: 'bad code' });
  var c = getCtrl_()[String(u[3]).toLowerCase()], now = Date.now();
  var login = String(u[4]).toUpperCase(), cache = CacheService.getScriptCache(), was = !!cache.get('sub:' + login);
  // повторне «здати» — без помилки: просто підказуємо, чи лишився прокторінг
  if (was && d.action === 'finish') return json_({ ok: true, proctor: !!(c && c.proct) && !cache.get('prd:' + login) });
  // файли й відповіді приймаються до завершення олімпіади (+ невеликий запас на мережу)
  if (win_(c, 'inFrom', 'inTo', now - GRACE_MS).s !== 'open') return json_({ ok: false, error: 'closed' });
  if (was) return json_({ ok: false, error: 'submitted' });
  var p = getParticipant_(u, true);
  if (!p) return json_({ ok: false, error: 'no class' });
  if (p.submitted && d.action !== 'finish') return json_({ ok: false, error: 'submitted' });
  var types = userTypes_(u);

  if (d.action === 'upload') {
    var task = parseInt(d.task, 10);
    var name = String(d.name || '').replace(/[\\\/:*?"<>|\u0000-\u001f]/g, '_').slice(0, 100);
    var ext = (name.split('.').pop() || '').toLowerCase();
    if (!(task >= 1 && task <= 50) || !name || !d.b64 || ALLOWED_EXT.indexOf(ext) < 0) return json_({ ok: false, error: 'bad file' });
    if (String(d.b64).length > 14000000) return json_({ ok: false, error: 'size' });
    if ((types[task] || 'file') !== 'file') return json_({ ok: false, error: 'wrong type' });
    var blob = Utilities.newBlob(Utilities.base64Decode(d.b64), String(d.mime || 'application/octet-stream'), task + '_' + name);
    var f = p.folder.createFile(blob);
    return json_({ ok: true, id: f.getId(), task: task, name: name });
  }

  if (d.action === 'text') {  
    var tk = parseInt(d.task, 10);
    if (!(tk >= 1 && tk <= 50)) return json_({ ok: false, error: 'bad task' });
    var ty = types[tk] || 'file';
    if (ty !== 'text' && ty !== 'tf1' && ty !== 'tf2' && ty !== 'match' && ty !== 'seq' && !isTest_(ty)) return json_({ ok: false, error: 'wrong type' });
    var txt = String(d.text || '').slice(0, 20000), fname = tk + '_текст.txt', ex = p.folder.getFilesByName(fname);
    if (ex.hasNext()) ex.next().setContent(txt); else p.folder.createFile(fname, txt, MimeType.PLAIN_TEXT);
    return json_({ ok: true });
  }

  if (d.action === 'delfile') {
    var it = p.folder.getFiles();
    while (it.hasNext()) {
      var g = it.next();
      if (g.getId() === d.id) { g.setTrashed(true); return json_({ ok: true }); }
    }
    return json_({ ok: false, error: 'not found' });
  }

  p.folder.setDescription('submitted');
  cache.put('sub:' + login, '1', 21600);
  return json_({ ok: true, proctor: !!(c && c.proct) && !p.proctorDone });
}

// запис у форматі MP4 вантажиться напряму в Google Диск (резюмована загрузка, шматками) у папку учасника.
function handleProctor_(d) {
  var u = findUser_(readRows_(getSheet_()), d.code);
  if (!u) return json_({ ok: false, error: 'bad code' });
  var c = getCtrl_()[String(u[3]).toLowerCase()];
  if (!c || !c.proct) return json_({ ok: false, error: 'not required' });
  var p = getParticipant_(u, false);
  if (!p || !p.submitted) return json_({ ok: false, error: 'not submitted' });
  if (p.proctorDone) return json_({ ok: false, error: 'done' });
  var login = String(u[4]).toUpperCase();

  if (d.action === 'p_start') {
    var size = Number(d.size) || 0;
    if (size <= 0 || size > 4 * 1024 * 1024 * 1024) return json_({ ok: false, error: 'size' });
    var res = UrlFetchApp.fetch('https://www.googleapis.com/upload/drive/v3/files?uploadType=resumable', {
      method: 'post', contentType: 'application/json; charset=UTF-8', muteHttpExceptions: true,
      headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken(), 'X-Upload-Content-Type': 'video/mp4',
                 'X-Upload-Content-Length': String(size), Origin: String(d.origin || '') },
      payload: JSON.stringify({ name: 'прокторінг.mp4', mimeType: 'video/mp4', parents: [p.folder.getId()] })
    });
    var hs = res.getAllHeaders(), loc = hs.Location || hs.location;
    if (res.getResponseCode() !== 200 || !loc) return json_({ ok: false, error: 'session ' + res.getResponseCode() + ': ' + res.getContentText().slice(0, 160) });
    return json_({ ok: true, url: loc });
  }

  // файл справді лежить у папці цього учасника
  var it = p.folder.getFiles(), found = null;
  while (it.hasNext()) {
    var f = it.next();
    if (f.getId() === d.id && /\.mp4$/i.test(f.getName())) { found = f; break; }
  }
  if (!found || found.getSize() <= 0) return json_({ ok: false, error: 'not found' });
  p.folder.setDescription('submitted;proctor');
  CacheService.getScriptCache().put('prd:' + login, '1', 21600);
  return json_({ ok: true });
}

// ---------- Обробка запитів ----------
function doPost(e) {
  try {
    var d = JSON.parse(e.postData.contents);
    console.log('doPost action=' + (d.action || 'register'));
    if (d.action === 'status') return json_(statusAll_(d.region, d.district, d.klass));
    if (d.action === 'p_start' || d.action === 'p_done') return handleProctor_(d);
    if (d.action === 'geo') { var g = getGeo_(); return json_({ ok: true, regions: g.regions, districts: g.districts }); }
    if (d.action === 'schools') return json_({ ok: true, list: getSchoolsFor_(String(d.region || '').trim(), String(d.district || '').trim()) });
    if (String(d.action).indexOf('g_') === 0) return handleGrader_(d);
    if (d.action === 'upload' || d.action === 'text' || d.action === 'delfile' || d.action === 'finish') return handleFiles_(d);
    if (d.action === 'login' || d.action === 'files' || d.action === 'pdf') return handleRead_(d);
    return handleRegister_(d);
  } catch (err) {
    console.error('doPost error: ' + err);
    return json_({ ok: false, error: String(err) });
  }
}

function isTest_(t) { return t === 'test1' || t === 'test2'; }
function handleRead_(d) {
  var u = findUser_(readRows_(getSheet_()), d.code);
  if (!u) return json_({ ok: false, error: 'bad code' });
  var c = getCtrl_()[String(u[3]).toLowerCase()], now = Date.now(), login = String(u[4]).toUpperCase();

  if (d.action === 'login') {
    var p = getParticipant_(u, true);
    if (p && p.submitted) {
      // повторний вхід неможливий, виняток - лишилось завантажити прокторінг
      if (c && c.proct && !p.proctorDone) return json_({ ok: true, phase: 'proctor', email: u[1], fio: u[2], olymp: u[3] });
      return json_({ ok: false, error: 'finished' });
    }
    var w = win_(c, 'inFrom', 'inTo', now);
    if (w.s !== 'open') return json_({ ok: false, error: 'closed', state: w.s, at: w.at || null });
    return json_({ ok: true, email: u[1], fio: u[2], olymp: u[3], now: now, until: w.until || null,
                   files: p ? listMy_(p.folder) : [], texts: p ? readTexts_(p.folder) : {} });
  }

  var w2 = win_(c, 'inFrom', 'inTo', now);
  if (w2.s !== 'open') return json_({ ok: false, error: 'closed', state: w2.s, at: w2.at || null });
  if (CacheService.getScriptCache().get('sub:' + login)) return json_({ ok: false, error: 'finished' });

  var where = ROOT_FOLDER_NAME + '/' + u[3] + '/' + u[5] + (u[8] ? '/' + u[8] : '') + '/' + (String(u[7]).trim() || '<клас не вказано — потрібна нова реєстрація>') + '/завдання';
  var folder = leafOf_(u);
  if (!folder) return json_({ ok: false, error: 'no folder', where: where });
  var kf = findClassFolder_(folder, u[7]);
  var tf = kf ? sub_(kf, 'завдання', false) : null;
  if (!tf) return json_({ ok: false, error: 'no class', where: where });
  var files = listPdfs_(tf);   // PDF і картинки

  if (d.action === 'files') {
    if (!files.length) return json_({ ok: false, error: 'no pdf', where: where });
    var sv = taskSheetValues_(tf), tt = parseTypes_(sv), dd = parseDownloads_(sv);
    var hasTest = files.some(function (f, i) { return isTest_(tt[i + 1]) || tt[i + 1] === 'seq'; }), to = hasTest ? testOptions_(tf, files) : {};
    var hasMatch = files.some(function (f, i) { return tt[i + 1] === 'match'; }), mo = hasMatch ? matchOptions_(tf, files) : {};
    return json_({ ok: true, where: where, files: files.map(function (f) { return { id: f.id, name: f.name, mime: f.mime }; }),
                   mimes: files.map(function (f) { return f.mime; }),
                   types: files.map(function (f, i) { return tt[i + 1] || 'file'; }),
                   opts: files.map(function (f, i) {
                     var t = tt[i + 1];
                     return (isTest_(t) || t === 'seq') ? (to[i + 1] || []) : t === 'match' ? (mo[i + 1] || { l: [], r: [] }) : null;
                   }),
                   dl: files.map(function (f, i) { return !!dd[i + 1]; }) });
  }

  var picked = null;
  files.forEach(function (f) { if (f.id === d.id) picked = f; });
  if (!picked) return json_({ ok: false, error: 'forbidden' });
  var bytes = DriveApp.getFileById(d.id).getBlob().getBytes();
  return json_({ ok: true, b64: Utilities.base64Encode(bytes), mime: picked.mime });
}

function handleRegister_(d) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var email = clean_(d.email), fio = clean_(d.fio), olymp = clean_(d.olymp);
    var region = clean_(d.region), district = clean_(d.district), school = clean_(d.school), klass = String(d.klass || '').trim();
    var teachers = clean_(d.teachers).slice(0, 200);
    if (!email || !fio || !olymp || !region || school.length < 2 || teachers.length < 2 || !/^(5|6|7|8|9|10|11)$/.test(klass)) {
      return json_({ ok: false, error: 'missing fields' });
    }
    var rw = win_(getCtrl_()[olymp.toLowerCase()], 'regFrom', 'regTo', Date.now());
    if (rw.s !== 'open') return json_({ ok: false, error: 'closed' });
    // олімпіада має існувати для цієї області/району, і для класу мають бути завдання
    if (!hasTasks_(olymp, region, district, klass)) return json_({ ok: false, error: 'unavailable' });

    var sh = getSheet_();
    var rows = readRows_(sh), used = {};
    for (var j = 0; j < rows.length; j++) {
      // одна пошта може реєструватись на кілька олімпіад, але на одну олімпіаду — лише раз
      if (String(rows[j][1]).toLowerCase() === email.toLowerCase() && String(rows[j][3]).toLowerCase() === olymp.toLowerCase()) {
        return json_({ ok: false, error: 'exists' });
      }
      if (rows[j][4]) used[String(rows[j][4]).toUpperCase()] = true;
    }

    console.log('reg: generating code');
    var code = newCode_(used);
    var row = sh.getLastRow() + 1;
    sh.getRange(row, 5, 1, 6).setNumberFormat('@'); // код, область, навчальний заклад, клас, район, вчитель — як текст
    sh.getRange(row, 1, 1, HEADERS.length).setValues([[new Date(), email, fio, olymp, code, region, school, klass, district, teachers]]);

    console.log('reg: row written, sending mail');
    var mailed = false;
    if (SEND_MAIL) try {
      MailApp.sendEmail(
        email,
        'Код доступу до олімпіади МАН 2026',
        'Вітаємо, ' + fio + '!\n\nВи зареєстровані на олімпіаду: ' + olymp +
        '.\nВаш код доступу: ' + code +
        '\n\nЗбережіть цей лист: код потрібен для входу на олімпіаду.'
      );
      mailed = true;
    } catch (mailErr) {}

    return json_({ ok: true, code: code, mailed: mailed });
  } finally {
    try { lock.releaseLock(); } catch (e0) {}
  }
}

// Запускати по таймеру (раз в 5 хв) або вручну перед перевіркою робіт. Без блокування.
function syncRegistry() {
  var groups = {};
  readRows_(getSheet_()).forEach(function (u) {
    if (!u[4] || !u[3]) return;
    var of = leafOf_(u); if (!of || !findClassFolder_(of, u[7])) return;
    var k = of.getId() + '|' + String(u[7]).trim();
    (groups[k] = groups[k] || { of: of, olymp: u[3], klass: u[7], users: [] }).users.push(u);
  });
  Object.keys(groups).forEach(function (k) {
    var g = groups[k], sh = getRegistry_(g.olymp, g.of, g.klass, true);
    var n = sh.getLastRow() - 1, rows = n > 0 ? sh.getRange(2, 1, n, 6).getValues() : [], idx = {}, add = [], changed = false;
    rows.forEach(function (r, i) { idx[String(r[3]).toUpperCase()] = i; });
    g.users.forEach(function (u) {
      var login = String(u[4]).toUpperCase(), p = getParticipant_(u, false);
      var sub = p && p.submitted ? 'так' : '', prd = p && p.proctorDone ? 'так' : '';
      if (idx[login] === undefined) add.push([hidden_(login), u[2], String(u[7]).trim(), login, sub, prd]);
      else { var r = rows[idx[login]]; if (r[4] !== sub || r[5] !== prd) { r[4] = sub; r[5] = prd; changed = true; } }
    });
    if (changed) { sh.getRange(2, 1, rows.length, 6).setNumberFormat('@'); sh.getRange(2, 1, rows.length, 6).setValues(rows); }
    if (add.length) { var s = sh.getLastRow() + 1; sh.getRange(s, 1, add.length, 6).setNumberFormat('@'); sh.getRange(s, 1, add.length, 6).setValues(add); }
  });
  Logger.log('Реєстр синхронізовано');
}

function doGet() {
  return json_({ ok: true, service: 'olympiad' });
}

/* що скрипт бачить на Диску
function checkFolders() {
  var roots = DriveApp.getFoldersByName(ROOT_FOLDER_NAME);
  if (!roots.hasNext()) { Logger.log('Папку "' + ROOT_FOLDER_NAME + '" не знайдено'); return; }
  var root = roots.next();
  var subs = root.getFolders();
  while (subs.hasNext()) {
    var f = subs.next();
    Logger.log(f.getName() + ': ' + listPdfs_(f).map(function (x) { return x.name; }).join(', '));
  }
}
*/


/* ---------- Діагностика ----------
function dump_(f, pad, depth) {
  var cnt = listPdfs_(f).length;
  Logger.log(pad + f.getName() + '/   (PDF/картинок: ' + cnt + ')');
  if (depth >= 5) return;
  var sub = f.getFolders();
  while (sub.hasNext()) dump_(sub.next(), pad + '   ', depth + 1);
}

function diagnose() {
  var leaves = allLeaves_();
  Logger.log('Кінцевих папок (район, або область без районів): ' + leaves.length);
  leaves.forEach(function (l) {
    Logger.log(l.olymp + ' / ' + l.region + (l.district ? ' / ' + l.district : '') + '  — класи: ' + classFolders_(l.f).map(function (c) { return c.k; }).join(', '));
  });
  var rows = readRows_(getSheet_()), u = rows[rows.length - 1];
  if (!u) { Logger.log('Реєстрацій ще немає'); return; }
  Logger.log('== Остання реєстрація: ' + u[2] + ', «' + u[3] + '», ' + u[5] + (u[8] ? ' / ' + u[8] : '') + ', клас «' + u[7] + '» ==');
  var of = leafOf_(u);
  Logger.log('Папка району/області: ' + (of ? 'знайдено' : 'НЕ ЗНАЙДЕНО (олімпіада/область/район мають збігатися з назвами папок)'));
  if (!of) return;
  var kf = findClassFolder_(of, u[7]);
  Logger.log('Папка класу: ' + (kf ? 'знайдено: ' + kf.getName() : 'НЕ ЗНАЙДЕНО'));
  if (!kf) return;
  var tf = sub_(kf, 'завдання', false);
  Logger.log('Папка «завдання»: ' + (tf ? 'знайдено, файлів (PDF/картинки): ' + listPdfs_(tf).length : 'НЕ ЗНАЙДЕНО'));
}


// як розпізнано типи відповідей у кожному класі
function checkTypes() {
  allLeaves_().forEach(function (l) {
    classFolders_(l.f).forEach(function (c) {
      var tag = l.olymp + ' / ' + l.region + (l.district ? ' / ' + l.district : '') + ' / ' + c.k;
      var tf = sub_(c.f, 'завдання', false);
      if (!tf) { Logger.log(tag + ': немає папки «завдання»'); return; }
      var names = [], it = tf.getFilesByType(MimeType.GOOGLE_SHEETS);
      while (it.hasNext()) names.push(it.next().getName());
      var xl = [], x = tf.getFilesByType('application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
      while (x.hasNext()) xl.push(x.next().getName());
      if (xl.length) Logger.log(tag + ': знайдено Excel (.xlsx): ' + xl.join(', ') + ' — скрипт його не читає; відкрийте на Диску й виберіть «Файл → Зберегти як Google Таблицю»');
      var sv = taskSheetValues_(tf);
      Logger.log(tag + ': таблиці: ' + (names.join(', ') || 'немає (усі завдання — файлом)') + '; типи: ' + JSON.stringify(parseTypes_(sv)) + '; завантаження дозволене: ' + JSON.stringify(parseDownloads_(sv)) + '; варіанти тестів: ' + JSON.stringify(testOptions_(tf, listPdfs_(tf))));
    });
  });
}

// Імітація реєстрації з редактора.
function testRegister() {
  var me = Session.getEffectiveUser().getEmail(), l = allLeaves_()[0];
  if (!l) { Logger.log('Немає жодної кінцевої папки (олімпіада/область/район з папками класів)'); return; }
  var res = doPost({ postData: { contents: JSON.stringify({
    email: me.replace('@', '+test' + Date.now() + '@'), fio: 'Тест Тестович', olymp: l.olymp, teachers: 'Тестова В. В.',
    region: l.region, district: l.district, school: 'Тестова школа', klass: '9'
  }) } });
  Logger.log('Відповідь сервера: ' + res.getContent());
  Logger.log('Залишок листів на сьогодні: ' + MailApp.getRemainingDailyQuota());
}


// В яку таблицю скрипт пише реєстрації
function whereIsTable() {
  var sh = getSheet_(), ss = sh.getParent();
  Logger.log('Папка: «' + getRoot_().getName() + '»\nСкрипт пише в: «' + ss.getName() + '»\n' + ss.getUrl() +
             '\nПерший аркуш: «' + sh.getName() + '», реєстрацій: ' + Math.max(sh.getLastRow() - 1, 0) +
             '\nВсього аркушів у таблиці: ' + ss.getSheets().length);
}

// Спакувати реєстрації на 1 аркуш (без дублів).
function mergeRegistrations() {
  var main = getSheet_(), ss = main.getParent(), have = {};
  readRows_(main).forEach(function (r) { have[String(r[1]).toLowerCase()] = true; });
  ss.getSheets().slice(1).forEach(function (sh) {
    var n = sh.getLastRow() - 1, moved = 0;
    if (n < 1 || String(sh.getRange(1, 2).getValue()) !== 'Email') { Logger.log('Аркуш «' + sh.getName() + '»: схожих на реєстрації рядків немає — пропущено'); return; }
    sh.getRange(2, 1, n, HEADERS.length).getValues().forEach(function (r) {
      var em = String(r[1]).trim().toLowerCase();
      if (em.indexOf('@') < 0 || have[em]) return;
      var row = main.getLastRow() + 1;
      main.getRange(row, 5, 1, 4).setNumberFormat('@');
      main.getRange(row, 1, 1, HEADERS.length).setValues([r]);
      have[em] = true; moved++;
    });
    Logger.log('З аркуша «' + sh.getName() + '» перенесено реєстрацій: ' + moved);
  });
}

// ПОВНЕ ОЧИЩЕННЯ ТЕСТОВИХ ДАНИХ
// Файли із завданнями не чіпаються.
// Щоб запустити, тимчасово поставити true; після очищення повернути false.
var ALLOW_CLEAN = false;

function cleanTestData() {
  if (!ALLOW_CLEAN) { Logger.log('Захист: поставте ALLOW_CLEAN = true у коді й запустіть ще раз'); return; }
  var cache = CacheService.getScriptCache(), sh = getSheet_(), n = sh.getLastRow() - 1;
  if (n > 0) {
    var keys = [];
    readRows_(sh).forEach(function (r) { if (r[4]) { keys.push('pf:' + String(r[4]).toUpperCase(), 'sub:' + String(r[4]).toUpperCase()); } });
    for (var i = 0; i < keys.length; i += 90) cache.removeAll(keys.slice(i, i + 90));
    sh.deleteRows(2, n);
  }
  Logger.log('Реєстрації очищено, видалено рядків: ' + Math.max(n, 0));
  allLeaves_().forEach(function (l) {
    var tag = l.olymp + ' / ' + l.region + (l.district ? ' / ' + l.district : '');
    var rf = l.f.getFilesByType(MimeType.GOOGLE_SHEETS);
    while (rf.hasNext()) {
      var f = rf.next();
      if (/_реєстр$/i.test(f.getName().trim())) { f.setTrashed(true); Logger.log('У кошик: ' + tag + ' / ' + f.getName()); }
    }
    classFolders_(l.f).forEach(function (c) {
      var reg = findFolderCI_(c.f, 'Реєстр');
      if (reg) {
        var it = reg.getFilesByType(MimeType.GOOGLE_SHEETS);
        while (it.hasNext()) { var g = it.next(); if (g.getName().trim().toLowerCase() === RES_NAME) { g.setTrashed(true); Logger.log('У кошик: ' + tag + ' / ' + c.k + ' / ' + g.getName()); } }
      }
      var af = findFolderCI_(c.f, 'відповіді');
      if (af) {
        var pf = af.getFolders(), cnt = 0;
        while (pf.hasNext()) { pf.next().setTrashed(true); cnt++; }
        if (cnt) Logger.log('У кошик: папок учнів у ' + tag + ' / ' + c.k + ': ' + cnt);
      }
    });
  });
  Logger.log('Готово.');
}


//чи вдається створити сесію завантаження прокторінгу
function testProctorSession() {
  var res = UrlFetchApp.fetch('https://www.googleapis.com/upload/drive/v3/files?uploadType=resumable', {
    method: 'post', contentType: 'application/json; charset=UTF-8', muteHttpExceptions: true,
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken(), 'X-Upload-Content-Type': 'video/mp4', Origin: 'https://example.com' },
    payload: JSON.stringify({ name: 'тест-прокторінг.mp4', mimeType: 'video/mp4' })
  });
  var hs = res.getAllHeaders();
  Logger.log('Код відповіді: ' + res.getResponseCode() + (hs.Location ? ' — сесія створена (усе гаразд)' : ' — ' + res.getContentText().slice(0, 300)));
}


// ============ чому олімпіада не показується/не знаходиться ============
// Впишсати свої значення й запустити explainAvailability
var EXPLAIN = { olymp: 'Шифрування', region: 'Харківська область', district: 'Шевченківський район', klass: '5' };

function explainAvailability() {
  var E = EXPLAIN, L = function (m) { Logger.log(m); }, cache = CacheService.getScriptCache();
  ['ctrl', 'geo', 'ht:' + [E.olymp, E.region, E.district, E.klass].join('|'), 'hl:' + [E.olymp, E.region, E.district].join('|')]
    .forEach(function (k) { cache.remove(k); });
  var tz = Session.getScriptTimeZone();
  function fd(ms) { return ms == null ? '—' : Utilities.formatDate(new Date(ms), tz, 'dd.MM.yyyy HH:mm:ss'); }
  function hms(s) { return s == null ? '—' : ('0' + Math.floor(s / 3600)).slice(-2) + ':' + ('0' + Math.floor(s % 3600 / 60)).slice(-2) + ':' + ('0' + (s % 60)).slice(-2); }
  function names(f) { var a = [], it = f.getFolders(); while (it.hasNext()) a.push(it.next().getName()); return a.join(' | ') || '— порожньо —'; }
  L('Часовий пояс скрипту: ' + tz + ' (має бути Europe/Kyiv). Зараз: ' + fd(Date.now()));

  var cfg = getCtrl_(), c = cfg[E.olymp.toLowerCase()];
  L('Олімпіади в «Управління»: ' + (Object.keys(cfg).map(function (k) { return cfg[k].name; }).join(', ') || '— немає —'));
  if (!c) { L('✗ Рядка «' + E.olymp + '» немає в «Управління» (назва має збігатися з назвою папки)'); return; }
  var now = Date.now(), rw = win_(c, 'regFrom', 'regTo', now), iw = win_(c, 'inFrom', 'inTo', now);
  L('Реєстрація: ' + fd(c.regFrom) + ' — ' + fd(c.regTo) + ' → зараз «' + rw.s + '»');
  L('Вхід: ' + fd(c.inFrom) + ' — ' + fd(c.inTo) + '; щодня ' + hms(c.tS) + ' — ' + hms(c.tE) + ' → зараз «' + iw.s + '»; прокторінг: ' + (c.proct ? 'так' : 'ні'));

  var g = getGeo_(), ds = g.districts[E.region] || [];
  L('Таблиця «області»: ' + (g.regions.indexOf(E.region) >= 0 ? '✓ є «' + E.region + '»' : '✗ немає точного «' + E.region + '» (є: ' + g.regions.slice(0, 6).join(', ') + '…)'));
  L('Таблиця «райони» для області: ' + (ds.length ? ds.join(', ') : '— районів немає (учень не побачить вибору району!)'));
  if (E.district && ds.length && ds.indexOf(E.district) < 0) L('✗ У таблиці «райони» немає точного «' + E.district + '»');

  var of = findOlympFolder_(E.olymp);
  if (!of) { L('✗ Папки «' + E.olymp + '» немає в «' + getRoot_().getName() + '»'); return; }
  L('✓ Папка олімпіади. Усередині: ' + names(of));
  var rf = findFolderCI_(of, E.region);
  if (!rf) { L('✗ Немає папки області «' + E.region + '»'); return; }
  L('✓ Папка області. Усередині: ' + names(rf));
  var df = E.district ? findFolderCI_(rf, E.district) : null;
  if (E.district && !df) L('✗ Немає папки району «' + E.district + '»');
  var lf = df || (isLeaf_(rf) ? rf : null);
  if (!lf) { L('✗ Кінцевої папки немає: у районі/області не знайдено папок класів'); return; }
  L('✓ Кінцева папка: ' + lf.getName() + '. Усередині: ' + names(lf));
  var kf = findClassFolder_(lf, E.klass);
  if (!kf) { L('✗ Немає папки класу «' + E.klass + '» (назва має починатися з номера класу)'); return; }
  L('✓ Папка класу «' + kf.getName() + '». Усередині: ' + names(kf));
  var tf = sub_(kf, 'завдання', false);
  if (!tf) { L('✗ У папці класу немає папки «завдання»'); return; }
  var n = listPdfs_(tf).length;
  L(n ? '✓ У «завдання» файлів (PDF/картинки): ' + n : '✗ У «завдання» немає жодного PDF чи картинки (PNG/JPG/WEBP/GIF)');
  L('ПІДСУМОК: ' + (hasTasks_(E.olymp, E.region, E.district, E.klass) ? '✓ олімпіада має показуватись' : '✗ олімпіада не показується (див. перший рядок з ✗ вище)'));
}
*/
