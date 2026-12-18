// ===== Нагрузочный тест: уровни 20, 50, 100 … 500 =====
// ltRun — запуск (можно повторять, продолжит с места остановки), ltReset — сначала,
// ltCleanFast — быстро убрать тестовые данные (в конце), ltClean — выборочная очистка.
var LT = {
  olymp: 'Шифрування', region: 'Харківська область', district: 'Шевченківський район', klass: '5',
  levels: [20, 50, 100, 150, 200, 250, 300, 350, 400, 450, 500],
  fresh: true,        // true: на каждом уровне новые ученики; false: одни и те же
  finish: false,      // true: после загрузки ещё и «здать» работу
  pauseSec: 5,        // пауза между уровнями
  budgetMs: 5 * 60 * 1000 + 30000,
  msPerReq: 2500,     // оценка времени на одного ученика (добавление + вход + загрузка)
  url: ''             // если пусто — берётся адрес этого веб-приложения
};
var LT_PREFIX = 'load+';

function ltUrl_() { return LT.url || ScriptApp.getService().getUrl(); }

function ltReq_(body) {
  return {
    url: ltUrl_(), method: 'post', contentType: 'text/plain; charset=utf-8',
    payload: JSON.stringify(body), muteHttpExceptions: true, followRedirects: true,
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }
  };
}

function ltParse_(resp) {
  try { return JSON.parse(resp.getContentText()); }
  catch (e) { return { ok: false, error: 'http ' + resp.getResponseCode() }; }
}

function ltOne_(body) { return ltParse_(UrlFetchApp.fetch(ltUrl_(), ltReq_(body))); }

// Шлёт запросы пачками по 30 (лимит одновременных выполнений Apps Script)
function ltBatch_(reqs) {
  var out = [];
  for (var i = 0; i < reqs.length; i += 30) out = out.concat(UrlFetchApp.fetchAll(reqs.slice(i, i + 30)));
  return out;
}

// Массово добавляем тестовых учеников прямо в таблицу (быстро, без HTTP и без писем)
function ltAddUsers_(n) {
  var sh = getSheet_(), used = {}, runId = Date.now().toString(36), rows = [];
  readRows_(sh).forEach(function (r) { if (r[4]) used[String(r[4]).toUpperCase()] = true; });
  for (var i = 0; i < n; i++) {
    var code = newCode_(used); used[code] = true;
    rows.push([new Date(), LT_PREFIX + runId + '_' + i + '@example.com', 'Тест Навантаження ' + runId + '_' + i,
               LT.olymp, code, LT.region, 'Тестова школа', LT.klass, LT.district, 'Тестова В. В.']);
  }
  var start = sh.getLastRow() + 1;
  sh.getRange(start, 5, n, 6).setNumberFormat('@');
  sh.getRange(start, 1, n, HEADERS.length).setValues(rows);
  SpreadsheetApp.flush();   // без этого веб-приложение не увидит новых учеников
  return rows.map(function (r) { return r[4]; });
}

function ltLog_(row) {
  var ss = getSheet_().getParent(), sh = ss.getSheetByName('loadtest');
  if (!sh) {
    sh = ss.insertSheet('loadtest');
    sh.appendRow(['Час', 'Рівень', 'ok', 'fail', 'wall, с', 'запитів/с', 'сер. на запит, с', 'помилки']);
  }
  sh.appendRow(row);
}

function ltReset() { PropertiesService.getScriptProperties().deleteProperty('lt_done'); Logger.log('Скинуто'); }

function ltRun() {
  var t0 = Date.now(), props = PropertiesService.getScriptProperties();
  var done = parseInt(props.getProperty('lt_done') || '0', 10);
  CacheService.getScriptCache().remove('ctrl');
  Logger.log('Адреса: ' + ltUrl_() + ' | продовжуємо з рівня #' + (done + 1));

  // Дізнаємось, яке завдання з типом «файл» (інакше шлемо текст)
  var probe = ltAddUsers_(1)[0];
  var fl = ltOne_({ action: 'files', code: probe });
  if (!fl.ok) { Logger.log('Не вдалося отримати завдання: ' + JSON.stringify(fl) + '. Перевірте «Управління» (вхід відкритий?) і папки.'); return; }
  var idx = (fl.types || []).indexOf('file');
  var textTask = (fl.types || []).indexOf('text');
  Logger.log('Типи завдань: ' + JSON.stringify(fl.types));

  function bodyFor(code) {
    var txt = 'Тестова відповідь ' + code;
    if (idx >= 0) return { action: 'upload', code: code, task: idx + 1, name: 'answer.txt', mime: 'text/plain',
                           b64: Utilities.base64Encode(txt + new Array(200).join(' x')) };
    return { action: 'text', code: code, task: (textTask >= 0 ? textTask : 0) + 1, text: txt };
  }

  // Базовий рівень: один запит без навантаження (лише при першому запуску)
  if (done === 0) {
    ltOne_({ action: 'login', code: probe });
    var s = Date.now(), r0 = ltOne_(bodyFor(probe));
    Logger.log('Один запит (без навантаження): ' + ((Date.now() - s) / 1000).toFixed(2) + ' с, ' + (r0.ok ? 'ok' : r0.error));
  }

  var shared = null;
  for (var li = done; li < LT.levels.length; li++) {
    var N = LT.levels[li];
    if (Date.now() - t0 + N * LT.msPerReq > LT.budgetMs + 30000) {
      Logger.log('Недостатньо часу на рівень ' + N + ' — запустіть ltRun ще раз');
      return;
    }
    var codes;
    if (LT.fresh) codes = ltAddUsers_(N);
    else { if (!shared) shared = ltAddUsers_(Math.max.apply(null, LT.levels)); codes = shared.slice(0, N); }

    // підготовка: «вхід» створює папку учасника (як у реальності), у замір не входить
    ltBatch_(codes.map(function (c) { return ltReq_({ action: 'login', code: c }); }));
    var reqs = codes.map(function (c) { return ltReq_(bodyFor(c)); });
    var a = Date.now();
    var resps = ltBatch_(reqs);
    var wall = (Date.now() - a) / 1000;

    var ok = 0, errs = {}, fin = [];
    resps.forEach(function (rp, i) {
      var j = ltParse_(rp);
      if (j.ok) { ok++; if (LT.finish) fin.push(ltReq_({ action: 'finish', code: codes[i] })); }
      else errs[j.error] = (errs[j.error] || 0) + 1;
    });
    if (fin.length) ltBatch_(fin);

    var msg = 'Рівень ' + N + ': ok ' + ok + ', fail ' + (N - ok) + ', ' + wall.toFixed(1) + ' с, ' +
              (ok / wall).toFixed(2) + ' зап/с, у середньому ' + (wall / N).toFixed(2) + ' с/зап ' + JSON.stringify(errs);
    Logger.log(msg);
    ltLog_([new Date(), N, ok, N - ok, +wall.toFixed(1), +(ok / wall).toFixed(2), +(wall / N).toFixed(2), JSON.stringify(errs)]);
    props.setProperty('lt_done', String(li + 1));
    Utilities.sleep(LT.pauseSec * 1000);
  }
  Logger.log('Усі рівні пройдено. Запустіть ltCleanFast().');
}

// Быстрая очистка тестового класса: ОДИН вызов вместо сотен. Только если там нет реальных работ!
function ltCleanFast() {
  var lf = leafFolder_(LT.olymp, LT.region, LT.district), kf = lf ? findClassFolder_(lf, LT.klass) : null;
  var af = kf ? sub_(kf, 'відповіді', false) : null;
  if (af) { af.setTrashed(true); Logger.log('Папку «відповіді» відправлено в кошик'); }

  var sh = getSheet_(), n = sh.getLastRow() - 1;
  if (n > 0) {
    var rows = readRows_(sh), keepM = rows.filter(function (r) { return String(r[1]).indexOf(LT_PREFIX) !== 0; });
    sh.getRange(2, 1, n, HEADERS.length).clearContent();
    if (keepM.length) {
      sh.getRange(2, 5, keepM.length, 6).setNumberFormat('@');
      sh.getRange(2, 1, keepM.length, HEADERS.length).setValues(keepM);
    }
    Logger.log('Тестових реєстрацій видалено: ' + (rows.length - keepM.length));
  }

  var reg = lf ? getRegistry_(LT.olymp, lf, LT.klass, false) : null;
  if (reg && reg.getLastRow() > 1) {
    var m = reg.getLastRow() - 1, rr = reg.getRange(2, 1, m, 6).getValues(),
        keep = rr.filter(function (r) { return !/^Тест Навантаження/.test(String(r[1])); });
    reg.getRange(2, 1, m, 6).clearContent();
    if (keep.length) { reg.getRange(2, 1, keep.length, 6).setNumberFormat('@'); reg.getRange(2, 1, keep.length, 6).setValues(keep); }
  }
  CacheService.getScriptCache().removeAll(['ctrl', 'geo']);
  Logger.log('Готово');
}

// Видаляє лише тестових учнів («load+…@example.com»), один прохід по папках
function ltClean() {
  var sh = getSheet_(), n = sh.getLastRow() - 1, removed = 0;
  var rows = readRows_(sh);
  var testLogins = rows.filter(function (r) { return String(r[1]).indexOf(LT_PREFIX) === 0; })
                       .map(function (r) { return String(r[4]).toUpperCase(); });
  if (n > 0) {
    var keep = rows.filter(function (r) { return String(r[1]).indexOf(LT_PREFIX) !== 0; });
    removed = rows.length - keep.length;
    sh.getRange(2, 1, n, HEADERS.length).clearContent();
    if (keep.length) {
      sh.getRange(2, 5, keep.length, 6).setNumberFormat('@');
      sh.getRange(2, 1, keep.length, HEADERS.length).setValues(keep);
    }
  }
  Logger.log('Реєстрацій видалено: ' + removed);

  var lf = leafFolder_(LT.olymp, LT.region, LT.district), kf = lf ? findClassFolder_(lf, LT.klass) : null;
  var af = kf ? sub_(kf, 'відповіді', false) : null, t = 0;
  if (af) {
    var want = {};
    testLogins.forEach(function (lg) { want[hidden_(lg)] = true; });
    var it = af.getFolders();
    while (it.hasNext()) { var f = it.next(); if (want[f.getName()]) { f.setTrashed(true); t++; } }
  }
  var reg = lf ? getRegistry_(LT.olymp, lf, LT.klass, false) : null;
  if (reg && reg.getLastRow() > 1) {
    var m = reg.getLastRow() - 1, rr = reg.getRange(2, 1, m, 6).getValues(),
        keepR = rr.filter(function (r) { return !/^Тест Навантаження/.test(String(r[1])); });
    reg.getRange(2, 1, m, 6).clearContent();
    if (keepR.length) { reg.getRange(2, 1, keepR.length, 6).setNumberFormat('@'); reg.getRange(2, 1, keepR.length, 6).setValues(keepR); }
  }
  Logger.log('Папок учнів у кошик: ' + t);
  CacheService.getScriptCache().remove('ctrl');
}

function ltPool_() {
  var ss = getSheet_().getParent(), sh = ss.getSheetByName('ltpool');
  if (!sh) sh = ss.insertSheet('ltpool');
  return sh;
}
function ltPoolGet_() {
  var sh = ltPool_(), n = sh.getLastRow();
  return n ? sh.getRange(1, 1, n, 1).getValues().map(function (r) { return String(r[0]); }) : [];
}

// Запускайте повторно, пока не напишет «Готово»
function ltPrepare() {
  var t0 = Date.now(), target = Math.max.apply(null, LT.levels), sh = ltPool_(), have = ltPoolGet_().length;
  while (have < target && Date.now() - t0 < 200000) {
    var codes = ltAddUsers_(Math.min(50, target - have));
    ltBatch_(codes.map(function (c) { return ltReq_({ action: 'login', code: c }); }));
    sh.getRange(have + 1, 1, codes.length, 1).setNumberFormat('@').setValues(codes.map(function (c) { return [c]; }));
    have += codes.length;
    Logger.log('Підготовлено: ' + have + '/' + target);
  }
  Logger.log(have >= target ? 'Готово — запускайте ltMeasure()' : 'Запустіть ltPrepare ще раз');
}

function ltMeasure() {
  var t0 = Date.now();
  var props = PropertiesService.getScriptProperties(), pool = ltPoolGet_();
  var done = parseInt(props.getProperty('lt_done') || '0', 10);
  CacheService.getScriptCache().remove('ctrl');
  var fl = ltOne_({ action: 'files', code: pool[0] });
  if (!fl.ok) { Logger.log('Завдання не отримано: ' + JSON.stringify(fl)); return; }
  var idx = (fl.types || []).indexOf('file'), textTask = (fl.types || []).indexOf('text');

  function bodyFor(code) {
    var txt = 'Тестова відповідь ' + code;
    if (idx >= 0) return { action: 'upload', code: code, task: idx + 1, name: 'answer.txt', mime: 'text/plain',
                           b64: Utilities.base64Encode(txt + new Array(200).join(' x')) };
    return { action: 'text', code: code, task: (textTask >= 0 ? textTask : 0) + 1, text: txt };
  }

  for (var li = done; li < LT.levels.length; li++) {
    var N = LT.levels[li];
    if (Date.now() - t0 + N * 350 + 15000 > 330000) {
      Logger.log('Не вистачає часу на рівень ' + N + ' — запустіть ltMeasure ще раз');
      return;
    }
    if (pool.length < N) { Logger.log('У пулі ' + pool.length + ' < ' + N + ' — запустіть ltPrepare'); return; }
    var codes = pool.slice(0, N), a = Date.now();
    var resps = ltBatch_(codes.map(function (c) { return ltReq_(bodyFor(c)); }));
    var js = resps.map(ltParse_);

    // один повтор для тимчасових збоїв
    var bad = [];
    js.forEach(function (j, i) { if (!j.ok) bad.push(i); });
    var retried = bad.length;
    if (bad.length) {
      var r2 = ltBatch_(bad.map(function (i) { return ltReq_(bodyFor(codes[i])); }));
      r2.forEach(function (rp, k) { js[bad[k]] = ltParse_(rp); });
    }
    var wall = (Date.now() - a) / 1000, ok = 0, errs = {};
    js.forEach(function (j) { if (j.ok) ok++; else errs[j.error] = (errs[j.error] || 0) + 1; });

    Logger.log('Рівень ' + N + ': ok ' + ok + ', fail ' + (N - ok) + ', повторів ' + retried + ', ' + wall.toFixed(1) +
               ' с, ' + (ok / wall).toFixed(2) + ' зап/с ' + JSON.stringify(errs));
    ltLog_([new Date(), N, ok, N - ok, +wall.toFixed(1), +(ok / wall).toFixed(2), +(wall / N).toFixed(2),
            JSON.stringify(errs) + (retried ? ' (повторів: ' + retried + ')' : '')]);
    props.setProperty('lt_done', String(li + 1));
    Utilities.sleep(LT.pauseSec * 1000);
  }
  Logger.log('Усі рівні пройдено. Запустіть ltCleanFast().');
}
