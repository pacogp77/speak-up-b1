// Seguimiento de "Speak Up B1". Se pega en script.google.com con tu cuenta personal.
// 1) Ejecuta "configurar" una vez.  2) Implementa como aplicación web.
var COLS = ['id','date','start','minutes','speakMin','words','wpm','repeat','vocab','speak','score','level','done','activities','typed','expr','errors','hard'];
var TITULOS = ['id','Fecha','Hora','Minutos','Min. hablando','Palabras','Palabras/min','Repetir %','Vocabulario %','Hablar %','Puntos','Nivel','Sesión completa','Actividades','Respuestas escritas','Expresiones usadas','Errores','Le costó'];

function configurar() {
  var p = PropertiesService.getScriptProperties();
  if (!p.getProperty('hoja')) {
    var ss = SpreadsheetApp.create('Seguimiento inglés B1');
    var h = ss.getSheets()[0];
    h.setName('Días');
    h.getRange(1, 1, h.getMaxRows(), 3).setNumberFormat('@');
    h.appendRow(TITULOS);
    h.setFrozenRows(1);
    h.hideColumns(1);
    p.setProperty('hoja', ss.getId());
  }
  ScriptApp.getProjectTriggers().forEach(function (t) { ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('informeSemanal').timeBased().onWeekDay(ScriptApp.WeekDay.SUNDAY).atHour(20).create();
  Logger.log('Hoja creada: ' + SpreadsheetApp.openById(p.getProperty('hoja')).getUrl());
}

function hoja_() {
  return SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('hoja')).getSheetByName('Días');
}

function limpio_(v) {
  if (typeof v === 'number') return v;
  var s = String(v === undefined || v === null ? '' : v).slice(0, 1000);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var d = JSON.parse(e.postData.contents);
    if (!/^[a-z0-9]{1,8}-\d{4}-\d{2}-\d{2}$/.test(d.id) || !/^\d{4}-\d{2}-\d{2}$/.test(d.date)) return json_({ ok: false });
    var h = hoja_();
    var n = h.getLastRow();
    var ids = n > 1 ? h.getRange(2, 1, n - 1, 1).getValues() : [];
    var fila = n + 1;
    for (var i = 0; i < ids.length; i++) if (ids[i][0] === d.id) { fila = i + 2; break; }
    h.getRange(fila, 1, 1, 3).setNumberFormat('@');
    h.getRange(fila, 1, 1, COLS.length).setValues([COLS.map(function (c) { return limpio_(d[c]); })]);
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false });
  } finally {
    lock.releaseLock();
  }
}

function doGet() { return json_({ ok: true }); }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function fecha_(offset) {
  var d = new Date();
  d.setDate(d.getDate() + offset);
  return Utilities.formatDate(d, 'Europe/Madrid', 'yyyy-MM-dd');
}

function filas_() {
  var v = hoja_().getDataRange().getValues().slice(1);
  return v.map(function (r) {
    var o = {};
    COLS.forEach(function (c, i) { o[c] = r[i]; });
    return o;
  });
}

function media_(l, c) {
  var x = l.map(function (r) { return r[c]; }).filter(function (v) { return v !== '' && !isNaN(v); });
  return x.length ? Math.round(x.reduce(function (a, b) { return a + Number(b); }, 0) / x.length) : null;
}

function resumen_(filas) {
  var dias = [];
  for (var i = -6; i <= 0; i++) dias.push(fecha_(i));
  var antes = [];
  for (var j = -13; j <= -7; j++) antes.push(fecha_(j));
  var sem = filas.filter(function (r) { return dias.indexOf(r.date) >= 0; });
  var prev = filas.filter(function (r) { return antes.indexOf(r.date) >= 0; });
  var usados = dias.filter(function (d) { return sem.some(function (r) { return r.date === d; }); }).length;
  var min = Math.round(sem.reduce(function (a, r) { return a + Number(r.minutes || 0); }, 0));
  var t = ['Resumen de los últimos 7 días (' + dias[0] + ' a ' + dias[6] + ')', '',
    'Días con práctica: ' + usados + ' de 7 · Minutos: ' + min, ''];
  dias.forEach(function (d) {
    var l = sem.filter(function (r) { return r.date === d; });
    if (!l.length) { t.push(d + '  —  no ha practicado'); return; }
    var m = Math.round(l.reduce(function (a, r) { return a + Number(r.minutes || 0); }, 0));
    var completa = l.some(function (r) { return r.done === 'sí'; });
    var p = media_(l, 'score');
    t.push(d + '  —  ' + m + ' min, ' + (p === null ? 'sin puntos' : p + ' puntos') + (completa ? '' : ', sesión sin terminar'));
  });
  t.push('', 'Comparado con la semana anterior:');
  [['score', 'Puntos (0-100)'], ['repeat', 'Repetir %'], ['vocab', 'Vocabulario %'], ['speak', 'Hablar %'], ['wpm', 'Palabras por minuto']].forEach(function (c) {
    var a = media_(sem, c[0]), b = media_(prev, c[0]);
    if (a !== null) t.push('  ' + c[1] + ': ' + a + (b === null ? ' (sin datos anteriores)' : ' (antes ' + b + ')'));
  });
  var nota = media_(sem, 'score');
  var nivel = sem.length ? sem[sem.length - 1].level : '';
  t.push('', 'Nivel de la app: ' + (nivel || '—') + ' (1 fácil, 2 B1, 3 B1 sólido)');
  if (!sem.length) t.push('Esta semana no hay datos: comprueba que use la app y que en ella ponga «enviado».');
  else if (usados < 3) t.push('Con tan pocos días no se puede juzgar si mejora.');
  else if (nota !== null && nota < 50) t.push('AVISO: le está resultando demasiado difícil.');
  else if (nota !== null && nota > 90) t.push('AVISO: le está resultando demasiado fácil.');
  else t.push('La dificultad parece adecuada.');
  var escritas = sem.reduce(function (a, r) { return a + Number(r.typed || 0); }, 0);
  if (escritas) t.push('Respuestas escritas en vez de habladas: ' + escritas + '.');
  ['errors', 'hard'].forEach(function (c) {
    var todo = sem.map(function (r) { return String(r[c]); }).join(' | ').split(' | ').filter(function (x, i, l) { return x && l.indexOf(x) === i; }).join(' | ');
    if (todo) t.push('', (c === 'errors' ? 'Errores detectados: ' : 'Le costó: ') + todo.slice(0, 900));
  });
  t.push('', 'Estos puntos miden cantidad, expresiones usadas y aciertos en ejercicios cerrados. No certifican su nivel.');
  return t.join('\n');
}

function informeSemanal() {
  MailApp.sendEmail(Session.getEffectiveUser().getEmail(), 'Inglés B1: resumen de la semana', resumen_(filas_()));
}
