/**
 * ESPEJO → hoja «Слоты»
 * Todo lo que cambies en la app (crear, editar, borrar, aceptar, pistas de Matchpoint)
 * se pinta en la pestaña del mes correspondiente de «Слоты»:
 *   columna del día = nombre (con su color) · columna de al lado = nº de pista (amarillo).
 * Solo toca las celdas de los eventos que cambian; lo que escribas a mano en «Слоты» no se borra.
 */
var SLOTS_ID = '1-fig9DVSJmlwtc9Qd7T040pDtatNbl3REHT_uJ_2jt0';
var SL_FIRST_ROW = 2, SL_LAST_ROW = 33, SL_DAY0 = 480;   // fila 2 = 8:00, cada fila 30 min, última 23:30
var SL_COLORS = {
  one: '#a4c2f4',   // One Pádel
  xiri: '#00ffff',  // Xirivella
  urb: '#3c78d8',   // Urbanizaciones
  upv: '#ea9999',
  entreno: '#6aa84f',
  ocupado: '#d9d9d9',
  court: '#ffd966', // nº de pista
  free: '#ffffff'
};
var SL_MONTHS = ['JANUARY', 'FEBRUARY', 'MARCH', 'APRIL', 'MAY', 'JUNE', 'JULY', 'AUGUST', 'SEPTEMBER', 'OCTOBER', 'NOVEMBER', 'DECEMBER'];
var SL_DAYS = ['SUNDAY', 'MONDAY', 'TUESDAY', 'WEDNESDAY', 'THURSDAY', 'FRIDAY', 'SATURDAY'];

/* Ejecutar UNA vez desde el editor: da permisos y guarda el estado actual como punto de partida
   (no repinta lo que ya está en «Слоты»). */
function espejoInicio() {
  setEspejo_(snapshot_());
  Logger.log('Espejo listo. A partir de ahora los cambios de la app se copian a «Слоты».');
}

/* Se llama solo (desde bust_) después de cada cambio en la app */
function espejoSlots() {
  try { espejoSlots_(); } catch (err) { Logger.log('Espejo Слоты: ' + err.message); }
}

function espejoSlots_() {
  var old = getEspejo_();
  if (!old) { setEspejo_(snapshot_()); return; }          // primera vez: solo punto de partida
  var cur = snapshot_(), gone = [], added = [];
  Object.keys(old).forEach(function (id) { if (!cur[id] || cur[id].sig !== old[id].sig) gone.push(old[id]); });
  Object.keys(cur).forEach(function (id) { if (!old[id] || old[id].sig !== cur[id].sig) added.push(cur[id]); });
  if (!gone.length && !added.length) return;
  var ctx = { ss: SpreadsheetApp.openById(SLOTS_ID), cache: {} };
  gone.forEach(function (e) { clearEvent_(ctx, e); });
  added.forEach(function (e) { paintEvent_(ctx, e); });
  setEspejo_(cur);
}

/* ---------- estado guardado ---------- */
function snapshot_() {
  var cut = Utilities.formatDate(new Date(Date.now() - 31 * 864e5), TZ, 'yyyy-MM-dd'), out = {};
  events_().forEach(function (e) {
    if (e.date < cut) return;
    var o = { id: e.id, date: e.date, start: e.start, dur: e.dur, type: e.type, place: e.place, court: e.court, label: e.label };
    o.sig = [o.date, o.start, o.dur, o.type, o.place, o.court, o.label].join('|');
    out[e.id] = o;
  });
  return out;
}
function espejoSheet_() {
  var ss = ss_(), sh = ss.getSheetByName('Espejo');
  if (!sh) { sh = ss.insertSheet('Espejo'); sh.hideSheet(); }
  return sh;
}
// Una fila por evento: A = id, B = fecha|inicio|duración|tipo|sitio|pista|nombre
function getEspejo_() {
  var sh = espejoSheet_(), n = sh.getLastRow();
  if (n < 1) return null;
  var out = {};
  sh.getRange(1, 1, n, 2).getValues().forEach(function (r) {
    if (r[0] === '' || r[0] === 'init') return;
    var p = String(r[1]).split('|');
    out[r[0]] = { id: String(r[0]), date: p[0], start: +p[1], dur: +p[2], type: p[3], place: p[4], court: p[5], label: p.slice(6).join('|'), sig: String(r[1]) };
  });
  return out;
}
function setEspejo_(o) {
  var sh = espejoSheet_();
  var rows = [['init', '']].concat(Object.keys(o).map(function (id) { return [id, o[id].sig]; }));
  sh.clearContents();
  sh.getRange(1, 1, rows.length, 2).setNumberFormat('@').setValues(rows);
}

/* ---------- localizar celdas en «Слоты» ---------- */
// Devuelve {sh, col} de la columna del día, o null si no existe la pestaña / el día
function dayCol_(ctx, date) {
  if (ctx.cache[date] !== undefined) return ctx.cache[date];
  var p = date.split('-'), y = +p[0], m = +p[1], d = +p[2];
  var wd = SL_DAYS[new Date(y, m - 1, d).getDay()];
  var names = [SL_MONTHS[m - 1] + String(y).slice(2), SL_MONTHS[m - 1] + y, SL_MONTHS[m - 1]];
  var res = null;
  ctx.ss.getSheets().some(function (sh) {
    var t = sh.getName().toUpperCase().replace(/\s+/g, '');
    if (names.indexOf(t) < 0) return false;
    var hdr = sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0];
    for (var c = 0; c < hdr.length; c++) {
      var h = String(hdr[c]).trim().toUpperCase().split(/\s+/);
      if (h.length === 2 && +h[1] === d) {
        if (h[0] === wd) { res = { sh: sh, col: c + 1 }; return true; }
        return false;                      // mismo día pero otro año → probar otra pestaña
      }
    }
    return false;
  });
  ctx.cache[date] = res;
  return res;
}
function rows_(e) {
  var r0 = SL_FIRST_ROW + Math.floor((e.start - SL_DAY0) / 30);
  var r1 = SL_FIRST_ROW + Math.ceil((e.start + e.dur - SL_DAY0) / 30) - 1;
  r0 = Math.max(r0, SL_FIRST_ROW); r1 = Math.min(r1, SL_LAST_ROW);
  return r1 >= r0 ? [r0, r1 - r0 + 1] : null;
}
function unmerge_(rg) { rg.getMergedRanges().forEach(function (m) { m.breakApart(); }); }

/* ---------- pintar / borrar ---------- */
function paintEvent_(ctx, e) {
  var dc = dayCol_(ctx, e.date), rr = rows_(e);
  if (!dc || !rr) return;
  var sh = dc.sh;
  if (e.type !== 'pista') {
    var color = e.type === 'upv' ? SL_COLORS.upv : e.type === 'entreno' ? SL_COLORS.entreno : e.type === 'ocupado' ? SL_COLORS.ocupado : (SL_COLORS[e.place] || SL_COLORS.one);
    var text = e.label || (e.type === 'upv' ? 'UPV' : e.type === 'entreno' ? 'Entreno' : '');
    var nm = sh.getRange(rr[0], dc.col, rr[1], 1);
    unmerge_(nm); nm.clearContent();
    if (rr[1] > 1) nm.merge();
    nm.setBackground(color).setVerticalAlignment('middle').setHorizontalAlignment('center');
    sh.getRange(rr[0], dc.col).setValue(text);
  }
  if (e.court) {
    var ct = sh.getRange(rr[0], dc.col + 1, rr[1], 1);
    unmerge_(ct); ct.clearContent();
    if (rr[1] > 1) ct.merge();
    ct.setBackground(SL_COLORS.court).setVerticalAlignment('middle').setHorizontalAlignment('center');
    sh.getRange(rr[0], dc.col + 1).setValue(e.court);
  }
}
function clearEvent_(ctx, e) {
  var dc = dayCol_(ctx, e.date), rr = rows_(e);
  if (!dc || !rr) return;
  var cols = [];
  if (e.type !== 'pista') cols.push(dc.col);
  if (e.court) cols.push(dc.col + 1);
  cols.forEach(function (c) {
    var rg = dc.sh.getRange(rr[0], c, rr[1], 1);
    unmerge_(rg);
    rg.clearContent().setBackground(SL_COLORS.free);
  });
}