/**
 * Agenda de clases · Illia Krat
 * Web app publicada como "Ejecutar como: yo" y "Acceso: cualquier usuario" (sin cuenta).
 * Los datos viven en la hoja "Agenda de clases - datos".
 */
var SS_ID = '1aIQVTwHxKI4kdz1eaS2-8yByY2O8dJleUtk4-9bS_Tk';
var PIN_INICIAL = ''; // solo se usa la primera vez; después el PIN vive en las propiedades del script
var PIN = PropertiesService.getScriptProperties().getProperty('PIN') || PIN_INICIAL; // tu PIN de entrenador
var TG_TOKEN = '';                // <-- token del bot de Telegram (opcional, ver instrucciones)
var TZ = 'Europe/Madrid';
var DAY0 = 480, DAY1 = 1320;      // 8:00 a 22:00
var H_EV = ['id', 'fecha', 'inicio', 'duracion', 'tipo', 'sitio', 'pista', 'nombre', 'estado', 'notas', 'rq', 'loc', 'man'];
var H_RQ = ['id', 'nombre', 'fecha', 'inicio', 'duracion', 'sitio', 'nota', 'estado', 'ts'];
var PLACES = ['', 'one', 'xiri', 'urb'];
var TYPES = ['clase', 'upv', 'entreno', 'ocupado', 'reserva', 'pista'];

function doGet(e) {
  var t = HtmlService.createTemplateFromFile('Index');
  t.ent = (e && e.parameter && e.parameter.entrenador) ? '1' : '';
  t.pinUrl = (e && e.parameter && PIN && String(e.parameter.k || '') === PIN) ? PIN : ''; // enlace del entrenador: .../exec?k=PIN
  return t.evaluate()
    .setTitle('PadelKrat Schedule')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* ---------- API para la página de GitHub (padelkrat) ---------- */
var API_FNS = ['getData', 'getOwnerData', 'myRequests', 'submitRequest', 'cancelRequest', 'ownerSave', 'ownerDelete', 'ownerAccept', 'ownerSync', 'ownerReject', 'ownerSaveMany', 'ownerSetXDay'];
function doPost(e) {
  var out;
  try {
    var q = JSON.parse(e.postData.contents);
    if (API_FNS.indexOf(q.fn) < 0) throw new Error('Invalid data');
    var F = { getData: getData, getOwnerData: getOwnerData, myRequests: myRequests, submitRequest: submitRequest, cancelRequest: cancelRequest, ownerSave: ownerSave, ownerDelete: ownerDelete, ownerAccept: ownerAccept, ownerSync: ownerSync, ownerReject: ownerReject, ownerSaveMany: ownerSaveMany, ownerSetXDay: ownerSetXDay };
    out = { ok: true, r: F[q.fn].apply(null, q.args || []) };
  } catch (err) {
    out = { ok: false, err: String((err && err.message) || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------- hojas ---------- */
var SS__ = null;
function ss_() { return SS__ || (SS__ = SpreadsheetApp.openById(SS_ID)); }
function bustCache_() { try { CacheService.getScriptCache().remove('pub1'); } catch (e) {} } // solicitudes: no tocan «Слоты», más rápido
function bust_() { try { CacheService.getScriptCache().remove('pub1'); } catch (e) {} espejoSlots(); }
function sheet_(name) {
  var ss = ss_(), sh = ss.getSheetByName(name);
  if (sh) return sh;
  if (name === 'Eventos') {
    sh = ss.getSheets()[0]; sh.setName('Eventos'); return sh;
  }
  sh = ss.insertSheet(name);
  sh.appendRow(H_RQ);
  sh.getRange('C:C').setNumberFormat('@');
  return sh;
}
function ds_(x) { return x instanceof Date ? Utilities.formatDate(x, TZ, 'yyyy-MM-dd') : String(x); }
function read_(sh, headers) {
  var v = sh.getDataRange().getValues(), out = [];
  for (var i = 1; i < v.length; i++) {
    if (v[i][0] === '') continue;
    var o = { _row: i + 1 };
    for (var j = 0; j < headers.length; j++) o[headers[j]] = v[i][j];
    out.push(o);
  }
  return out;
}
function events_() {
  return read_(sheet_('Eventos'), H_EV).map(function (r) {
    return { id: String(r.id), date: ds_(r.fecha), start: +r.inicio, dur: +r.duracion, type: String(r.tipo), place: String(r.sitio || ''),
      court: String(r.pista === 0 ? '' : r.pista), label: String(r.nombre || ''), status: String(r.estado || 'confirmada'), notes: String(r.notas || ''), rq: String(r.rq || ''), loc: String(r.loc || ''), man: r.man ? '1' : '', _row: r._row };
  });
}
function requests_() {
  return read_(sheet_('Solicitudes'), H_RQ).map(function (r) {
    return { id: String(r.id), name: String(r.nombre), date: ds_(r.fecha), start: +r.inicio, dur: +r.duracion, place: String(r.sitio || ''),
      note: String(r.nota || ''), status: String(r.estado), ts: +r.ts, _row: r._row };
  });
}
function clean_(o) { delete o._row; return o; }

/* ---------- lectura ---------- */
function getData() {
  var cache = CacheService.getScriptCache(), hit = null;
  try { hit = cache.get('pub1'); } catch (e) {}
  if (hit) return JSON.parse(hit);
  var res = getData_();
  try { cache.put('pub1', JSON.stringify(res), 20); } catch (e) {}
  return res;
}
function getData_() {
  var evs = events_().map(function (e) {
    return { id: e.id, date: e.date, start: e.start, dur: e.dur, type: e.type, place: e.place, court: e.court, status: e.status, label: '', rq: e.rq };
  });
  var pend = requests_().filter(function (r) { return r.status === 'pendiente'; }).map(function (r) {
    return { id: r.id, date: r.date, start: r.start, dur: r.dur, status: 'pendiente' };
  });
  return { events: evs, reqs: pend, xdays: xdays_() };
}
/* ---------- días de guardia en Xirivella (solo se dan clases allí) ---------- */
function xdays_() {
  var today = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'), v = [];
  try { v = JSON.parse(PropertiesService.getScriptProperties().getProperty('XDAYS') || '[]'); } catch (e) {}
  return v.filter(function (d) { return d >= today; }).sort();
}
function ownerSetXDay(pin, date, on) {
  auth_(pin);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) throw new Error('Invalid date');
  var v = xdays_().filter(function (d) { return d !== date; });
  if (on) v.push(date);
  PropertiesService.getScriptProperties().setProperty('XDAYS', JSON.stringify(v.sort()));
  bustCache_();
  return v;
}
function getOwnerData(pin) {
  auth_(pin);
  var me = ''; try { me = PropertiesService.getScriptProperties().getProperty('MAIL_ERR') || ''; } catch (e) {}
  var st = getState_() || {};
  return { events: events_().map(clean_), reqs: requests_().map(clean_), mailErr: me, xdays: xdays_(), resv: st.act || {} };
}
function myRequests(ids, name) {
  ids = (ids || []).slice(0, 30);
  var out = requests_().filter(function (r) { return ids.indexOf(r.id) >= 0; }).map(function (r) {
    return { id: r.id, date: r.date, start: r.start, dur: r.dur, place: r.place, status: r.status };
  });
  // Clases que has puesto tú con el mismo nombre y apellido que el alumno (sin distinguir mayúsculas ni tildes)
  var n = normName_(name);
  if (n.split(' ').length >= 2) {
    var today = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
    events_().forEach(function (e) {
      if (e.type !== 'clase' || e.date < today || (e.rq && ids.indexOf(e.rq) >= 0) || normName_(e.label) !== n) return;
      out.push({ id: 'ev:' + e.id, ev: e.id, date: e.date, start: e.start, dur: e.dur, place: e.place, status: e.status === 'aceptada' ? 'aceptada' : 'confirmada' });
    });
  }
  return out;
}
function normName_(s) { return String(s || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().replace(/\s+/g, ' ').trim(); }

/* ---------- alumnos ---------- */
function submitRequest(req) {
  var name = String(req.name || '').trim().slice(0, 60), note = String(req.note || '').trim().slice(0, 200);
  if (!name) throw new Error('Enter your name');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(req.date)) throw new Error('Invalid date');
  var start = +req.start, dur = +req.dur, place = String(req.place || '');
  if (start % 30 || start < DAY0 || start + dur > DAY1) throw new Error('Invalid time');
  if (dur !== 60 && dur !== 90) throw new Error('Invalid duration');
  if (PLACES.indexOf(place) < 0) throw new Error('Invalid place');
  if (xdays_().indexOf(req.date) >= 0) place = 'xiri'; // día de guardia: solo Xirivella
  var now = new Date(), today = Utilities.formatDate(now, TZ, 'yyyy-MM-dd'), nowMin = +Utilities.formatDate(now, TZ, 'H') * 60 + +Utilities.formatDate(now, TZ, 'm');
  if (req.date < today || (req.date === today && start < nowMin + 30)) throw new Error('That slot has already passed');
  var lock = LockService.getScriptLock(), msg = ''; lock.waitLock(15000);
  try {
    if (busy_(req.date, start, dur)) throw new Error('That slot has just been taken. Please pick another.');
    var pend = requests_().filter(function (r) { return r.status === 'pendiente'; });
    if (pend.length >= 40) throw new Error('There are too many pending requests. Please message me directly.');
    var id = Utilities.getUuid().replace(/-/g, '').slice(0, 12);
    var sh = sheet_('Solicitudes'), row = sh.getLastRow() + 1;
    sh.getRange(row, 3).setNumberFormat('@');
    sh.getRange(row, 1, 1, H_RQ.length).setValues([[id, name, req.date, start, dur, place, note, 'pendiente', Date.now()]]);
    SpreadsheetApp.flush(); bustCache_();
    msg = ('New lesson request\n' + name + '\n' + fmt_(req.date, start, dur) + (place ? '\nPlace: ' + placeName_(place) : '') + (note ? '\nNote: ' + note : '') + '\n\nOpen the schedule to accept or reject.');
    return { ok: true, id: id };
  } finally { lock.releaseLock(); if (msg) notify_(msg); }
}
function cancelRequest(id) {
  var lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    var r = requests_().filter(function (x) { return x.id === id && x.status === 'pendiente'; })[0];
    if (!r) return false;
    sheet_('Solicitudes').getRange(r._row, 8).setValue('cancelada'); bustCache_();
    return true;
  } finally { lock.releaseLock(); }
}
function busy_(date, start, dur) {
  var end = start + dur;
  var hit = events_().some(function (e) { return e.type !== 'pista' && e.date === date && e.start < end && e.start + e.dur > start; });
  return hit || requests_().some(function (r) { return r.status === 'pendiente' && r.date === date && r.start < end && r.start + r.dur > start; });
}

/* ---------- entrenador ---------- */
function auth_(pin) { if (!PIN || String(pin) !== PIN) throw new Error('Wrong PIN'); }
// Busca la fila de un id leyendo solo la columna A (mucho más rápido que leer toda la hoja)
function findRow_(sh, id) {
  if (!id) return 0;
  var n = sh.getLastRow(); if (n < 2) return 0;
  var v = sh.getRange(2, 1, n - 1, 1).getValues();
  for (var i = 0; i < v.length; i++) if (String(v[i][0]) === id) return i + 2;
  return 0;
}
function ownerSave(pin, e) {
  auth_(pin);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(e.date) || TYPES.indexOf(e.type) < 0 || PLACES.indexOf(e.place || '') < 0) throw new Error('Invalid data');
  var start = +e.start, dur = +e.dur;
  if (!(dur > 0) || start < DAY0 - 120 || start > DAY1) throw new Error('Invalid time');
  var lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    var sh = sheet_('Eventos'), id = String(e.id || '');
    // Si la clase/entreno cae sobre una "pista sin clase", la ocupa: toma su nº y la reserva, y la pista se recorta
    var loc = '';
    if (['clase', 'reserva', 'entreno'].indexOf(e.type) >= 0 && e.status !== 'cancelar') {
      var pe = null, best = 0;
      events_().forEach(function (x) {
        if (x.type !== 'pista' || x.status === 'cancelar' || x.date !== e.date || x.id === id) return;
        var ov = Math.min(x.start + x.dur, start + dur) - Math.max(x.start, start);
        if (ov > best) { best = ov; pe = x; }
      });
      if (pe) {
        splitPista_(pe, start, start + dur);
        loc = pe.loc;
        e.court = pe.court; // la clase usa la pista de la reserva donde cae
        if (e.type !== 'entreno') { e.place = 'one'; if (e.status !== 'cancelar') e.status = 'confirmada'; }
      }
    }
    var frow = findRow_(sh, id), hasLoc = frow ? !!sh.getRange(frow, 12).getValue() : false;
    if (!id) id = 'n' + Utilities.getUuid().replace(/-/g, '').slice(0, 8);
    var row = frow || sh.getLastRow() + 1;
    sh.getRange(row, 2).setNumberFormat('@');
    sh.getRange(row, 1, 1, 11).setValues([[id, e.date, start, dur, e.type, e.place || '', String(e.court || ''), String(e.label || ''), e.status || 'confirmada', String(e.notes || ''), String(e.rq || '')]]);
    if (loc) sh.getRange(row, 12).setValue(loc);
    if (e.type === 'pista' && hasLoc) sh.getRange(row, 13).setValue(1); // editada a mano: la sincronización ya no la pisa
    if (e.rq) setReqStatus_(String(e.rq), e.status === 'aceptada' || e.status === 'confirmada' ? e.status : e.status === 'mover' ? 'confirmada' : 'aceptada');
    bust_();
    return id;
  } finally { lock.releaseLock(); }
}
function ownerDelete(pin, id) {
  auth_(pin);
  var lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    var sh = sheet_('Eventos'), row = findRow_(sh, id);
    if (!row) return false;
    var rq = String(sh.getRange(row, 11).getValue() || '');
    sh.deleteRow(row);
    if (rq) setReqStatus_(rq, 'cancelada');
    bust_();
    return true;
  } finally { lock.releaseLock(); }
}
function ownerAccept(pin, reqId, place) {
  auth_(pin);
  var lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    var r = requests_().filter(function (x) { return x.id === reqId; })[0];
    if (!r) throw new Error('Request not found');
    var id = 'q' + reqId, sh = sheet_('Eventos'), court = '', loc = '', status = 'aceptada';
    var pe = events_().filter(function (x) { return x.type === 'pista' && x.status !== 'cancelar' && x.date === r.date && x.start <= r.start && r.start + r.dur <= x.start + x.dur; })[0];
    if (pe) { court = pe.court; loc = pe.loc; status = 'confirmada'; place = 'one'; splitPista_(pe, r.start, r.start + r.dur); }
    var row = sh.getLastRow() + 1;
    sh.getRange(row, 2).setNumberFormat('@');
    sh.getRange(row, 1, 1, 12).setValues([[id, r.date, r.start, r.dur, 'clase', place || r.place || 'one', court, r.name, status, r.note, reqId, loc]]);
    sheet_('Solicitudes').getRange(r._row, 8).setValue(status === 'confirmada' ? 'confirmada' : 'aceptada');
    bust_();
    return id;
  } finally { lock.releaseLock(); }
}
// Quita de una pista reservada (sin clase) el tramo [a,b) y deja los restos como pista libre
function splitPista_(pe, a, b) {
  var sh = sheet_('Eventos');
  sh.deleteRow(pe._row);
  [[pe.start, a], [b, pe.start + pe.dur]].forEach(function (s) {
    if (s[1] - s[0] >= 30) addPista_(sh, pe.date, s[0], s[1] - s[0], pe.court, pe.loc);
  });
}
function addPista_(sh, date, start, dur, court, loc) {
  var row = sh.getLastRow() + 1;
  sh.getRange(row, 2).setNumberFormat('@');
  sh.getRange(row, 1, 1, 12).setValues([['p' + Utilities.getUuid().replace(/-/g, '').slice(0, 8), date, start, dur, 'pista', 'one', String(court || ''), '', 'confirmada', '', '', String(loc || '')]]);
}
// Botón ↻ del modo entrenador: revisa Gmail ahora mismo
function ownerSync(pin) { auth_(pin); sincronizarPistas(); return true; }
function ownerReject(pin, reqId) { auth_(pin); setReqStatus_(reqId, 'rechazada'); bust_(); return true; }
// Guarda varios eventos nuevos de una sola vez (repeticiones semanales)
function ownerSaveMany(pin, list) {
  auth_(pin);
  list = (list || []).slice(0, 30);
  var lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    var ids = [], rows = list.map(function (e) {
      if (!/^\d{4}-\d{2}-\d{2}$/.test(e.date) || TYPES.indexOf(e.type) < 0 || PLACES.indexOf(e.place || '') < 0) throw new Error('Invalid data');
      var start = +e.start, dur = +e.dur;
      if (!(dur > 0) || start < DAY0 - 120 || start > DAY1) throw new Error('Invalid time');
      var id = 'n' + Utilities.getUuid().replace(/-/g, '').slice(0, 8); ids.push(id);
      return [id, e.date, start, dur, e.type, e.place || '', String(e.court || ''), String(e.label || ''), e.status || 'confirmada', String(e.notes || ''), ''];
    });
    if (!rows.length) return [];
    var sh = sheet_('Eventos'), first = sh.getLastRow() + 1;
    sh.getRange(first, 2, rows.length, 1).setNumberFormat('@');
    sh.getRange(first, 1, rows.length, 11).setValues(rows);
    bust_();
    return ids;
  } finally { lock.releaseLock(); }
}
function setReqStatus_(id, status) {
  var r = requests_().filter(function (x) { return x.id === id; })[0];
  if (r) sheet_('Solicitudes').getRange(r._row, 8).setValue(status);
}

/* ---------- avisos ---------- */
function placeName_(p) { return { one: 'One Pádel', xiri: 'Xirivella', urb: 'Urbanization' }[p] || ''; }
function fmt_(date, start, dur) {
  var d = new Date(date + 'T12:00:00'), dias = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
  function t(m) { return Math.floor(m / 60) + ':' + ('0' + (m % 60)).slice(-2); }
  return dias[d.getDay()] + ' ' + date.slice(8) + '/' + date.slice(5, 7) + ' · ' + t(start) + '–' + t(start + dur) + ' (' + (dur === 60 ? '1 h' : dur === 90 ? '1 h 30' : dur + ' min') + ')';
}
function notify_(text, subject) {
  var to = Session.getEffectiveUser().getEmail(), sp = PropertiesService.getScriptProperties(), err = '';
  subject = subject || 'New lesson request';
  try { MailApp.sendEmail(to, subject, text); }
  catch (e1) {
    err = 'MailApp: ' + e1.message;
    try { GmailApp.sendEmail(to, subject, text); err = ''; } // plan B con el permiso de Gmail que ya tiene el script
    catch (e2) { err += ' | GmailApp: ' + e2.message; }
  }
  try { if (err) sp.setProperty('MAIL_ERR', err.slice(0, 300)); else sp.deleteProperty('MAIL_ERR'); } catch (e3) {}
  var chat = PropertiesService.getScriptProperties().getProperty('TG_CHAT');
  if (TG_TOKEN && chat) {
    try { UrlFetchApp.fetch('https://api.telegram.org/bot' + TG_TOKEN + '/sendMessage', { method: 'post', payload: { chat_id: chat, text: text } }); } catch (e) {}
  }
}

/* ---------- ejecutar UNA vez desde el editor ---------- */
function configurarTelegram() {
  if (!TG_TOKEN) throw new Error('First paste the bot token into TG_TOKEN (at the top) and save.');
  var r = JSON.parse(UrlFetchApp.fetch('https://api.telegram.org/bot' + TG_TOKEN + '/getUpdates').getContentText());
  var chat = null;
  (r.result || []).forEach(function (u) { if (u.message && u.message.chat) chat = u.message.chat.id; });
  if (!chat) throw new Error('I cannot find your chat. Open the bot in Telegram, press Start / type "hi" and run this again.');
  PropertiesService.getScriptProperties().setProperty('TG_CHAT', String(chat));
  UrlFetchApp.fetch('https://api.telegram.org/bot' + TG_TOKEN + '/sendMessage', { method: 'post', payload: { chat_id: chat, text: 'Done: I will notify you here about lesson requests.' } });
}
function probarAviso() { notify_('Test notification from the lesson schedule.'); }
function prepararHojas() { sheet_('Eventos'); sheet_('Solicitudes'); }


// Ejecutar desde el editor para probar el correo: te enseña el error exacto si falla
function probarCorreo() {
  var to = Session.getEffectiveUser().getEmail();
  MailApp.sendEmail(to, 'Schedule: test', 'If you read this, notifications work.');
  Logger.log('Enviado a: ' + to + ' | cuota restante: ' + MailApp.getRemainingDailyQuota());
}

/* ---------- pistas de One Pádel desde Gmail (automático) ---------- */
var MP_SENDER = 'noreply@send.tpcmatchpoint.com';

// Lee un correo de Matchpoint y devuelve {loc, borrar} o {loc, court, date, start, end} o null
function parseMatchpoint_(subj, body) {
  var loc = (body.match(/Localizador n[º°o]\s*(\d+)/i) || [])[1];
  if (!loc) return null;
  if (/anulaci[oó]n/i.test(subj)) return { loc: loc, borrar: true };
  var courtM = body.match(/Pista:\s*([^\r\n]+)/);
  var dateM = (body + ' ' + subj).match(/(\d{2})\/(\d{2})\/(\d{4})/);
  var timeM = (subj + ' ' + body).match(/(\d{1,2}):(\d{2})\s*(?:-|a)\s*(\d{1,2}):(\d{2})/);
  if (!courtM || !dateM || !timeM) return null;
  return {
    loc: loc,
    court: courtM[1].trim().replace(/^Pista\s+/i, ''),
    date: dateM[3] + '-' + dateM[2] + '-' + dateM[1],
    start: +timeM[1] * 60 + +timeM[2],
    end: +timeM[3] * 60 + +timeM[4]
  };
}

// Estado guardado entre ejecuciones (hoja oculta "Estado"): así solo se leen los correos nuevos
function stateSheet_() {
  var ss = ss_(), sh = ss.getSheetByName('Estado');
  if (!sh) { sh = ss.insertSheet('Estado'); try { sh.hideSheet(); } catch (e) {} }
  return sh;
}
function getState_() {
  try { var v = stateSheet_().getRange(1, 1).getValue(); return v ? JSON.parse(v) : null; } catch (e) { return null; }
}
function setState_(st) { stateSheet_().getRange(1, 1).setValue(JSON.stringify(st)); }

// Devuelve {act: reservas vigentes por localizador, canc: localizadores anulados, st: estado nuevo}
function reservasMatchpoint_() {
  var st = getState_() || { t: 0, act: {}, canc: {} };
  var q = 'from:' + MP_SENDER + (st.t ? ' after:' + Utilities.formatDate(new Date(st.t - 86400000), TZ, 'yyyy/MM/dd') : ' newer_than:60d');
  var msgs = [];
  GmailApp.search(q, 0, 100).forEach(function (t) {
    if (st.t && t.getLastMessageDate().getTime() <= st.t) return;
    t.getMessages().forEach(function (m) { if (m.getDate().getTime() > st.t) msgs.push(m); });
  });
  msgs.sort(function (a, b) { return a.getDate() - b.getDate(); });
  msgs.forEach(function (m) {
    var ts = m.getDate().getTime(), p = parseMatchpoint_(m.getSubject(), m.getPlainBody());
    if (ts > st.t) st.t = ts;
    if (!p) return;
    if (p.borrar) { delete st.act[p.loc]; st.canc[p.loc] = ts; }
    else { st.act[p.loc] = p; delete st.canc[p.loc]; }
  });
  var today = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'), old = Date.now() - 45 * 86400000;
  Object.keys(st.act).forEach(function (k) { if (st.act[k].date < today) delete st.act[k]; });
  Object.keys(st.canc).forEach(function (k) { if (st.canc[k] < old) delete st.canc[k]; });
  st.warn = st.warn || {};
  Object.keys(st.warn).forEach(function (k) { if (!st.act[k]) delete st.warn[k]; });
  return { act: st.act, canc: st.canc, st: st, n: msgs.length };
}

// Huella de los eventos futuros: si no hay correos nuevos y nada ha cambiado desde la última vez, no hace falta repasar nada
function evSig_(list, today) {
  var a = list.filter(function (e) { return e.date >= today; }).map(function (e) { return [e.id, e.date, e.start, e.dur, e.type, e.place, e.court, e.status, e.loc, e.man].join('|'); }).sort();
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, 'v2\n' + a.join('\n'), Utilities.Charset.UTF_8)); // v2: obliga a repasar una vez tras actualizar el código
}
function hm_(m) { return Math.floor(m / 60) + ':' + ('0' + (m % 60)).slice(-2); }
function desc_(e) { return (e.label || (e.type === 'pista' ? 'Court, no lesson' : 'Lesson')) + ' · ' + e.date.slice(8) + '/' + e.date.slice(5, 7) + ' ' + hm_(e.start) + '–' + hm_(e.start + e.dur); }

/*
  Cada 10 min:
  1) Reserva anulada en Matchpoint  -> la pista sin clase se borra; la clase confirmada se cancela (y su solicitud)
     (si la habías marcado "cancelar pista", se limpia sin más).
  2) Clase de One Pádel dentro de una reserva -> pone el nº de pista y la pasa a confirmada.
  3) Reserva nueva sin clase (o con trozos sin clase) -> crea "pista reservada, hueco libre".
*/
function sincronizarPistas() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return;
  try {
    sincronizarPistas_();
  } catch (err) {
    try {
      var c = CacheService.getScriptCache();
      if (!c.get('mp_err')) { c.put('mp_err', '1', 3600); notify_('Court sync failed: ' + err.message, 'Schedule: error'); }
    } catch (e2) {}
    throw err;
  } finally { lock.releaseLock(); }
}
function sincronizarPistas_() {
  {
    var R = reservasMatchpoint_(), sh = sheet_('Eventos'), msgs = [];
    var today = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
    if (!sh.getRange(1, 12).getValue()) sh.getRange(1, 12).setValue('loc');
    var evs = events_();
    var sig0 = evSig_(evs, today);
    if (!R.n && R.st.sig === sig0 && R.st.day === today) return; // nada nuevo: salida rápida, sin tocar hojas
    var had = {};
    evs.forEach(function (e) { if (e.loc) had[e.loc] = true; });
    var del = [];

    evs.forEach(function (e) {
      if (e.date < today) return;
      // 1) anulaciones y cambios de horario
      if (e.loc && R.canc[e.loc]) {
        if (e.type === 'pista') { del.push(e._row); msgs.push('Court cancelled (no lesson): ' + desc_(e)); return; }
        // ¿otra reserva activa cubre esta clase? (p. ej. se amplió otra reserva y se anuló esta) -> pasa a esa pista
        var cov = null;
        Object.keys(R.act).forEach(function (k) {
          var r = R.act[k];
          if (r.date === e.date && r.start <= e.start && e.start + e.dur <= r.end && (!cov || r.end - r.start < cov.end - cov.start)) cov = r;
        });
        if (cov && e.status !== 'cancelar') {
          sh.getRange(e._row, 7).setValue(cov.court);
          sh.getRange(e._row, 12).setValue(cov.loc);
          if (e.status === 'mover' || e.status === 'aceptada') {
            sh.getRange(e._row, 9).setValue('confirmada');
            sh.getRange(e._row, 10).setValue(String(e.notes || '').replace(/\s*\[desde [^\]]*\]$/, ''));
            if (e.rq) setReqStatus_(e.rq, 'confirmada');
          }
          msgs.push('Court changed: ' + desc_(e) + ' · court ' + (e.court || '?') + ' → ' + cov.court);
          return;
        }
        if (e.status === 'mover') {
          // se anuló la reserva vieja para mover la clase: queda esperando la nueva reserva
          sh.getRange(e._row, 7).setValue('');
          sh.getRange(e._row, 12).setValue('');
          return;
        }
        if (e.type === 'clase' && e.status !== 'cancelar') {
          // clase confirmada y la pista se ha anulado -> la clase se cancela (el alumno la ve como «Cancelada»)
          del.push(e._row);
          if (e.rq) setReqStatus_(e.rq, 'cancelada');
          msgs.push('Court cancelled, lesson cancelled: ' + desc_(e));
        }
        else {
          sh.getRange(e._row, 7).setValue('');
          sh.getRange(e._row, 12).setValue('');
          if (e.status === 'cancelar') sh.getRange(e._row, 9).setValue('confirmada');
          else { sh.getRange(e._row, 9).setValue('aceptada'); msgs.push('Court cancelled, another one must be booked: ' + desc_(e)); }
        }
        return;
      }
      if (e.loc && e.type === 'pista') {
        if (e.man) return; // editada a mano
        var r0 = R.act[e.loc];
        if (r0 && !(r0.date === e.date && r0.start <= e.start && e.start + e.dur <= r0.end)) { del.push(e._row); had[e.loc] = false; } // cambió de horario: se recalcula
        else if (r0 && String(e.court) !== String(r0.court)) sh.getRange(e._row, 7).setValue(r0.court);
        return;
      }
      // clase/entreno ya ligado a una reserva: cambios de pista u horario que llegan por correo
      if (e.loc && e.type !== 'pista') {
        var r1 = R.act[e.loc];
        if (!r1) return;
        if (r1.date === e.date && r1.start <= e.start && e.start + e.dur <= r1.end) {
          if (e.status === 'mover') {
            sh.getRange(e._row, 9).setValue('confirmada');
            sh.getRange(e._row, 10).setValue(String(e.notes || '').replace(/\s*\[desde [^\]]*\]$/, ''));
            if (String(e.court) !== String(r1.court)) sh.getRange(e._row, 7).setValue(r1.court);
            msgs.push('Court moved: ' + desc_(e) + ' · court ' + r1.court);
          } else if (String(e.court) !== String(r1.court)) {
            sh.getRange(e._row, 7).setValue(r1.court);
            msgs.push('Court changed: ' + desc_(e) + ' · court ' + (e.court || '?') + ' → ' + r1.court);
          }
        } else {
          // la clase ya no está dentro de su reserva: ¿cae dentro de otra reserva? -> pasa a esa pista
          var oth = null;
          Object.keys(R.act).forEach(function (k) {
            var r = R.act[k];
            if (k !== e.loc && r.date === e.date && r.start <= e.start && e.start + e.dur <= r.end && (!oth || r.end - r.start < oth.end - oth.start)) oth = r;
          });
          if (oth) {
            had[e.loc] = false; // la reserva vieja queda libre y se vuelve a pintar como pista sin clase
            sh.getRange(e._row, 7).setValue(oth.court);
            sh.getRange(e._row, 12).setValue(oth.loc);
            if (e.status === 'mover' || e.status === 'aceptada') {
              sh.getRange(e._row, 9).setValue('confirmada');
              sh.getRange(e._row, 10).setValue(String(e.notes || '').replace(/\s*\[desde [^\]]*\]$/, ''));
              if (e.rq) setReqStatus_(e.rq, 'confirmada');
            }
            if (String(e.court) !== String(oth.court)) msgs.push('Lesson moved to court ' + oth.court + ': ' + desc_(e));
            return;
          }
        }
        if (r1.date === e.date && r1.start <= e.start && e.start + e.dur <= r1.end) {
          // (ya tratado arriba)
        } else if (e.status === 'mover') {
          // aún esperando el correo del cambio en Matchpoint: no tocar
        } else if (e.type !== 'entreno') {
          // la reserva se movió de hora y la clase ya no cabe: se queda sin pista y la reserva nueva aparece como hueco
          sh.getRange(e._row, 7).setValue('');
          sh.getRange(e._row, 12).setValue('');
          sh.getRange(e._row, 9).setValue('aceptada');
          if (e.rq) setReqStatus_(e.rq, 'aceptada');
          had[e.loc] = false;
          msgs.push('Reservation time changed, lesson needs a court: ' + desc_(e) + ' (new: ' + r1.date.slice(8) + '/' + r1.date.slice(5, 7) + ' ' + hm_(r1.start) + '–' + hm_(r1.end) + ')');
        }
        return;
      }
      // 2) clases de One Pádel dentro de una reserva
      var isEnt = e.type === 'entreno'; // tus entrenos/partidos dentro de una reserva cuentan como cubiertos
      if (e.loc || !(isEnt || (e.place === 'one' && (e.type === 'clase' || e.type === 'reserva')))) return;
      var hit = null;
      Object.keys(R.act).forEach(function (k) {
        var r = R.act[k];
        if (r.date === e.date && r.start <= e.start && e.start + e.dur <= r.end && (!hit || r.end - r.start < hit.end - hit.start)) hit = r;
      });
      if (!hit) return;
      if (!isEnt || !e.court) sh.getRange(e._row, 7).setValue(hit.court);
      sh.getRange(e._row, 12).setValue(hit.loc);
      if (isEnt) return;
      if (e.status === 'aceptada' || e.status === 'mover') {
        sh.getRange(e._row, 9).setValue('confirmada');
        if (e.status === 'mover') sh.getRange(e._row, 10).setValue(String(e.notes || '').replace(/\s*\[desde [^\]]*\]$/, ''));
        if (e.rq) setReqStatus_(e.rq, 'confirmada');
        msgs.push((e.status === 'mover' ? 'Court moved: ' : 'Court confirmed: ') + desc_(e) + ' · court ' + hit.court);
      }
    });

    // 3) reservas nuevas -> pista reservada con hueco libre.
    //    Un "ocupado" sin nombre debajo de la reserva se quita; cualquier otro solape se avisa.
    var cur = events_();
    Object.keys(R.act).forEach(function (k) {
      var r = R.act[k];
      if (r.date < today || had[k]) return;
      var sig = r.date + '|' + r.start + '|' + r.end, seen = R.st.warn[k] === sig, warned = false;
      var ttl = 'court ' + r.court + ' · ' + r.date.slice(8) + '/' + r.date.slice(5, 7) + ' ' + hm_(r.start) + '–' + hm_(r.end);
      cur.forEach(function (e) {
        if (e._gone || e.type === 'pista' || e.date !== r.date || !(e.start < r.end && e.start + e.dur > r.start)) return;
        if (e.loc === k) return; // ya cubierto por esta reserva
        if (e.type === 'ocupado' && !e.label) {
          var pcs = [];
          if (e.start < r.start) pcs.push([e.start, r.start]);
          if (e.start + e.dur > r.end) pcs.push([r.end, e.start + e.dur]);
          msgs.push('Busy replaced by reservation (' + ttl + '): ' + hm_(e.start) + '–' + hm_(e.start + e.dur));
          if (!pcs.length) { del.push(e._row); e._gone = true; return; }
          var fixed = pcs[0];
          sh.getRange(e._row, 3, 1, 2).setValues([[fixed[0], fixed[1] - fixed[0]]]);
          e.start = fixed[0]; e.dur = fixed[1] - fixed[0];
          if (pcs[1]) {
            var rw = sh.getLastRow() + 1;
            sh.getRange(rw, 2).setNumberFormat('@');
            sh.getRange(rw, 1, 1, 9).setValues([['n' + Utilities.getUuid().replace(/-/g, '').slice(0, 8), r.date, pcs[1][0], pcs[1][1] - pcs[1][0], 'ocupado', '', '', '', 'confirmada']]);
          }
          return;
        }
        // una clase de One Pádel entera dentro de la reserva ya se encarga el paso 2
        if (e.place === 'one' && (e.type === 'clase' || e.type === 'reserva') && r.start <= e.start && e.start + e.dur <= r.end) return;
        warned = true;
        if (!seen) msgs.push('⚠ OVERLAP with reservation (' + ttl + '): ' + desc_(e)); // solo se avisa una vez por reserva
      });
      if (warned) R.st.warn[k] = sig;
      var busy = cur.filter(function (e) { return !e._gone && e.loc === k && (e.type !== 'pista' || del.indexOf(e._row) < 0); })
        .map(function (e) { return [Math.max(e.start, r.start), Math.min(e.start + e.dur, r.end)]; })
        .sort(function (a, b) { return a[0] - b[0]; });
      var t = r.start;
      busy.concat([[r.end, r.end]]).forEach(function (b) {
        if (b[0] - t >= 30) addPista_(sh, r.date, t, b[0] - t, r.court, k);
        t = Math.max(t, b[1]);
      });
    });

    del.sort(function (a, b) { return b - a; }).forEach(function (r) { sh.deleteRow(r); });

    var sig1 = evSig_(events_(), today);
    if (sig1 !== sig0) bust_(); // solo se repinta «Слоты» si algo ha cambiado
    if (msgs.length) notify_(msgs.join('\n'), 'Schedule: courts');
    R.st.sig = sig1; R.st.day = today;
    setState_(R.st);
  }
}

// Ejecutar UNA vez desde el editor: crea el temporizador (cada 10 minutos)
function activarAutoPistas() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'sincronizarPistas') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('sincronizarPistas').timeBased().everyMinutes(5).create();
  sincronizarPistas();
}

/* ---------- actualización automática desde GitHub ----------
   Claude sube el código a github.com/IlliaKrat/PadelKrat (carpeta gas/) y cambia gas/version.txt.
   Cada 5 minutos este script lo mira; si hay versión nueva, se reemplaza a sí mismo y actualiza la implementación. */
var GH_RAW = 'https://raw.githubusercontent.com/IlliaKrat/PadelKrat/main/gas/';
var DEPLOY_ID = 'AKfycbw6Y7yBjny6MNeNL-7rLCU7DMM7jBmnk81mnk0HODdXGMR9uObNiHW4cd1sFvZWEnWo5A';
var GH_FILES = [['Codigo.gs', 'Código', 'SERVER_JS'], ['Espejo.gs', 'Espejo', 'SERVER_JS'], ['Index.html', 'Index', 'HTML'], ['appsscript.json', 'appsscript', 'JSON']];

function ghApi_(method, path, body) {
  var o = { method: method, headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true };
  if (body) { o.contentType = 'application/json'; o.payload = JSON.stringify(body); }
  var r = UrlFetchApp.fetch('https://script.googleapis.com/v1/projects/' + ScriptApp.getScriptId() + path, o);
  if (r.getResponseCode() >= 300) throw new Error(method.toUpperCase() + ' ' + path + ': ' + r.getContentText().slice(0, 300));
  return JSON.parse(r.getContentText() || '{}');
}
function autoActualizar() {
  var sp = PropertiesService.getScriptProperties();
  var vr = UrlFetchApp.fetch(GH_RAW + 'version.txt?t=' + Date.now(), { muteHttpExceptions: true });
  if (vr.getResponseCode() !== 200) return;
  var ver = vr.getContentText().trim();
  if (!ver || ver === sp.getProperty('CODE_VER')) return;
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return;
  try {
    var files = GH_FILES.map(function (f) {
      var r = UrlFetchApp.fetch(GH_RAW + encodeURIComponent(f[0]) + '?t=' + Date.now());
      return { name: f[1], type: f[2], source: r.getContentText() };
    });
    if (!/function doPost/.test(files[0].source)) throw new Error('Codigo.gs looks incomplete, not installed');
    ghApi_('put', '/content', { files: files });
    var v = ghApi_('post', '/versions', { description: 'GitHub ' + ver });
    ghApi_('put', '/deployments/' + DEPLOY_ID, { deploymentConfig: { scriptId: ScriptApp.getScriptId(), versionNumber: v.versionNumber, manifestFileName: 'appsscript', description: 'GitHub ' + ver } });
    sp.setProperty('CODE_VER', ver); sp.deleteProperty('UPD_ERR');
    notify_('The schedule was updated automatically (version ' + ver + ').', 'Schedule: updated');
  } catch (err) {
    var m = String((err && err.message) || err).slice(0, 300);
    if (sp.getProperty('UPD_ERR') !== m) { sp.setProperty('UPD_ERR', m); notify_('Automatic update failed: ' + m, 'Schedule: update error'); }
  } finally { lock.releaseLock(); }
}
// Ejecutar UNA vez desde el editor (después de pegar también el appsscript.json y activar la API de Apps Script)
function configurarActualizaciones() {
  var sp = PropertiesService.getScriptProperties();
  if (!sp.getProperty('PIN') && PIN_INICIAL && PIN_INICIAL !== '__' + 'PIN__') sp.setProperty('PIN', PIN_INICIAL);
  if (!sp.getProperty('PIN')) throw new Error('No PIN saved');
  ghApi_('get', '/deployments'); // comprueba que la API está activada
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'autoActualizar') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('autoActualizar').timeBased().everyMinutes(5).create();
  autoActualizar();
  Logger.log('Listo: versión instalada ' + (sp.getProperty('CODE_VER') || '(ninguna)') + (sp.getProperty('UPD_ERR') ? ' · error: ' + sp.getProperty('UPD_ERR') : ''));
}
