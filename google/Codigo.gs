/**
 * Web de reservas de peluquería - parte de Google (Apps Script)
 * Guarda las citas en esta hoja de cálculo, el horario y los textos en
 * las propiedades del script, y mete cada cita en el Google Calendar
 * de la cuenta que la publica.
 */

var STEP = 30;            // minutos entre horas ofrecidas
var MARGIN = 30;          // no se puede reservar con menos de 30 min de antelación
var SHEET = 'Citas';
var HEAD = ['ID', 'Fecha', 'Hora', 'Nombre', 'Teléfono', 'Servicio', 'Estado', 'Evento calendario', 'Creada'];
var DEF_CFG = {shop: 'Mi peluquería', sub: 'Reserva tu cita en un minuto', svc: 'Corte de pelo', price: '8 €', min: 30, note: '', pin: '1234', ahead: 14, useCal: true};

/* ---------- página ---------- */
function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle(getCfg_().shop)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/* ---------- API para la web alojada fuera de Google (GitHub Pages) ---------- */
var API = {getPublic: getPublic, book: book, adminLoad: adminLoad, adminSaveAvail: adminSaveAvail, adminSaveCfg: adminSaveCfg, adminCancel: adminCancel};
function doPost(e) {
  var out;
  try {
    var req = JSON.parse(e.postData.contents);
    if (!API[req.fn]) throw new Error('Función desconocida');
    out = {ok: true, data: API[req.fn].apply(null, req.args || [])};
  } catch (err) {
    out = {ok: false, error: String(err && err.message || err)};
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------- utilidades ---------- */
function tz_() { return Session.getScriptTimeZone(); }
function fmt_(d, f) { return Utilities.formatDate(d, tz_(), f); }
function toDate_(day, hm) { return Utilities.parseDate(day + ' ' + hm, tz_(), 'yyyy-MM-dd HH:mm'); }
function toMin_(hm) { var p = String(hm).split(':'); return (+p[0]) * 60 + (+p[1]); }
function toHM_(m) { return ('0' + Math.floor(m / 60)).slice(-2) + ':' + ('0' + (m % 60)).slice(-2); }
function props_() { return PropertiesService.getScriptProperties(); }

function getCfg_() {
  var raw = props_().getProperty('cfg');
  var c = raw ? JSON.parse(raw) : {};
  for (var k in DEF_CFG) if (c[k] === undefined) c[k] = DEF_CFG[k];
  return c;
}
function getAvail_() {
  var raw = props_().getProperty('avail');
  var a = raw ? JSON.parse(raw) : {};
  var today = fmt_(new Date(), 'yyyy-MM-dd');
  for (var d in a) if (d < today) delete a[d];   // limpia días pasados
  return a;
}
function sheet_() {
  var ss = SpreadsheetApp.getActive();
  var sh = ss.getSheetByName(SHEET);
  if (!sh) {
    sh = ss.insertSheet(SHEET);
    sh.getRange(1, 1, 1, HEAD.length).setValues([HEAD]).setFontWeight('bold');
    sh.getRange('A:I').setNumberFormat('@');
    sh.setFrozenRows(1);
  }
  return sh;
}
function rows_() {
  var sh = sheet_();
  var n = sh.getLastRow();
  if (n < 2) return [];
  return sh.getRange(2, 1, n - 1, HEAD.length).getDisplayValues().map(function (r, i) {
    return {row: i + 2, id: r[0], date: r[1], start: r[2], name: r[3], phone: r[4], svc: r[5], state: r[6], ev: r[7], at: r[8]};
  });
}
function active_(from) {
  return rows_().filter(function (b) { return b.state !== 'Cancelada' && b.date >= from; });
}

/* Huecos libres por día, quitando citas y (si se quiere) eventos del calendario */
function slots_(cfg, avail, bookings) {
  var dur = +cfg.min;
  var now = new Date();
  var today = fmt_(now, 'yyyy-MM-dd');
  var nowMin = toMin_(fmt_(now, 'HH:mm')) + MARGIN;
  var busy = {};
  bookings.forEach(function (b) {
    (busy[b.date] = busy[b.date] || []).push([toMin_(b.start), toMin_(b.start) + dur]);
  });
  var days = [];
  for (var i = 0; i < cfg.ahead; i++) {
    var d = new Date(now.getTime() + i * 86400000);
    days.push(fmt_(d, 'yyyy-MM-dd'));
  }
  if (cfg.useCal && days.length) {
    var own = {};
    bookings.forEach(function (b) { if (b.ev) own[b.ev] = 1; });
    var start = toDate_(days[0], '00:00');
    var end = toDate_(days[days.length - 1], '23:59');
    CalendarApp.getDefaultCalendar().getEvents(start, end).forEach(function (e) {
      if (own[e.getId()] || e.isAllDayEvent()) {
        if (e.isAllDayEvent()) {           // día entero ocupado (vacaciones, etc.)
          var dd = fmt_(e.getAllDayStartDate(), 'yyyy-MM-dd');
          var de = fmt_(e.getAllDayEndDate(), 'yyyy-MM-dd');
          days.forEach(function (k) { if (k >= dd && k < de) (busy[k] = busy[k] || []).push([0, 24 * 60]); });
        }
        return;
      }
      var k = fmt_(e.getStartTime(), 'yyyy-MM-dd');
      var s = toMin_(fmt_(e.getStartTime(), 'HH:mm'));
      var en = fmt_(e.getEndTime(), 'yyyy-MM-dd') > k ? 24 * 60 : toMin_(fmt_(e.getEndTime(), 'HH:mm'));
      (busy[k] = busy[k] || []).push([s, en]);
    });
  }
  return days.map(function (k) {
    var out = [];
    (avail[k] || []).forEach(function (r) {
      if (!r[0] || !r[1]) return;
      for (var m = toMin_(r[0]); m + dur <= toMin_(r[1]); m += STEP) {
        if (k === today && m < nowMin) continue;
        var clash = (busy[k] || []).some(function (x) { return m < x[1] && m + dur > x[0]; });
        if (!clash) out.push(toHM_(m));
      }
    });
    return {date: k, slots: out};
  });
}

/* ---------- llamadas de los clientes ---------- */
function getPublic() {
  var cfg = getCfg_();
  var today = fmt_(new Date(), 'yyyy-MM-dd');
  var pub = {shop: cfg.shop, sub: cfg.sub, svc: cfg.svc, price: cfg.price, min: cfg.min, note: cfg.note};
  return {cfg: pub, days: slots_(cfg, getAvail_(), active_(today))};
}

function book(date, time, name, phone) {
  name = String(name || '').trim().slice(0, 60);
  phone = String(phone || '').replace(/\s/g, '');
  if (name.length < 2) throw new Error('Escribe tu nombre.');
  if (!/^\+?\d{9,13}$/.test(phone)) throw new Error('Escribe un teléfono válido.');
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var cfg = getCfg_();
    var today = fmt_(new Date(), 'yyyy-MM-dd');
    var day = slots_(cfg, getAvail_(), active_(today)).filter(function (d) { return d.date === date; })[0];
    if (!day || day.slots.indexOf(time) < 0) throw new Error('Esa hora se acaba de ocupar. Elige otra.');
    var start = toDate_(date, time);
    var end = new Date(start.getTime() + cfg.min * 60000);
    var evId = '';
    if (cfg.useCal) {
      var ev = CalendarApp.getDefaultCalendar().createEvent(cfg.svc + ' – ' + name, start, end,
        {description: 'Teléfono: ' + phone + '\nReservado desde la web'});
      evId = ev.getId();
    }
    var id = Utilities.getUuid();
    sheet_().appendRow([id, "'" + date, "'" + time, name, "'" + phone, cfg.svc, 'Confirmada', evId, "'" + fmt_(new Date(), 'yyyy-MM-dd HH:mm')]);
    return {date: date, start: time, name: name, svc: cfg.svc, min: cfg.min, shop: cfg.shop};
  } finally {
    lock.releaseLock();
  }
}

/* ---------- llamadas del panel del peluquero ---------- */
function checkPin_(pin) {
  if (String(pin) !== String(getCfg_().pin)) throw new Error('PIN incorrecto.');
}

function adminLoad(pin) {
  checkPin_(pin);
  var cfg = getCfg_();
  var today = fmt_(new Date(), 'yyyy-MM-dd');
  var list = active_(today).map(function (b) { return {id: b.id, date: b.date, start: b.start, name: b.name, phone: b.phone, svc: b.svc}; });
  return {cfg: cfg, avail: getAvail_(), bookings: list, today: today, days: slots_(cfg, getAvail_(), active_(today))};
}

function adminSaveAvail(pin, avail) {
  checkPin_(pin);
  var clean = {};
  Object.keys(avail || {}).forEach(function (d) {
    if (!/^\d{4}-\d{2}-\d{2}$/.test(d)) return;
    var r = (avail[d] || []).filter(function (x) { return /^\d\d:\d\d$/.test(x[0]) && /^\d\d:\d\d$/.test(x[1]); });
    if (r.length) clean[d] = r;
  });
  props_().setProperty('avail', JSON.stringify(clean));
  return adminLoad(pin);
}

function adminSaveCfg(pin, c) {
  checkPin_(pin);
  var cfg = getCfg_();
  ['shop', 'sub', 'svc', 'price', 'note', 'pin'].forEach(function (k) { if (c[k] !== undefined) cfg[k] = String(c[k]).trim().slice(0, 300); });
  if (c.min) cfg.min = Math.max(5, Math.min(240, +c.min));
  if (c.ahead) cfg.ahead = Math.max(1, Math.min(60, +c.ahead));
  if (c.useCal !== undefined) cfg.useCal = !!c.useCal;
  if (!/^\d{4,8}$/.test(cfg.pin)) throw new Error('El PIN debe tener de 4 a 8 números.');
  props_().setProperty('cfg', JSON.stringify(cfg));
  return adminLoad(cfg.pin);
}

function adminCancel(pin, id) {
  checkPin_(pin);
  var b = rows_().filter(function (x) { return x.id === id; })[0];
  if (!b) throw new Error('No encuentro esa cita.');
  sheet_().getRange(b.row, 7).setValue('Cancelada');
  if (b.ev) {
    try { var e = CalendarApp.getDefaultCalendar().getEventById(b.ev); if (e) e.deleteEvent(); } catch (err) {}
  }
  return adminLoad(pin);
}

/* Ejecuta esta función una vez desde el editor para dar los permisos */
function autorizar() {
  sheet_();
  CalendarApp.getDefaultCalendar().getName();
  Logger.log('Listo. Ya puedes implementar la web.');
}
