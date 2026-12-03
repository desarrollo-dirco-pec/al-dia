/* =========================================================
   Al Día · servidor en Google Apps Script
   Guarda todo en la hoja de cálculo donde vive este script (hojas Tareas, Notas, Categorias y Personas).
   Cada persona entra con su número de celular y un PIN de 4 dígitos.
   ========================================================= */

var TZ = 'America/Bogota';
var SESION_DIAS = 30;
var INTENTOS_MAX = 5;
var BLOQUEO_MIN = 15;
var RESPALDOS_MAX = 30;
var PERSONAS_INI = ['Julián Hincapié', 'Luis Miguel Cuadros'];

/* columnas: [titulo, clave, tipo ('s' texto, 'd' fecha, 'dt' fecha y hora, 'w' texto largo)] */
var COLS = {
  Tareas: [['ID', 'id', 's'], ['Título', 'titulo', 's'], ['Descripción', 'desc', 'w'], ['Eje', 'eje', 's'], ['Categoría', 'cat', 's'], ['Prioridad', 'prio', 's'], ['Estado', 'estado', 's'], ['Responsable', 'resp', 's'],
    ['Fecha límite', 'limite', 'd'], ['Recordar el', 'recordar', 'dt'], ['Repetir', 'repetir', 's'], ['Creada por', 'creadaPor', 's'], ['Creada el', 'creada', 'dt'], ['Hecha el', 'hecha', 'dt'],
    ['Actualizada el', 'act', 'dt'], ['Actualizada por', 'actPor', 's'], ['Eliminada', 'elim', 's'], ['Viene de', 'origen', 's'],
    ['Tipo', 'tipo', 's'], ['Inicio', 'inicio', 'dt'], ['Fin', 'fin', 'dt'], ['Participantes', 'part', 's'], ['Externos', 'ext', 's'], ['Lugar o enlace', 'lugar', 's'], ['Avisar', 'avisar', 's'], ['Excepciones', 'excep', 's']],
  Notas: [['ID tarea', 'tarea', 's'], ['Fecha', 'fecha', 'dt'], ['Autor', 'autor', 's'], ['Nota', 'texto', 'w']],
  Categorias: [['Categoría', 'nombre', 's'], ['Color', 'color', 's'], ['Activa', 'activa', 's'], ['Creada por', 'creadaPor', 's'], ['Creada el', 'creada', 'dt']],
  Personas: [['Nombre', 'nombre', 's'], ['Activa', 'activa', 's'], ['Celular', 'cel', 's'], ['Correo', 'correo', 's'], ['PIN', 'pin', 's']],
  Calendarios: [['Persona', 'persona', 's'], ['Etiqueta', 'etiqueta', 's'], ['Tipo', 'tipo', 's'], ['ID o enlace', 'ref', 's'], ['Color', 'color', 's'], ['Privacidad', 'priv', 's'], ['Activo', 'activo', 's']]
};
var CLAVE = {Tareas: 'tareas', Notas: 'notas', Categorias: 'cats', Personas: 'personas', Calendarios: 'calendarios'};
var LLAVE_FILA = {Tareas: 'id', Categorias: 'nombre', Personas: 'nombre'};

/* ---------- Página ---------- */
/* La página publicada en GitHub le pide los datos a Apps Script por aquí. Solo responde funciones api_ */
function doPost(e){
  var out;
  try{
    var b = JSON.parse(e && e.postData && e.postData.contents || '{}'), f = globalThis[b.fn];
    if (!/^api_[A-Za-z]+$/.test(String(b.fn)) || typeof f !== 'function') throw new Error('Función no permitida');
    var r = f.apply(null, Array.isArray(b.args) ? b.args : []);
    out = {r: r === undefined ? null : r};
  }catch(err){ out = {error: String(err && err.message || err)}; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}
function doGet(){
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Al Día')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.DEFAULT);
}

/* ---------- Utilidades ---------- */
function norm_(s){ return String(s == null ? '' : s).normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase().replace(/\s+/g, ' ').trim(); }
function p2_(n){ return ('0' + n).slice(-2); }
function libro_(){ return SpreadsheetApp.getActive(); }
function props_(){ return PropertiesService.getScriptProperties(); }
function hoyISO_(){ return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function ahoraISO_(){ return Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd'T'HH:mm"); }
function soloCel_(c){ var d = String(c == null ? '' : c).replace(/\D/g, ''); if (d.length === 12 && d.indexOf('57') === 0) d = d.slice(2); return d; }

/* Convierte lo que haya en la celda a texto con el formato que usa la app */
function valFecha_(v, conHora){
  if (v === null || v === undefined || v === '') return '';
  if (Object.prototype.toString.call(v) === '[object Date]'){
    if (isNaN(v.getTime())) return '';
    var s = Utilities.formatDate(v, TZ, 'yyyy-MM-dd'), hm = Utilities.formatDate(v, TZ, 'HH:mm');
    return conHora && hm !== '00:00' ? s + 'T' + hm : s;
  }
  if (typeof v === 'number'){ var d = new Date(Date.UTC(1899, 11, 30) + Math.round(v * 1440) * 6e4); var iso = d.toISOString(); return conHora && iso.slice(11, 16) !== '00:00' ? iso.slice(0, 10) + 'T' + iso.slice(11, 16) : iso.slice(0, 10); }
  var t = String(v).trim(), m;
  if ((m = t.match(/^(\d{4})-(\d{2})-(\d{2})(?:[T ](\d{1,2}):(\d{2}))?/))) return m[1] + '-' + m[2] + '-' + m[3] + (conHora && m[4] ? 'T' + p2_(m[4]) + ':' + m[5] : '');
  if ((m = t.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})(?:\s+(\d{1,2}):(\d{2}))?/))) return m[3] + '-' + p2_(m[2]) + '-' + p2_(m[1]) + (conHora && m[4] ? 'T' + p2_(m[4]) + ':' + m[5] : '');
  return '';
}
/* Texto de la app a fecha real de la hoja */
function aFecha_(s){
  var m = String(s).match(/^(\d{4})-(\d{2})-(\d{2})(?:T(\d{2}):(\d{2}))?/); if (!m) return s;
  return new Date(+m[1], +m[2] - 1, +m[3], m[4] ? +m[4] : 0, m[5] ? +m[5] : 0);
}

/* ---------- Leer y escribir las hojas ---------- */
function hoja_(nombre){
  var ss = libro_(), sh = ss.getSheetByName(nombre);
  if (!sh){
    for (var i = 0, L = ss.getSheets(); i < L.length; i++) if (norm_(L[i].getName()) === norm_(nombre)){ sh = L[i]; break; }
  }
  if (!sh){ sh = ss.insertSheet(nombre); sh.getRange(1, 1, 1, COLS[nombre].length).setValues([COLS[nombre].map(function(c){ return c[0]; })]); sh.setFrozenRows(1); }
  return sh;
}
function leerHoja_(nombre){
  var sh = hoja_(nombre), vals = sh.getDataRange().getValues(), out = [];
  if (!vals.length) return out;
  var head = vals[0].map(norm_), idx = {};
  COLS[nombre].forEach(function(c){ var j = head.indexOf(norm_(c[0])); if (j >= 0) idx[c[1]] = j; });
  for (var i = 1; i < vals.length; i++){
    var r = vals[i]; if (!r.some(function(v){ return v !== '' && v !== null; })) continue;
    var o = {};
    COLS[nombre].forEach(function(c){ var v = idx[c[1]] != null ? r[idx[c[1]]] : ''; o[c[1]] = c[2] === 'd' ? valFecha_(v, false) : c[2] === 'dt' ? valFecha_(v, true) : (v == null ? '' : String(v).trim()); });
    out.push(o);
  }
  return out;
}
function escribirHoja_(nombre, filas){
  var sh = hoja_(nombre), cols = COLS[nombre];
  var lastCol = Math.max(sh.getLastColumn(), 1), head = sh.getRange(1, 1, 1, lastCol).getValues()[0];
  if (!head.some(function(h){ return h !== ''; })) head = [];
  /* agrega al final las columnas que falten, así un archivo viejo queda completo */
  cols.forEach(function(c){ if (head.map(norm_).indexOf(norm_(c[0])) < 0) head.push(c[0]); });
  sh.getRange(1, 1, 1, head.length).setValues([head]);
  var hn = head.map(norm_), defs = hn.map(function(h){ for (var k = 0; k < cols.length; k++) if (norm_(cols[k][0]) === h) return cols[k]; return null; });
  /* columnas que la app no conoce se conservan, buscando la fila por su llave */
  var viejos = {}, llave = LLAVE_FILA[nombre], hayExtra = defs.some(function(d){ return !d; });
  if (hayExtra && sh.getLastRow() > 1){
    var vals = sh.getRange(2, 1, sh.getLastRow() - 1, head.length).getValues(), jk = -1;
    defs.forEach(function(d, j){ if (d && d[1] === llave) jk = j; });
    vals.forEach(function(r, i){ viejos[jk >= 0 ? String(r[jk]) : '#' + i] = r; });
  }
  var M = filas.map(function(f, i){
    return defs.map(function(d, j){
      if (!d){ var v = viejos[llave ? String(f[llave]) : '#' + i]; return v ? v[j] : ''; }
      var x = f[d[1]]; if (x === undefined || x === null || x === '') return '';
      if ((d[2] === 'd' || d[2] === 'dt') && /^\d{4}-\d{2}-\d{2}/.test(x)) return aFecha_(x);
      return String(x);
    });
  });
  var sobran = sh.getLastRow() - 1 - M.length;
  if (M.length) sh.getRange(2, 1, M.length, head.length).setValues(M);
  if (sobran > 0) sh.getRange(M.length + 2, 1, sobran, head.length).clearContent();
  defs.forEach(function(d, j){
    if (!d || !M.length) return;
    if (d[2] === 'd') sh.getRange(2, j + 1, M.length, 1).setNumberFormat('dd/mm/yyyy');
    else if (d[2] === 'dt') sh.getRange(2, j + 1, M.length, 1).setNumberFormat('dd/mm/yyyy hh:mm');
  });
}
function leerTodo_(){
  var D = {};
  Object.keys(COLS).forEach(function(h){ D[CLAVE[h]] = leerHoja_(h); });
  return D;
}
/* Lo que se le manda a la app. El celular, el correo y el PIN nunca salen del servidor */
function datosPublicos_(D){
  return {tareas: D.tareas, notas: D.notas, cats: D.cats, personas: D.personas.map(function(p){ return {nombre: p.nombre, activa: p.activa || 'Sí'}; })};
}
function getVer_(){ var v = props_().getProperty('ver'); if (!v){ v = String(Date.now()); props_().setProperty('ver', v); } return v; }
function subirVer_(){ var v = String(Math.max(Date.now(), +getVer_() + 1)); props_().setProperty('ver', v); return v; }

/* Si alguien edita la hoja a mano, la app se entera y recarga */
function onEdit(e){ try{ subirVer_(); }catch(err){} }

/* ---------- PIN y sesiones ---------- */
function hashPin_(pin, sal){
  var b = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, sal + '|' + pin, Utilities.Charset.UTF_8);
  return Utilities.base64Encode(b);
}
function personaPorCel_(cel){
  var L = leerHoja_('Personas'), c = soloCel_(cel);
  if (c.length < 7) return null;
  for (var i = 0; i < L.length; i++) if (L[i].activa !== 'No' && soloCel_(L[i].cel) === c) return {p: L[i], todos: L};
  return null;
}
function bloqueado_(cel){ var n = +(CacheService.getScriptCache().get('f_' + soloCel_(cel)) || 0); return n >= INTENTOS_MAX; }
function fallo_(cel){ var c = CacheService.getScriptCache(), k = 'f_' + soloCel_(cel), n = +(c.get(k) || 0) + 1; c.put(k, String(n), BLOQUEO_MIN * 60); return INTENTOS_MAX - n; }
function nuevaSesion_(nombre){
  var t = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  props_().setProperty('s_' + t, JSON.stringify({n: nombre, e: Date.now() + SESION_DIAS * 864e5}));
  limpiarSesiones_();
  return t;
}
function limpiarSesiones_(){
  var P = props_(), all = P.getProperties(), ahora = Date.now();
  Object.keys(all).forEach(function(k){ if (k.indexOf('s_') === 0){ try{ if (JSON.parse(all[k]).e < ahora) P.deleteProperty(k); }catch(e){ P.deleteProperty(k); } } });
}
/* Revisa el token y devuelve el nombre de la persona. Si no sirve, lanza un error que la app entiende */
function quien_(token){
  if (!token) throw new Error('SESION');
  var raw = props_().getProperty('s_' + token); if (!raw) throw new Error('SESION');
  var s = JSON.parse(raw); if (s.e < Date.now()){ props_().deleteProperty('s_' + token); throw new Error('SESION'); }
  var L = leerHoja_('Personas'), ok = L.some(function(p){ return p.nombre === s.n && p.activa !== 'No'; });
  if (!ok){ props_().deleteProperty('s_' + token); throw new Error('SESION'); }
  return s.n;
}

/* ---------- Funciones que llama la app ---------- */
function api_entrar(cel, pin){
  var r = personaPorCel_(cel);
  if (!r) return {ok: false, msg: 'Ese número no está autorizado en Al Día. Pídele a quien administra la app que lo agregue en la hoja Personas.'};
  if (!r.p.pin) return {ok: false, crearPin: true, nombre: r.p.nombre};
  if (!/^\d{4}$/.test(String(pin || ''))) return {ok: false, msg: 'Escribe tu PIN de 4 números.'};
  if (bloqueado_(cel)) return {ok: false, msg: 'Demasiados intentos. Espera ' + BLOQUEO_MIN + ' minutos y vuelve a intentar.'};
  var partes = String(r.p.pin).split(':');
  if (partes.length !== 2 || hashPin_(String(pin), partes[0]) !== partes[1]){
    var quedan = fallo_(cel);
    return {ok: false, msg: quedan > 0 ? 'PIN incorrecto. Te quedan ' + quedan + ' intento' + (quedan === 1 ? '' : 's') + '.' : 'Demasiados intentos. Espera ' + BLOQUEO_MIN + ' minutos y vuelve a intentar.'};
  }
  CacheService.getScriptCache().remove('f_' + soloCel_(cel));
  return {ok: true, token: nuevaSesion_(r.p.nombre), nombre: r.p.nombre};
}
function api_crearPin(cel, pin){
  if (!/^\d{4}$/.test(String(pin))) return {ok: false, msg: 'El PIN debe tener 4 números.'};
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try{
    var r = personaPorCel_(cel);
    if (!r) return {ok: false, msg: 'Ese número no está autorizado en Al Día.'};
    if (r.p.pin) return {ok: false, msg: 'Este número ya tiene PIN. Entra con él o pide que lo borren en la hoja Personas para crear uno nuevo.'};
    var sal = Utilities.getUuid().replace(/-/g, '').slice(0, 16);
    r.p.pin = sal + ':' + hashPin_(String(pin), sal);
    escribirHoja_('Personas', r.todos);
    return {ok: true, token: nuevaSesion_(r.p.nombre), nombre: r.p.nombre};
  } finally { lock.releaseLock(); }
}
function api_datos(token){
  var yo = quien_(token);
  var D = leerTodo_();
  return {yo: yo, ver: getVer_(), D: datosPublicos_(D), url: urlApp_(), cals: D.calendarios.filter(function(c){ return c.activo !== 'No'; }).length};
}
function api_estado(token){ quien_(token); var pr = PropertiesService.getScriptProperties(); return {ver: getVer_(), extv: pr.getProperty('extv') || '0'}; }
/* Guarda solo las hojas que cambiaron. Si otro guardó primero, devuelve lo más reciente para que la app vuelva a aplicar el cambio */
function api_guardar(token, ver, partes){
  var yo = quien_(token);
  var lock = LockService.getScriptLock(); lock.waitLock(25000);
  try{
    var actual = getVer_();
    if (String(ver) !== String(actual)) return {ok: false, conflicto: true, ver: actual, D: datosPublicos_(leerTodo_())};
    if (partes.tareas) escribirHoja_('Tareas', partes.tareas);
    if (partes.notas) escribirHoja_('Notas', partes.notas);
    if (partes.cats) escribirHoja_('Categorias', partes.cats);
    if (partes.personas){
      /* las personas se mezclan por nombre para no perder celular, correo ni PIN */
      var viejas = leerHoja_('Personas'), porNom = {};
      viejas.forEach(function(p){ porNom[norm_(p.nombre)] = p; });
      var lista = partes.personas.map(function(p){ var v = porNom[norm_(p.nombre)] || {}; delete porNom[norm_(p.nombre)]; return {nombre: p.nombre, activa: p.activa || 'Sí', cel: v.cel || '', correo: v.correo || '', pin: v.pin || ''}; });
      Object.keys(porNom).forEach(function(k){ lista.push(porNom[k]); });
      escribirHoja_('Personas', lista);
    }
    SpreadsheetApp.flush();
    return {ok: true, ver: subirVer_(), por: yo};
  } finally { lock.releaseLock(); }
}
function api_salir(token){ if (token) props_().deleteProperty('s_' + token); return {ok: true}; }
function urlApp_(){ try{ return ScriptApp.getService().getUrl() || ''; }catch(e){ return ''; } }

/* ---------- Calendarios conectados ---------- */
function subirExtv_(){ var p = props_(); p.setProperty('extv', String((+p.getProperty('extv') || 0) + 1)); }
/* Google avisa cuando cambia una cita de un calendario conectado. Así la app se entera en la siguiente revisión de 30 segundos */
function calCambio(e){ subirExtv_(); }
function sincronizarAvisosCal_(){
  try{
    ScriptApp.getProjectTriggers().forEach(function(t){ if (t.getHandlerFunction() === 'calCambio') ScriptApp.deleteTrigger(t); });
    var vistos = {};
    leerHoja_('Calendarios').forEach(function(c){
      if (c.activo === 'No' || norm_(c.tipo) !== 'google') return;
      var id = c.ref === 'primary' ? correoDueno_() : c.ref; if (!id || vistos[id]) return; vistos[id] = 1;
      try{ ScriptApp.newTrigger('calCambio').forUserCalendar(id).onEventUpdated().create(); }catch(err){ console.warn('Sin aviso para ' + id + ' ' + err); }
    });
  }catch(err){ console.warn('No se pudieron programar los avisos de calendario ' + err); }
}
var COLORES_CAL = ['#0b6bcb', '#1f7f7b', '#8a6a00', '#a02e6d', '#5d5b54', '#b35200'];
function correoDueno_(){ try{ return Session.getEffectiveUser().getEmail() || ''; }catch(e){ return ''; } }
/* La persona que puede conectar el calendario de la cuenta dueña es la que tiene ese Gmail en su columna Correo */
function personaDueno_(){
  var c = norm_(correoDueno_()); if (!c) return '';
  var L = leerHoja_('Personas');
  for (var i = 0; i < L.length; i++) if (L[i].activa !== 'No' && norm_(L[i].correo) === c) return L[i].nombre;
  return '';
}
function calendarioDe_(c){
  if (norm_(c.tipo) !== 'google') return null;
  try{ return c.ref === 'primary' ? CalendarApp.getDefaultCalendar() : CalendarApp.getCalendarById(c.ref); }catch(e){ return null; }
}
function api_calendarios(token){
  var yo = quien_(token), L = leerHoja_('Calendarios'), dueno = correoDueno_(), pd = personaDueno_();
  return {
    lista: L.map(function(c, i){ return {i: i, persona: c.persona, etiqueta: c.etiqueta, tipo: c.tipo, color: c.color, priv: c.priv || 'Solo ocupado', activo: c.activo !== 'No', mio: c.persona === yo, ref: c.persona === yo ? c.ref : ''}; }),
    dueno: dueno, personaDueno: pd, puedoConectarDueno: pd === yo,
    duenoConectado: L.some(function(c){ return norm_(c.tipo) === 'google' && (norm_(c.ref) === norm_(dueno) || c.ref === 'primary'); })
  };
}
function agregarCal_(fila){
  var L = leerHoja_('Calendarios');
  if (L.some(function(c){ return c.persona === fila.persona && norm_(c.ref) === norm_(fila.ref); })) return {ok: false, msg: 'Ese calendario ya está conectado.'};
  fila.color = fila.color || COLORES_CAL[L.length % COLORES_CAL.length]; fila.priv = fila.priv || 'Solo ocupado'; fila.activo = 'Sí';
  L.push(fila); escribirHoja_('Calendarios', L); subirExtv_(); sincronizarAvisosCal_();
  return {ok: true};
}
function api_conectarDueno(token){
  var yo = quien_(token), pd = personaDueno_(), dueno = correoDueno_();
  if (!dueno) return {ok: false, msg: 'No se pudo leer el correo de la cuenta dueña de la app.'};
  if (pd !== yo) return {ok: false, msg: 'Solo puede conectarlo la persona que tiene ' + dueno + ' en su columna Correo de la hoja Personas.'};
  var cal = CalendarApp.getDefaultCalendar();
  if (!cal) return {ok: false, msg: 'No se pudo abrir el calendario. Revisa que la app tenga permiso de Calendar (corre instalar en el editor).'};
  var r = agregarCal_({persona: yo, etiqueta: dueno, tipo: 'Google', ref: cal.getId()});
  return r.ok ? api_calendarios(token) : r;
}
function api_agregarGoogle(token, id, etiqueta){
  var yo = quien_(token), ref = String(id || '').trim();
  if (!ref) return {ok: false, msg: 'Escribe el ID del calendario.'};
  var cal = null; try{ cal = CalendarApp.getCalendarById(ref); }catch(e){}
  if (!cal) return {ok: false, msg: 'La cuenta ' + correoDueno_() + ' no tiene acceso a ese calendario. Compártelo primero con ese Gmail y vuelve a intentar.'};
  var r = agregarCal_({persona: yo, etiqueta: String(etiqueta || '').trim() || cal.getName() || ref, tipo: 'Google', ref: ref});
  return r.ok ? api_calendarios(token) : r;
}
function api_editarCalendario(token, i, cambios){
  var yo = quien_(token), L = leerHoja_('Calendarios'), c = L[i];
  if (!c || c.persona !== yo) return {ok: false, msg: 'Solo la persona dueña de ese calendario puede cambiarlo.'};
  if (cambios.priv) c.priv = cambios.priv === 'Detalles' ? 'Detalles' : 'Solo ocupado';
  if (cambios.etiqueta) c.etiqueta = String(cambios.etiqueta).slice(0, 60);
  if (cambios.activo !== undefined) c.activo = cambios.activo ? 'Sí' : 'No';
  escribirHoja_('Calendarios', L); subirExtv_(); sincronizarAvisosCal_();
  return api_calendarios(token);
}
function api_quitarCalendario(token, i){
  var yo = quien_(token), L = leerHoja_('Calendarios');
  if (!L[i] || L[i].persona !== yo) return {ok: false, msg: 'Solo la persona dueña de ese calendario puede quitarlo.'};
  L.splice(i, 1); escribirHoja_('Calendarios', L); subirExtv_(); sincronizarAvisosCal_();
  return api_calendarios(token);
}
/* Citas de los calendarios conectados entre dos fechas (incluidas). Las de otra persona salen como Ocupado salvo que haya elegido mostrar detalles */
function api_eventosExternos(token, desde, hasta, fresco){
  var yo = quien_(token);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(desde) || !/^\d{4}-\d{2}-\d{2}$/.test(hasta)) throw new Error('Rango no válido');
  if (diasEntre_(desde, hasta) > 70 || hasta < desde) throw new Error('Rango no válido');
  var cache = CacheService.getScriptCache(), k = 'ext_' + (props_().getProperty('extv') || '0') + '_' + desde + '_' + hasta, base = null;
  if (!fresco){ try{ var hit = cache.get(k); if (hit) base = JSON.parse(hit); }catch(e){} }
  if (!base){
    base = [];
    var ini = deISO_(desde), fin = deISO_(hasta); fin.setDate(fin.getDate() + 1);
    leerHoja_('Calendarios').forEach(function(c){
      if (c.activo === 'No') return;
      var cal = calendarioDe_(c); if (!cal) return;
      var evs = []; try{ evs = cal.getEvents(ini, fin); }catch(e){ return; }
      evs.forEach(function(ev){
        var desc = ''; try{ desc = ev.getDescription() || ''; }catch(e){}
        if (desc.indexOf('[aldia:') >= 0) return;
        var todo = ev.isAllDayEvent(), o = {persona: c.persona, etiqueta: c.etiqueta, color: c.color || '#0b6bcb', priv: c.priv || 'Solo ocupado', titulo: ev.getTitle() || '(Sin título)', lugar: ev.getLocation() || '', todo: todo};
        if (todo){ o.inicio = Utilities.formatDate(ev.getAllDayStartDate(), TZ, 'yyyy-MM-dd'); var e2 = new Date(ev.getAllDayEndDate().getTime() - 864e5); o.fin = Utilities.formatDate(e2, TZ, 'yyyy-MM-dd'); }
        else { o.inicio = Utilities.formatDate(ev.getStartTime(), TZ, "yyyy-MM-dd'T'HH:mm"); o.fin = Utilities.formatDate(ev.getEndTime(), TZ, "yyyy-MM-dd'T'HH:mm"); }
        base.push(o);
      });
    });
    try{ var txt = JSON.stringify(base); if (txt.length < 90000) cache.put(k, txt, 120); }catch(e){}
  }
  return {eventos: base.map(function(o){
    var verDetalle = o.persona === yo || o.priv === 'Detalles';
    return {persona: o.persona, etiqueta: verDetalle ? o.etiqueta : 'Calendario de ' + o.persona.split(' ')[0], color: o.color, titulo: verDetalle ? o.titulo : 'Ocupado', lugar: verDetalle ? o.lugar : '', todo: o.todo, inicio: o.inicio, fin: o.fin, detalle: verDetalle};
  }), desde: desde, hasta: hasta};
}

/* ---------- Avisos por correo ---------- */
var AVISO_MIN = {'5 minutos antes': 5, '10 minutos antes': 10, '15 minutos antes': 15, '30 minutos antes': 30, '1 hora antes': 60};
function esTarea_(t){ return !t.tipo || norm_(t.tipo) === 'tarea'; }
function partDe_(t){ var L = String(t.part || '').split(/\s*[,;]\s*/).filter(function(s){ return s; }); return L.length ? L : [t.resp].filter(function(s){ return s; }); }
function minDe_(s){ return s && s.length > 10 ? +s.slice(11, 13) * 60 + +s.slice(14, 16) : null; }
function deISO_(s){ var p = s.slice(0, 10).split('-'); return new Date(+p[0], +p[1] - 1, +p[2]); }
function diasEntre_(a, b){ return Math.round((deISO_(b) - deISO_(a)) / 864e5); }
function ocurre_(t, dia){
  var f = (t.inicio || t.limite || '').slice(0, 10);
  if (!f || dia < f) return false;
  if (String(t.excep || '').indexOf(dia) >= 0) return false;
  if (dia === f) return true;
  var r = t.repetir; if (!r || r === 'No se repite') return false;
  var n = diasEntre_(f, dia), wd = deISO_(dia).getDay();
  if (r === 'Cada día hábil') return wd > 0 && wd < 6;
  if (r === 'Cada semana') return n % 7 === 0;
  if (r === 'Cada 15 días') return n % 15 === 0;
  if (r === 'Cada mes'){ var a = deISO_(f), b = deISO_(dia), ult = new Date(b.getFullYear(), b.getMonth() + 1, 0).getDate(); return b.getDate() === Math.min(a.getDate(), ult); }
  return false;
}
function fH_(m){ var h = Math.floor(m / 60), mi = m % 60; return (h % 12 || 12) + ':' + p2_(mi) + (h < 12 ? ' a. m.' : ' p. m.'); }
var DIAS_ = ['domingo', 'lunes', 'martes', 'miércoles', 'jueves', 'viernes', 'sábado'];
var MESES_ = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto', 'septiembre', 'octubre', 'noviembre', 'diciembre'];
function fLarga_(s){ var d = deISO_(s); return DIAS_[d.getDay()] + ' ' + d.getDate() + ' de ' + MESES_[d.getMonth()]; }
function esc_(s){ return String(s == null ? '' : s).replace(/[&<>"]/g, function(c){ return {'&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;'}[c]; }); }
function correoHTML_(titulo, filas){
  var url = urlApp_();
  return '<div style="font-family:Arial,sans-serif;color:#37352f;max-width:560px">' +
    '<div style="font-size:13px;color:#787671">Al Día · Tareas y recordatorios</div>' +
    '<h2 style="margin:6px 0 14px;color:#1a1a1a">' + esc_(titulo) + '</h2>' + filas +
    (url ? '<p style="margin-top:20px"><a href="' + url + '" style="background:#5645d4;color:#fff;padding:10px 18px;border-radius:8px;text-decoration:none;font-weight:bold">Abrir Al Día</a></p>' : '') + '</div>';
}
function enviar_(to, asunto, html){ if (!to) return; MailApp.sendEmail({to: to, subject: asunto, htmlBody: html, name: 'Al Día'}); }
function enviados_(){ try{ return JSON.parse(props_().getProperty('enviados') || '{}'); }catch(e){ return {}; } }
function guardarEnviados_(E){ var lim = Date.now() - 4 * 864e5; Object.keys(E).forEach(function(k){ if (E[k] < lim) delete E[k]; }); props_().setProperty('enviados', JSON.stringify(E)); }

/* Corre cada 5 minutos. Avisa de recordatorios de tareas y de reuniones que están por empezar */
function revisarAvisos(){
  var D = leerTodo_(), hoy = hoyISO_(), ahora = ahoraISO_(), nm = minDe_(ahora), E = enviados_(), correo = {};
  D.personas.forEach(function(p){ if (p.activa !== 'No' && p.correo) correo[p.nombre] = p.correo; });
  D.tareas.forEach(function(t){
    if (t.elim) return;
    if (esTarea_(t)){
      if (t.estado === 'Hecha' || !t.recordar) return;
      var rec = t.recordar.length > 10 ? t.recordar : t.recordar + 'T08:00', k = 'r|' + t.id + '|' + rec;
      if (rec > ahora || E[k] || diasEntre_(rec.slice(0, 10), hoy) > 1) return;
      enviar_(correo[t.resp], 'Recordatorio · ' + t.titulo, correoHTML_(t.titulo, '<p>' + (t.limite ? 'Vence el ' + fLarga_(t.limite) + '.' : 'Recordatorio de tarea.') + '</p>' + (t.desc ? '<p style="color:#787671">' + esc_(t.desc) + '</p>' : '')));
      E[k] = Date.now();
    } else {
      if (t.estado !== 'Programada' || !t.inicio || !ocurre_(t, hoy)) return;
      var m = AVISO_MIN[t.avisar]; if (m == null) return;
      var a = minDe_(t.inicio), k2 = 'e|' + t.id + '|' + hoy;
      if (E[k2] || nm < a - m || nm > a + 5) return;
      var b = minDe_(t.fin) || a + 60;
      var cuerpo = '<p><b>' + fH_(a) + ' a ' + fH_(b) + '</b> · ' + esc_(t.tipo) + '</p>' + (t.lugar ? '<p>Lugar ' + (/^https?:\/\//i.test(t.lugar) ? '<a href="' + esc_(t.lugar) + '">' + esc_(t.lugar) + '</a>' : esc_(t.lugar)) + '</p>' : '') + '<p style="color:#787671">Con ' + esc_(partDe_(t).concat(t.ext ? [t.ext] : []).join(', ')) + '</p>';
      partDe_(t).forEach(function(n){ enviar_(correo[n], 'Empieza a las ' + fH_(a) + ' · ' + t.titulo, correoHTML_(t.titulo, cuerpo)); });
      E[k2] = Date.now();
    }
  });
  guardarEnviados_(E);
}

/* Corre cada mañana. Manda a cada persona su resumen del día */
function resumenDiario(){
  var D = leerTodo_(), hoy = hoyISO_();
  D.personas.forEach(function(p){
    if (p.activa === 'No' || !p.correo) return;
    var abiertas = D.tareas.filter(function(t){ return !t.elim && esTarea_(t) && t.estado !== 'Hecha' && t.resp === p.nombre; });
    var venc = abiertas.filter(function(t){ return t.limite && t.limite < hoy; }), hoyT = abiertas.filter(function(t){ return t.limite === hoy; });
    var ag = D.tareas.filter(function(t){ return !t.elim && !esTarea_(t) && t.estado === 'Programada' && t.inicio && ocurre_(t, hoy) && partDe_(t).indexOf(p.nombre) >= 0; })
      .sort(function(x, y){ return minDe_(x.inicio) - minDe_(y.inicio); });
    if (!venc.length && !hoyT.length && !ag.length) return;
    var li = function(t, extra){ return '<li style="margin:4px 0">' + esc_(t.titulo) + (extra ? ' <span style="color:#787671">' + extra + '</span>' : '') + '</li>'; };
    var h = '';
    if (ag.length) h += '<h3 style="margin:14px 0 4px">Agenda</h3><ul>' + ag.map(function(t){ return li(t, fH_(minDe_(t.inicio))); }).join('') + '</ul>';
    if (venc.length) h += '<h3 style="margin:14px 0 4px;color:#e03131">Vencidas</h3><ul>' + venc.map(function(t){ return li(t, 'desde el ' + fLarga_(t.limite)); }).join('') + '</ul>';
    if (hoyT.length) h += '<h3 style="margin:14px 0 4px;color:#dd5b00">Para hoy</h3><ul>' + hoyT.map(function(t){ return li(t); }).join('') + '</ul>';
    enviar_(p.correo, 'Tu día · ' + fLarga_(hoy), correoHTML_('Buenos días, ' + p.nombre.split(' ')[0], h));
  });
}

/* Corre cada noche. Guarda una copia de la hoja en Drive y conserva las últimas 30 */
function respaldoDiario(){
  var ss = libro_(), nombreCarpeta = 'Al Día · Respaldos', it = DriveApp.getFoldersByName(nombreCarpeta);
  var carpeta = it.hasNext() ? it.next() : DriveApp.createFolder(nombreCarpeta);
  DriveApp.getFileById(ss.getId()).makeCopy('Respaldo Al Día ' + Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HHmm'), carpeta);
  var L = [], f = carpeta.getFiles();
  while (f.hasNext()){ var x = f.next(); if (x.getName().indexOf('Respaldo Al Día ') === 0) L.push(x); }
  L.sort(function(a, b){ return b.getDateCreated() - a.getDateCreated(); });
  L.slice(RESPALDOS_MAX).forEach(function(x){ x.setTrashed(true); });
}

/* ---------- Instalación. Se corre una sola vez desde el editor ---------- */
function instalar(){
  Object.keys(COLS).forEach(function(h){ escribirHoja_(h, leerHoja_(h)); });
  var P = leerHoja_('Personas');
  if (!P.length){ P = PERSONAS_INI.map(function(n){ return {nombre: n, activa: 'Sí', cel: '', correo: '', pin: ''}; }); escribirHoja_('Personas', P); }
  var sh = hoja_('Personas'), head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(norm_);
  ['celular', 'pin'].forEach(function(c){ var j = head.indexOf(c); if (j >= 0) sh.getRange(2, j + 1, Math.max(sh.getMaxRows() - 1, 1), 1).setNumberFormat('@'); });
  getVer_();
  ScriptApp.getProjectTriggers().forEach(function(t){ if (['revisarAvisos', 'resumenDiario', 'respaldoDiario'].indexOf(t.getHandlerFunction()) >= 0) ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('revisarAvisos').timeBased().everyMinutes(5).create();
  ScriptApp.newTrigger('resumenDiario').timeBased().atHour(6).nearMinute(30).everyDays(1).inTimezone(TZ).create();
  ScriptApp.newTrigger('respaldoDiario').timeBased().atHour(1).everyDays(1).inTimezone(TZ).create();
  sincronizarAvisosCal_();
  return 'Listo. Escribe el celular y el correo de cada persona en la hoja Personas y publica la app.';
}
/* Para pruebas manuales desde el editor. Manda el resumen y revisa avisos de una vez */
function probarCorreos(){ resumenDiario(); revisarAvisos(); }
/* Para revisar desde el editor que la app puede leer el calendario de la cuenta dueña */
function probarCalendario(){ var c = CalendarApp.getDefaultCalendar(), hoy = new Date(), fin = new Date(hoy.getTime() + 7 * 864e5); return c.getName() + ' · ' + c.getEvents(hoy, fin).length + ' citas en los próximos 7 días'; }
