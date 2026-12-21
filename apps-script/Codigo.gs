/**
 * Tablero de disponibilidad de backups – Bogotá y Medellín
 * Bogotá: lee las hojas PROGRAMACION y COLABORADORES de este mismo Google Sheet.
 * Medellín: lee la malla del Google Sheet PROGRAMACION BACKUPS MED (ID abajo).
 */
const TZ = 'America/Bogota';

function doGet(e) {
  // ?json=1 entrega solo los datos (lo usa el tablero publicado en GitHub)
  if (e && e.parameter && e.parameter.json) {
    const d = e.parameter.ciudad === 'med' ? getDatosMed() : getDatos();
    return ContentService.createTextOutput(JSON.stringify(d))
      .setMimeType(ContentService.MimeType.JSON);
  }
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('Disponibilidad Backups BOG')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// Devuelve las filas de una hoja como objetos {encabezado: {v: valor, d: texto mostrado}}
function tabla_(nombre) {
  const sh = SpreadsheetApp.getActive().getSheetByName(nombre);
  if (!sh) throw new Error('No existe la hoja ' + nombre);
  const rng = sh.getDataRange();
  const vals = rng.getValues();
  const disp = rng.getDisplayValues();
  const head = vals[0].map(function (h) { return String(h).trim(); });
  const out = [];
  for (let i = 1; i < vals.length; i++) {
    if (!vals[i].some(function (c) { return c !== '' && c !== null; })) continue;
    const o = {};
    head.forEach(function (h, j) { o[h] = { v: vals[i][j], d: String(disp[i][j] || '').trim() }; });
    out.push(o);
  }
  return out;
}

function fecha_(c) {
  return c && c.v instanceof Date ? Utilities.formatDate(c.v, TZ, 'yyyy-MM-dd') : '';
}
function txt_(c) { return c ? c.d : ''; }

// La página llama a esta función para obtener los datos
function getDatos() {
  const reg = tabla_('PROGRAMACION')
    .filter(function (r) { return fecha_(r['Fecha']) && txt_(r['Colaborador']); })
    .map(function (r) {
      return {
        f: fecha_(r['Fecha']),
        n: txt_(r['Colaborador']),
        e: txt_(r['Estado']).toUpperCase(),
        op: txt_(r['Operación / cliente']),
        hi: txt_(r['Hora de ingreso']),
        hs: txt_(r['Hora de salida']),
        t: txt_(r['Tipo de asignación / motivo']),
        rep: txt_(r['Reemplaza a']),
        sol: txt_(r['Solicitado por']),
        obs: txt_(r['Observaciones'])
      };
    });
  const col = tabla_('COLABORADORES')
    .filter(function (r) { return txt_(r['Colaborador']); })
    .map(function (r) {
      return {
        n: txt_(r['Colaborador']),
        e: (txt_(r['Estado']) || 'ACTIVO').toUpperCase(),
        ret: fecha_(r['Fecha de retiro']),
        obs: txt_(r['Observaciones'])
      };
    });
  return { ciudad: 'bog', col: col, reg: reg, act: Utilities.formatDate(new Date(), TZ, 'dd/MM/yyyy HH:mm') };
}

// ===================== Medellín =====================
// Google Sheet con la malla de Medellín (se lee la primera hoja)
const MED_ID = '1tFciaGCOkfdQkDFabmfy-22AtnN17sYTJQ-qv-BfMhM';
// Valores de OPERACIÓN que significan que el colaborador no se puede asignar ese día
const MED_NO = ['DESCANSO', 'PNR', 'INCAPACIDAD', 'INCAPACITADO', 'VACACIONES', 'PERMISO', 'AUSENCIA', 'SANCION', 'SANCIONADO', 'RENUNCIA', 'RETIRADO'];

function norm_(t) { return String(t || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toUpperCase().replace(/\s+/g, ' ').trim(); }
function na_(t) { t = String(t || '').trim(); return /^(NA|N\/A|-)$/i.test(t) ? '' : t; }

function getDatosMed() {
  const ss = SpreadsheetApp.openById(MED_ID);
  const sh = ss.getSheets()[0];
  const tz = ss.getSpreadsheetTimeZone() || TZ;
  const rng = sh.getDataRange(), vals = rng.getValues(), disp = rng.getDisplayValues();
  const H = vals[0].map(norm_);
  const ix = function (n) { return H.indexOf(n); };
  const c = { q: ix('QUICKER'), f: ix('FECHA'), hi: ix('IN'), hs: ix('OUT'), op: ix('OPERACION'), nov: ix('NOVEDAD'),
              nom: ix('NOMBRE'), sol: ix('SOLICITADO POR'), obs: ix('OBSERVACIONES'), pyp: ix('PICO Y PLACA') };
  // Pestaña QUICKERS: día de pico y placa, ESTADO (ACTIVO / RETIRADO) y FECHA DE RETIRO de cada quicker
  const diaPP = {}, infoQ = {};
  const shQ = ss.getSheetByName('QUICKERS');
  if (shQ) {
    const qr = shQ.getDataRange(), q = qr.getDisplayValues(), qv = qr.getValues(), qh = q[0].map(norm_);
    const qn = qh.indexOf('QUICKER'), qd = qh.indexOf('DIA DE PICO Y PLACA'), qe = qh.indexOf('ESTADO'), qf = qh.indexOf('FECHA DE RETIRO');
    for (let j = 1; j < q.length; j++) {
      if (qn < 0 || !q[j][qn]) continue;
      const kq = norm_(q[j][qn]);
      if (qd >= 0) diaPP[kq] = String(q[j][qd] || '').toLowerCase();
      infoQ[kq] = { n: String(q[j][qn]).replace(/\s+/g, ' ').trim().toUpperCase(),
                    e: qe >= 0 && norm_(q[j][qe]) === 'RETIRADO' ? 'RETIRADO' : 'ACTIVO',
                    ret: qf >= 0 && qv[j][qf] instanceof Date ? Utilities.formatDate(qv[j][qf], tz, 'yyyy-MM-dd') : '' };
    }
  }
  const get = function (i, k) { return c[k] < 0 ? '' : String(disp[i][c[k]] || '').trim(); };
  const reg = [], gente = {};
  for (let i = 1; i < vals.length; i++) {
    const crudo = get(i, 'q');
    const fv = c.f < 0 ? null : vals[i][c.f];
    if (!crudo || !(fv instanceof Date)) continue;
    const pp = (crudo.match(/\(([^)]*)\)/) || [, ''])[1].trim().toLowerCase();
    const limpio = crudo.replace(/\([^)]*\)/g, '').replace(/\s+/g, ' ').trim().toUpperCase();
    const k = norm_(limpio);  // clave sin tildes para unir escrituras distintas del mismo nombre
    const obs = get(i, 'obs');
    if (!gente[k]) gente[k] = { n: limpio, e: infoQ[k] ? infoQ[k].e : 'ACTIVO', ret: infoQ[k] ? infoQ[k].ret : '', obs: '', pp: diaPP[k] || pp };
    if (obs) gente[k].obs = obs;
    if (pp && !diaPP[k]) gente[k].pp = pp;
    const n = gente[k].n;
    const op = norm_(get(i, 'op')), nov = norm_(get(i, 'nov'));
    if (!op && !nov) continue;  // fila vacía = sin programación
    let e, t = nov, opTxt = get(i, 'op');
    if (op === 'DISPONIBLE' || op === 'LIBRE') { e = 'DISPONIBLE'; t = ''; }
    else if (MED_NO.indexOf(op) >= 0 || (!op && MED_NO.indexOf(nov) >= 0)) {
      e = 'NO DISPONIBLE';
      t = op === 'PNR' ? 'PERMISO NO REMUNERADO' : op === 'DESCANSO' ? (nov && nov !== 'COMPENSATORIO' ? 'DESCANSO · ' + nov : 'DESCANSO') : (op || nov);
      opTxt = '';
    } else e = 'ASIGNADO';
    const rep = na_(get(i, 'nom'));
    reg.push({
      f: Utilities.formatDate(fv, tz, 'yyyy-MM-dd'), n: n, e: e, op: opTxt,
      hi: na_(get(i, 'hi')), hs: na_(get(i, 'hs')), t: t,
      rep: norm_(rep) === k ? '' : rep.replace(/\s+/g, ' '),
      sol: get(i, 'sol').toUpperCase(), obs: '', pyp: /^S/i.test(get(i, 'pyp'))
    });
  }
  // Quickers de la pestaña QUICKERS que aún no tienen filas en la malla
  Object.keys(infoQ).forEach(function (k) {
    if (!gente[k]) gente[k] = { n: infoQ[k].n, e: infoQ[k].e, ret: infoQ[k].ret, obs: '', pp: diaPP[k] || '' };
  });
  const col = Object.keys(gente).map(function (k) { return gente[k]; });
  // Festivos sin pico y placa (pestaña PICO Y PLACA, columna F)
  const fes = [];
  const shP = ss.getSheetByName('PICO Y PLACA');
  if (shP) shP.getRange('F2:F60').getValues().forEach(function (r) { if (r[0] instanceof Date) fes.push(Utilities.formatDate(r[0], tz, 'yyyy-MM-dd')); });
  return { ciudad: 'med', col: col, reg: reg, fes: fes, act: Utilities.formatDate(new Date(), TZ, 'dd/MM/yyyy HH:mm') };
}

// Ejecutar una vez desde el editor para dar permiso de leer el Sheet de Medellín
function autorizarMedellin() { Logger.log(getDatosMed().reg.length + ' filas leídas de Medellín'); }

// ===================== Clave del Informe =====================
// La clave se guarda cifrada (SHA-256) en las propiedades del script, no en la página.
// Si se olvida, el código de recuperación llega a este correo:
const CORREO_ADMIN = 'helpq1433@gmail.com';
const CLAVE_INICIAL = '1234';

function sha_(t) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(t), Utilities.Charset.UTF_8)
    .map(function (b) { return ('0' + (b & 255).toString(16)).slice(-2); }).join('');
}
function claveSha_() {
  const p = PropertiesService.getScriptProperties();
  let h = p.getProperty('CLAVE_SHA');
  if (!h) { h = sha_(CLAVE_INICIAL); p.setProperty('CLAVE_SHA', h); }
  return h;
}
// Bloquea 10 minutos después de 5 intentos fallidos
function bloqueado_() { return Number(CacheService.getScriptCache().get('fallos') || 0) >= 5; }
function fallo_() { const c = CacheService.getScriptCache(); c.put('fallos', String(Number(c.get('fallos') || 0) + 1), 600); }
function okClave_(t) {
  if (bloqueado_()) return false;
  const ok = sha_(String(t || '').trim()) === claveSha_();
  if (ok) CacheService.getScriptCache().remove('fallos'); else fallo_();
  return ok;
}
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function doPost(e) {
  let d = {};
  try { d = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, msg: 'Solicitud inválida.' }); }
  const lock = 'Demasiados intentos. Espera 10 minutos e inténtalo de nuevo.';
  const nuevaOk = function (n) { return String(n || '').trim().length >= 4; };

  if (d.accion === 'verificar') {
    if (bloqueado_()) return json_({ ok: false, msg: lock });
    return json_(okClave_(d.clave) ? { ok: true } : { ok: false, msg: bloqueado_() ? lock : 'Clave incorrecta.' });
  }
  if (d.accion === 'cambiar') {
    if (bloqueado_()) return json_({ ok: false, msg: lock });
    if (!okClave_(d.actual)) return json_({ ok: false, msg: 'La clave actual no es correcta.' });
    if (!nuevaOk(d.nueva)) return json_({ ok: false, msg: 'La clave nueva debe tener al menos 4 caracteres.' });
    PropertiesService.getScriptProperties().setProperty('CLAVE_SHA', sha_(String(d.nueva).trim()));
    return json_({ ok: true, msg: 'Clave cambiada.' });
  }
  if (d.accion === 'olvido') {
    const c = CacheService.getScriptCache();
    if (c.get('envio')) return json_({ ok: true, msg: 'Ya se envió un código hace poco. Revisa el correo.' });
    const cod = String(Math.floor(100000 + Math.random() * 900000));
    c.put('codigo', sha_(cod), 900); c.put('envio', '1', 60); c.remove('intCod');
    MailApp.sendEmail(CORREO_ADMIN, 'Código para restablecer la clave del Informe de backups',
      'Tu código es: ' + cod + '\n\nVence en 15 minutos. Escríbelo en el tablero, en "Olvidé mi clave", junto con la clave nueva.\n\nSi no lo pediste, ignora este correo; la clave actual sigue igual.');
    return json_({ ok: true, msg: 'Enviamos un código al correo de administración.' });
  }
  if (d.accion === 'restablecer') {
    const c = CacheService.getScriptCache(), h = c.get('codigo'), n = Number(c.get('intCod') || 0);
    if (!h || n >= 5) return json_({ ok: false, msg: 'El código venció. Pide uno nuevo.' });
    if (sha_(String(d.codigo || '').trim()) !== h) { c.put('intCod', String(n + 1), 900); return json_({ ok: false, msg: 'Código incorrecto.' }); }
    if (!nuevaOk(d.nueva)) return json_({ ok: false, msg: 'La clave nueva debe tener al menos 4 caracteres.' });
    PropertiesService.getScriptProperties().setProperty('CLAVE_SHA', sha_(String(d.nueva).trim()));
    c.remove('codigo'); c.remove('intCod'); c.remove('fallos');
    return json_({ ok: true, msg: 'Clave restablecida.' });
  }
  return json_({ ok: false, msg: 'Acción desconocida.' });
}

// Ejecuta esta función UNA vez desde el editor para autorizar el envío de correos
function autorizarCorreo() { MailApp.getRemainingDailyQuota(); claveSha_(); }
