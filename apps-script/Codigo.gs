/**
 * Tablero de disponibilidad de backups – Bogotá
 * Lee las hojas PROGRAMACION y COLABORADORES de este mismo Google Sheet
 * y sirve el tablero (archivo Index.html) como aplicación web.
 */
/** @OnlyCurrentDoc */
const TZ = 'America/Bogota';

function doGet(e) {
  // ?json=1 entrega solo los datos (lo usa el tablero publicado en GitHub)
  if (e && e.parameter && e.parameter.json) {
    return ContentService.createTextOutput(JSON.stringify(getDatos()))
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
  return { col: col, reg: reg, act: Utilities.formatDate(new Date(), TZ, 'dd/MM/yyyy HH:mm') };
}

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
