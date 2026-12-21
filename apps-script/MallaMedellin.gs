/**
 * Automatización de la malla de backups Medellín
 * (va en el Apps Script de ESTE Sheet: PROGRAMACION BACKUPS MED)
 *
 * 1. Al registrar un quicker nuevo en la pestaña QUICKERS (nombre + placa, ESTADO ACTIVO),
 *    se crean solas sus filas en la MALLA desde hoy hasta el último día programado:
 *    - su día de pico y placa  -> DESCANSO / PICO Y PLACA / COMPENSATORIO
 *    - los demás días           -> DISPONIBLE
 *    Cada fila se inserta dentro del bloque de su fecha (la malla queda en orden). La columna EN MALLA de QUICKERS
 *    queda marcada para no repetirlo.
 * 2. Al poner ESTADO = RETIRADO con FECHA DE RETIRO, se borran sus filas DISPONIBLE o
 *    DESCANSO desde esa fecha (las asignaciones a clientes no se tocan).
 *
 * Funciona sola al editar (no pide permisos). También queda el menú "Backups".
 */
const HOJA_MALLA = 'MALLA', HOJA_Q = 'QUICKERS', HOJA_PP = 'PICO Y PLACA';
const TZM = 'America/Bogota';
// Columnas de la malla que se calculan con fórmula: el script nunca escribe en ellas
const COLS_FORMULA = ['CEDULA', 'TELEFONO', 'PLACA', 'PICO Y PLACA', 'CECO', 'NOMBRE CECO'];

function norm_(t) { return String(t || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toUpperCase().replace(/\s+/g, ' ').trim(); }
function clave_(d) { return Utilities.formatDate(d, TZM, 'yyyy-MM-dd'); }
function fecha_(k) { const p = k.split('-').map(Number); return new Date(p[0], p[1] - 1, p[2], 12); }
function cols_(sh) {
  const h = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(norm_), o = {};
  h.forEach(function (x, i) { if (x && !(x in o)) o[x] = i + 1; });
  return o;
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Backups')
    .addItem('Crear filas en la malla para el quicker seleccionado', 'crearDesdeSeleccion')
    .addToUi();
}

function onEdit(e) {
  try {
    const sh = e.range.getSheet();
    if (sh.getName() !== HOJA_Q) return;
    const r0 = e.range.getRow(), n = e.range.getNumRows();
    for (let r = Math.max(2, r0); r < r0 + n; r++) procesarQuicker_(sh, r, false);
  } catch (err) { console.error(err); }
}

function crearDesdeSeleccion() {
  const sh = SpreadsheetApp.getActiveSheet(), ui = SpreadsheetApp.getUi();
  if (sh.getName() !== HOJA_Q) { ui.alert('Selecciona la fila del quicker en la pestaña QUICKERS.'); return; }
  ui.alert(procesarQuicker_(sh, sh.getActiveRange().getRow(), true));
}

function procesarQuicker_(sh, row, forzar) {
  if (row < 2) return '';
  const c = cols_(sh), v = sh.getRange(row, 1, 1, sh.getLastColumn()).getValues()[0];
  const get = function (k) { return c[k] ? v[c[k] - 1] : ''; };
  const nombre = String(get('QUICKER')).replace(/\s+/g, ' ').trim();
  const placa = String(get('PLACA')).trim();
  if (!nombre || !placa) return 'Falta el nombre o la placa del quicker.';
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(20000)) return 'Otra persona está editando. Intenta de nuevo.';
  try {
    if (norm_(get('ESTADO')) === 'RETIRADO') {
      const ret = get('FECHA DE RETIRO');
      if (!(ret instanceof Date)) return 'Pon la FECHA DE RETIRO para quitarlo de la malla.';
      const b = borrarDesde_(nombre, clave_(ret));
      return b ? 'Se quitaron ' + b + ' filas sin asignación de ' + nombre + ' desde su retiro.' : '';
    }
    if (!get('ESTADO') && c['ESTADO']) sh.getRange(row, c['ESTADO']).setValue('ACTIVO');
    if (!c['EN MALLA']) return 'Falta la columna EN MALLA en QUICKERS.';
    if (get('EN MALLA') && !forzar) return 'Ya estaba creado en la malla.';
    const k = crearFilas_(nombre, placa);
    sh.getRange(row, c['EN MALLA']).setValue('Sí · ' + Utilities.formatDate(new Date(), TZM, 'dd/MM/yyyy'));
    return k ? 'Listo: se crearon ' + k + ' filas en la MALLA para ' + nombre + '.' : 'No había días nuevos por crear para ' + nombre + '.';
  } finally { lock.releaseLock(); }
}

// Reglas de la pestaña PICO Y PLACA: dígitos por día (A:D) y festivos (F)
function reglaPP_(ss) {
  const sh = ss.getSheetByName(HOJA_PP), dig = {}, fes = {};
  if (!sh) return function () { return false; };
  sh.getRange('A2:D6').getValues().forEach(function (r) { if (r[0]) dig[Number(r[0])] = [String(r[2]), String(r[3])]; });
  sh.getRange('F2:F60').getValues().forEach(function (r) { if (r[0] instanceof Date) fes[clave_(r[0])] = true; });
  return function (d, placa) {
    const p = String(placa).toUpperCase().replace(/[^A-Z0-9]/g, ''), nums = p.replace(/[^0-9]/g, '');
    if (!nums || fes[clave_(d)]) return false;
    const digito = /[A-Z]$/.test(p) ? nums.charAt(0) : nums.charAt(nums.length - 1);  // moto: primer número; carro: último
    const dia = ((d.getDay() + 6) % 7) + 1;  // 1 = lunes … 7 = domingo
    return !!dig[dia] && dig[dia].indexOf(digito) >= 0;
  };
}

// Escribe una fila saltando las columnas con fórmula
function escribir_(sh, row, c, datos) {
  Object.keys(datos).forEach(function (k) {
    if (c[k] && COLS_FORMULA.indexOf(k) < 0) sh.getRange(row, c[k]).setValue(datos[k]);
  });
}

function crearFilas_(nombre, placa) {
  const ss = SpreadsheetApp.getActive(), m = ss.getSheetByName(HOJA_MALLA), c = cols_(m);
  const last = m.getLastRow(), hoy = clave_(new Date());
  const fechas = last > 1 ? m.getRange(2, c['FECHA'], last - 1, 1).getValues() : [];
  const nombres = last > 1 ? m.getRange(2, c['QUICKER'], last - 1, 1).getValues() : [];
  const ya = {}; let maxK = hoy;
  fechas.forEach(function (r, i) {
    if (!(r[0] instanceof Date)) return;
    const k = clave_(r[0]); if (k > maxK) maxK = k;
    if (norm_(nombres[i][0]) === norm_(nombre)) ya[k] = true;
  });
  const dias = []; for (let d = fecha_(hoy); clave_(d) <= maxK; d.setDate(d.getDate() + 1)) if (!ya[clave_(d)]) dias.push(new Date(d));
  if (!dias.length) return 0;
  const pp = reglaPP_(ss);
  const datos = function (d) {
    const pico = pp(d, placa);
    return { 'CIUDAD': 'MEDELLIN', 'QUICKER': nombre, 'FECHA': d, 'IN': 'NA', 'OUT': 'NA', 'TIME': 'NA',
             'OPERACION': pico ? 'DESCANSO' : 'DISPONIBLE', 'DIRECCION': pico ? 'PICO Y PLACA' : 'DISPONIBLE',
             'NOVEDAD': pico ? 'COMPENSATORIO' : 'DISPONIBLE', 'NOMBRE': nombre };
  };
  // Cada día se inserta justo después de la última fila con fecha igual o anterior (la malla queda en orden)
  dias.forEach(function (d) {
    const k = clave_(d), n = m.getLastRow();
    const fs = n > 1 ? m.getRange(2, c['FECHA'], n - 1, 1).getValues() : [];
    let despues = 1;
    fs.forEach(function (r, i) { if (r[0] instanceof Date && clave_(r[0]) <= k) despues = i + 2; });
    m.insertRowAfter(despues);
    escribir_(m, despues + 1, c, datos(d));
  });
  return dias.length;
}

function borrarDesde_(nombre, desdeK) {
  const m = SpreadsheetApp.getActive().getSheetByName(HOJA_MALLA), c = cols_(m), last = m.getLastRow();
  if (last < 2) return 0;
  const v = m.getRange(2, 1, last - 1, m.getLastColumn()).getValues(); let n = 0;
  for (let i = v.length - 1; i >= 0; i--) {
    const f = v[i][c['FECHA'] - 1], op = norm_(v[i][c['OPERACION'] - 1]);
    if (f instanceof Date && clave_(f) >= desdeK && norm_(v[i][c['QUICKER'] - 1]) === norm_(nombre)
        && (op === 'DISPONIBLE' || op === 'DESCANSO')) { m.deleteRow(i + 2); n++; }
  }
  return n;
}
