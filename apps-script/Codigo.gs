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
