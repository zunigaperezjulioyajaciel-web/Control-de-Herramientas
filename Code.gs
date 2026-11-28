/**
 * Pase de Entrada / Salida de Herramientas — Backend en Google Apps Script
 * Guarda cada pase en la hoja de cálculo donde se pega este código.
 *
 * Pasos (ver LEEME.md):
 *  1. Cambie CLAVE por una contraseña propia (la misma va en index.html).
 *  2. Ejecute la función setup() una vez (Ejecutar ▸ setup) y autorice.
 *  3. Implementar ▸ Nueva implementación ▸ Aplicación web
 *     Ejecutar como: Yo · Quién tiene acceso: Cualquier usuario
 *  4. Copie la URL /exec en index.html (API_URL).
 */

const CLAVE = 'CAMBIE-ESTA-CLAVE';
const H_REGISTRO = 'Registro';
const H_HERR = 'Herramientas';
const H_BUSCAR = 'Buscar';
const COLS = ['Folio', 'Fecha', 'Proyecto', 'Contratista / Proveedor', 'Solicitante', 'Teléfono',
  'Núm. herramientas', 'Guardia entrada', 'Entrada', 'Guardia salida', 'Salida', 'Estado',
  'Creado', 'Actualizado', 'Datos (no editar)'];
const FOLIO_RE = /^PH-\d{6}-[A-Z0-9]{5}$/;

/* ---------- Instalación: crea y da formato a las hojas ---------- */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const reg = ss.getSheetByName(H_REGISTRO) || ss.insertSheet(H_REGISTRO);
  reg.getRange(1, 1, 1, COLS.length).setValues([COLS])
    .setFontWeight('bold').setFontColor('#ffffff').setBackground('#111511');
  reg.setFrozenRows(1);
  reg.setColumnWidths(1, 12, 140);
  reg.setColumnWidth(3, 200); reg.setColumnWidth(4, 200);
  reg.hideColumns(COLS.length); // columna con el JSON completo (firmas incluidas)

  const her = ss.getSheetByName(H_HERR) || ss.insertSheet(H_HERR);
  her.getRange(1, 1, 1, 6).setValues([['Folio', 'No.', 'Descripción', 'Cantidad', 'Unidad', 'Salida parcial']])
    .setFontWeight('bold').setFontColor('#ffffff').setBackground('#111511');
  her.setFrozenRows(1);
  her.setColumnWidth(3, 320);

  const bus = ss.getSheetByName(H_BUSCAR) || ss.insertSheet(H_BUSCAR, 0);
  bus.clear();
  bus.getRange('A1').setValue('Buscar pase por código QR').setFontSize(16).setFontWeight('bold');
  bus.getRange('A2').setValue('Haga clic en la celda amarilla, escanee el QR (o escriba el folio) y presione Enter.').setFontColor('#5b645c');
  bus.getRange('A4').setValue('Escaneo:').setFontWeight('bold');
  bus.getRange('B4').setBackground('#fff4b8').setBorder(true, true, true, true, false, false, '#000000', SpreadsheetApp.BorderStyle.SOLID_MEDIUM).setFontSize(13);
  bus.getRange('A5').setValue('Folio:').setFontWeight('bold');
  // El QR puede traer el enlace completo de la app; aquí se extrae sólo el folio
  bus.getRange('B5').setFormula('=IFERROR(REGEXEXTRACT(UPPER(B4),"PH-\\d{6}-[A-Z0-9]{5}"),"")').setFontWeight('bold');
  const etiquetas = COLS.slice(1, 12);
  etiquetas.forEach((t, i) => {
    const r = 7 + i, col = String.fromCharCode(66 + i);
    bus.getRange('A' + r).setValue(t + ':').setFontWeight('bold');
    bus.getRange('B' + r).setFormula(`=IF($B$5="","",IFERROR(INDEX(${H_REGISTRO}!${col}:${col},MATCH($B$5,${H_REGISTRO}!$A:$A,0)),"Folio no encontrado"))`);
  });
  bus.getRange('A19').setValue('Herramientas del pase').setFontWeight('bold').setFontSize(12);
  bus.getRange('A20:E20').setValues([['No.', 'Descripción', 'Cantidad', 'Unidad', 'Salida parcial']])
    .setFontWeight('bold').setBackground('#e3e6e3');
  bus.getRange('A21').setFormula(`=IF($B$5="","",IFERROR(FILTER(${H_HERR}!B:F,${H_HERR}!A:A=$B$5),"Sin herramientas"))`);
  bus.setColumnWidth(1, 190); bus.setColumnWidth(2, 340);
  ss.setActiveSheet(bus);
  return 'Listo';
}

/* ---------- API ---------- */
function doGet(e) {
  const p = e.parameter || {};
  if (p.clave !== CLAVE) return out({ ok: false, error: 'Clave incorrecta' });
  if (p.accion === 'buscar') {
    const folio = String(p.folio || '').toUpperCase();
    if (!FOLIO_RE.test(folio)) return out({ ok: false, error: 'Folio no válido' });
    const fila = buscarFila(folio);
    if (!fila) return out({ ok: true, pase: null });
    const datos = hoja(H_REGISTRO).getRange(fila, COLS.length).getValue();
    return out({ ok: true, pase: JSON.parse(datos || '{}') });
  }
  if (p.accion === 'lista') {
    const sh = hoja(H_REGISTRO), n = sh.getLastRow() - 1;
    if (n < 1) return out({ ok: true, pases: [] });
    const vals = sh.getRange(2, 1, n, 14).getDisplayValues();
    const pases = vals.map(v => ({ folio: v[0], fecha: v[1], proyecto: v[2], contratista: v[3], estado: v[11], actualizado: v[13] }))
      .sort((a, b) => b.actualizado.localeCompare(a.actualizado)).slice(0, 150);
    return out({ ok: true, pases });
  }
  return out({ ok: false, error: 'Acción no válida' });
}

function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (err) { return out({ ok: false, error: 'Datos no válidos' }); }
  if (b.clave !== CLAVE) return out({ ok: false, error: 'Clave incorrecta' });
  if (b.accion !== 'guardar' || !b.pase) return out({ ok: false, error: 'Acción no válida' });
  const p = b.pase, folio = String(p.folio || '').toUpperCase();
  if (!FOLIO_RE.test(folio)) return out({ ok: false, error: 'Folio no válido' });

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = hoja(H_REGISTRO);
    let fila = buscarFila(folio);
    if (fila && b.nuevo) return out({ ok: false, conflicto: true }); // folio ya usado por otro pase
    const ahora = new Date().toISOString();
    const items = (Array.isArray(p.items) ? p.items : []).slice(0, 25);
    const estado = p.fhSalida ? 'Cerrado' : (p.fhEntrada ? 'Dentro' : 'Pendiente');
    const creado = fila ? sh.getRange(fila, 13).getValue() : ahora;
    p.folio = folio; p.creado = creado; p.actualizado = ahora; p.estado = estado;
    const json = JSON.stringify(p);
    if (json.length > 49000) return out({ ok: false, error: 'Las firmas son demasiado grandes; bórrelas y vuelva a firmar más pequeño.' });
    const fh = v => v ? String(v).replace('T', ' ') : '';
    const row = [folio, s(p.fecha), s(p.proyecto), s(p.contratista), s(p.solicitante), s(p.telefono),
      items.filter(i => i && i.d).length, s(p.guardiaEntrada), fh(p.fhEntrada), s(p.guardiaSalida), fh(p.fhSalida),
      estado, creado, ahora, json];
    if (!fila) fila = sh.getLastRow() + 1;
    sh.getRange(fila, 1, 1, 14).setNumberFormat('@'); // texto, para que Sheets no cambie fechas ni folios
    sh.getRange(fila, 1, 1, row.length).setValues([row]);

    // Herramientas: se reemplazan los renglones de este folio
    const her = hoja(H_HERR), last = her.getLastRow();
    if (last > 1) {
      const col = her.getRange(2, 1, last - 1, 1).getValues();
      for (let i = col.length - 1; i >= 0; i--) if (col[i][0] === folio) her.deleteRow(i + 2);
    }
    const nuevas = items.map((it, i) => [folio, i + 1, s(it.d), s(it.c), s(it.u), s(it.s)]).filter(r => r[2] || r[3] || r[5]);
    if (nuevas.length) her.getRange(her.getLastRow() + 1, 1, nuevas.length, 6).setNumberFormat('@').setValues(nuevas);
    return out({ ok: true, folio, actualizado: ahora, estado });
  } finally {
    lock.releaseLock();
  }
}

/* ---------- utilidades ---------- */
function hoja(n) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(n);
  if (!sh) throw new Error('Falta la hoja "' + n + '". Ejecute setup().');
  return sh;
}
function buscarFila(folio) {
  const r = hoja(H_REGISTRO).getRange('A:A').createTextFinder(folio).matchEntireCell(true).findNext();
  return r ? r.getRow() : 0;
}
function s(v) { v = String(v == null ? '' : v).slice(0, 500); return /^[=+\-@]/.test(v) ? "'" + v : v; }
function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
