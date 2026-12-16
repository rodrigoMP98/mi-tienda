/**
 * MI TIENDA - Servidor en Google Sheets
 * --------------------------------------
 * Este script guarda las ventas, gastos y marcas de la app en esta hoja de cálculo.
 * Pasos: Extensiones > Apps Script > pega este código > cambia la CLAVE > Implementar > Nueva implementación
 * > Tipo: Aplicación web > Ejecutar como: Yo > Quién tiene acceso: Cualquier persona > Implementar.
 */

// 1) CAMBIA ESTA CLAVE por una que solo tú conozcas (la pedirá la app).
var CLAVE = '1234';

// 2) Zona horaria para la columna "Hora". Bolivia = America/La_Paz
var ZONA = 'America/La_Paz';

var TIPOS = {
  camisa_ml: 'Camisa manga larga', camisa_mc: 'Camisa manga corta', polera: 'Polera',
  bermuda: 'Bermuda', pantalon: 'Pantalón', interior: 'Ropa interior'
};

var HOJAS = {
  sales: { nombre: 'Ventas', cab: ['Fecha', 'Hora', 'Prenda', 'Marca', 'Talla', 'Cantidad', 'Precio unitario', 'Total', 'Pago', 'id', 'ts'], idCol: 9, textCols: [1, 2, 5] },
  expenses: { nombre: 'Gastos', cab: ['Fecha', 'Hora', 'Concepto', 'Prenda', 'Marca', 'Talla', 'Cantidad', 'Monto', 'Pago', 'id', 'ts'], idCol: 9, textCols: [1, 2, 6] },
  brands: { nombre: 'Marcas', cab: ['Marca', 'Tallas (resumen)', 'Configuración (no editar)', 'id'], idCol: 3, textCols: [] }
};

function respuesta(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function fechaTxt(v) {
  if (v instanceof Date) return Utilities.formatDate(v, ZONA, 'yyyy-MM-dd');
  return String(v == null ? '' : v);
}
function horaDe(ts) {
  return ts ? Utilities.formatDate(new Date(Number(ts)), ZONA, 'HH:mm') : '';
}
function pagoTxt(p) { return p === 'qr' ? 'QR' : 'Efectivo'; }
function pagoVal(t) { return String(t).toLowerCase() === 'qr' ? 'qr' : 'efectivo'; }

function resumenMarca(sizes) {
  var out = [];
  Object.keys(TIPOS).forEach(function (k) {
    var c = sizes && sizes[k];
    if (c) out.push(TIPOS[k] + ': ' + c.from + ' a ' + c.to);
  });
  return out.join(' | ');
}

function aFila(col, id, d) {
  if (col === 'sales') {
    return [d.date || '', horaDe(d.ts), d.tipo || '', d.marca || '', String(d.talla == null ? '' : d.talla),
      d.qty || 0, d.precio || 0, d.total || 0, pagoTxt(d.pago), id, d.ts || 0];
  }
  if (col === 'expenses') {
    return [d.date || '', horaDe(d.ts), d.concepto || '', d.tipo || '', d.marca || '', String(d.talla == null ? '' : d.talla),
      d.qty || '', d.monto || 0, pagoTxt(d.pago), id, d.ts || 0];
  }
  return [d.name || '', resumenMarca(d.sizes), JSON.stringify(d.sizes || {}), id];
}

function aDoc(col, r) {
  if (col === 'sales') {
    return { id: String(r[9]), date: fechaTxt(r[0]), tipo: String(r[2]), marca: String(r[3]), talla: String(r[4]),
      qty: Number(r[5]) || 0, precio: Number(r[6]) || 0, total: Number(r[7]) || 0, pago: pagoVal(r[8]), ts: Number(r[10]) || 0 };
  }
  if (col === 'expenses') {
    var g = { id: String(r[9]), date: fechaTxt(r[0]), concepto: String(r[2]), monto: Number(r[7]) || 0, pago: pagoVal(r[8]), ts: Number(r[10]) || 0 };
    if (r[3] !== '') g.tipo = String(r[3]);
    if (r[4] !== '') g.marca = String(r[4]);
    if (r[5] !== '') g.talla = String(r[5]);
    if (r[6] !== '' && Number(r[6]) > 0) g.qty = Number(r[6]);
    return g;
  }
  var sizes = {};
  try { sizes = JSON.parse(r[2] || '{}'); } catch (e) { sizes = {}; }
  return { id: String(r[3]), name: String(r[0]), sizes: sizes };
}

function hoja(col) {
  var def = HOJAS[col];
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(def.nombre);
  if (!sh) sh = ss.insertSheet(def.nombre);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, def.cab.length).setValues([def.cab]).setFontWeight('bold').setBackground('#e7f3ff');
    sh.setFrozenRows(1);
    def.textCols.forEach(function (c) { sh.getRange(1, c + 1, sh.getMaxRows(), 1).setNumberFormat('@'); });
  }
  return sh;
}

function leerIds(sh, def) {
  var n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, def.idCol + 1, n, 1).getValues().map(function (x) { return String(x[0]); });
}

function leerTodo() {
  var out = {};
  Object.keys(HOJAS).forEach(function (col) {
    var def = HOJAS[col], sh = hoja(col), n = sh.getLastRow() - 1;
    out[col] = [];
    if (n < 1) return;
    sh.getRange(2, 1, n, def.cab.length).getValues().forEach(function (r) {
      if (String(r[def.idCol]) !== '') out[col].push(aDoc(col, r));
    });
  });
  return out;
}

function aplicar(ops) {
  var est = {};
  Object.keys(HOJAS).forEach(function (col) { est[col] = null; });
  function st(col) {
    if (!est[col]) {
      var sh = hoja(col), def = HOJAS[col];
      est[col] = { sh: sh, def: def, ids: leerIds(sh, def), nuevos: [] };
    }
    return est[col];
  }
  function volcar(s) {
    if (!s.nuevos.length) return;
    var ini = s.sh.getLastRow() + 1;
    s.sh.getRange(ini, 1, s.nuevos.length, s.def.cab.length).setValues(s.nuevos);
    s.nuevos = [];
  }
  ops.forEach(function (op) {
    if (!HOJAS[op.col] || !op.id) return;
    var s = st(op.col), id = String(op.id);
    if (op.op === 'add') {
      if (s.ids.indexOf(id) >= 0) return;
      s.nuevos.push(aFila(op.col, id, op.data || {}));
      s.ids.push(id);
      return;
    }
    volcar(s);
    var i = s.ids.indexOf(id);
    if (op.op === 'delete') {
      if (i >= 0) { s.sh.deleteRow(i + 2); s.ids.splice(i, 1); }
    } else if (op.op === 'set') {
      var fila = aFila(op.col, id, op.data || {});
      if (i >= 0) s.sh.getRange(i + 2, 1, 1, s.def.cab.length).setValues([fila]);
      else { s.sh.getRange(s.sh.getLastRow() + 1, 1, 1, s.def.cab.length).setValues([fila]); s.ids.push(id); }
    }
  });
  Object.keys(est).forEach(function (col) { if (est[col]) volcar(est[col]); });
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(25000);
    var req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (String(req.pin) !== String(CLAVE)) return respuesta({ ok: false, error: 'pin' });
    if (req.ops && req.ops.length) aplicar(req.ops);
    return respuesta({ ok: true, data: leerTodo() });
  } catch (err) {
    return respuesta({ ok: false, error: String(err && err.message || err) });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

function doGet() {
  return ContentService.createTextOutput('Mi Tienda: servidor activo. Abre la app para usarlo.');
}
