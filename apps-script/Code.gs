/**
 * Cuentitas 🌸 — backend en Google Apps Script
 *
 * 1. Crea un Google Sheet vacío → Extensiones → Apps Script.
 * 2. Pega este archivo completo en Code.gs y guarda.
 * 3. Ejecuta la función `setup` (te pedirá permisos la primera vez).
 * 4. Implementar → Nueva implementación → Aplicación web
 *      Ejecutar como: Yo   ·   Quién tiene acceso: Cualquier usuario
 * 5. Copia la URL que termina en /exec y tu clave (menú 🌸 Cuentitas → Ver mi clave).
 */

const SHEETS = {
  mov: 'Movimientos',
  cat: 'Categorías',
  mes: 'Resumen mensual',
  qna: 'Resumen quincenal',
  cta: 'Cuentas',
  tra: 'Traspasos',
  fij: 'Gastos fijos',
};

const HEADERS = ['ID', 'Fecha', 'Tipo', 'Monto', 'Método', 'Concepto', 'Categoría', 'Notas', 'Origen', 'Estado', 'Referencia', 'Creado', 'Comercio', 'Gasto fijo', 'Meses'];
const COL = {};
HEADERS.forEach((h, i) => (COL[h] = i));

const CATEGORIAS = [
  ['Gasto', 'Súper', '🛒', '#F9C6D3'],
  ['Gasto', 'Comida', '🍜', '#FBD5C5'],
  ['Gasto', 'Transporte', '🚗', '#CDE3F7'],
  ['Gasto', 'Casa', '🏠', '#D9CFF5'],
  ['Gasto', 'Salud', '💊', '#C8EBDD'],
  ['Gasto', 'Suscripciones', '📺', '#F6E2B3'],
  ['Gasto', 'Belleza', '💅', '#F7C5E0'],
  ['Gasto', 'Gastos personales', '🛍️', '#E8CFE9'],
  ['Gasto', 'Deporte', '🏋️', '#C6E7EE'],
  ['Gasto', 'Otros', '✨', '#E6E0E3'],
  ['Ingreso', 'Quincena', '💰', '#C8EBDD'],
  ['Ingreso', 'Extra', '🌟', '#F6E2B3'],
  ['Ingreso', 'Reembolso', '↩️', '#CDE3F7'],
  ['Ingreso', 'Otro ingreso', '➕', '#E6E0E3'],
];

const CTA_HEADERS = ['Nombre', 'Tipo', 'Emoji', 'Color', 'Meta', 'Saldo', 'Límite', 'Pago sin intereses', 'Pago mínimo', 'Día de corte', 'Día de pago', 'Corte capturado', 'Pagos base'];
const VERSION = 9; // la app la usa para saber si este script está al día
const TRA_HEADERS = ['ID', 'Fecha', 'Monto', 'Desde', 'Hacia', 'Nota', 'Creado'];
const FIJ_HEADERS = ['Concepto', 'Categoría', 'Cantidad', 'Notas', 'Último pago', 'Pagado este año', 'Día de pago', 'Emoji', 'Frecuencia', 'Mes de cobro'];
const CUENTAS_DEFAULT = [
  { nombre: 'Débito', tipo: 'Disponible', emoji: '💳', color: '#F9C6D3' },
  { nombre: 'Efectivo', tipo: 'Disponible', emoji: '💵', color: '#C8EBDD' },
  { nombre: 'Crédito', tipo: 'Crédito', emoji: '🩷', color: '#D9CFF5' },
];

const PINK = '#FDE2EC';
const PINK_SOFT = '#FFF4F8';
const PINK_DARK = '#B34D76';
const INK = '#4A2E3A';
const MONEY = '$#,##0.00';

/* ───────────────────────── Menú en la hoja ───────────────────────── */

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('🌸 Cuentitas')
    .addItem('Actualizar resúmenes', 'actualizarResumenes')
    .addItem('Ver mi clave', 'verClave')
    .addSeparator()
    .addItem('📧 Importar correos de Banamex ahora', 'importarBanamex')
    .addItem('📧 Activar importación automática', 'activarImportacion')
    .addToUi();
}

function verClave() {
  SpreadsheetApp.getUi().alert('Tu clave para la app es:\n\n' + getToken_());
}

function actualizarResumenes() {
  const ss = SpreadsheetApp.getActive();
  const cats = gastoCats_(ss);
  buildResumenMensual_(ss, cats);
  buildResumenQuincenal_(ss, cats);
}

/* ───────────────────────── Setup inicial ───────────────────────── */

function setup() {
  const ss = SpreadsheetApp.getActive();
  const token = getToken_();

  // Movimientos
  let mov = ss.getSheetByName(SHEETS.mov);
  if (!mov) {
    const sheets = ss.getSheets();
    if (sheets.length === 1 && sheets[0].getLastRow() === 0) {
      mov = sheets[0];
      mov.setName(SHEETS.mov);
    } else {
      mov = ss.insertSheet(SHEETS.mov, 0);
    }
  }
  mov.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
  styleHeader_(mov.getRange(1, 1, 1, HEADERS.length));
  mov.setFrozenRows(1);
  mov.getRange('B2:B').setNumberFormat('dd/mm/yyyy');
  mov.getRange('D2:D').setNumberFormat(MONEY);
  mov.getRange('L2:L').setNumberFormat('dd/mm/yyyy hh:mm');
  mov.hideColumns(COL['ID'] + 1);
  [0, 95, 80, 95, 85, 200, 140, 220, 80, 100, 110, 130, 220, 140, 70].forEach((w, i) => w && mov.setColumnWidth(i + 1, w));

  const list = (vals) => SpreadsheetApp.newDataValidation().requireValueInList(vals, true).setAllowInvalid(true).build();
  mov.getRange('C2:C').setDataValidation(list(['Gasto', 'Ingreso']));
  mov.getRange('E2:E').setDataValidation(list(['Débito', 'Crédito', 'Efectivo']));
  mov.getRange('J2:J').setDataValidation(list(['Completo', 'Por revisar']));

  // Categorías
  let cat = ss.getSheetByName(SHEETS.cat) || ss.insertSheet(SHEETS.cat);
  if (cat.getLastRow() < 2) {
    cat.getRange(1, 1, 1, 5).setValues([['Tipo', 'Nombre', 'Emoji', 'Color', 'Presupuesto quincenal']]);
    cat.getRange(2, 1, CATEGORIAS.length, 4).setValues(CATEGORIAS);
  }
  styleHeader_(cat.getRange(1, 1, 1, 5));
  cat.setFrozenRows(1);
  cat.getRange('E2:E').setNumberFormat(MONEY);
  cat.setColumnWidth(2, 160);
  cat.setColumnWidth(5, 170);

  mov.getRange('G2:G').setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInRange(cat.getRange('B2:B'), true).setAllowInvalid(true).build()
  );

  setupDinero_(ss);
  setupFijos_(ss);
  actualizarResumenes();
  ss.setActiveSheet(mov);

  Logger.log('Listo ✨ Tu clave para la app es: ' + token);
  try {
    SpreadsheetApp.getUi().alert('¡Listo! ✨\n\nTu clave para la app es: ' + token + '\n\nAhora implementa el script como aplicación web.');
  } catch (e) {
    /* se ejecutó sin la hoja abierta: la clave quedó en el registro */
  }
}

/* ───────────────────────── Resúmenes ───────────────────────── */

function buildResumenMensual_(ss, cats) {
  const sh = ss.getSheetByName(SHEETS.mes) || ss.insertSheet(SHEETS.mes);
  const year = Number(sh.getRange('B2').getValue()) || new Date().getFullYear();
  sh.getCharts().forEach((c) => sh.removeChart(c));
  sh.clear();
  sh.clearConditionalFormatRules();

  sh.getRange('A1').setValue('Resumen mensual 🌸').setFontSize(16).setFontWeight('bold').setFontColor(PINK_DARK);
  sh.getRange('A2').setValue('Año').setFontWeight('bold').setFontColor(INK);
  sh.getRange('B2').setValue(year).setBackground(PINK).setHorizontalAlignment('center').setNote('Cambia el año para ver otro periodo');

  const headers = ['Mes', 'Ingresos', 'Gastos', 'Balance', 'Débito', 'Crédito', 'Efectivo'].concat(cats);
  const n = headers.length;
  sh.getRange(4, 1, 1, n).setValues([headers]);
  styleHeader_(sh.getRange(4, 1, 1, n));

  const R = refs_();
  const rows = [];
  for (let m = 1; m <= 12; m++) {
    const r = 4 + m;
    const per = `${R.fecha},">="&$A${r},${R.fecha},"<"&EDATE($A${r},1)`;
    const row = [
      `=DATE($B$2,${m},1)`,
      `=SUMIFS(${R.monto},${R.tipo},"Ingreso",${R.fecha},">="&${diaPago_(`($A${r}-1)`)},${R.fecha},"<"&${diaPago_(`EOMONTH($A${r},0)`)})`,
      `=SUMIFS(${R.monto},${R.tipo},"Gasto",${per})`,
      `=B${r}-C${r}`,
      `=SUMIFS(${R.monto},${R.tipo},"Gasto",${R.metodo},"Débito",${per})`,
      `=SUMIFS(${R.monto},${R.tipo},"Gasto",${R.metodo},"Crédito",${per})`,
      `=SUMIFS(${R.monto},${R.tipo},"Gasto",${R.metodo},"Efectivo",${per})`,
    ];
    cats.forEach((_, i) => {
      const L = colLetter_(8 + i);
      row.push(`=SUMIFS(${R.monto},${R.tipo},"Gasto",${R.cat},${L}$4,${per})`);
    });
    rows.push(row);
  }
  sh.getRange(5, 1, 12, n).setFormulas(rows);
  totalRow_(sh, 17, n, 5, 16);
  sh.getRange('B4').setNote('Los ingresos del 15 cuentan para la 2ª quincena, y los del 30, 31 o último día del mes, para la 1ª quincena del mes siguiente.');
  budgetRow_(sh, 18, 8, n, 2, 'Presupuesto', 5, 16);

  sh.getRange('A5:A16').setNumberFormat('mmmm');
  sh.getRange(5, 2, 13, n - 1).setNumberFormat(MONEY);
  finishTable_(sh, 5, 17, n, `=AND(YEAR(TODAY())=$B$2,MONTH(TODAY())=MONTH($A5))`, 'D');
  sh.setColumnWidth(1, 110);

  addBudgetRule_(sh, 18, 5, 16, 8, n, '$A5', 'EOMONTH($A5,0)');
  const chart = sh
    .newChart()
    .setChartType(Charts.ChartType.COLUMN)
    .addRange(sh.getRange('A4:C16'))
    .setNumHeaders(1)
    .setPosition(20, 1, 0, 0)
    .setOption('title', 'Ingresos vs gastos ' + year)
    .setOption('colors', ['#8FD3B8', '#F4A7C0'])
    .setOption('legend', { position: 'bottom' })
    .setOption('width', 720)
    .setOption('height', 320)
    .build();
  sh.insertChart(chart);
}

function buildResumenQuincenal_(ss, cats) {
  const sh = ss.getSheetByName(SHEETS.qna) || ss.insertSheet(SHEETS.qna);
  const year = Number(sh.getRange('B2').getValue()) || new Date().getFullYear();
  sh.clear();
  sh.clearConditionalFormatRules();

  sh.getRange('A1').setValue('Resumen quincenal 🌸').setFontSize(16).setFontWeight('bold').setFontColor(PINK_DARK);
  sh.getRange('A2').setValue('Año').setFontWeight('bold').setFontColor(INK);
  sh.getRange('B2').setValue(year).setBackground(PINK).setHorizontalAlignment('center').setNote('Cambia el año para ver otro periodo');

  const headers = ['Quincena', 'Inicio', 'Fin', 'Ingresos', 'Gastos', 'Balance', 'Débito', 'Crédito', 'Efectivo'].concat(cats);
  const n = headers.length;
  sh.getRange(4, 1, 1, n).setValues([headers]);
  styleHeader_(sh.getRange(4, 1, 1, n));

  const R = refs_();
  const rows = [];
  for (let i = 0; i < 24; i++) {
    const r = 5 + i;
    const m = Math.floor(i / 2) + 1;
    const first = i % 2 === 0;
    const per = `${R.fecha},">="&$B${r},${R.fecha},"<="&$C${r}`;
    const row = [
      `=TEXT(B${r},"d")&"–"&TEXT(C${r},"d mmm")`,
      first ? `=DATE($B$2,${m},1)` : `=DATE($B$2,${m},16)`,
      first ? `=DATE($B$2,${m},15)` : `=EOMONTH(B${r},0)`,
      first
        ? `=SUMIFS(${R.monto},${R.tipo},"Ingreso",${R.fecha},">="&${diaPago_(`($B${r}-1)`)},${R.fecha},"<"&$C${r})`
        : `=SUMIFS(${R.monto},${R.tipo},"Ingreso",${R.fecha},">="&($B${r}-1),${R.fecha},"<"&${diaPago_(`$C${r}`)})`,
      `=SUMIFS(${R.monto},${R.tipo},"Gasto",${per})`,
      `=D${r}-E${r}`,
      `=SUMIFS(${R.monto},${R.tipo},"Gasto",${R.metodo},"Débito",${per})`,
      `=SUMIFS(${R.monto},${R.tipo},"Gasto",${R.metodo},"Crédito",${per})`,
      `=SUMIFS(${R.monto},${R.tipo},"Gasto",${R.metodo},"Efectivo",${per})`,
    ];
    cats.forEach((_, j) => {
      const L = colLetter_(10 + j);
      row.push(`=SUMIFS(${R.monto},${R.tipo},"Gasto",${R.cat},${L}$4,${per})`);
    });
    rows.push(row);
  }
  sh.getRange(5, 1, 24, n).setFormulas(rows);
  totalRow_(sh, 29, n, 5, 28, 4);
  sh.getRange('D4').setNote('Los ingresos del 15 cuentan para la 2ª quincena, y los del 30, 31 o último día del mes, para la 1ª quincena del mes siguiente.');
  budgetRow_(sh, 30, 10, n, 1, 'Presupuesto', 5, 28);

  sh.getRange('B5:C28').setNumberFormat('dd/mm/yyyy').setFontColor('#9A7F8B');
  sh.getRange(5, 4, 25, n - 3).setNumberFormat(MONEY);
  finishTable_(sh, 5, 29, n, `=AND(TODAY()>=$B5,TODAY()<=$C5)`, 'F');
  addBudgetRule_(sh, 30, 5, 28, 10, n, '$B5', '$C5');
  sh.setColumnWidth(1, 110);
}

/* ───────────────────────── API para la app ───────────────────────── */

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (!checkToken_(p.token)) return json_({ ok: false, error: 'Clave incorrecta' });
  try {
    if (p.action === 'list') {
      const ss = SpreadsheetApp.getActive();
      if (!ss.getSheetByName(SHEETS.cta) || !ss.getSheetByName(SHEETS.tra) || !cuentas_(ss).some((c) => c.tipo === 'Crédito')) setupDinero_(ss);
      if (!ss.getSheetByName(SHEETS.fij)) setupFijos_(ss);
      return json_({ ok: true, version: VERSION, movimientos: list_(ss), categorias: categorias_(ss), cuentas: cuentas_(ss), traspasos: traspasos_(ss), gastosFijos: fijos_(ss) });
    }
    return json_({ ok: true, app: 'Cuentitas' });
  } catch (err) {
    return json_({ ok: false, error: String(err.message || err) });
  }
}

function doPost(e) {
  let body;
  try {
    body = JSON.parse(e.postData.contents);
  } catch (err) {
    return json_({ ok: false, error: 'Petición inválida' });
  }
  if (!checkToken_(body.token)) return json_({ ok: false, error: 'Clave incorrecta' });

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = SpreadsheetApp.getActive();
    const d = body.data || {};
    if (body.action === 'add') return json_({ ok: true, id: add_(ss, d) });
    if (body.action === 'update') return json_({ ok: true, id: update_(ss, d) });
    if (body.action === 'delete') return json_({ ok: true, id: delete_(ss, d.id) });
    if (body.action === 'saveCats') return json_({ ok: true, n: saveCats_(ss, d) });
    if (body.action === 'saveCuentas') return json_({ ok: true, n: saveCuentas_(ss, d) });
    if (body.action === 'addTraspaso') return json_({ ok: true, id: addTraspaso_(ss, d) });
    if (body.action === 'saveFijos') return json_({ ok: true, n: saveFijos_(ss, d) });
    if (body.action === 'assignFijo') return json_({ ok: true, n: assignFijo_(ss, d) });
    if (body.action === 'deleteTraspaso') return json_({ ok: true, id: deleteTraspaso_(ss, d.id) });
    return json_({ ok: false, error: 'Acción desconocida' });
  } catch (err) {
    return json_({ ok: false, error: String(err.message || err) });
  } finally {
    lock.releaseLock();
  }
}

function add_(ss, d) {
  const sh = ss.getSheetByName(SHEETS.mov);
  if (d.id && findRow_(sh, d.id)) return d.id; // ya existe (reintento)
  const id = d.id || Utilities.getUuid().slice(0, 12);
  sh.appendRow(rowFrom_(ss, d, id, d.origen || 'App', new Date()));
  return id;
}

function update_(ss, d) {
  const sh = ss.getSheetByName(SHEETS.mov);
  const r = findRow_(sh, d.id);
  if (!r) return add_(ss, d); // por si el alta original nunca llegó
  const current = sh.getRange(r, 1, 1, HEADERS.length).getValues()[0];
  const row = rowFrom_(ss, d, d.id, current[COL['Origen']] || 'App', current[COL['Creado']] || new Date());
  if (!d.referencia) row[COL['Referencia']] = current[COL['Referencia']];
  if (!d.comercio) row[COL['Comercio']] = current[COL['Comercio']];
  if (d.fijo === undefined) row[COL['Gasto fijo']] = current[COL['Gasto fijo']];
  if (d.meses === undefined) row[COL['Meses']] = current[COL['Meses']];
  sh.getRange(r, 1, 1, HEADERS.length).setValues([row]);
  return d.id;
}

function delete_(ss, id) {
  const sh = ss.getSheetByName(SHEETS.mov);
  const r = findRow_(sh, id);
  if (r) sh.deleteRow(r);
  return id;
}

function rowFrom_(ss, d, id, origen, creado) {
  const tz = ss.getSpreadsheetTimeZone();
  const fecha = /^\d{4}-\d{2}-\d{2}$/.test(d.fecha || '') ? Utilities.parseDate(d.fecha, tz, 'yyyy-MM-dd') : new Date();
  const concepto = safe_(d.concepto);
  const categoria = safe_(d.categoria);
  const row = new Array(HEADERS.length).fill('');
  row[COL['ID']] = id;
  row[COL['Fecha']] = fecha;
  row[COL['Tipo']] = d.tipo === 'Ingreso' ? 'Ingreso' : 'Gasto';
  row[COL['Monto']] = Math.abs(Number(d.monto) || 0);
  row[COL['Método']] = safe_(d.metodo);
  row[COL['Concepto']] = concepto;
  row[COL['Categoría']] = categoria;
  row[COL['Notas']] = safe_(d.notas);
  row[COL['Origen']] = origen;
  row[COL['Estado']] = concepto && categoria ? 'Completo' : 'Por revisar';
  row[COL['Referencia']] = safe_(d.referencia);
  row[COL['Comercio']] = safe_(d.comercio);
  row[COL['Gasto fijo']] = d.tipo === 'Ingreso' ? '' : safe_(d.fijo);
  row[COL['Meses']] = d.tipo !== 'Ingreso' && d.metodo === 'Crédito' && Number(d.meses) > 1 ? Number(d.meses) : '';
  row[COL['Creado']] = creado;
  return row;
}

function list_(ss) {
  const sh = ss.getSheetByName(SHEETS.mov);
  const last = sh.getLastRow();
  if (last < 2) return [];
  const tz = ss.getSpreadsheetTimeZone();
  const values = sh.getRange(2, 1, last - 1, HEADERS.length).getValues();
  const fmt = (v, p) => (v instanceof Date ? Utilities.formatDate(v, tz, p) : String(v || ''));
  const out = [];
  values.forEach((v, i) => {
    if (v[COL['Monto']] === '' && !v[COL['Concepto']]) return; // fila vacía
    if (!v[COL['ID']]) {
      // fila capturada a mano en la hoja: le asignamos ID
      v[COL['ID']] = Utilities.getUuid().slice(0, 12);
      sh.getRange(i + 2, 1).setValue(v[COL['ID']]);
    }
    out.push({
      id: String(v[COL['ID']]),
      fecha: fmt(v[COL['Fecha']], 'yyyy-MM-dd'),
      tipo: v[COL['Tipo']] || 'Gasto',
      monto: Number(v[COL['Monto']]) || 0,
      metodo: v[COL['Método']],
      concepto: v[COL['Concepto']],
      categoria: v[COL['Categoría']],
      notas: v[COL['Notas']],
      origen: v[COL['Origen']],
      estado: v[COL['Estado']] || (v[COL['Concepto']] && v[COL['Categoría']] ? 'Completo' : 'Por revisar'),
      creado: fmt(v[COL['Creado']], "yyyy-MM-dd'T'HH:mm:ss"),
      comercio: v[COL['Comercio']] || '',
      fijo: String(v[COL['Gasto fijo']] || ''),
      meses: Number(v[COL['Meses']]) || 0,
    });
  });
  return out;
}

function categorias_(ss) {
  const sh = ss.getSheetByName(SHEETS.cat);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh
    .getRange(2, 1, sh.getLastRow() - 1, 5)
    .getValues()
    .filter((r) => r[1])
    .map((r) => ({ tipo: r[0] || 'Gasto', nombre: r[1], emoji: r[2] || '•', color: r[3] || '#F6DCE6', presupuesto: Number(r[4]) || 0 }));
}

/* ───────────────────────── Utilidades ───────────────────────── */

function getToken_() {
  const props = PropertiesService.getScriptProperties();
  let token = props.getProperty('TOKEN');
  if (!token) {
    token = Utilities.getUuid().replace(/-/g, '').slice(0, 10);
    props.setProperty('TOKEN', token);
  }
  return token;
}

function checkToken_(t) {
  return !!t && t === PropertiesService.getScriptProperties().getProperty('TOKEN');
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function findRow_(sh, id) {
  if (!id || sh.getLastRow() < 2) return 0;
  const cell = sh.getRange(2, 1, sh.getLastRow() - 1, 1).createTextFinder(String(id)).matchEntireCell(true).findNext();
  return cell ? cell.getRow() : 0;
}

// Evita que un texto como "=algo" o "+52…" se interprete como fórmula.
function safe_(v) {
  const s = String(v == null ? '' : v).trim();
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function gastoCats_(ss) {
  return categorias_(ss)
    .filter((c) => c.tipo === 'Gasto')
    .map((c) => c.nombre);
}

// Primer día que ya cuenta como pago de la quincena siguiente: el 30, o el último día si el mes es más corto.
function diaPago_(finDeMes) {
  return `MIN(${finDeMes},DATE(YEAR(${finDeMes}),MONTH(${finDeMes}),30))`;
}

function refs_() {
  const m = `'${SHEETS.mov}'!`;
  return { fecha: `${m}$B:$B`, tipo: `${m}$C:$C`, monto: `${m}$D:$D`, metodo: `${m}$E:$E`, cat: `${m}$G:$G`, fijo: `${m}$N:$N`, meses: `${m}$O:$O` };
}

function totalRow_(sh, row, n, from, to, firstSumCol) {
  const start = firstSumCol || 2;
  const vals = new Array(n).fill('');
  vals[0] = 'Total';
  for (let c = start; c <= n; c++) {
    const L = colLetter_(c);
    vals[c - 1] = `=SUM(${L}${from}:${L}${to})`;
  }
  sh.getRange(row, 1, 1, n).setValues([vals]).setFontWeight('bold').setBackground(PINK).setFontColor(INK);
}

function finishTable_(sh, firstRow, totalRow, n, currentFormula, balanceCol) {
  sh.setFrozenRows(4);
  sh.setFrozenColumns(1);
  const body = sh.getRange(firstRow, 1, totalRow - firstRow, n);
  body.setFontColor(INK);
  const bal = sh.getRange(`${balanceCol}${firstRow}:${balanceCol}${totalRow}`);
  bal.setFontWeight('bold');
  const rules = [
    SpreadsheetApp.newConditionalFormatRule().whenNumberLessThan(0).setFontColor('#C24D6A').setRanges([bal]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenNumberGreaterThan(0).setFontColor('#3E8E6E').setRanges([bal]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied(currentFormula).setBackground(PINK_SOFT).setBold(true).setRanges([body]).build(),
  ];
  sh.setConditionalFormatRules(rules);
  for (let c = 2; c <= n; c++) sh.setColumnWidth(c, 115);
}

function styleHeader_(range) {
  range.setBackground('#F4A7C0').setFontColor('#FFFFFF').setFontWeight('bold').setVerticalAlignment('middle').setWrap(true);
}

function colLetter_(n) {
  let s = '';
  while (n > 0) {
    const m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

/* ───────────────────────── Fase 2: correos de Banamex ─────────────────────────
 * Tus alertas llegan a Outlook → una regla las reenvía a este Gmail →
 * cada 10 min este script las lee y crea el movimiento.
 */

// Opcional: limita de qué remitentes se aceptan (tu Outlook y/o Banamex). Vacío = cualquiera.
const BANAMEX_REMITENTES = [];
const BANAMEX_BUSQUEDA = '"siguiente operación" newer_than:7d';

function activarImportacion() {
  ScriptApp.getProjectTriggers()
    .filter((t) => t.getHandlerFunction() === 'importarBanamex')
    .forEach((t) => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('importarBanamex').timeBased().everyMinutes(10).create();
  importarBanamex();
  try {
    SpreadsheetApp.getUi().alert('Listo ✨ Revisaré tu Gmail cada 10 minutos para registrar tus compras con débito.');
  } catch (e) {}
}

function importarBanamex() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return 0;
  try {
    const ss = SpreadsheetApp.getActive();
    const sh = ss.getSheetByName(SHEETS.mov);
    const tz = ss.getSpreadsheetTimeZone();
    const last = sh.getLastRow();
    const rows = last > 1 ? sh.getRange(2, 1, last - 1, HEADERS.length).getValues() : [];
    const props = PropertiesService.getScriptProperties();
    const vistos = JSON.parse(props.getProperty('BNMX_REFS') || '[]');
    const refs = new Set(rows.map((r) => String(r[COL['Referencia']])).filter(Boolean).concat(vistos));
    const fijos = fijos_(ss);
    let nuevos = 0;

    GmailApp.search(BANAMEX_BUSQUEDA, 0, 50).forEach((thread) => {
      thread.getMessages().forEach((msg) => {
        if (BANAMEX_REMITENTES.length && !BANAMEX_REMITENTES.some((r) => msg.getFrom().toLowerCase().includes(r.toLowerCase()))) return;
        const op = parseBanamex_(htmlToText_(msg.getBody()) || msg.getPlainBody());
        if (!op || op.estatus.toLowerCase() !== 'exitoso') return;

        const ymd = Utilities.formatDate(op.fecha, tz, 'yyyy-MM-dd');
        const ref = `BNMX-${op.autorizacion || msg.getId()}-${ymd.replace(/-/g, '')}-${op.monto.toFixed(2)}`;
        if (refs.has(ref)) return;
        refs.add(ref);
        vistos.push(ref);

        // ¿Ya lo habías capturado a mano? (mismo día, mismo monto, débito, sin referencia)
        const posibleDuplicado = rows.some(
          (r) =>
            !r[COL['Referencia']] &&
            r[COL['Fecha']] instanceof Date &&
            Utilities.formatDate(r[COL['Fecha']], tz, 'yyyy-MM-dd') === ymd &&
            Math.abs(Number(r[COL['Monto']]) - op.monto) < 0.01 &&
            r[COL['Método']] === 'Débito'
        );

        // Aprende de lo que ya hiciste con este comercio antes
        const previo = posibleDuplicado ? null : aprendido_(rows, op.comercio);
        const notas = [
          op.tarjeta ? `Tarjeta ***${op.tarjeta}` : '',
          op.autorizacion ? `Aut. ${op.autorizacion}` : '',
          op.hora ? op.hora : '',
          posibleDuplicado ? '⚠️ ¿Duplicado? Ya hay un débito igual ese día' : '',
        ].filter(Boolean).join(' · ');

        const d = {
          fecha: ymd,
          tipo: op.ingreso ? 'Ingreso' : 'Gasto',
          monto: op.monto,
          metodo: 'Débito',
          concepto: previo ? previo.concepto : bonito_(op.comercio),
          categoria: previo ? previo.categoria : '',
          notas: notas,
          referencia: ref,
          comercio: op.comercio,
          fijo: op.ingreso ? '' : fijoPara_(fijos, rows, op.comercio, op.monto),
        };
        const row = rowFrom_(ss, d, Utilities.getUuid().slice(0, 12), 'Correo', new Date());
        if (posibleDuplicado) row[COL['Estado']] = 'Por revisar';
        sh.appendRow(row);
        rows.push(row);
        nuevos++;
      });
    });
    props.setProperty('BNMX_REFS', JSON.stringify(vistos.slice(-400)));
    return nuevos;
  } finally {
    lock.releaseLock();
  }
}

// Lee el texto del correo y saca los datos de la operación.
function parseBanamex_(text) {
  if (!text || !/siguiente operaci[oó]n/i.test(text)) return null;
  const t = text.replace(/\r/g, '');
  const get = (re) => {
    const m = re.exec(t);
    return m ? m[1].trim() : '';
  };

  const montoTxt = get(/Monto\s*\$?\s*([\d,]+(?:\.\d{1,2})?)/i);
  const monto = Number(montoTxt.replace(/,/g, ''));
  if (!monto) return null;

  const MESES = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto', 'septiembre', 'octubre', 'noviembre', 'diciembre'];
  const f = /(\d{1,2})\s+([A-Za-zÁÉÍÓÚáéíóú]+)\s+(\d{4})\s*\/\s*(\d{1,2}):(\d{2})/.exec(t);
  let fecha = new Date();
  let hora = '';
  if (f) {
    const mes = MESES.indexOf(f[2].toLowerCase());
    if (mes >= 0) {
      fecha = new Date(Number(f[3]), mes, Number(f[1]), Number(f[4]), Number(f[5]));
      hora = `${f[4].padStart(2, '0')}:${f[5]}`;
    }
  }

  const operacion = get(/siguiente operaci[oó]n:\s*([^\n]+)/i);
  return {
    operacion: operacion,
    ingreso: /dep[oó]sito|abono|recib/i.test(operacion),
    monto: monto,
    comercio: get(/Establecimiento\s*([\s\S]*?)\s*Fecha y hora/i).replace(/\s+/g, ' '),
    fecha: fecha,
    hora: hora,
    estatus: get(/Estatus\s*([^\n]+)/i) || 'Exitoso',
    autorizacion: get(/Autorizaci[oó]n\s*(\d+)/i),
    tarjeta: get(/\*{2,}\s*(\d{3,4})/),
  };
}

// Convierte el HTML del correo en texto con un dato por línea.
function htmlToText_(html) {
  if (!html) return '';
  return html
    .replace(/<(style|script)[\s\S]*?<\/\1>/gi, '')
    .replace(/<br\s*\/?>/gi, '\n')
    .replace(/<\/(td|th|tr|p|div|h\d|li|table)>/gi, '\n')
    .replace(/<[^>]+>/g, ' ')
    .replace(/&nbsp;/gi, ' ')
    .replace(/&amp;/gi, '&')
    .replace(/&#36;|&dollar;/gi, '$')
    .replace(/&#(\d+);/g, (_, n) => String.fromCharCode(Number(n)))
    .replace(/&[a-z]+;/gi, ' ')
    .split('\n')
    .map((l) => l.replace(/\s+/g, ' ').trim())
    .filter(Boolean)
    .join('\n');
}

// ¿Es el pago de un gasto fijo? Por el nombre, o porque ya asignaste antes ese comercio, y con un monto parecido.
function fijoPara_(fijos, rows, comercio, monto) {
  if (!comercio) return '';
  const norm = (s) => String(s || '').toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '');
  const parecido = (f) => Math.abs(monto - f.monto) <= f.monto * 0.25;
  const previos = rows.filter((r) => r[COL['Comercio']] === comercio && r[COL['Gasto fijo']]).map((r) => r[COL['Gasto fijo']]);
  const f = fijos.find((x) => previos.includes(x.concepto) && parecido(x)) || fijos.find((x) => norm(comercio).includes(norm(x.concepto)) && parecido(x));
  return f ? f.concepto : '';
}

// Busca el último movimiento completo con el mismo comercio para reutilizar concepto y categoría.
function aprendido_(rows, comercio) {
  if (!comercio) return null;
  for (let i = rows.length - 1; i >= 0; i--) {
    const r = rows[i];
    if (r[COL['Comercio']] === comercio && r[COL['Categoría']] && r[COL['Concepto']]) {
      return { concepto: r[COL['Concepto']], categoria: r[COL['Categoría']] };
    }
  }
  return null;
}

// "ABTS DQ LAGUNA TAMPICO TAMPS028MX" → "Abts Dq Laguna Tampico"
function bonito_(comercio) {
  const words = String(comercio || '').split(' ');
  while (words.length > 1 && /\d|^MX$/i.test(words[words.length - 1])) words.pop();
  return words
    .join(' ')
    .toLowerCase()
    .replace(/(^|\s)\S/g, (c) => c.toUpperCase());
}


/* ───────────────────────── Fase 3: dinero, apartados, categorías ───────────────────────── */

function setupDinero_(ss) {
  let cta = ss.getSheetByName(SHEETS.cta);
  if (!cta) {
    cta = ss.insertSheet(SHEETS.cta);
    writeCuentas_(ss, CUENTAS_DEFAULT);
  } else {
    const actuales = cuentas_(ss);
    if (!actuales.some((c) => c.tipo === 'Crédito')) writeCuentas_(ss, actuales.concat(CUENTAS_DEFAULT[2]));
  }
  cta.getRange(1, 1, 1, CTA_HEADERS.length).setValues([CTA_HEADERS]);
  styleHeader_(cta.getRange(1, 1, 1, CTA_HEADERS.length));
  cta.setFrozenRows(1);
  cta.setColumnWidth(1, 160);
  cta.getRange('F1').setNote('Calculado: ingresos − gastos con ese método + traspasos que entran − traspasos que salen');

  let tra = ss.getSheetByName(SHEETS.tra);
  if (!tra) {
    tra = ss.insertSheet(SHEETS.tra);
    tra.getRange(1, 1, 1, TRA_HEADERS.length).setValues([TRA_HEADERS]);
  }
  styleHeader_(tra.getRange(1, 1, 1, TRA_HEADERS.length));
  tra.setFrozenRows(1);
  tra.getRange('B2:B').setNumberFormat('dd/mm/yyyy');
  tra.getRange('C2:C').setNumberFormat(MONEY);
  tra.getRange('G2:G').setNumberFormat('dd/mm/yyyy hh:mm');
  tra.hideColumns(1);
  [0, 95, 100, 140, 140, 220, 130].forEach((w, i) => w && tra.setColumnWidth(i + 1, w));
}

function writeCuentas_(ss, list) {
  const sh = ss.getSheetByName(SHEETS.cta);
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, CTA_HEADERS.length).clearContent();
  const clean = (list || []).filter((c) => c && c.nombre);
  if (!clean.length) return 0;
  const R = refs_();
  const T = `'${SHEETS.tra}'!`;
  const rows = clean.map((c, i) => {
    const r = i + 2;
    return [
      safe_(c.nombre),
      ['Apartado', 'Crédito', 'Préstamo'].includes(c.tipo) ? c.tipo : 'Disponible',
      c.emoji || '',
      c.color || '',
      Number(c.meta) || '',
      `=SUMIFS(${R.monto},${R.tipo},"Ingreso",${R.metodo},$A${r})-SUMIFS(${R.monto},${R.tipo},"Gasto",${R.metodo},$A${r})` +
        `+SUMIFS(${T}$C:$C,${T}$E:$E,$A${r})-SUMIFS(${T}$C:$C,${T}$D:$D,$A${r})`,
      Number(c.limite) || '',
      Number(c.pagoSinInt) || '',
      Number(c.pagoMin) || '',
      Number(c.corteDia) || '',
      Number(c.pagoDia) || '',
      c.corteAl || '',
      Number(c.pagosBase) || '',
    ];
  });
  sh.getRange(2, 1, rows.length, CTA_HEADERS.length).setValues(rows);
  sh.getRange(2, 5, rows.length, 5).setNumberFormat(MONEY);
  sh.getRange(2, 12, rows.length, 1).setNumberFormat('dd/mm/yyyy');
  sh.getRange(2, 13, rows.length, 1).setNumberFormat(MONEY);
  return rows.length;
}

function cuentas_(ss) {
  const sh = ss.getSheetByName(SHEETS.cta);
  if (!sh || sh.getLastRow() < 2) return CUENTAS_DEFAULT;
  return sh
    .getRange(2, 1, sh.getLastRow() - 1, CTA_HEADERS.length)
    .getValues()
    .filter((r) => r[0])
    .map((r) => ({ nombre: String(r[0]), tipo: r[1] || 'Disponible', emoji: r[2] || '💰', color: r[3] || '#F6DCE6', meta: Number(r[4]) || 0,
      limite: Number(r[6]) || 0, pagoSinInt: Number(r[7]) || 0, pagoMin: Number(r[8]) || 0, corteDia: Number(r[9]) || 0, pagoDia: Number(r[10]) || 0,
      corteAl: r[11] instanceof Date ? Utilities.formatDate(r[11], ss.getSpreadsheetTimeZone(), 'yyyy-MM-dd') : String(r[11] || ''), pagosBase: Number(r[12]) || 0 }));
}

function traspasos_(ss) {
  const sh = ss.getSheetByName(SHEETS.tra);
  if (!sh || sh.getLastRow() < 2) return [];
  const tz = ss.getSpreadsheetTimeZone();
  const fmt = (v, p) => (v instanceof Date ? Utilities.formatDate(v, tz, p) : String(v || ''));
  return sh
    .getRange(2, 1, sh.getLastRow() - 1, TRA_HEADERS.length)
    .getValues()
    .filter((r) => r[0] && r[2] !== '')
    .map((r) => ({
      id: String(r[0]),
      fecha: fmt(r[1], 'yyyy-MM-dd'),
      monto: Number(r[2]) || 0,
      desde: String(r[3] || ''),
      hacia: String(r[4] || ''),
      nota: String(r[5] || ''),
      creado: fmt(r[6], "yyyy-MM-dd'T'HH:mm:ss"),
    }));
}

function addTraspaso_(ss, d) {
  const sh = ss.getSheetByName(SHEETS.tra) || (setupDinero_(ss), ss.getSheetByName(SHEETS.tra));
  if (d.id && findRow_(sh, d.id)) return d.id;
  const id = d.id || Utilities.getUuid().slice(0, 12);
  const tz = ss.getSpreadsheetTimeZone();
  const fecha = /^\d{4}-\d{2}-\d{2}$/.test(d.fecha || '') ? Utilities.parseDate(d.fecha, tz, 'yyyy-MM-dd') : new Date();
  sh.appendRow([id, fecha, Math.abs(Number(d.monto) || 0), safe_(d.desde), safe_(d.hacia), safe_(d.nota), new Date()]);
  return id;
}

function deleteTraspaso_(ss, id) {
  const sh = ss.getSheetByName(SHEETS.tra);
  const r = sh ? findRow_(sh, id) : 0;
  if (r) sh.deleteRow(r);
  return id;
}

function saveCuentas_(ss, d) {
  if (!ss.getSheetByName(SHEETS.cta)) setupDinero_(ss);
  const n = writeCuentas_(ss, d.cuentas);
  const tra = ss.getSheetByName(SHEETS.tra);
  renameIn_(tra, 4, d.renames);
  renameIn_(tra, 5, d.renames);
  return n;
}

function saveCats_(ss, d) {
  const sh = ss.getSheetByName(SHEETS.cat);
  const list = (d.cats || []).filter((c) => c && c.nombre);
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 5).clearContent();
  if (list.length) {
    sh.getRange(2, 1, list.length, 5).setValues(
      list.map((c) => [c.tipo === 'Ingreso' ? 'Ingreso' : 'Gasto', safe_(c.nombre), c.emoji || '', c.color || '', Number(c.presupuesto) || ''])
    );
  }
  renameIn_(ss.getSheetByName(SHEETS.mov), COL['Categoría'] + 1, d.renames);
  renameIn_(ss.getSheetByName(SHEETS.fij), 2, d.renames);
  actualizarResumenes();
  return list.length;
}

// Cambia nombres viejos por nuevos en una columna (cuando renombras una categoría o apartado).
function renameIn_(sh, col, renames) {
  const keys = Object.keys(renames || {});
  if (!sh || !keys.length || sh.getLastRow() < 2) return;
  const rg = sh.getRange(2, col, sh.getLastRow() - 1, 1);
  const vals = rg.getValues();
  let changed = false;
  vals.forEach((r) => {
    if (Object.prototype.hasOwnProperty.call(renames, r[0])) {
      r[0] = renames[r[0]];
      changed = true;
    }
  });
  if (changed) rg.setValues(vals);
}

// Renglón con el presupuesto de cada categoría (tomado de la pestaña Categorías).
function budgetRow_(sh, row, firstCatCol, n, mult, label, from, to) {
  const vals = new Array(n).fill('');
  vals[0] = mult === 2 ? 'Presupuesto (mes)' : 'Presupuesto';
  for (let c = firstCatCol; c <= n; c++) {
    const L = colLetter_(c);
    vals[c - 1] = `=IFERROR(INDEX('${SHEETS.cat}'!$E:$E,MATCH(${L}$4,'${SHEETS.cat}'!$B:$B,0))*${mult},0)`;
  }
  sh.getRange(row, 1, 1, n).setValues([vals]).setFontColor('#9A7F8B').setFontStyle('italic').setNumberFormat(MONEY);
  sh.getRange(row, 1).setNumberFormat('@').setNote('Es para el día a día: no incluye gastos fijos ni compras a meses.');
}

// Pinta de rojo las celdas donde te pasaste del presupuesto (sin contar gastos fijos ni compras a meses).
function addBudgetRule_(sh, budgetRow, from, to, firstCatCol, n, ini, fin) {
  if (n < firstCatCol) return;
  const L = colLetter_(firstCatCol);
  const range = sh.getRange(from, firstCatCol, to - from + 1, n - firstCatCol + 1);
  const R = refs_();
  const I = (ref) => `INDIRECT("${ref}")`; // el formato condicional solo ve otras pestañas con INDIRECT
  const gasto = `SUMIFS(${I(R.monto)},${I(R.tipo)},"Gasto",${I(R.cat)},${L}$4,${I(R.fecha)},">="&${ini},${I(R.fecha)},"<="&${fin},${I(R.fijo)},"",${I(R.meses)},"")`;
  const rule = SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied(`=AND(${L}$${budgetRow}>0,${gasto}>${L}$${budgetRow})`)
    .setBackground('#FBE4E8')
    .setFontColor('#C24D6A')
    .setRanges([range])
    .build();
  sh.setConditionalFormatRules(sh.getConditionalFormatRules().concat([rule]));
}


/* ───────────────────────── Fase 4: gastos fijos ───────────────────────── */

function setupFijos_(ss) {
  let sh = ss.getSheetByName(SHEETS.fij);
  if (!sh) sh = ss.insertSheet(SHEETS.fij);
  sh.getRange('I1:M1').clear(); // ahí estaba el total en versiones anteriores
  sh.getRange(1, 1, 1, FIJ_HEADERS.length).setValues([FIJ_HEADERS]);
  styleHeader_(sh.getRange(1, 1, 1, FIJ_HEADERS.length));
  sh.setFrozenRows(1);
  [180, 150, 130, 240, 120, 140, 100, 70, 100, 110].forEach((w, i) => sh.setColumnWidth(i + 1, w));
  sh.getRange('L1:M1').setValues([['Total al mes', '=SUMIF(I2:I,"<>Anual",C2:C)']]).setFontWeight('bold').setBackground(PINK).setFontColor(INK);
  sh.getRange('M1').setNumberFormat(MONEY).setNote('Sin los gastos anuales');

  // Columna que liga cada movimiento con su gasto fijo
  const head = ss.getSheetByName(SHEETS.mov).getRange(1, COL['Gasto fijo'] + 1, 1, 1);
  head.setValues([['Gasto fijo']]);
  styleHeader_(head);
}

function fijos_(ss) {
  const sh = ss.getSheetByName(SHEETS.fij);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh
    .getRange(2, 1, sh.getLastRow() - 1, FIJ_HEADERS.length)
    .getValues()
    .filter((r) => r[0])
    .map((r) => ({ concepto: String(r[0]), categoria: String(r[1] || ''), monto: Number(r[2]) || 0, notas: String(r[3] || ''), dia: Number(r[6]) || 0, emoji: String(r[7] || ''), frec: r[8] === 'Anual' ? 'Anual' : '', mes: Number(r[9]) || 0 }));
}

function saveFijos_(ss, d) {
  const previa = ss.getSheetByName(SHEETS.fij);
  if (!previa || previa.getRange(1, FIJ_HEADERS.length, 1, 1).getValues()[0][0] !== FIJ_HEADERS[FIJ_HEADERS.length - 1]) setupFijos_(ss);
  const sh = ss.getSheetByName(SHEETS.fij);
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, FIJ_HEADERS.length).clearContent();
  const list = (d.fijos || []).filter((f) => f && f.concepto);
  if (list.length) {
    const R = refs_();
    const F = `'${SHEETS.mov}'!$${colLetter_(COL['Gasto fijo'] + 1)}:$${colLetter_(COL['Gasto fijo'] + 1)}`;
    const rows = list.map((f, i) => {
      const r = i + 2;
      return [
        safe_(f.concepto),
        safe_(f.categoria),
        Number(f.monto) || 0,
        safe_(f.notas),
        `=IF(COUNTIFS(${F},$A${r})=0,"",MAXIFS(${R.fecha},${F},$A${r}))`,
        `=SUMIFS(${R.monto},${F},$A${r},${R.fecha},">="&DATE(YEAR(TODAY()),1,1),${R.fecha},"<"&DATE(YEAR(TODAY())+1,1,1))`,
        Number(f.dia) || '',
        f.emoji || '',
        f.frec === 'Anual' ? 'Anual' : '',
        f.frec === 'Anual' ? Number(f.mes) || '' : '',
      ];
    });
    sh.getRange(2, 1, rows.length, FIJ_HEADERS.length).setValues(rows);
    sh.getRange(2, 3, rows.length, 1).setNumberFormat(MONEY);
    sh.getRange(2, 5, rows.length, 1).setNumberFormat('dd/mm/yyyy');
    sh.getRange(2, 6, rows.length, 1).setNumberFormat(MONEY);
  }
  renameIn_(ss.getSheetByName(SHEETS.mov), COL['Gasto fijo'] + 1, d.renames);
  return list.length;
}

// d.cambios = { idMovimiento: 'nombre del gasto fijo' }  ('' lo quita)
function assignFijo_(ss, d) {
  const sh = ss.getSheetByName(SHEETS.mov);
  let n = 0;
  Object.keys(d.cambios || {}).forEach((id) => {
    const r = findRow_(sh, id);
    if (!r) return;
    sh.getRange(r, COL['Gasto fijo'] + 1, 1, 1).setValues([[safe_(d.cambios[id])]]);
    n++;
  });
  return n;
}
