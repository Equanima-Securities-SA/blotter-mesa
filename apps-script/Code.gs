// ─── WEB APP ─────────────────────────────────────────────────────────────────
// Sin parámetros : devuelve lo guardado en cache (1-2 segundos).
// ?refresh=1     : vuelve a leer solo los días recientes y devuelve todo (unos segundos).
// ?fresh=1       : vuelve a leer TODAS las pestañas (tarda ~1 minuto) y rearma el cache.
function doGet(e) {
  const p = (e && e.parameter) || {};
  const modo = p.fresh ? 'completo' : (p.refresh ? 'recientes' : 'cache');
  const data = getBlotterData({ modo: modo });
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

// ─── CACHE POR DÍA ───────────────────────────────────────────────────────────
const CACHE_PREFIX = 'bm1_tab_';
const CACHE_TTL = 21600;        // 6 horas (máximo de CacheService); los triggers lo renuevan
const CACHE_MAX_VALOR = 90000;  // CacheService admite 100 KB por valor
const DIAS_RECIENTES = 3;       // se vuelven a leer los últimos 3 días y los futuros

// Pestañas de día: "30-12", "30/12" o con año: "30-12-26", "30/12/26", "30-12-2026"
const RE_HOJA_DIA = /^\s*(\d{1,2})([-\/])(\d{2})(?:\2(\d{4}|\d{2}))?\s*$/;

function esHojaDia(name) {
  return RE_HOJA_DIA.test(name);
}

function infoHoja(name) {
  const m = name.match(RE_HOJA_DIA);
  if (!m) return null;
  const now = new Date();
  const dia = parseInt(m[1]);
  const mes = parseInt(m[3]);
  let year;
  if (m[4]) {
    year = parseInt(m[4]);
    if (year < 100) year += 2000;
  } else {
    // Sin año en el nombre: un mes posterior al actual es del año pasado
    year = mes > now.getMonth() + 1 ? now.getFullYear() - 1 : now.getFullYear();
  }
  return { dia: dia, mes: mes, year: year, fecha: pad2(dia) + '/' + pad2(mes) + '/' + year, fechaDate: new Date(year, mes - 1, dia) };
}

function cacheLeer(claves) {
  const cache = CacheService.getScriptCache();
  const out = {};
  for (let i = 0; i < claves.length; i += 50) {
    const lote = cache.getAll(claves.slice(i, i + 50));
    Object.keys(lote).forEach(k => { out[k] = lote[k]; });
  }
  return out;
}

function cacheGuardar(valores) {
  const cache = CacheService.getScriptCache();
  const claves = Object.keys(valores).filter(k => valores[k].length <= CACHE_MAX_VALOR);
  for (let i = 0; i < claves.length; i += 50) {
    const lote = {};
    claves.slice(i, i + 50).forEach(k => { lote[k] = valores[k]; });
    try { cache.putAll(lote, CACHE_TTL); } catch (err) { /* si falla, ese día se vuelve a leer en la próxima */ }
  }
}

// modo 'cache'     : usa lo guardado y lee solo las pestañas que faltan
// modo 'recientes' : usa lo guardado salvo los días recientes, que se vuelven a leer
// modo 'completo'  : lee todo de nuevo
function getBlotterData(opts) {
  const modo = (opts && opts.modo) || 'completo';
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const hojas = ss.getSheets().filter(sh => esHojaDia(sh.getName()));
  const guardado = modo === 'completo' ? {} : cacheLeer(hojas.map(sh => CACHE_PREFIX + sh.getName()));
  const hoy = new Date(); hoy.setHours(0, 0, 0, 0);
  const limite = hoy.getTime() - DIAS_RECIENTES * 86400000;

  const result = [];
  const aGuardar = {};
  hojas.forEach(sheet => {
    const name = sheet.getName();
    const clave = CACHE_PREFIX + name;
    const info = infoHoja(name);
    const reciente = info.fechaDate.getTime() >= limite;
    let crudo = guardado[clave];
    const usarGuardado = crudo !== undefined && crudo !== null && modo !== 'completo' && !(modo === 'recientes' && reciente);
    let item;
    if (usarGuardado) {
      item = JSON.parse(crudo);
    } else {
      item = parsearHoja(sheet);
      crudo = JSON.stringify(item);
      aGuardar[clave] = crudo;
    }
    if (modo !== 'cache' && !aGuardar[clave]) aGuardar[clave] = crudo; // renueva la vigencia
    if (item) result.push(item);
  });
  cacheGuardar(aGuardar);

  result.sort((a, b) => {
    const [da, ma, ya] = a.fecha.split('/').map(Number);
    const [db, mb, yb] = b.fecha.split('/').map(Number);
    return new Date(ya, ma - 1, da) - new Date(yb, mb - 1, db);
  });
  return result;
}

// Lee UNA pestaña de día y devuelve {fecha, ops, totalDia, hb, comisionTotalBruta, posicion} o null si no tiene datos
function parsearHoja(sheet) {
  const info = infoHoja(sheet.getName());
  if (!info) return null;
  const fecha = info.fecha;
  const fechaDate = info.fechaDate;
  const HB_DESDE = new Date(2026, 3, 17);

  const data = sheet.getDataRange().getValues();
  if (data.length < 5) return null;

  // Leer comisión total bruta (col O fila 3)
  let comisionTotalBruta = 0;
  if (data.length >= 3) {
    for (let c = 0; c < data[2].length - 1; c++) {
      const label = normalizar(String(data[2][c]));
      if (label.includes('comision') || label.includes('comisión')) {
        const raw = data[2][c + 1];
        const val = parseFloat(String(raw).replace(/[^0-9.,-]/g, '').replace(',', '.')) || 0;
        if (val > 0) { comisionTotalBruta = val; break; }
      }
    }
    if (comisionTotalBruta === 0 && data[2].length >= 15) {
      const raw = data[2][14];
      comisionTotalBruta = parseFloat(String(raw).replace(/[^0-9.,-]/g, '').replace(',', '.')) || 0;
    }
  }

  // Buscar header
  let headerRow = -1;
  for (let i = 0; i < data.length; i++) {
    const row = data[i].map(h => normalizar(String(h)));
    if (row.includes('especie') && row.includes('vn') && row.includes('monto')) {
      headerRow = i; break;
    }
  }
  if (headerRow === -1) return null;

  const headers = data[headerRow].map(h => normalizar(String(h)));
  const idx = {
    mercado:   headers.indexOf('mercado'),
    op:        headers.indexOf('operacion'),
    especie:   headers.indexOf('especie'),
    moneda:    headers.indexOf('moneda'),
    precio:    headers.indexOf('precio'),
    vn:        headers.indexOf('vn'),
    monto:     headers.indexOf('monto'),
    comitente: headers.indexOf('comitente'),
    cliente:   headers.indexOf('cliente'),
    productor: headers.indexOf('productor'),
    plazo:     headers.indexOf('plazo'),
    pyl:       headers.findIndex(h => h.includes('pyl')),
  };
  const idxComProductor = headers.findIndex(h =>
    h.includes('productor $') || h.includes('productor$') ||
    (h.includes('productor') && h !== headers[idx.productor])
  );

  // Total día
  let totalDia = 0;
  for (let c = 0; c < data[0].length - 1; c++) {
    if (normalizar(String(data[0][c])) === 'total') {
      const val = parseFloat(String(data[0][c + 1]).replace(',', '.'));
      if (!isNaN(val)) { totalDia = val; break; }
    }
  }

  // Leer HOMEBROKER
  const hbRows = [];
  if (fechaDate >= HB_DESDE) {
    let enHB = false;
    const OTRAS_SECCIONES = ['pase', 'contado inmediato', 't+1', 'contado inmed'];
    for (let i = 0; i < data.length; i++) {
      const row = data[i];
      const celdas = row.filter(c => c !== '').length;
      const rowJoined = normalizar(row.join(''));
      if (rowJoined.includes('homebroker') && celdas <= 3) {
        enHB = true; continue;
      }
      if (enHB) {
        const esOtraSeccion = OTRAS_SECCIONES.some(s => rowJoined.includes(s)) && celdas <= 3;
        if (esOtraSeccion) { enHB = false; continue; }
      }
      if (!enHB) continue;
      const productor = String(row[12] || '').trim();
      const comTotal = parseFloat(String(row[14] || '0').replace(/[^0-9.,-]/g, '').replace(',', '.')) || 0;
      const pylMesa  = parseFloat(String(row[15] || '0').replace(/[^0-9.,-]/g, '').replace(',', '.')) || 0;
      const comProd  = parseFloat(String(row[16] || '0').replace(/[^0-9.,-]/g, '').replace(',', '.')) || 0;
      if (!comTotal && !pylMesa && !comProd) continue;
      hbRows.push([productor, comTotal, pylMesa, comProd]);
    }
  }

  // Posición de la cartera propia del día
  const posicion = leerPosicion(data);

  // Leer operaciones
  const SECCIONES = ['pase', 'contado inmediato', 't+1'];
  let seccionActual = 'pase';
  const rows = [];
  const finOps = posicion.inicio >= 0 ? posicion.inicio : data.length;

  for (let i = headerRow + 1; i < finOps; i++) {
    const row = data[i];
    for (const sec of SECCIONES) {
      if (normalizar(row.join('')).includes(sec) && row.filter(c => c !== '').length <= 3) {
        seccionActual = sec; break;
      }
    }
    const op = String(row[idx.op] || '').trim().toUpperCase();
    if (!op) continue;
    const especie = String(row[idx.especie] || '').trim();
    if (!especie) continue;
    const vnRaw = row[idx.vn];
    const montoRaw = row[idx.monto];
    const vn = parseFloat(String(vnRaw).replace(',', '.')) || 0;
    const monto = parseFloat(String(montoRaw).replace(',', '.')) || 0;
    if (vn === 0 && monto === 0) continue;
    if (String(vnRaw).includes('DIV') || String(montoRaw).includes('DIV')) continue;
    const precioRaw = row[idx.precio];
    const precio = typeof precioRaw === 'number'
      ? Math.round(precioRaw * 10000) / 10000
      : parseFloat(String(precioRaw || '0').replace(/[^0-9.,-]/g, '').replace(',', '.')) || 0;
    const pylMesa = idx.pyl >= 0
      ? (parseFloat(String(row[idx.pyl] || '0').replace(',', '.')) || 0) : 0;
    const comProductor = idxComProductor >= 0
      ? (parseFloat(String(row[idxComProductor] || '0').replace(',', '.')) || 0) : 0;

    rows.push([
      seccionActual,
      String(row[idx.mercado] || '').trim().toUpperCase(),
      String(row[idx.plazo] || '').trim() || (seccionActual === 't+1' ? '1' : '0'),
      op,
      especie.toUpperCase(),
      String(row[idx.moneda] || '').trim(),
      precio, vn, monto,
      String(row[idx.comitente] || '').trim(),
      String(row[idx.cliente] || '').trim(),
      idx.productor >= 0 ? String(row[idx.productor] || '').trim() : '',
      pylMesa, comProductor
    ]);
  }

  if (rows.length > 0 || hbRows.length > 0 || posicion.items.length > 0) {
    return {
      fecha: fecha,
      ops: rows,
      totalDia: totalDia,
      hb: hbRows,
      comisionTotalBruta: comisionTotalBruta,
      posicion: { mep: posicion.mep, canje: posicion.canje, items: posicion.items }
    };
  }
  return null;
}

// ─── DISPARADORES ────────────────────────────────────────────────────────────
// Se ejecuta sola cada 5 minutos: relee los días recientes y renueva el cache.
function actualizarCache() { getBlotterData({ modo: 'recientes' }); }

// Se ejecuta sola una vez al día: relee todas las pestañas.
function reconstruirCacheCompleto() { getBlotterData({ modo: 'completo' }); }

// EJECUTAR UNA SOLA VEZ A MANO (menú Ejecutar → instalarTriggers): crea los disparadores y llena el cache.
function instalarTriggers() {
  ScriptApp.getProjectTriggers().forEach(t => {
    const f = t.getHandlerFunction();
    if (f === 'actualizarCache' || f === 'reconstruirCacheCompleto') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('actualizarCache').timeBased().everyMinutes(5).create();
  ScriptApp.newTrigger('reconstruirCacheCompleto').timeBased().everyDays(1).atHour(4).create();
  reconstruirCacheCompleto();
}

// Al editar una pestaña de día se actualiza solo esa pestaña en el cache.
function onEdit(e) {
  try {
    const sheet = e.range.getSheet();
    const name = sheet.getName();
    if (!esHojaDia(name)) return;
    const clave = CACHE_PREFIX + name;
    const valores = {};
    valores[clave] = JSON.stringify(parsearHoja(sheet));
    cacheGuardar(valores);
  } catch (err) { /* el trigger de 5 minutos lo corrige */ }
}

// Mantener getBlotterJSON para compatibilidad (escribe en _blotter_json). Ya no se llama en cada edición.
function getBlotterJSON() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const data = getBlotterData({ modo: 'completo' });

  let outputSheet = ss.getSheetByName('_blotter_json');
  if (!outputSheet) outputSheet = ss.insertSheet('_blotter_json');
  outputSheet.clearContents();
  outputSheet.getRange('A1').setValue('fecha');
  outputSheet.getRange('B1').setValue('json');
  outputSheet.getRange('C1').setValue('totalDia');
  outputSheet.getRange('D1').setValue('actualizado');
  outputSheet.getRange('E1').setValue('homebroker');
  outputSheet.getRange('F1').setValue('comisionTotalBruta');

  data.forEach((d, i) => {
    const fila = i + 2;
    outputSheet.getRange(fila, 1).setValue(d.fecha);
    outputSheet.getRange(fila, 2).setValue(JSON.stringify(d.ops));
    outputSheet.getRange(fila, 3).setValue(d.totalDia);
    outputSheet.getRange(fila, 4).setValue(new Date().toLocaleString('es-AR'));
    outputSheet.getRange(fila, 5).setValue(JSON.stringify(d.hb));
    outputSheet.getRange(fila, 6).setValue(d.comisionTotalBruta);
  });
}

// Convierte un valor de celda a número (acepta números, "$492,097.35", "35.400%", "-$68,103.16")
function aNumero(v) {
  if (typeof v === 'number') return v;
  const sPct = String(v === null || v === undefined ? '' : v);
  if (sPct.indexOf('%') >= 0) return (parseFloat(sPct.replace(/[%,$\s]/g, '')) || 0) / 100;
  let c = sPct.replace(/[$\s"]/g, '').trim();
  if (!c) return 0;
  const hasComa = c.includes(','), hasPunto = c.includes('.');
  if (hasComa && hasPunto) {
    c = c.lastIndexOf('.') > c.lastIndexOf(',') ? c.replace(/,/g, '') : c.replace(/\./g, '').replace(',', '.');
  } else if (hasComa) {
    c = c.split(',').pop().length <= 2 ? c.replace(',', '.') : c.replace(/,/g, '');
  } else if (hasPunto) {
    if (c.split('.').pop().length > 2) c = c.replace(/\./g, '');
  }
  return parseFloat(c) || 0;
}

// Busca "POSICION CARTERA PROPIA" (con o sin "RESUMEN") y lee cada bloque: fila "Concepto" (encabezados) + fila siguiente (datos).
// MEP y canje del día: celdas sueltas "MEP" / "CANJE" con el valor al lado; si no están, se toman de "mep actual" y de la columna "canje".
function leerPosicion(data) {
  const res = { inicio: -1, mep: 0, canje: 0, items: [] };
  for (let i = 0; i < data.length; i++) {
    if (normalizar(data[i].join('')).includes('posicion cartera propia')) { res.inicio = i; break; }
  }
  if (res.inicio < 0) return res;
  let cab = null;
  let mepSuelto = 0, canjeSuelto = 0, mepBloque = 0, canjeBloque = 0;
  for (let i = res.inicio + 1; i < data.length; i++) {
    const row = data[i];
    const hdr = row.map(c => normalizar(String(c)).replace(/\s/g, ''));
    const cIdx = hdr.indexOf('concepto');
    if (cIdx >= 0) {
      cab = {
        c: cIdx,
        detalle: String(row[cIdx + 1] || '').trim(),
        monto: hdr.indexOf('montoactual'),
        resultado: hdr.indexOf('resultado'),
        mep: hdr.indexOf('mepactual'),
        canje: hdr.indexOf('canje')
      };
      continue;
    }
    for (let k = 0; k < hdr.length - 1; k++) {
      if (hdr[k] === 'mep' && !mepSuelto) mepSuelto = aNumero(row[k + 1]);
      if (hdr[k] === 'canje' && !canjeSuelto) canjeSuelto = aNumero(row[k + 1]);
    }
    if (!cab || cab.monto < 0) continue;
    const concepto = String(row[cab.c] || '').trim();
    if (!concepto) continue;
    if (cab.mep >= 0 && !mepBloque) mepBloque = aNumero(row[cab.mep]);
    if (cab.canje >= 0 && !canjeBloque) canjeBloque = aNumero(row[cab.canje]);
    const resRaw = cab.resultado >= 0 ? row[cab.resultado] : '';
    res.items.push({
      concepto: concepto,
      detalleLabel: cab.detalle,
      detalle: aNumero(row[cab.c + 1]),
      monto: aNumero(row[cab.monto]),
      resultado: (resRaw === '' || resRaw === null || resRaw === undefined) ? null : aNumero(resRaw)
    });
    cab = null;
  }
  res.mep = mepSuelto || mepBloque;
  res.canje = canjeSuelto || canjeBloque;
  return res;
}

function pad2(n) { return String(n).padStart(2, '0'); }

function normalizar(s) {
  return s.trim().toLowerCase()
    .normalize('NFD').replace(/[̀-ͯ]/g, '');
}

// ─── COPIA SEMANAL DE LA PLANILLA ────────────────────────────────────────────
// Cada lunes guarda una copia completa de esta planilla en la carpeta "Backups Blotter" de tu Drive.
// No borra nada: las copias se acumulan (podés borrar las viejas a mano cuando quieras).
const CARPETA_BACKUPS = 'Backups Blotter';

function copiaSemanal() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const archivo = DriveApp.getFileById(ss.getId());
  const carpetas = DriveApp.getFoldersByName(CARPETA_BACKUPS);
  const carpeta = carpetas.hasNext() ? carpetas.next() : DriveApp.createFolder(CARPETA_BACKUPS);
  const hoy = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const nombre = ss.getName() + ' - copia ' + hoy;
  if (carpeta.getFilesByName(nombre).hasNext()) return; // ya existe la de hoy
  archivo.makeCopy(nombre, carpeta);
}

// EJECUTAR UNA SOLA VEZ A MANO (menú Ejecutar → instalarCopiaSemanal): programa los lunes ~7 am y hace una copia ahora.
function instalarCopiaSemanal() {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'copiaSemanal') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('copiaSemanal').timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(7).create();
  copiaSemanal();
}
