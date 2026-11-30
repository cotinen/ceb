/**
 * ============================================================
 *  SISTEMA DE GESTIÓN DEPORTIVA – BÁSQUETBOL
 *  Base de datos: esta misma planilla de Google Sheets
 *  Archivo: Code.gs  (pegar completo en el editor de Apps Script)
 * ============================================================
 *  No es necesario modificar nada de este archivo.
 *  Todo se configura desde el módulo "Configuración" del sistema.
 */

// ---------- Estructura de la base de datos (una hoja por tabla) ----------
const TABLAS = {
  Config:      ['Clave', 'Valor'],
  Categorias:  ['ID', 'Nombre', 'Entrenador', 'Cuota', 'Orden', 'Activa'],
  Jugadores:   ['ID', 'Numero', 'Categoria', 'ApellidoPaterno', 'ApellidoMaterno', 'Nombres', 'RUT',
                'FechaNacimiento', 'Posicion', 'Talla', 'Telefono', 'Email', 'Apoderado', 'TelefonoApoderado',
                'FechaIngreso', 'Estado', 'Foto', 'Observaciones'],
  Asistencias: ['ID', 'Fecha', 'Categoria', 'Tipo', 'JugadorID', 'Estado'],
  Pagos:       ['ID', 'JugadorID', 'Anio', 'Mes', 'Estado', 'Monto', 'FechaPago', 'Medio', 'Observacion'],
  Partidos:    ['ID', 'Fecha', 'Hora', 'Categoria', 'Rival', 'Lugar', 'Condicion', 'Torneo',
                'PuntosPropios', 'PuntosRival', 'Estado'],
  Nominas:     ['ID', 'Nombre', 'Categoria', 'PartidoID', 'Fecha', 'Entrenador', 'Jugadores', 'Estado', 'Creada']
};

const CONFIG_INICIAL = {
  NombreClub: 'CEB Puerto Montt',
  Subtitulo: 'Gestión del club',
  NombreDocumentos: 'CEB - PUERTO MONTT',
  Ciudad: 'Puerto Montt',
  CuotaDefault: '20000',
  DiaVencimiento: '10',
  Logo: ''
};

const CATEGORIAS_INICIALES = [
  ['U9', '', '15000'], ['U11', '', '15000'], ['U13', '', '20000'],
  ['U15', '', '20000'], ['U17', '', '25000'], ['Adulto', '', '25000']
];

const CARPETA_EXPORT = 'Gestión Básquetbol – Exportaciones';
const MESES_CORTOS = ['E', 'F', 'M', 'A', 'M', 'J', 'J', 'A', 'S', 'O', 'N', 'D'];
const MESES = ['Enero', 'Febrero', 'Marzo', 'Abril', 'Mayo', 'Junio', 'Julio', 'Agosto',
               'Septiembre', 'Octubre', 'Noviembre', 'Diciembre'];

// ======================= APERTURA =======================

/** Abre el sistema como página web (cuando se publica como aplicación web). */
function doGet() {
  prepararHojas_();
  const cfg = leerConfig_();
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle(cfg.NombreClub || 'Gestión del club')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** Crea el menú "🏀 Club" en la planilla. */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('🏀 Club')
    .addItem('Abrir sistema', 'abrirSistema')
    .addItem('Preparar / reparar hojas', 'prepararHojas')
    .addToUi();
}

/** Abre el sistema en una ventana grande dentro de la planilla. */
function abrirSistema() {
  prepararHojas_();
  const html = HtmlService.createHtmlOutputFromFile('Index').setWidth(1400).setHeight(850);
  SpreadsheetApp.getUi().showModalDialog(html, leerConfig_().NombreClub || 'Gestión del club');
}

/** Opción del menú: crea las hojas que falten. */
function prepararHojas() {
  prepararHojas_();
  SpreadsheetApp.getUi().alert('✅ Listo. Las hojas de la base de datos están preparadas.');
}

// ======================= BASE DE DATOS =======================

function libro_() { return SpreadsheetApp.getActiveSpreadsheet(); }

function prepararHojas_() {
  const ss = libro_();
  Object.keys(TABLAS).forEach(function (nombre) {
    let sh = ss.getSheetByName(nombre);
    const cab = TABLAS[nombre];
    if (!sh) {
      sh = ss.insertSheet(nombre);
      sh.getRange(1, 1, 1, cab.length).setValues([cab]);
      sh.getRange(1, 1, 1, cab.length).setFontWeight('bold').setBackground('#1f3d2b').setFontColor('#ffffff');
      sh.setFrozenRows(1);
      sh.getRange(1, 1, sh.getMaxRows(), cab.length).setNumberFormat('@');
      if (nombre === 'Config') {
        const filas = Object.keys(CONFIG_INICIAL).map(function (k) { return [k, CONFIG_INICIAL[k]]; });
        sh.getRange(2, 1, filas.length, 2).setValues(filas);
      }
      if (nombre === 'Categorias') {
        const filas = CATEGORIAS_INICIALES.map(function (c, i) { return [nuevoId_(), c[0], c[1], c[2], String(i + 1), 'Sí']; });
        sh.getRange(2, 1, filas.length, cab.length).setValues(filas);
      }
    } else {
      // Agrega columnas nuevas si faltan (por actualizaciones futuras)
      const actuales = sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), 1)).getValues()[0];
      cab.forEach(function (c) {
        if (actuales.indexOf(c) === -1) {
          const col = sh.getLastColumn() + 1;
          sh.getRange(1, col).setValue(c).setFontWeight('bold').setBackground('#1f3d2b').setFontColor('#ffffff');
        }
      });
    }
  });
  // Elimina la "Hoja 1" vacía si existe
  ['Hoja 1', 'Sheet1', 'Hoja1'].forEach(function (n) {
    const h = ss.getSheetByName(n);
    if (h && ss.getSheets().length > 1 && h.getLastRow() === 0) ss.deleteSheet(h);
  });
}

function nuevoId_() { return Utilities.getUuid().replace(/-/g, '').slice(0, 10); }

function normalizar_(valor, clave) {
  if (valor instanceof Date) {
    const tz = Session.getScriptTimeZone();
    if (clave === 'Hora') return Utilities.formatDate(valor, tz, 'HH:mm');
    return Utilities.formatDate(valor, tz, 'yyyy-MM-dd');
  }
  return valor === null || valor === undefined ? '' : String(valor);
}

function leerTabla_(nombre) {
  const sh = libro_().getSheetByName(nombre);
  if (!sh || sh.getLastRow() < 2) return [];
  const datos = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues();
  const cab = datos.shift();
  return datos.filter(function (f) { return String(f[0]).trim() !== ''; }).map(function (f) {
    const o = {};
    cab.forEach(function (k, i) { if (k) o[k] = normalizar_(f[i], k); });
    return o;
  });
}

function cabeceras_(sh) {
  return sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
}

/** Inserta o actualiza una fila según su ID. */
function guardarFila_(nombre, obj) {
  const sh = libro_().getSheetByName(nombre);
  const cab = cabeceras_(sh);
  if (!obj.ID) obj.ID = nuevoId_();
  const fila = cab.map(function (k) { return obj[k] === undefined || obj[k] === null ? '' : String(obj[k]); });
  const ids = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().map(function (r) { return String(r[0]); }) : [];
  const pos = ids.indexOf(String(obj.ID));
  const nroFila = pos >= 0 ? pos + 2 : sh.getLastRow() + 1;
  if (pos >= 0) {
    // conserva valores de columnas que no vienen en el objeto
    const actual = sh.getRange(nroFila, 1, 1, cab.length).getValues()[0];
    cab.forEach(function (k, i) { if (obj[k] === undefined) fila[i] = normalizar_(actual[i], k); });
  }
  sh.getRange(nroFila, 1, 1, cab.length).setNumberFormat('@').setValues([fila]);
  return obj;
}

function borrarFila_(nombre, id) {
  const sh = libro_().getSheetByName(nombre);
  if (sh.getLastRow() < 2) return;
  const ids = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
  for (let i = ids.length - 1; i >= 0; i--) {
    if (String(ids[i][0]) === String(id)) sh.deleteRow(i + 2);
  }
}

/** Reescribe completa una tabla (para borrados masivos). */
function reescribirTabla_(nombre, filasObj) {
  const sh = libro_().getSheetByName(nombre);
  const cab = cabeceras_(sh);
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).clearContent();
  if (!filasObj.length) return;
  const filas = filasObj.map(function (o) { return cab.map(function (k) { return o[k] === undefined ? '' : String(o[k]); }); });
  sh.getRange(2, 1, filas.length, cab.length).setNumberFormat('@').setValues(filas);
}

function conBloqueo_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

function leerConfig_() {
  const cfg = {};
  leerTabla_('Config').forEach(function (f) { cfg[f.Clave] = f.Valor; });
  Object.keys(CONFIG_INICIAL).forEach(function (k) { if (cfg[k] === undefined) cfg[k] = CONFIG_INICIAL[k]; });
  return cfg;
}

// ======================= API (la usa la pantalla) =======================

function obtenerTodo() {
  prepararHojas_();
  return {
    config: leerConfig_(),
    categorias: leerTabla_('Categorias'),
    jugadores: leerTabla_('Jugadores'),
    asistencias: leerTabla_('Asistencias'),
    pagos: leerTabla_('Pagos'),
    partidos: leerTabla_('Partidos'),
    nominas: leerTabla_('Nominas'),
    hoy: Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd')
  };
}

// ---- Configuración ----
function guardarConfig(cambios) {
  return conBloqueo_(function () {
    const sh = libro_().getSheetByName('Config');
    const datos = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues() : [];
    Object.keys(cambios).forEach(function (k) {
      let valor = String(cambios[k] === null ? '' : cambios[k]);
      if (valor.length > 49000) throw new Error('La imagen del logo es demasiado grande. Usa una imagen más liviana.');
      const pos = datos.findIndex(function (f) { return f[0] === k; });
      if (pos >= 0) sh.getRange(pos + 2, 2).setNumberFormat('@').setValue(valor);
      else { sh.appendRow([k, '']); sh.getRange(sh.getLastRow(), 2).setNumberFormat('@').setValue(valor); datos.push([k, valor]); }
    });
    return obtenerTodo();
  });
}

// ---- Categorías ----
function guardarCategoria(cat) {
  return conBloqueo_(function () {
    if (!cat.Nombre) throw new Error('La categoría necesita un nombre.');
    const existentes = leerTabla_('Categorias');
    const repetida = existentes.find(function (c) { return c.Nombre.toLowerCase() === String(cat.Nombre).toLowerCase() && c.ID !== cat.ID; });
    if (repetida) throw new Error('Ya existe una categoría llamada ' + cat.Nombre + '.');
    const anterior = existentes.find(function (c) { return c.ID === cat.ID; });
    guardarFila_('Categorias', cat);
    // Si cambió el nombre, se actualiza en todas las tablas
    if (anterior && anterior.Nombre !== cat.Nombre) {
      ['Jugadores', 'Asistencias', 'Partidos', 'Nominas'].forEach(function (t) {
        const filas = leerTabla_(t);
        let cambio = false;
        filas.forEach(function (f) { if (f.Categoria === anterior.Nombre) { f.Categoria = cat.Nombre; cambio = true; } });
        if (cambio) reescribirTabla_(t, filas);
      });
    }
    return obtenerTodo();
  });
}

function eliminarCategoria(id) {
  return conBloqueo_(function () {
    const cat = leerTabla_('Categorias').find(function (c) { return c.ID === id; });
    if (!cat) return obtenerTodo();
    const n = leerTabla_('Jugadores').filter(function (j) { return j.Categoria === cat.Nombre; }).length;
    if (n > 0) throw new Error('No se puede eliminar: la categoría ' + cat.Nombre + ' tiene ' + n + ' jugador(es). Muévelos a otra categoría o desactívala.');
    borrarFila_('Categorias', id);
    return obtenerTodo();
  });
}

// ---- Jugadores ----
function guardarJugador(j) {
  return conBloqueo_(function () {
    if (!j.Nombres || !j.ApellidoPaterno) throw new Error('Nombre y apellido paterno son obligatorios.');
    if (j.Foto && j.Foto.length > 49000) throw new Error('La foto es demasiado grande. Intenta con otra imagen.');
    if (!j.Estado) j.Estado = 'Activo';
    if (!j.FechaIngreso) j.FechaIngreso = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
    guardarFila_('Jugadores', j);
    return obtenerTodo();
  });
}

function eliminarJugador(id) {
  return conBloqueo_(function () {
    borrarFila_('Jugadores', id);
    reescribirTabla_('Pagos', leerTabla_('Pagos').filter(function (p) { return p.JugadorID !== id; }));
    reescribirTabla_('Asistencias', leerTabla_('Asistencias').filter(function (a) { return a.JugadorID !== id; }));
    return obtenerTodo();
  });
}

// ---- Asistencias ----
function guardarAsistencia(fecha, categoria, tipo, registros) {
  return conBloqueo_(function () {
    const resto = leerTabla_('Asistencias').filter(function (a) { return !(a.Fecha === fecha && a.Categoria === categoria); });
    registros.forEach(function (r) {
      resto.push({ ID: nuevoId_(), Fecha: fecha, Categoria: categoria, Tipo: tipo, JugadorID: r.JugadorID, Estado: r.Estado });
    });
    reescribirTabla_('Asistencias', resto);
    return obtenerTodo();
  });
}

// ---- Pagos ----
/** Estado: 'Pagado', 'Liberado' o '' (vacío = queda pendiente). */
function guardarPago(p) {
  return conBloqueo_(function () {
    const pagos = leerTabla_('Pagos');
    const existe = pagos.find(function (x) { return x.JugadorID === p.JugadorID && String(x.Anio) === String(p.Anio) && String(x.Mes) === String(p.Mes); });
    if (!p.Estado) {
      if (existe) borrarFila_('Pagos', existe.ID);
    } else {
      p.ID = existe ? existe.ID : nuevoId_();
      guardarFila_('Pagos', p);
    }
    return obtenerTodo();
  });
}

// ---- Partidos ----
function guardarPartido(p) {
  return conBloqueo_(function () {
    if (!p.Fecha || !p.Rival) throw new Error('Fecha y rival son obligatorios.');
    if (!p.Estado) p.Estado = 'Programado';
    guardarFila_('Partidos', p);
    return obtenerTodo();
  });
}

function eliminarPartido(id) {
  return conBloqueo_(function () { borrarFila_('Partidos', id); return obtenerTodo(); });
}

// ---- Nóminas ----
function guardarNomina(n) {
  return conBloqueo_(function () {
    if (!n.Categoria) throw new Error('La nómina necesita una categoría.');
    if (typeof n.Jugadores !== 'string') n.Jugadores = JSON.stringify(n.Jugadores || []);
    const lista = JSON.parse(n.Jugadores);
    n.Estado = lista.length > 0 && lista.every(function (x) { return x.conf; }) ? 'Confirmada' : 'Borrador';
    if (!n.Creada) n.Creada = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
    guardarFila_('Nominas', n);
    return obtenerTodo();
  });
}

function eliminarNomina(id) {
  return conBloqueo_(function () { borrarFila_('Nominas', id); return obtenerTodo(); });
}

// ======================= EXPORTACIONES =======================

function carpetaExport_() {
  const it = DriveApp.getFoldersByName(CARPETA_EXPORT);
  return it.hasNext() ? it.next() : DriveApp.createFolder(CARPETA_EXPORT);
}

function entregar_(blob) {
  const archivo = carpetaExport_().createFile(blob);
  return { nombre: blob.getName(), base64: Utilities.base64Encode(blob.getBytes()), mime: blob.getContentType(), url: archivo.getUrl() };
}

function esc_(t) {
  return String(t || '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

/** Nómina en PDF con el formato oficial del club. */
function exportarNominaPdf(id) {
  const cfg = leerConfig_();
  const n = leerTabla_('Nominas').find(function (x) { return x.ID === id; });
  if (!n) throw new Error('No se encontró la nómina.');
  const lista = JSON.parse(n.Jugadores || '[]');
  if (!lista.length || !lista.every(function (x) { return x.conf; })) {
    throw new Error('Todos los jugadores deben estar confirmados antes de exportar.');
  }
  const jug = leerTabla_('Jugadores');
  const filas = lista.map(function (x) { return jug.find(function (j) { return j.ID === x.id; }); })
    .filter(Boolean)
    .sort(function (a, b) { return (Number(a.Numero) || 999) - (Number(b.Numero) || 999); });

  const html = htmlNomina_(cfg, n, filas);
  const nombre = 'Nomina ' + n.Categoria + ' ' + (n.Nombre || '') + ' ' + (n.Fecha || '') + '.pdf';
  const blob = Utilities.newBlob(html, 'text/html', 'nomina.html').getAs('application/pdf').setName(nombre.replace(/\s+/g, ' ').trim());
  return entregar_(blob);
}

function htmlNomina_(cfg, n, filas) {
  const logo = cfg.Logo ? '<img src="' + cfg.Logo + '" style="width:70px;height:70px;object-fit:contain">' : '';
  let cuerpo = '';
  filas.forEach(function (j) {
    cuerpo += '<tr><td style="text-align:center;font-weight:bold">' + esc_(j.Numero) + '</td>' +
      '<td>' + esc_(j.Nombres) + '</td>' +
      '<td>' + esc_((j.ApellidoPaterno + ' ' + (j.ApellidoMaterno || '')).trim()) + '</td>' +
      '<td>' + esc_(j.RUT) + '</td></tr>';
  });
  return '<html><head><meta charset="utf-8"><style>' +
    'body{font-family:Arial,Helvetica,sans-serif;font-size:11px;color:#000;margin:20px 30px}' +
    'table{border-collapse:collapse}' +
    '.grid{width:100%;margin-top:18px}' +
    '.grid th{background:#e6e6e6;border:1px solid #000;padding:6px;font-size:10px}' +
    '.grid td{border:1px solid #000;padding:6px;font-size:11px}' +
    '.lbl{font-weight:bold;font-size:10px}' +
    '.caja{border:1px solid #000;padding:6px;font-size:11px}' +
    '</style></head><body>' +
    '<table style="width:100%"><tr><td style="width:90px">' + logo + '</td>' +
    '<td style="text-align:center;font-size:15px;font-weight:bold">Listado de Jugadores ' + esc_(cfg.NombreDocumentos || cfg.NombreClub) + '</td>' +
    '<td style="width:90px"></td></tr></table>' +
    '<table style="margin-top:22px"><tr><td class="lbl" style="width:95px">CATEGORIA</td>' +
    '<td class="caja" style="width:210px">' + esc_(n.Categoria) + '</td></tr></table>' +
    '<table class="grid"><tr><th style="width:45px">N°</th><th>NOMBRE</th><th>APELLIDO</th><th style="width:130px">RUT</th></tr>' +
    cuerpo + '</table>' +
    '<table style="width:100%;margin-top:22px"><tr><td class="lbl" style="width:40%;text-align:right;padding-right:10px">ENTRENADOR</td>' +
    '<td class="caja">' + esc_(n.Entrenador) + '</td></tr></table>' +
    '</body></html>';
}

/** Calcula el símbolo de pago de un jugador en un mes: ✓ pagado, ✗ pendiente, L liberado, '' no aplica. */
function simboloPago_(j, anio, mes, pagos, hoy) {
  const p = pagos.find(function (x) { return x.JugadorID === j.ID && Number(x.Anio) === anio && Number(x.Mes) === mes; });
  if (p) return p.Estado === 'Liberado' ? 'L' : '✓';
  const ing = String(j.FechaIngreso || '').split('-');
  if (ing.length >= 2) {
    const ia = Number(ing[0]), im = Number(ing[1]);
    if (anio < ia || (anio === ia && mes < im)) return '';
  }
  if (j.Estado === 'Inactivo') return '';
  const ha = hoy.getFullYear(), hm = hoy.getMonth() + 1;
  if (anio < ha || (anio === ha && mes <= hm)) return '✗';
  return '';
}

/** Arma una planilla temporal con el cuadro de pagos y la exporta como Excel o PDF. */
function exportarPagos(anio, categoria, formato) {
  anio = Number(anio);
  const cfg = leerConfig_();
  const pagos = leerTabla_('Pagos');
  const cats = leerTabla_('Categorias');
  const orden = {}; cats.forEach(function (c) { orden[c.Nombre] = Number(c.Orden) || 99; });
  const hoy = new Date();
  let jug = leerTabla_('Jugadores').filter(function (j) {
    if (categoria && categoria !== 'Todas' && j.Categoria !== categoria) return false;
    if (j.Estado === 'Inactivo') return pagos.some(function (p) { return p.JugadorID === j.ID && Number(p.Anio) === anio; });
    return true;
  });
  jug.sort(function (a, b) {
    return (orden[a.Categoria] || 99) - (orden[b.Categoria] || 99) ||
      a.ApellidoPaterno.localeCompare(b.ApellidoPaterno) || a.Nombres.localeCompare(b.Nombres);
  });

  const tmp = SpreadsheetApp.create('tmp_pagos_' + Date.now());
  try {
    const sh = tmp.getSheets()[0];
    sh.setName('Pagos ' + anio);
    const nCols = 5 + 12 + 2;
    sh.getRange(1, 1).setValue((cfg.NombreClub || '') + ' — Control de pagos ' + anio +
      (categoria && categoria !== 'Todas' ? ' — ' + categoria : ''));
    sh.getRange(1, 1, 1, nCols).merge().setFontSize(13).setFontWeight('bold').setHorizontalAlignment('center');
    sh.getRange(2, 6).setValue(String(anio));
    sh.getRange(2, 6, 1, 12).merge().setBackground('#ff3fa4').setFontColor('#ffffff').setFontWeight('bold').setHorizontalAlignment('center');

    const cab = ['N°', 'SERIE', 'APELLIDO P.', 'APELLIDO M.', 'NOMBRES'].concat(MESES_CORTOS).concat(['PAGADOS', 'PENDIENTES']);
    const filas = [cab];
    const fondos = [cab.map(function () { return '#d9d9d9'; })];
    const colores = [cab.map(function () { return '#000000'; })];
    jug.forEach(function (j, i) {
      const fila = [String(i + 1), j.Categoria, j.ApellidoPaterno, j.ApellidoMaterno || '', j.Nombres];
      const f = ['#ffffff', '#ffffff', '#ffffff', '#ffffff', '#ffffff'];
      const c = ['#000000', '#000000', '#000000', '#000000', '#000000'];
      let pag = 0, pen = 0;
      for (let m = 1; m <= 12; m++) {
        const s = simboloPago_(j, anio, m, pagos, hoy);
        fila.push(s);
        if (s === '✓') { pag++; f.push('#92d050'); c.push('#1e5b0f'); }
        else if (s === '✗') { pen++; f.push('#ffc7ce'); c.push('#c00000'); }
        else if (s === 'L') { f.push('#ffff00'); c.push('#000000'); }
        else { f.push('#ffffff'); c.push('#000000'); }
      }
      fila.push(String(pag), String(pen));
      f.push('#e2efda', pen ? '#ffc7ce' : '#e2efda');
      c.push('#000000', pen ? '#c00000' : '#000000');
      filas.push(fila); fondos.push(f); colores.push(c);
    });
    const rango = sh.getRange(3, 1, filas.length, nCols);
    rango.setNumberFormat('@').setValues(filas).setBackgrounds(fondos).setFontColors(colores)
      .setBorder(true, true, true, true, true, true, '#000000', SpreadsheetApp.BorderStyle.SOLID)
      .setFontFamily('Calibri').setFontSize(10).setVerticalAlignment('middle');
    sh.getRange(3, 1, 1, nCols).setFontWeight('bold').setHorizontalAlignment('center');
    sh.getRange(4, 6, Math.max(filas.length - 1, 1), 12).setHorizontalAlignment('center').setFontWeight('bold').setFontSize(11);
    sh.getRange(3, 1, filas.length, 2).setHorizontalAlignment('center');
    sh.getRange(3, 18, filas.length, 2).setHorizontalAlignment('center');
    sh.setColumnWidth(1, 32); sh.setColumnWidth(2, 55); sh.setColumnWidths(3, 2, 95); sh.setColumnWidth(5, 150);
    sh.setColumnWidths(6, 12, 26); sh.setColumnWidths(18, 2, 75);
    sh.setFrozenRows(3);

    const ley = filas.length + 5;
    sh.getRange(ley, 3, 1, 6).setValues([['Simbología:', '✓', 'Pagado', '✗', 'Pendiente', 'L = Liberado']]);
    sh.getRange(ley, 4).setBackground('#92d050').setHorizontalAlignment('center');
    sh.getRange(ley, 6).setBackground('#ffc7ce').setFontColor('#c00000').setHorizontalAlignment('center');
    sh.getRange(ley, 3).setFontWeight('bold');
    sh.getRange(ley + 1, 3).setValue('Generado el ' + Utilities.formatDate(hoy, Session.getScriptTimeZone(), 'dd-MM-yyyy HH:mm'))
      .setFontColor('#777777').setFontSize(9);
    SpreadsheetApp.flush();

    let url = 'https://docs.google.com/spreadsheets/d/' + tmp.getId() + '/export?';
    let nombre = 'Pagos ' + anio + (categoria && categoria !== 'Todas' ? ' ' + categoria : '');
    if (formato === 'pdf') {
      url += 'format=pdf&size=A4&portrait=false&fitw=true&gridlines=false&sheetnames=false&printtitle=false' +
        '&pagenumbers=false&top_margin=0.4&bottom_margin=0.4&left_margin=0.4&right_margin=0.4&gid=' + sh.getSheetId();
      nombre += '.pdf';
    } else {
      url += 'format=xlsx';
      nombre += '.xlsx';
    }
    const resp = UrlFetchApp.fetch(url, { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() } });
    return entregar_(resp.getBlob().setName(nombre));
  } finally {
    DriveApp.getFileById(tmp.getId()).setTrashed(true);
  }
}

/** Respaldo completo de la base de datos en Excel (una hoja por tabla). */
function exportarRespaldo() {
  const tz = Session.getScriptTimeZone();
  const ahora = new Date();
  const jugadores = leerTabla_('Jugadores');
  const nombreJug = {};
  jugadores.forEach(function (j) { nombreJug[j.ID] = (j.Nombres + ' ' + j.ApellidoPaterno + ' ' + (j.ApellidoMaterno || '')).trim(); });
  const tmp = SpreadsheetApp.create('tmp_respaldo_' + Date.now());
  try {
    const hojas = [];
    Object.keys(TABLAS).forEach(function (t, i) {
      const sh = i === 0 ? tmp.getSheets()[0] : tmp.insertSheet();
      sh.setName(t);
      let cab = TABLAS[t].slice();
      let filas = leerTabla_(t);
      if (t === 'Config') filas = filas.map(function (f) { return f.Clave === 'Logo' ? { Clave: 'Logo', Valor: f.Valor ? '(imagen guardada en el sistema)' : '' } : f; });
      if (t === 'Jugadores') filas = filas.map(function (f) { const c = Object.assign({}, f); c.Foto = f.Foto ? 'Sí' : 'No'; return c; });
      if (t === 'Asistencias' || t === 'Pagos') { cab.splice(cab.indexOf('JugadorID') + 1, 0, 'Jugador'); filas.forEach(function (f) { f.Jugador = nombreJug[f.JugadorID] || ''; }); }
      if (t === 'Nominas') {
        cab.splice(cab.indexOf('Jugadores') + 1, 0, 'Convocados');
        filas.forEach(function (f) { let l = []; try { l = JSON.parse(f.Jugadores || '[]'); } catch (e) {}
          f.Convocados = l.map(function (x) { return (nombreJug[x.id] || x.id) + (x.conf ? ' ✓' : ' (por confirmar)'); }).join(', '); });
      }
      const datos = [cab].concat(filas.map(function (f) { return cab.map(function (k) { const v = f[k] === undefined ? '' : String(f[k]); return v.length > 30000 ? v.slice(0, 30000) : v; }); }));
      sh.getRange(1, 1, datos.length, cab.length).setNumberFormat('@').setValues(datos);
      sh.getRange(1, 1, 1, cab.length).setFontWeight('bold').setBackground('#1f3d2b').setFontColor('#ffffff');
      sh.setFrozenRows(1);
      sh.autoResizeColumns(1, cab.length);
      hojas.push(t + ': ' + filas.length);
    });
    SpreadsheetApp.flush();
    const url = 'https://docs.google.com/spreadsheets/d/' + tmp.getId() + '/export?format=xlsx';
    const resp = UrlFetchApp.fetch(url, { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() } });
    const nombre = 'Respaldo ' + (leerConfig_().NombreClub || 'club') + ' ' + Utilities.formatDate(ahora, tz, 'yyyy-MM-dd HH.mm') + '.xlsx';
    const r = entregar_(resp.getBlob().setName(nombre));
    r.resumen = hojas;
    return r;
  } finally {
    DriveApp.getFileById(tmp.getId()).setTrashed(true);
  }
}

/** Ejecuta esta función una vez desde el editor para dar los permisos. */
function autorizar() {
  prepararHojas_();
  DriveApp.getRootFolder();
  UrlFetchApp.fetch('https://www.google.com', { muteHttpExceptions: true });
  Logger.log('Permisos OK');
}
