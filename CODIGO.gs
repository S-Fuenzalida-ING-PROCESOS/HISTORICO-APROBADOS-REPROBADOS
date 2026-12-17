/* =========================================================================
 *  APROBADOS Y REPROBADOS — MOTOR v2 (arquitectura de carpeta)
 *  Pegar este archivo completo en Extensiones → Apps Script del archivo MOTOR.
 *  En la primera ejecución crea las hojas de entrada que falten y la hoja INSTRUCCIONES.
 *  Recomendado: activar el servicio avanzado «Google Sheets API» (formato más rápido).
 * ========================================================================= */

/* ========================================================================= */
/*  MOTOR v2 — Lectura desde carpeta de Drive                                */
/* ========================================================================= */
/*
 *  Arquitectura:
 *    Carpeta de Drive (ID en CONFIG)
 *      ├── UG206 - Porcentaje de Aprobados y Reprobados   (Google Sheets, consolidado
 *      │     con todos los periodos; también acepta varios archivos, p. ej. uno por periodo)
 *      └── CONSOLIDADO_CATÁLOGOS_Y_HOMOLOGACIONES          (Google Sheets)
 *
 *    Tipos de periodo (CONFIG): regulares 10/20, verano 65, invierno 18.
 *    Cada tipo tiene su propia vista: CURSOS_REGULAR, CURSOS_VERANO, CURSOS_INVIERNO.
 *
 *    Archivo MOTOR (este archivo, con el código):
 *      CONFIG, NRC (Consolidado NRC), AREAS, NO_EQUIVALENTES,
 *      EQUIVALENCIAS_MANUALES, EXCEPCIONES                 ← entradas
 *      ARCHIVOS, EQUIVALENCIAS, CONFLICTOS, MAESTRO,
 *      BASE_CALCULADA, RESULTADOS, CURSOS_REGULAR,
 *      CURSOS_VERANO, CURSOS_INVIERNO, REVISION,
 *      CODIGOS_SIN_HOMOLOGACION, LOG                       ← salidas
 *
 *  Menú «Aprobados/Reprobados v2 → Actualizar todo».
 */

var H2 = {
  CONFIG: 'CONFIG', NRC: 'NRC', NOEQ: 'NO_EQUIVALENTES', MAN: 'EQUIVALENCIAS_MANUALES', EXCEP: 'EXCEPCIONES',
  ARCH: 'ARCHIVOS', EQUIV: 'EQUIVALENCIAS', CONF: 'CONFLICTOS', MAESTRO: 'MAESTRO',
  BASE: 'BASE_CALCULADA', RES: 'RESULTADOS', REV: 'REVISION', FUERA: 'CODIGOS_SIN_HOMOLOGACION', LOG: 'LOG',
  INSTR: 'INSTRUCCIONES'
};

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Aprobados/Reprobados v2')
    .addItem('Actualizar todo', 'actualizarTodoV2')
    .addItem('Solo derivar equivalencias (sin calcular tasas)', 'soloEquivalencias')
    .addSeparator()
    .addItem('Convertir Excel de la carpeta a Google Sheets', 'convertirExcelsEnCarpeta')
    .addItem('Regenerar hoja INSTRUCCIONES', 'regenerarInstrucciones')
    .addToUi();
  try { asegurarEstructura_(SpreadsheetApp.getActive()); } catch (e) { /* sin permisos en apertura: se crea al ejecutar */ }
}

/* ---------------- CONFIG ---------------- */

function leerConfigV2_(ss) {
  var m = ss.getSheetByName(H2.CONFIG).getDataRange().getValues();
  var c = {};
  m.forEach(function (f) { if (txt_(f[0])) c[headerKey_(f[0])] = f[1]; });
  function lista(v, def) { return txt_(v || def).split(/\s*[,;]\s*/).filter(String); }
  var carpeta = txt_(c['ID CARPETA']);
  var mUrl = carpeta.match(/folders\/([A-Za-z0-9_-]+)/);
  if (mUrl) carpeta = mUrl[1];
  return {
    carpeta: carpeta,
    patronUG206: txt_(c['PATRON ARCHIVOS UG206'] || 'UG206').toUpperCase(),
    patronCatalogo: txt_(c['PATRON ARCHIVO CATALOGOS'] || 'CATALOGOS').toUpperCase(),
    planReferencia: txt_(c['PLAN DE REFERENCIA'] || 'CATALOGO PE2026'),
    planSiguiente: txt_(c['PLAN SIGUIENTE'] || 'CATALOGO PE2027'),
    catalogosHistoricos: lista(c['CATALOGOS HISTORICOS'], 'CATALOGO OLD'),
    hojasHomologacion: lista(c['HOJAS DE HOMOLOGACION'], 'ICC, IOC, ICA, ICE, ICI, ICQ'),
    periodoInicio: normPeriodo_(c['PERIODO INICIO'] || '201610'),
    vistas: [
      { nombre: 'REGULAR', hoja: 'CURSOS_REGULAR', sufijos: sufijos_(c['PERIODOS REGULARES'], '10 20') },
      { nombre: 'VERANO', hoja: 'CURSOS_VERANO', sufijos: sufijos_(c['PERIODOS VERANO'], '65') },
      { nombre: 'INVIERNO', hoja: 'CURSOS_INVIERNO', sufijos: sufijos_(c['PERIODOS INVIERNO'], '18') }
    ].filter(function (v) { return v.sufijos.length; }),
    escuela: txt_(c['ESCUELAS CONSOLIDADO'] || 'IN AN'),
    periodosRevision: num_(c['PERIODOS A REVISAR']) || 1,
    patronElectivos: txt_(c['PATRON CODIGOS ELECTIVOS']) || '^[A-Z]{3}0\\d{3}$'
  };
}

function sufijos_(v, def) {
  return txt_(v === '' || v === undefined || v === null ? def : v).split(/[^0-9]+/).filter(function (x) { return /^\d\d$/.test(x); });
}

function sinTildes_(s) { return txt_(s).toUpperCase().normalize('NFD').replace(/[\u0300-\u036f]/g, ''); }

/* ---------------- Lectura de la carpeta ---------------- */

/**
 * Devuelve {ug206: [objetos], catalogo: {hojas}, archivos: [[...]], alertas: [[...]]}
 * Las funciones de acceso a Drive se inyectan para poder probar fuera de Google.
 */
function leerCarpeta_(cfg, drive) {
  var archivos = drive.listar(cfg.carpeta);
  var filasArch = [], alertas = [];
  var ugPorClave = {};     // clave -> {fila, archivo, fecha}
  var catalogo = null, nombreCat = '';

  archivos.forEach(function (a) {
    var n = sinTildes_(a.nombre);
    var esUG = n.indexOf(cfg.patronUG206) >= 0;
    var esCat = n.indexOf(sinTildes_(cfg.patronCatalogo)) >= 0;
    if (!esUG && !esCat) return;
    if (!a.esGoogleSheets) {
      filasArch.push([a.nombre, a.tipo, '', 0, a.fecha, 'NO LEÍDO: no es Google Sheets (use «Convertir Excel…»)', a.url]);
      alertas.push(['ARCHIVO_NO_CONVERTIDO', '', '', '', '', 'El archivo ' + a.nombre + ' no es Google Sheets y no se leyó', '']);
      return;
    }
    if (esCat) {
      if (catalogo) {
        alertas.push(['CATALOGO_DUPLICADO', '', '', '', '', 'Hay más de un archivo de catálogos; se usó ' + nombreCat, a.nombre]);
        return;
      }
      catalogo = drive.leerCatalogo(a.id, [cfg.planReferencia, cfg.planSiguiente].concat(cfg.catalogosHistoricos), cfg.hojasHomologacion);
      nombreCat = a.nombre;
      filasArch.push([a.nombre, 'CATALOGO', Object.keys(catalogo).join(', '), '', a.fecha, 'OK', a.url]);
      return;
    }
    // UG206
    var matriz = drive.leerPrimeraHojaConDatos(a.id, ['PERIODO', 'NRC', 'APROBADOS']);
    var objs;
    try {
      objs = tablaAObjetos_(matriz, ALIAS.UG206, ['PERIODO', 'NRC', 'MATERIA', 'CURSO', 'APROBADOS', 'REPROBADOS'], a.nombre);
    } catch (e) {
      filasArch.push([a.nombre, 'UG206', '', 0, a.fecha, 'ERROR: ' + e.message, a.url]);
      alertas.push(['ARCHIVO_UG206_ILEGIBLE', '', '', '', '', e.message, a.nombre]);
      return;
    }
    var periodos = {};
    objs.forEach(function (o) {
      var per = normPeriodo_(o.PERIODO);
      periodos[per] = (periodos[per] || 0) + 1;
      var clave = per + '|' + normNRC_(o.NRC) + '|' + normCodigo_(txt_(o.MATERIA) + normCurso_(o.CURSO));
      var previo = ugPorClave[clave];
      if (previo && previo.archivo === a.nombre) { previo.filas.push(o); return; }   // filas repetidas dentro del mismo reporte (p. ej. SG001)
      if (previo) {
        alertas.push(['DUPLICADO_ENTRE_ARCHIVOS', per, normNRC_(o.NRC), normCodigo_(txt_(o.MATERIA) + normCurso_(o.CURSO)), '',
          'La sección aparece en ' + previo.archivo + ' y en ' + a.nombre + '; se usa la del archivo modificado más recientemente', '']);
        if (a.fecha <= previo.fecha) return;
      }
      ugPorClave[clave] = { filas: [o], archivo: a.nombre, fecha: a.fecha };
    });
    var lp = Object.keys(periodos).sort();
    // Si el nombre trae periodos (p. ej. «…201610-202620» o «UG206_202610»), se verifica que los datos calcen
    var enNombre = (a.nombre.match(/20\d{4}/g) || []).sort();
    var estado = 'OK';
    if (enNombre.length && lp.length) {
      var desde = enNombre[0], hasta = enNombre[enNombre.length - 1];
      var fuera = lp.filter(function (p) { return p < desde || p > hasta; });
      var faltaExtremo = lp[0] !== desde || lp[lp.length - 1] !== hasta;
      if (fuera.length || faltaExtremo) {
        estado = 'REVISAR: el nombre indica ' + (desde === hasta ? desde : desde + '–' + hasta) +
          ' pero los datos van de ' + lp[0] + ' a ' + lp[lp.length - 1];
        alertas.push(['PERIODO_NO_COINCIDE_CON_NOMBRE', lp[0] + '–' + lp[lp.length - 1], '', '', '', estado, a.nombre]);
      }
    }
    filasArch.push([a.nombre, 'UG206', lp.join(', '), objs.length, a.fecha, estado, a.url]);
  });

  var nUG = filasArch.filter(function (f) { return f[1] === 'UG206'; }).length;
  if (nUG > 1) alertas.push(['VARIOS_ARCHIVOS_UG206', '', '', '', '',
    'Hay ' + nUG + ' archivos UG206 en la carpeta. Si uno es el consolidado, deje solo ese para evitar datos antiguos', '']);
  if (!catalogo) throw new Error('No se encontró en la carpeta un archivo de catálogos (nombre con «' + cfg.patronCatalogo + '»).');
  var ug = [];
  Object.keys(ugPorClave).forEach(function (k) { ug = ug.concat(ugPorClave[k].filas); });
  filasArch.sort(function (x, y) { return x[0] < y[0] ? -1 : 1; });
  return { ug206: ug, catalogo: catalogo, archivos: filasArch, alertas: alertas };
}

/* Implementación real de acceso a Drive */
var DRIVE_REAL = {
  listar: function (idCarpeta) {
    if (!idCarpeta) throw new Error('Falta «ID CARPETA» en CONFIG.');
    var it = DriveApp.getFolderById(idCarpeta).getFiles();
    var out = [];
    while (it.hasNext()) {
      var f = it.next();
      out.push({ id: f.getId(), nombre: f.getName(), tipo: f.getMimeType(),
        esGoogleSheets: f.getMimeType() === MimeType.GOOGLE_SHEETS, fecha: f.getLastUpdated(), url: f.getUrl() });
    }
    return out;
  },
  leerPrimeraHojaConDatos: function (id, requeridos) {
    var hojas = SpreadsheetApp.openById(id).getSheets();
    for (var i = 0; i < hojas.length; i++) {
      var v = hojas[i].getDataRange().getValues();
      var cab = v.slice(0, 30).map(function (f) { return f.map(headerKey_).join('|'); }).join('\n');
      if (requeridos.every(function (r) { return cab.indexOf(r) >= 0; })) return v;
    }
    return hojas[0].getDataRange().getValues();
  },
  leerCatalogo: function (id, hojasCatalogo, hojasHomol) {
    var ss = SpreadsheetApp.openById(id);
    var out = {};
    hojasCatalogo.concat(hojasHomol).forEach(function (n) {
      var sh = ss.getSheetByName(n);
      if (!sh) return;
      var nf = sh.getLastRow(), nc = Math.min(sh.getLastColumn(), 40);   // los catálogos traen miles de columnas vacías
      if (nf < 1 || nc < 1) return;
      out[n] = sh.getRange(1, 1, nf, nc).getValues();
    });
    return out;
  }
};

/* ---------------- Ejecución ---------------- */

function leerTabla_(ss, nombre, alias, req) {
  var sh = ss.getSheetByName(nombre);
  if (!sh || sh.getLastRow() < 1) return [];
  return tablaAObjetos_(sh.getDataRange().getValues(), alias, req, nombre);
}

function leerNoEquivalentes_(ss) {
  var sh = ss.getSheetByName(H2.NOEQ);
  if (!sh) return [];
  return sh.getDataRange().getValues().slice(1).filter(function (f) { return txt_(f[0]) && txt_(f[1]); });
}

function prepararEntradas_(ss, drive) {
  var cfg = leerConfigV2_(ss);
  var carpeta = leerCarpeta_(cfg, drive);
  var noEq = leerNoEquivalentes_(ss);
  var manuales = leerTabla_(ss, H2.MAN, { ORIGEN: ['CODIGO_ORIGEN'], VIGENTE: ['CODIGO_VIGENTE'], OBS: ['OBSERVACION'] }, ['ORIGEN', 'VIGENTE']);
  var nrc = leerNRC_(ss);
  var der = derivarEquivalencias({ hojas: carpeta.catalogo, cfg: cfg, noEquiv: noEq, manuales: manuales,
    paresLC: paresListaCruzada_(nrc, cfg) });
  return { cfg: cfg, carpeta: carpeta, der: der, nrc: nrc };
}

/**
 * Lee la hoja NRC (reporte UG201 de Banner, 33 columnas y una fila por horario/sala).
 * Para no cargar las ~1,5 millones de celdas del reporte, solo se leen las columnas que usa el motor.
 */
function leerNRC_(ss) {
  var sh = ss.getSheetByName(H2.NRC);
  if (!sh || sh.getLastRow() < 2) return [];
  var nf = sh.getLastRow(), nc = sh.getLastColumn();
  var cab = sh.getRange(1, 1, Math.min(30, nf), nc).getValues();
  var filaHdr = -1, cols = {};
  for (var i = 0; i < cab.length && filaHdr < 0; i++) {
    var keys = cab[i].map(headerKey_), m = {};
    Object.keys(ALIAS.NRC).forEach(function (campo) {
      for (var a = 0; a < ALIAS.NRC[campo].length; a++) {
        var j = keys.indexOf(headerKey_(ALIAS.NRC[campo][a]));
        if (j >= 0) { m[campo] = j; break; }
      }
    });
    if (['PERIODO', 'NRC', 'MATERIA', 'CURSO'].every(function (c) { return m[c] !== undefined; })) { filaHdr = i; cols = m; }
  }
  if (filaHdr < 0) throw new Error('La hoja NRC no tiene la estructura del reporte UG201 (faltan PERIODO, NRC, MATERIA o CURSO en el encabezado).');
  var n = nf - filaHdr - 1;
  if (n <= 0) return [];
  var datos = {};
  Object.keys(cols).forEach(function (campo) {
    datos[campo] = sh.getRange(filaHdr + 2, cols[campo] + 1, n, 1).getValues();
  });
  var out = [];
  for (var r = 0; r < n; r++) {
    var o = {};
    Object.keys(cols).forEach(function (campo) { o[campo] = datos[campo][r][0]; });
    if (txt_(o.PERIODO) || txt_(o.NRC)) out.push(o);
  }
  return out;
}

/** Pares de códigos que se dictaron en una misma lista cruzada: {'A|B': 'periodo LC'} (primera vez que ocurrió). */
function paresListaCruzada_(nrc, cfg) {
  var escuelas = txt_(cfg.escuela || '').toUpperCase().split(/[,; ]+/).filter(String);
  var grupos = {};
  nrc.forEach(function (r) {
    var lc = txt_(r.LC).toUpperCase();
    if (!lc) return;
    if (escuelas.length && r.ESCUELA !== undefined && escuelas.indexOf(txt_(r.ESCUELA).toUpperCase()) < 0) return;
    var per = normPeriodo_(r.PERIODO), cod = normCodigo_(txt_(r.MATERIA) + normCurso_(r.CURSO));
    var k = per + '|' + lc;
    (grupos[k] = grupos[k] || {})[cod] = true;
  });
  var pares = {};
  Object.keys(grupos).sort().forEach(function (k) {
    var cods = Object.keys(grupos[k]);
    var etiqueta = k.replace('|', ' ');
    for (var i = 0; i < cods.length; i++) for (var j = 0; j < cods.length; j++) {
      if (i !== j && !pares[cods[i] + '|' + cods[j]]) pares[cods[i] + '|' + cods[j]] = etiqueta;
    }
  });
  return pares;
}

function ejecutarV2_(ss, drive, soloEquiv) {
  var t0 = new Date();
  var creadas = asegurarEstructura_(ss);
  if (!leerConfigV2_(ss).carpeta) {
    throw new Error('Falta «ID CARPETA» en la hoja CONFIG.' + (creadas.length ? ' Se crearon las hojas: ' + creadas.join(', ') +
      '. Lea INSTRUCCIONES, complete CONFIG y vuelva a ejecutar.' : ''));
  }
  var e = prepararEntradas_(ss, drive);
  var der = e.der, cfg = e.cfg;

  escribir_(ss, H2.ARCH, [['ARCHIVO', 'TIPO', 'PERIODOS / HOJAS', 'FILAS', 'ÚLTIMA MODIFICACIÓN', 'ESTADO', 'URL']].concat(e.carpeta.archivos));
  escribir_(ss, H2.EQUIV, [['CODIGO_ORIGEN', 'CODIGO_VIGENTE', 'METODO', 'TRAZA (fuente en el consolidado de catálogos)']].concat(der.equivalencias));
  escribir_(ss, H2.CONF, [['CODIGO', 'TITULO', 'CANDIDATOS', 'TITULOS CANDIDATOS', 'ACCION']].concat(der.conflictos)
    .concat([[''], ['VÍNCULOS ELIMINADOS POR NO_EQUIVALENTES', 'FUENTE']]).concat(der.aristasExcluidas)
    .concat([[''], ['HOMOLOGACIONES COMBINADAS (varios cursos → uno)', 'SE VINCULAN CON', 'FUENTE', 'TEXTO',
      'Revise si corresponde agregarlas a NO_EQUIVALENTES']]).concat(der.combinadas));
  escribir_(ss, H2.MAESTRO, [der.maestroHdr].concat(der.maestro));
  if (soloEquiv) return;

  var nrc = e.nrc;
  var excep = leerTabla_(ss, H2.EXCEP, ALIAS.EXCEP, ['PERIODO', 'NRC', 'VIGENTE']);
  var anterior = leerAnterior_(ss);
  var previa = leerBaseAnterior_(ss);
  var conocidos = {};
  Object.keys(der.conocidos).forEach(function (k) { conocidos[k] = true; });
  leerTabla_(ss, H2.MAN, { ORIGEN: ['CODIGO_ORIGEN'] }, ['ORIGEN']).forEach(function (m) { conocidos[normCodigo_(m.ORIGEN)] = true; });
  var equivObjs = der.equivalencias.map(function (x) { return { ORIGEN: x[0], VIGENTE: x[1] }; });

  var r = calcular({
    config: cfg,
    maestro: { encabezado: der.maestroHdr, filas: der.maestro, colCodigo: 0, colNombre: 1, colEstado: 2 },
    ug206: e.carpeta.ug206, nrc: nrc, equiv: equivObjs, excep: excep, anterior: anterior,
    codigosConocidos: conocidos, codigosAnteriores: previa.codigos, periodosAnteriores: previa.periodos
  });

  var colsBase = ['PERIODO', 'TIPO_PERIODO', 'ESCUELA', 'NRC', 'CODIGO', 'CODIGO_VIGENTE', 'EN_MAESTRO', 'METODO', 'DETALLE',
    'SECCION', 'NOMBRE', 'PROFESOR', 'TOTAL', 'APROBADOS', 'REPROBADOS', 'PROMEDIO'];
  escribir_(ss, H2.BASE, [colsBase].concat(r.base.map(function (b) { return colsBase.map(function (c) { return b[c]; }); })));
  var areas = prepararAreas_(ss, der.maestro);
  r.resultados.forEach(function (x) { x.AREA = areas.areaDe(x.CODIGO_VIGENTE); });
  var colsRes = ['CODIGO_VIGENTE', 'NOMBRE', 'AREA', 'PERIODO', 'TIPO_PERIODO', 'SECCIONES', 'TOTAL', 'APROBADOS', 'REPROBADOS',
    'PCT_APROBADOS', 'PCT_REPROBADOS', 'PROMEDIO', 'CODIGOS_ORIGEN'];
  escribir_(ss, H2.RES, [colsRes].concat(r.resultados.map(function (x) { return colsRes.map(function (c) { return x[c]; }); })), { porcentajes: [10, 11] });
  cfg.vistas.forEach(function (v) { escribirVistaCursos_(ss, v.hoja, r.cursosPorVista[v.nombre], areas.areaDe); });

  escribir_(ss, H2.FUERA, [['ESTADO', 'CODIGO', 'NOMBRE (UG206)', 'ÚLTIMO PERIODO', 'PERIODOS', 'TIPOS DE PERIODO', 'SECCIONES', 'ALUMNOS', 'TRATAMIENTO ACTUAL']]
    .concat(r.fueraDeCatalogo));

  var alertas = e.carpeta.alertas.concat(der.conflictos.map(function (c) {
    return ['CONFLICTO_EQUIVALENCIA', '', '', c[0], c[2], c[4], c[1]];
  })).concat(areas.alertas).concat(r.alertas);
  escribir_(ss, H2.REV, [['TIPO', 'PERIODO', 'NRC', 'CODIGO', 'CODIGO_SUGERIDO', 'MENSAJE', 'NOMBRE / DETALLE']].concat(alertas));

  var log = ss.getSheetByName(H2.LOG) || ss.insertSheet(H2.LOG);
  if (log.getLastRow() === 0) log.appendRow(['FECHA', 'ARCHIVOS UG206', 'FILAS UG206', 'PERIODOS', 'EQUIVALENCIAS', 'CONFLICTOS', 'MÉTODOS', 'ALERTAS', 'SEGUNDOS']);
  var cuenta = {};
  alertas.forEach(function (a) { cuenta[a[0]] = (cuenta[a[0]] || 0) + 1; });
  log.appendRow([new Date(), e.carpeta.archivos.filter(function (a) { return a[1] === 'UG206'; }).length, r.base.length,
    r.periodos.length, der.equivalencias.length, der.conflictos.length, JSON.stringify(r.resumenMetodos), JSON.stringify(cuenta), (new Date() - t0) / 1000]);
  return r;
}

function actualizarTodoV2() {
  var ss = SpreadsheetApp.getActive();
  ss.toast('Leyendo carpeta y catálogos…', 'Aprobados/Reprobados v2', 10);
  var r = ejecutarV2_(ss, DRIVE_REAL, false);
  ss.toast('Listo: ' + r.periodos.length + ' periodos. Revise la hoja REVISION.', 'Aprobados/Reprobados v2', 10);
}

function soloEquivalencias() {
  var ss = SpreadsheetApp.getActive();
  ejecutarV2_(ss, DRIVE_REAL, true);
  ss.toast('Equivalencias derivadas. Revise CONFLICTOS.', 'Aprobados/Reprobados v2', 10);
}

/**
 * Convierte a Google Sheets los .xlsx de la carpeta cuyo nombre contenga el patrón UG206 o de catálogos.
 * Requiere activar el servicio avanzado «Drive API» (Editor de Apps Script → Servicios → Drive API).
 */
function convertirExcelsEnCarpeta() {
  var ss = SpreadsheetApp.getActive();
  var cfg = leerConfigV2_(ss);
  if (typeof Drive === 'undefined') {
    throw new Error('Active el servicio avanzado «Drive API» en el editor de Apps Script (Servicios → + → Drive API).');
  }
  var carpeta = DriveApp.getFolderById(cfg.carpeta);
  var it = carpeta.getFilesByType(MimeType.MICROSOFT_EXCEL);
  var n = 0;
  while (it.hasNext()) {
    var f = it.next();
    var nom = sinTildes_(f.getName());
    if (nom.indexOf(cfg.patronUG206) < 0 && nom.indexOf(sinTildes_(cfg.patronCatalogo)) < 0) continue;
    var nuevoNombre = f.getName().replace(/\.xlsx?$/i, '');
    if (carpeta.getFilesByName(nuevoNombre).hasNext()) continue;
    Drive.Files.copy({ name: nuevoNombre, mimeType: MimeType.GOOGLE_SHEETS, parents: [cfg.carpeta] }, f.getId());
    n++;
  }
  ss.toast(n + ' archivos convertidos. Puede mover los .xlsx originales a otra carpeta.', 'Aprobados/Reprobados v2', 10);
}

/* ---------------- Utilidades de escritura (compartidas) ---------------- */

/** Códigos y periodos de la corrida anterior (para detectar lo nuevo). */
function leerBaseAnterior_(ss) {
  var out = { codigos: null, periodos: {} };
  var sh = ss.getSheetByName(H2.BASE);
  if (!sh || sh.getLastRow() < 2) return out;
  var m = sh.getDataRange().getValues();
  var k = m[0].map(headerKey_), iC = k.indexOf('CODIGO'), iP = k.indexOf('PERIODO');
  if (iC < 0 || iP < 0) return out;
  out.codigos = {};
  for (var r = 1; r < m.length; r++) {
    out.codigos[normCodigo_(m[r][iC])] = true;
    out.periodos[normPeriodo_(m[r][iP])] = true;
  }
  return out;
}

function leerAnterior_(ss) {
  var sh = ss.getSheetByName(H2.RES);
  if (!sh || sh.getLastRow() < 2) return {};
  var m = sh.getDataRange().getValues();
  var k = m[0].map(headerKey_);
  var iC = k.indexOf('CODIGO VIGENTE'), iP = k.indexOf('PERIODO'),
      iA = k.indexOf('APROBADOS'), iR = k.indexOf('REPROBADOS');
  var out = {};
  for (var r = 1; r < m.length; r++) {
    out[normCodigo_(m[r][iC]) + '|' + normPeriodo_(m[r][iP])] = [num_(m[r][iA]), num_(m[r][iR])];
  }
  return out;
}

function escribir_(ss, nombre, matriz, opciones) {
  opciones = opciones || {};
  var sh = ss.getSheetByName(nombre) || ss.insertSheet(nombre);
  sh.clear();
  if (!matriz.length) return sh;
  var ancho = matriz.reduce(function (m, f) { return Math.max(m, f.length); }, 0);
  matriz = matriz.map(function (f) { f = f.slice(); while (f.length < ancho) f.push(''); return f; });
  if (sh.getMaxRows() < matriz.length) sh.insertRowsAfter(sh.getMaxRows(), matriz.length - sh.getMaxRows());
  if (sh.getMaxColumns() < ancho) sh.insertColumnsAfter(sh.getMaxColumns(), ancho - sh.getMaxColumns());
  sh.getRange(1, 1, matriz.length, ancho).setValues(matriz);
  var nHdr = opciones.filasEncabezado || 1;
  sh.getRange(1, 1, nHdr, ancho).setFontWeight('bold').setBackground('#1f3864').setFontColor('#ffffff');
  sh.setFrozenRows(nHdr);
  if (opciones.columnasFijas) sh.setFrozenColumns(opciones.columnasFijas);
  if (opciones.porcentajes && matriz.length > nHdr) {
    opciones.porcentajes.forEach(function (c) { sh.getRange(nHdr + 1, c, matriz.length - nHdr, 1).setNumberFormat('0%'); });
  }
  return sh;
}


/* ========================================================================= */
/*  VISTAS CURSOS_REGULAR / CURSOS_VERANO / CURSOS_INVIERNO                  */
/*  Replica el formato del reporte histórico «Cursos»:                       */
/*   fila 1 vacía · fila 2 periodo (combinado sobre 4 columnas) ·            */
/*   fila 3 encabezados (verticales) · datos centrados desde la fila 4,      */
/*   nombre del curso en celeste, % sin decimales, borde grueso por periodo. */
/* ========================================================================= */

var TXT_NO_DICTA = 'NO SE DICTA EN PERIODO';

/* Respaldo para sugerir el área de un curso nuevo que no está en la hoja AREAS */
var AREA_POR_MATERIA = {
  ICI: 'INDUSTRIAL', IOC: 'OBRAS CIVILES', ICE: 'ELECTRICA', ICC: 'COMPUTACION',
  ICA: 'AMBIENTAL', ICQ: 'QUIMICA', ING: 'FACULTAD', INM: 'INGENIERIA MATEMATICA', FRM: 'FACULTAD'
};

var ESTILO_CURSOS = {
  celeste: '#83cbeb',          // «Curso» (Azul, énfasis 1, claro 60 % del reporte original)
  grisNoDicta: '#f2f2f2',
  textoNoDicta: '#7f7f7f',
  fuente: 'Arial',
  altoEncabezado: 180,
  altoFila: 38,
  anchoPeriodo: 62
};

/** Columnas descriptivas de la vista a partir de una fila del MAESTRO
 *  [CODIGO_VIGENTE, NOMBRE, ESTADO, CODIGOS_EQUIVALENTES, SEM PLAN COMUN, SEM ICI, SEM IOC, SEM ICE, SEM ICC, SEM ICA, SEM ICQ] */
var COLS_VISTA = [
  { titulo: 'ÁREA', ancho: 120, vertical: false, valor: function (m, areaDe) { return areaDe(m[0]); } },
  { titulo: 'CODIGO', ancho: 85, vertical: false, valor: function (m) { return m[0]; } },
  { titulo: 'CODIGOS EQUIVALENTES (planes anteriores)', ancho: 150, vertical: false, valor: function (m) { return m[3]; } },
  { titulo: 'ESTADO', ancho: 110, vertical: false, valor: function (m) { return txt_(m[2]).replace(/\s*\(.*\)$/, ''); } },
  { titulo: 'Curso', ancho: 330, vertical: false, curso: true, valor: function (m) { return m[1]; } },
  { titulo: 'Plan Común', ancho: 38, vertical: true, valor: function (m) { return m[4]; } },
  { titulo: 'ICI', ancho: 38, vertical: true, valor: function (m) { return m[5]; } },
  { titulo: 'IOC', ancho: 38, vertical: true, valor: function (m) { return m[6]; } },
  { titulo: 'ICE', ancho: 38, vertical: true, valor: function (m) { return m[7]; } },
  { titulo: 'ICC', ancho: 38, vertical: true, valor: function (m) { return m[8]; } },
  { titulo: 'ICA', ancho: 38, vertical: true, valor: function (m) { return m[9]; } },
  { titulo: 'ICQ', ancho: 38, vertical: true, valor: function (m) { return m[10]; } }
];

/** Construye la matriz de valores (sin formato). Devuelve también las celdas «no se dicta». */
function matrizVistaCursos_(vista, areaDe) {
  var nMeta = COLS_VISTA.length;
  var f1 = [], f2 = [], f3 = [];
  COLS_VISTA.forEach(function (c) { f1.push(''); f2.push(''); f3.push(c.titulo); });
  vista.periodos.forEach(function (p) {
    f1.push('', '', '', ''); f2.push(Number(p), '', '', '');
    f3.push('APROBADOS ' + p, 'APROBADOS % ' + p, 'REPROBADOS ' + p, 'REPROBADOS % ' + p);
  });
  var m = [f1, f2, f3], noDicta = [];
  vista.filas.forEach(function (fila, i) {
    var r = COLS_VISTA.map(function (c) { return c.valor(fila.fila, areaDe); });
    fila.bloques.forEach(function (b, j) {
      if (b) { r.push(b[0], b[1], b[2], b[3]); }
      else { r.push(TXT_NO_DICTA, '', '', ''); noDicta.push([i + 4, nMeta + j * 4 + 1]); }
    });
    m.push(r);
  });
  return { matriz: m, noDicta: noDicta, nMeta: nMeta };
}

function a1_(fila, col, nFilas, nCols) {
  function letra(c) { var s = ''; while (c > 0) { var r = (c - 1) % 26; s = String.fromCharCode(65 + r) + s; c = Math.floor((c - 1) / 26); } return s; }
  var a = letra(col) + fila;
  if (nFilas === 1 && nCols === 1) return a;
  return a + ':' + letra(col + nCols - 1) + (fila + nFilas - 1);
}

/** Escribe y da formato a una vista. */
function escribirVistaCursos_(ss, nombreHoja, vista, areaDe) {
  var x = matrizVistaCursos_(vista, areaDe);
  var m = x.matriz, nMeta = x.nMeta, nPer = vista.periodos.length;
  var ancho = nMeta + nPer * 4, alto = m.length, nDatos = alto - 3;

  var sh = ss.getSheetByName(nombreHoja) || ss.insertSheet(nombreHoja);
  if (sh.getFilter && sh.getFilter()) sh.getFilter().remove();
  sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).breakApart();
  sh.clear();
  if (sh.getMaxRows() < alto) sh.insertRowsAfter(sh.getMaxRows(), alto - sh.getMaxRows());
  if (sh.getMaxColumns() < ancho) sh.insertColumnsAfter(sh.getMaxColumns(), ancho - sh.getMaxColumns());

  var todo = sh.getRange(1, 1, alto, ancho);
  todo.setValues(m)
    .setFontFamily(ESTILO_CURSOS.fuente).setFontSize(10)
    .setHorizontalAlignment('center').setVerticalAlignment('middle');
  sh.setHiddenGridlines(true);

  // Fila 2: periodos combinados sobre sus 4 columnas, con borde grueso
  for (var i = 0; i < nPer; i++) {
    sh.getRange(2, nMeta + 1 + i * 4, 1, 4).merge()
      .setBorder(true, true, true, true, null, null, '#000000', SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
  }
  sh.setRowHeight(1, 20);
  sh.setRowHeight(2, 38);

  // Fila 3: encabezados
  var hdr = sh.getRange(3, 1, 1, ancho);
  hdr.setWrap(true).setBorder(true, true, true, true, true, null, '#000000', SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
  sh.getRange(3, 1, 1, nMeta).setFontWeight('bold');
  COLS_VISTA.forEach(function (c, j) {
    sh.setColumnWidth(j + 1, c.ancho);
    if (c.vertical) sh.getRange(3, j + 1).setTextRotation(90);
  });
  if (nPer) {
    sh.getRange(3, nMeta + 1, 1, nPer * 4).setTextRotation(90);
    sh.setColumnWidths(nMeta + 1, nPer * 4, ESTILO_CURSOS.anchoPeriodo);
  }
  sh.setRowHeight(3, ESTILO_CURSOS.altoEncabezado);

  if (nDatos > 0) {
    var datos = sh.getRange(4, 1, nDatos, ancho);
    datos.setBorder(true, true, true, true, true, true, '#000000', SpreadsheetApp.BorderStyle.SOLID);
    sh.setRowHeights(4, nDatos, ESTILO_CURSOS.altoFila);
    sh.getRange(4, 1, nDatos, nMeta).setWrap(true);

    // Columna «Curso» en celeste con borde grueso, como el reporte original
    var iCurso = COLS_VISTA.map(function (c) { return !!c.curso; }).indexOf(true) + 1;
    sh.getRange(4, iCurso, nDatos, 1).setBackground(ESTILO_CURSOS.celeste)
      .setBorder(null, true, null, true, null, null, '#000000', SpreadsheetApp.BorderStyle.SOLID_MEDIUM);

    // Porcentajes y borde grueso al inicio de cada periodo
    var pct = [], inicio = [];
    for (var k = 0; k < nPer; k++) {
      var c0 = nMeta + 1 + k * 4;
      pct.push(a1_(4, c0 + 1, nDatos, 1), a1_(4, c0 + 3, nDatos, 1));
      inicio.push(a1_(3, c0, nDatos + 1, 1));
    }
    if (pct.length) sh.getRangeList(pct).setNumberFormat('0%');
    if (inicio.length) sh.getRangeList(inicio).setBorder(null, true, null, null, null, null, '#000000', SpreadsheetApp.BorderStyle.SOLID_MEDIUM);

    // «NO SE DICTA EN PERIODO»: se combinan las 4 celdas del periodo (en lotes para no exceder el tiempo)
    if (x.noDicta.length) {
      var rangos = x.noDicta.map(function (rc) { return a1_(rc[0], rc[1], 1, 4); });
      combinarEnLote_(sh, rangos);
      sh.getRangeList(rangos).setBackground(ESTILO_CURSOS.grisNoDicta).setFontColor(ESTILO_CURSOS.textoNoDicta)
        .setFontSize(8).setFontStyle('italic').setWrap(true);
    }
  }

  // Filtro y paneles fijos (encabezados y columnas hasta «Curso»)
  sh.getRange(3, 1, Math.max(1, nDatos + 1), ancho).createFilter();
  sh.setFrozenRows(3);
  sh.setFrozenColumns(COLS_VISTA.map(function (c) { return !!c.curso; }).indexOf(true) + 1);
  return sh;
}

/**
 * Combina muchos rangos. Usa la API avanzada de Sheets si está activada (una sola llamada);
 * si no, los combina uno a uno.
 */
function combinarEnLote_(sh, rangosA1) {
  if (typeof Sheets !== 'undefined' && Sheets.Spreadsheets) {
    var id = sh.getParent().getId(), sid = sh.getSheetId();
    var reqs = rangosA1.map(function (a1) {
      var r = sh.getRange(a1);
      return { mergeCells: { mergeType: 'MERGE_ALL', range: { sheetId: sid,
        startRowIndex: r.getRow() - 1, endRowIndex: r.getRow() - 1 + r.getNumRows(),
        startColumnIndex: r.getColumn() - 1, endColumnIndex: r.getColumn() - 1 + r.getNumColumns() } } };
    });
    for (var i = 0; i < reqs.length; i += 500) {
      Sheets.Spreadsheets.batchUpdate({ requests: reqs.slice(i, i + 500) }, id);
    }
    return;
  }
  rangosA1.forEach(function (a1) { sh.getRange(a1).merge(); });
}

/* ------------------------------------------------------------------------- */
/*  ÁREAS                                                                    */
/* ------------------------------------------------------------------------- */

/**
 * Lee la hoja AREAS y completa los cursos del MAESTRO que no tengan área:
 * se sugiere el área de un código equivalente que sí esté en AREAS o, si no hay,
 * la de su materia. Las sugerencias se agregan a la hoja (marcadas) y se alertan.
 * Devuelve {areaDe: function(codigo), alertas: [...]}.
 */
function prepararAreas_(ss, maestroFilas) {
  var sh = ss.getSheetByName('AREAS');
  var mapa = {}, alertas = [], nuevas = [];
  var nombres = {};
  maestroFilas.forEach(function (m) { nombres[normCodigo_(m[0])] = txt_(m[1]); });
  var iC = 0, iN = 1, iA = 2, iO = 3;
  if (sh && sh.getLastRow() >= 1) {
    var hdr = sh.getRange(1, 1, 1, Math.max(1, sh.getLastColumn())).getValues()[0].map(headerKey_);
    // Hoja creada con una versión anterior (sin NOMBRE): se agrega la columna después de CODIGO
    if (hdr.indexOf('NOMBRE') < 0) {
      sh.insertColumnAfter(Math.max(1, hdr.indexOf('CODIGO') + 1));
      sh.getRange(1, hdr.indexOf('CODIGO') + 2).setValue('NOMBRE');
      hdr = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(headerKey_);
    }
    iC = hdr.indexOf('CODIGO'); iN = hdr.indexOf('NOMBRE'); iA = hdr.indexOf('AREA'); iO = hdr.indexOf('OBSERVACION');
  }
  var ancho = Math.max(iC, iN, iA, iO) + 1;
  if (sh && sh.getLastRow() > 1) {
    var datos = sh.getRange(2, 1, sh.getLastRow() - 1, ancho).getValues();
    var colNombre = [], cambiado = false;
    datos.forEach(function (f) {
      var c = normCodigo_(f[iC]), a = txt_(f[iA]).toUpperCase();
      if (c && a) mapa[c] = a;
      var n = txt_(f[iN]);
      if (!n && nombres[c]) { n = nombres[c]; cambiado = true; }
      colNombre.push([n]);
    });
    if (cambiado) sh.getRange(2, iN + 1, colNombre.length, 1).setValues(colNombre);   // completa nombres vacíos
  }
  maestroFilas.forEach(function (m) {
    var cod = normCodigo_(m[0]);
    if (mapa[cod]) return;
    var eqs = txt_(m[3]).split(/\s*,\s*/).filter(String);
    var via = eqs.filter(function (e) { return mapa[normCodigo_(e)]; })[0];
    var sugerida, origen;
    if (via) { sugerida = mapa[normCodigo_(via)]; origen = 'vía código equivalente ' + via; }
    else { sugerida = AREA_POR_MATERIA[cod.slice(0, 3)] || cod.slice(0, 3); origen = 'por materia ' + cod.slice(0, 3); }
    mapa[cod] = sugerida;
    var fila = []; for (var k = 0; k < ancho; k++) fila.push('');
    fila[iC] = cod; fila[iN] = txt_(m[1]); fila[iA] = sugerida; fila[iO] = 'SUGERIDA AUTOMÁTICAMENTE (revisar) — ' + origen;
    nuevas.push(fila);
    alertas.push(['AREA_SUGERIDA', '', '', cod, sugerida, 'Curso sin área en la hoja AREAS: se agregó «' + sugerida + '» (' + origen + '). Revise y corrija en AREAS', txt_(m[1])]);
  });
  if (nuevas.length && sh) {
    sh.getRange(sh.getLastRow() + 1, 1, nuevas.length, ancho).setValues(nuevas).setBackground('#fff2cc');
  }
  // Recordatorio de sugerencias anteriores aún no revisadas
  if (sh && sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, ancho).getValues().forEach(function (f) {
      var cod = normCodigo_(f[iC]);
      if (/^SUGERIDA/i.test(txt_(f[iO])) && !nuevas.some(function (n) { return n[iC] === cod; })) {
        alertas.push(['AREA_SUGERIDA', '', '', cod, txt_(f[iA]), 'Área sugerida automáticamente aún sin revisar en AREAS (borre «SUGERIDA» de la observación al validarla)', txt_(f[iN])]);
      }
    });
  }
  return { areaDe: function (c) { return mapa[normCodigo_(c)] || ''; }, alertas: alertas };
}

/* ========================================================================= */
/*  ESTRUCTURA INICIAL E INSTRUCCIONES                                        */
/*  En la primera ejecución se crean las hojas de entrada que falten y la     */
/*  hoja INSTRUCCIONES. Si INSTRUCCIONES ya existe no se sobrescribe (puede   */
/*  regenerarse desde el menú).                                               */
/* ========================================================================= */

var CONFIG_POR_DEFECTO = [
  ['PARAMETRO', 'VALOR', 'DESCRIPCION'],
  ['ID CARPETA', '', 'ID o URL de la carpeta de Drive con el UG206 consolidado y el consolidado de catálogos'],
  ['PATRON ARCHIVOS UG206', 'UG206', 'Texto que identifica el archivo UG206 consolidado en la carpeta'],
  ['PATRON ARCHIVO CATALOGOS', 'CATALOGOS', 'Texto que identifica el consolidado de catálogos (sin tildes)'],
  ['PLAN DE REFERENCIA', 'CATALOGO PE2026', 'Hoja del catálogo cuyos códigos son los «vigentes»'],
  ['PLAN SIGUIENTE', 'CATALOGO PE2027', 'Hoja del próximo plan (desempata qué código continúa)'],
  ['CATALOGOS HISTORICOS', 'CATALOGO OLD', 'Hojas de catálogos anteriores, separadas por coma'],
  ['HOJAS DE HOMOLOGACION', 'ICC, IOC, ICA, ICE, ICI, ICQ', 'Hojas de homologación por carrera, separadas por coma'],
  ['PERIODO INICIO', '201610', 'Primer periodo del histórico (homologaciones confiables desde 201610)'],
  ['PERIODOS REGULARES', '10 20', 'Terminaciones de los periodos regulares (vista CURSOS_REGULAR)'],
  ['PERIODOS VERANO', '65', 'Terminación del periodo de verano (vista CURSOS_VERANO)'],
  ['PERIODOS INVIERNO', '18', 'Terminación del periodo de invierno (vista CURSOS_INVIERNO)'],
  ['ESCUELAS CONSOLIDADO', 'IN AN', 'Escuelas del Consolidado NRC usadas para listas cruzadas y control de NRC faltantes'],
  ['PERIODOS A REVISAR', '1', 'Si no hay periodos nuevos desde la última corrida, cuántos periodos recientes revisar'],
  ['PATRON CODIGOS ELECTIVOS', '^[A-Z]{3}0\\d{3}$', 'Códigos a los que se aplica la regla de lista cruzada']
];

var HOJAS_ENTRADA = [
  { nombre: 'CONFIG', filas: CONFIG_POR_DEFECTO },
  { nombre: 'NO_EQUIVALENTES', filas: [
    ['CODIGOS A', 'CODIGOS B', 'DESCRIPCION'],
    ['ING1100/ING1101', 'ING1107/ING1108', 'Álgebra e Introducción al Cálculo ≠ Introducción al Cálculo / Introducción al Álgebra y Geometría'],
    ['ING2201', 'ING2206', 'Probabilidades y Estadística ≠ Estadística Aplicada'],
    ['ING1204', 'ING2106', 'Biología de los Microorganismos ≠ Teoría de Probabilidades']] },
  { nombre: 'EQUIVALENCIAS_MANUALES', filas: [['CODIGO_ORIGEN', 'CODIGO_VIGENTE', 'OBSERVACION']] },
  { nombre: 'AREAS', filas: function () {
    return [['CODIGO', 'NOMBRE', 'AREA', 'OBSERVACION']].concat(AREAS_POR_DEFECTO.map(function (a) {
      return [a[0], a[1], a[2], 'Clasificación del histórico original'];
    }));
  } },
  { nombre: 'EXCEPCIONES', filas: [['PERIODO', 'NRC', 'CODIGO_ORIGEN', 'CODIGO_VIGENTE', 'OBSERVACION']] },
  // Estructura del reporte UG201 de Banner (Consolidado NRC), tal como se descarga
  { nombre: 'NRC', filas: [['N°', 'PERIODO', 'ESCUELA', 'NRC', 'CONECTOR  LIGA', 'LISTA CRUZADA', 'MATERIA', 'CURSO', 'SECC.',
    'CALIFICABLE', 'TITULO', 'STATUS', 'P/P', 'CREDITO', 'ESCALA CALIFICACION', 'CAMPUS', 'LUNES', 'MARTES', 'MIERCOLES',
    'JUEVES', 'VIERNES', 'SABADO', 'INICIO', 'FIN', 'SALA', 'TIPO', 'RUT PROFESOR', 'PROFESOR', 'CUPOS', 'INSCRITOS',
    '% INSCRITOS / CUPOS', 'CAPACIDAD SALA', '% OCUPACION SALA']] }
];

/** Crea las hojas de entrada que falten y la hoja INSTRUCCIONES. Devuelve los nombres creados. */
function asegurarEstructura_(ss) {
  var creadas = [];
  HOJAS_ENTRADA.forEach(function (h) {
    if (ss.getSheetByName(h.nombre)) return;
    var sh = ss.insertSheet(h.nombre);
    var filasDef = typeof h.filas === 'function' ? h.filas() : h.filas;
    var ancho = filasDef.reduce(function (m, f) { return Math.max(m, f.length); }, 0);
    var filas = filasDef.map(function (f) { f = f.slice(); while (f.length < ancho) f.push(''); return f; });
    sh.getRange(1, 1, filas.length, ancho).setNumberFormat('@').setValues(filas);
    sh.getRange(1, 1, 1, ancho).setFontWeight('bold').setBackground('#1f3864').setFontColor('#ffffff');
    sh.setFrozenRows(1);
    sh.setTabColor('#f1c232');
    creadas.push(h.nombre);
  });
  if (!ss.getSheetByName(H2.INSTR)) {
    crearInstrucciones_(ss);
    creadas.push(H2.INSTR);
  }
  return creadas;
}

function regenerarInstrucciones() {
  var ss = SpreadsheetApp.getActive();
  var sh = ss.getSheetByName(H2.INSTR);
  if (sh) ss.deleteSheet(sh);
  crearInstrucciones_(ss);
  ss.toast('Hoja INSTRUCCIONES regenerada.', 'Aprobados/Reprobados v2', 5);
}

/** Contenido: [tipo, columna A, columna B]. tipo: T (título), S (sección), P (paso / texto), H (encabezado de tabla), F (fila de tabla), N (nota), '' (vacía). */
function contenidoInstrucciones_() {
  return [
    ['T', 'HISTÓRICO DE APROBADOS Y REPROBADOS — Instrucciones de operación', ''],
    ['N', 'Facultad de Ingeniería · Motor v2. Esta hoja se creó automáticamente en la primera ejecución. Puede regenerarse desde el menú «Aprobados/Reprobados v2 → Regenerar hoja INSTRUCCIONES».', ''],
    ['', '', ''],

    ['S', '1. QUÉ HACE ESTA PLANILLA', ''],
    ['P', '', 'Calcula, para cada asignatura y periodo desde 201610, la cantidad y el porcentaje de alumnos aprobados y reprobados, agrupando bajo un único código vigente todas las versiones de una asignatura (cambios de código entre planes de estudio).'],
    ['P', '', 'Las equivalencias entre códigos NO se ingresan a mano: se derivan en cada ejecución desde el consolidado de catálogos y homologaciones. Lo único manual son las excepciones (hojas amarillas).'],
    ['P', '', 'Resultados separados por tipo de periodo: regulares (terminan en 10 y 20), verano (65) e invierno (18). Cada curso se clasifica por área según la hoja AREAS.'],
    ['', '', ''],

    ['S', '2. ARQUITECTURA', ''],
    ['H', 'Elemento', 'Descripción'],
    ['F', 'Carpeta de Drive', 'Contiene dos archivos Google Sheets: (1) el UG206 consolidado con todos los periodos (nombre con «UG206») y (2) el CONSOLIDADO_CATÁLOGOS_Y_HOMOLOGACIONES (nombre con «CATALOGOS»). Su ID va en CONFIG → ID CARPETA.'],
    ['F', 'Este archivo (MOTOR)', 'Contiene el código (Extensiones → Apps Script), el Consolidado NRC (hoja NRC), las reglas manuales y todas las salidas.'],
    ['F', 'Fuente de verdad', 'El consolidado de catálogos. Si una homologación falta o está mal, se corrige ahí, no en este archivo.'],
    ['', '', ''],

    ['S', '3. PUESTA EN MARCHA (una sola vez)', ''],
    ['P', 'Paso 1', 'Crear una carpeta en Drive y subir el UG206 consolidado y el consolidado de catálogos. Deben quedar como Google Sheets: active en Drive «Configuración → Convertir archivos subidos al formato de Google» o use el menú «Convertir Excel de la carpeta a Google Sheets» (requiere activar el servicio «Drive API» en Apps Script → Servicios).'],
    ['P', 'Paso 2', 'En la hoja CONFIG, escribir el ID o la URL de la carpeta en «ID CARPETA». Revisar los demás parámetros (sección 8).'],
    ['P', 'Paso 3', 'Pegar en la hoja NRC el reporte UG201 de Banner (Consolidado NRC, hoja BBDD) completo, tal como se descarga: todas sus columnas, desde la celda A1 y con encabezados. Las filas de título del reporte, si las trae, no molestan. La hoja HIST PROFES no se necesita.'],
    ['P', 'Paso 4', 'Revisar la hoja NO_EQUIVALENTES (viene con los pares conocidos).'],
    ['P', 'Paso 5', 'Recomendado: en Extensiones → Apps Script → Servicios (+), agregar «Google Sheets API». Con él, el formato de las vistas CURSOS (celdas «NO SE DICTA EN PERIODO» combinadas) se genera en segundos; sin él funciona igual, pero más lento.'],
    ['P', 'Paso 6', 'Menú «Aprobados/Reprobados v2 → Actualizar todo». La primera vez Google pedirá autorizar el acceso a Drive y a esta planilla.'],
    ['P', 'Paso 7', 'Revisar REVISION y CONFLICTOS (sección 5). La primera corrida deja el inventario completo de códigos sin homologación en CODIGOS_SIN_HOMOLOGACION.'],
    ['', '', ''],

    ['S', '4. RUTINA CADA VEZ QUE SE CIERRA UN PERIODO', ''],
    ['P', 'Paso 1', 'Descargar el UG206 consolidado actualizado (incluye el periodo nuevo) y reemplazar el archivo de la carpeta. Debe quedar un solo archivo UG206; si hay más de uno, el motor lo advierte.'],
    ['P', 'Paso 2', 'Reemplazar el contenido de la hoja NRC con el reporte UG201 (Consolidado NRC) actualizado, completo y con la misma estructura de Banner.'],
    ['P', 'Paso 3', 'Si hubo cambios de catálogo u homologaciones, actualizar el consolidado de catálogos en la carpeta.'],
    ['P', 'Paso 4', 'Ejecutar «Actualizar todo».'],
    ['P', 'Paso 5', 'Revisar REVISION: el motor detecta los periodos incorporados desde la corrida anterior (PERIODO_NUEVO) y alerta los códigos de esos periodos que no están en catálogos ni homologaciones.'],
    ['P', 'Paso 6', 'Resolver las alertas (sección 5) y volver a ejecutar «Actualizar todo» si se modificaron catálogos o reglas.'],
    ['P', 'Paso 7', 'Publicar o compartir las pestañas CURSOS_REGULAR, CURSOS_VERANO y CURSOS_INVIERNO (o RESULTADOS, en formato de tabla larga).'],
    ['', '', ''],

    ['S', '5. CÓMO LEER Y RESOLVER LA HOJA REVISION', ''],
    ['H', 'Alerta', 'Qué significa y qué hacer'],
    ['F', 'PERIODO_NUEVO', 'Periodo incorporado en esta ejecución. Informativo: confirma que el UG206 trae el periodo esperado.'],
    ['F', 'CODIGO_FUERA_DE_CATALOGO', 'Código que aparece en UG206 y no existe en catálogos, homologaciones ni EQUIVALENCIAS_MANUALES. Solo se alertan los NUEVOS y los que REAPARECEN; el inventario completo está en CODIGOS_SIN_HOMOLOGACION. Si es homologable con un curso vigente: agregarlo al consolidado de catálogos (preferible) o a EQUIVALENCIAS_MANUALES. Si es un electivo o un curso sin equivalente, no se hace nada.'],
    ['F', 'CONFLICTO_EQUIVALENCIA', 'Código del catálogo que calza con más de un curso vigente. Decidir el destino en EQUIVALENCIAS_MANUALES, separar con NO_EQUIVALENTES o, si la regla depende de la sección, usar EXCEPCIONES.'],
    ['F', 'SIN_REGLA', 'Código del catálogo que no quedó asociado a un curso vigente (normalmente por un conflicto). Ver CONFLICTOS.'],
    ['F', 'NRC_FALTANTE_EN_UG206', 'Sección con inscritos y calificable en el Consolidado NRC que no aparece en UG206. Suele indicar notas pendientes. Volver a descargar el UG206 cuando estén cerradas.'],
    ['F', 'CAMBIO_VS_ANTERIOR', 'Una cifra ya publicada cambió respecto de la ejecución anterior (notas tardías, correcciones). Verificar que el cambio sea esperado.'],
    ['F', 'LC_AMBIGUA', 'Un electivo está en una lista cruzada con más de un curso vigente. Definir el destino en EXCEPCIONES.'],
    ['F', 'DUPLICADO_ENTRE_ARCHIVOS / VARIOS_ARCHIVOS_UG206', 'Hay más de un UG206 en la carpeta. Dejar solo el consolidado vigente.'],
    ['F', 'ARCHIVO_NO_CONVERTIDO', 'Un archivo de la carpeta es .xlsx y no se leyó. Convertirlo a Google Sheets.'],
    ['F', 'AREA_SUGERIDA', 'Curso sin área definida en la hoja AREAS. Se agregó una sugerencia automática: revísela en AREAS.'],
    ['F', 'SIN_DATOS_ULTIMO_PERIODO', 'Informativo: curso vigente sin alumnos en el último periodo regular (no se dictó).'],
    ['', '', ''],

    ['S', '6. MANTENIMIENTO DE LAS REGLAS (hojas amarillas)', ''],
    ['H', 'Hoja', 'Cuándo y cómo usarla'],
    ['F', 'CONFIG', 'Parámetros de la ejecución (sección 8). Al cambiar de plan de referencia (p. ej. a PE2027), actualizar «PLAN DE REFERENCIA» y «PLAN SIGUIENTE».'],
    ['F', 'NO_EQUIVALENTES', 'Pares de códigos que el catálogo homologa pero que NO son el mismo curso académico. Una fila por par; se aceptan varios códigos separados por «/». Ejemplo: ING2201 | ING2206 | Probabilidades y Estadística ≠ Estadística Aplicada. Revisar también la sección «Homologaciones combinadas» de CONFLICTOS.'],
    ['F', 'EQUIVALENCIAS_MANUALES', 'Equivalencias que no están en las homologaciones del catálogo. Una fila por código: CODIGO_ORIGEN (el que se suma) → CODIGO_VIGENTE (bajo el que se reporta). Sirve para: (1) códigos que el catálogo no tiene, p. ej. Plan 2011 (ING2111 → ING2101); (2) resolver CONFLICTOS (ICI3010 → ICI6010); (3) unir dos cursos vigentes que son el mismo curso académico (IOC3205 → IOC3103): el ORIGEN deja de aparecer como fila propia y su historia se suma al VIGENTE. Si una equivalencia es permanente, lo ideal es llevarla también al consolidado de catálogos.'],
    ['F', 'EXCEPCIONES', 'Asigna una sección puntual (PERIODO + NRC, opcionalmente CODIGO_ORIGEN) a un código vigente. Úsela cuando la regla depende de la sección (p. ej. Proyecto Civil repartido entre menciones).'],
    ['F', 'NRC', 'Reporte UG201 de Banner (Consolidado NRC), con su estructura original de 33 columnas (N°, PERIODO, ESCUELA, NRC, CONECTOR LIGA, LISTA CRUZADA, MATERIA, CURSO, SECC., CALIFICABLE, TITULO, … CUPOS, INSCRITOS…). El motor solo usa PERIODO, ESCUELA, NRC, LISTA CRUZADA, MATERIA, CURSO, SECC., CALIFICABLE, TITULO e INSCRITOS; las demás columnas se ignoran y pueden quedar. Se usa para: (1) confirmar que dos cursos vigentes homologados son el mismo curso (si se dictan en lista cruzada se reportan juntos); (2) asignar electivos por lista cruzada; (3) detectar secciones faltantes en UG206. Reemplazarlo completo en cada actualización.'],
    ['F', 'AREAS', 'Área de cada curso (CODIGO vigente, NOMBRE → AREA; el NOMBRE es referencial y se completa solo si está vacío), usada en la columna ÁREA de las vistas CURSOS y en RESULTADOS. Se crea con la clasificación del histórico original. Si aparece un curso sin área, el motor agrega una fila «SUGERIDA AUTOMÁTICAMENTE (revisar)» (tomada de un código equivalente o de la materia) y lo alerta en REVISION: corrija el área si corresponde y borre la palabra SUGERIDA de la observación. Para cambiar el área de un curso, edite esta hoja y vuelva a ejecutar.'],
    ['', '', ''],

    ['S', '7. HOJAS DE SALIDA (azules: se reescriben en cada ejecución, no editarlas)', ''],
    ['H', 'Hoja', 'Contenido'],
    ['F', 'CURSOS_REGULAR', 'Vista principal, con el mismo formato del reporte histórico: una fila por curso del MAESTRO y, por cada periodo regular, aprobados, % aprobados, reprobados y % reprobados. Si el curso no tuvo secciones en un periodo, el bloque dice «NO SE DICTA EN PERIODO».'],
    ['F', 'CURSOS_VERANO / CURSOS_INVIERNO', 'Igual que la anterior para periodos 65 y 18; solo muestra cursos que se dictaron.'],
    ['F', 'RESULTADOS', 'Mismos datos en formato largo (curso × periodo), con tipo de periodo, secciones, promedio ponderado y códigos de origen. Útil para filtros y gráficos.'],
    ['F', 'BASE_CALCULADA', 'Cada fila de UG206 con el código vigente asignado y la regla aplicada (METODO). Sirve para auditar cualquier cifra.'],
    ['F', 'MAESTRO', 'Cursos reportados: vigentes del plan de referencia, no vigentes y del plan siguiente, con sus códigos equivalentes y semestre por carrera.'],
    ['F', 'EQUIVALENCIAS', 'Equivalencias derivadas del catálogo, con la hoja y fila que las respaldan.'],
    ['F', 'CONFLICTOS', 'Códigos ambiguos, vínculos eliminados por NO_EQUIVALENTES y homologaciones combinadas (varios cursos → uno).'],
    ['F', 'REVISION', 'Alertas de la última ejecución (sección 5).'],
    ['F', 'CODIGOS_SIN_HOMOLOGACION', 'Inventario de todos los códigos fuera de catálogo, con estado NUEVO, REAPARECE, YA INFORMADO o INVENTARIO INICIAL.'],
    ['F', 'ARCHIVOS / LOG', 'Archivos leídos en la carpeta y registro de cada ejecución.'],
    ['', '', ''],

    ['S', '8. PARÁMETROS DE CONFIG', ''],
    ['H', 'Parámetro', 'Descripción (valor por defecto)']
  ].concat(CONFIG_POR_DEFECTO.slice(1).map(function (f) {
    return ['F', f[0], f[2] + (f[1] ? ' (' + f[1] + ')' : '')];
  })).concat([
    ['', '', ''],
    ['S', '9. CÓMO SE ASIGNA EL CÓDIGO VIGENTE A CADA SECCIÓN (en este orden)', ''],
    ['P', '1. EXCEPCION', 'La sección (periodo + NRC) está en EXCEPCIONES.'],
    ['P', '2. EQUIVALENCIA', 'El código tiene una equivalencia derivada del catálogo o en EQUIVALENCIAS_MANUALES.'],
    ['P', '3. PROPIO', 'El código ya es un código vigente del MAESTRO.'],
    ['P', '4. LISTA_CRUZADA', 'Solo para electivos (patrón en CONFIG): se usa el único curso vigente de su lista cruzada en el Consolidado NRC.'],
    ['P', '5. SIN_REGLA', 'Se conserva el código original y no aparece en las vistas CURSOS.'],
    ['P', 'Derivación', 'Se vinculan los códigos de una misma fila de las hojas de homologación y los citados en las columnas «Homologación…» de los catálogos, menos los pares de NO_EQUIVALENTES. Dos códigos vigentes vinculados por homologación son el mismo curso (tasa conjunta) si además se dictaron en lista cruzada según el Consolidado NRC, o si tienen el mismo título; se reporta bajo el que continúa en el plan siguiente. Un código antiguo va al curso vigente que alcanza por la cadena de homologaciones; si alcanza varios, se desempata por título idéntico, luego por lista cruzada y, si no es posible, queda en CONFLICTOS.'],
    ['P', 'Porcentajes', '% aprobados = aprobados / (aprobados + reprobados).'],
    ['', '', ''],
    ['S', '10. PROBLEMAS FRECUENTES', ''],
    ['F', 'Error «Falta ID CARPETA»', 'Completar CONFIG → ID CARPETA con el ID o la URL de la carpeta.'],
    ['F', '«No se encontró un archivo de catálogos»', 'El nombre del consolidado de catálogos debe contener el texto de «PATRON ARCHIVO CATALOGOS» y estar convertido a Google Sheets.'],
    ['F', 'El catálogo tarda o falla al convertirse', 'El consolidado original trae miles de columnas vacías en algunas hojas. Eliminar las columnas sobrantes antes de subirlo.'],
    ['F', 'Una cifra no coincide con lo esperado', 'Filtrar BASE_CALCULADA por CODIGO_VIGENTE y PERIODO: muestra cada sección sumada y la regla que la asignó.'],
    ['F', 'Se editó una hoja azul', 'Se pierde en la próxima ejecución. Los cambios deben hacerse en el catálogo o en las hojas amarillas.']
  ]);
}

function crearInstrucciones_(ss) {
  var sh = ss.insertSheet(H2.INSTR, 0);
  var c = contenidoInstrucciones_();
  var valores = c.map(function (f) { return [f[1], f[2]]; });
  sh.getRange(1, 1, valores.length, 2).setValues(valores).setWrap(true).setVerticalAlignment('top').setFontSize(10);
  sh.setColumnWidth(1, 260);
  sh.setColumnWidth(2, 820);
  c.forEach(function (f, i) {
    var r = i + 1;
    if (f[0] === 'T') {
      sh.getRange(r, 1, 1, 2).merge().setFontSize(15).setFontWeight('bold').setFontColor('#ffffff').setBackground('#1f3864');
      sh.setRowHeight(r, 34);
    } else if (f[0] === 'S') {
      sh.getRange(r, 1, 1, 2).merge().setFontSize(12).setFontWeight('bold').setFontColor('#1f3864').setBackground('#d9e2f3');
    } else if (f[0] === 'H') {
      sh.getRange(r, 1, 1, 2).setFontWeight('bold').setBackground('#e7e6e6');
    } else if (f[0] === 'N') {
      sh.getRange(r, 1, 1, 2).merge().setFontStyle('italic').setFontColor('#595959');
    } else if (f[0] === 'F' || f[0] === 'P') {
      sh.getRange(r, 1).setFontWeight('bold');
    }
  });
  sh.setHiddenGridlines(true);
  sh.setTabColor('#38761d');
  ss.setActiveSheet(sh);
  ss.moveActiveSheet(1);
  return sh;
}

/* Clasificación por área tomada de la hoja «Cursos» del histórico original (Histórico Aprobados-Reprobados hasta 202610).
   [CODIGO, NOMBRE, AREA]. Solo se usa para crear la hoja AREAS la primera vez; después manda lo que diga esa hoja. */
var AREAS_POR_DEFECTO = [
  ['ICA5110', 'Gestión Residuos Sólidos y Remediación de Suelos', 'AMBIENTAL'],
  ['ICA5120', 'Air Quality and Environmental Pollution', 'AMBIENTAL'],
  ['ICA5150', 'Obras Civiles Sanitarias', 'AMBIENTAL'],
  ['ICA5210', 'Wastewater Treatment', 'AMBIENTAL'],
  ['ICA5220', 'Economía Ambiental y de los Recursos Naturales', 'AMBIENTAL'],
  ['ICA7000', 'Fundamentos de Ingeniería de Procesos', 'AMBIENTAL'],
  ['ICC3100', 'Paradigmas de Programación', 'COMPUTACION'],
  ['ICC3102', 'Programación de Bajo Nivel', 'COMPUTACION'],
  ['ICC3104', 'Pensamiento Algorítmico (HI)', 'COMPUTACION'],
  ['ICC3201', 'Sistemas Operativos y Redes', 'COMPUTACION'],
  ['ICC3202', 'Arquitectura de Computadores', 'COMPUTACION'],
  ['ICC3203', 'Estructuras de Datos y Algoritmos', 'COMPUTACION'],
  ['ICC3204', 'Bases de Datos', 'COMPUTACION'],
  ['ICC4101', 'Algorithms and Competitive Programming', 'COMPUTACION'],
  ['ICC4104', 'Fundamentos de Ciberseguridad', 'COMPUTACION'],
  ['ICC4105', 'Taller de Inteligencia Artificial (HI)', 'COMPUTACION'],
  ['ICC4130', 'Web Technologies', 'COMPUTACION'],
  ['ICC4203', 'Aplicaciones Móviles', 'COMPUTACION'],
  ['ICC4204', 'Introducción a la Ingeniería de Software', 'COMPUTACION'],
  ['ICC4205', 'Proyecto Desarrollo de Software', 'COMPUTACION'],
  ['ICC4206', 'Almacenamiento y Procesamiento Masivo de Datos', 'COMPUTACION'],
  ['ICC5106', 'Inteligencia Artificial Aplicada', 'COMPUTACION'],
  ['ICC5107', 'Sistemas Embebidos', 'COMPUTACION'],
  ['ICC5108', 'Software Design', 'COMPUTACION'],
  ['ICC5120', 'User Experience Design', 'COMPUTACION'],
  ['ICC5203', 'Gestión de Proyectos de Software', 'COMPUTACION'],
  ['ICC5204', 'Software Architecture', 'COMPUTACION'],
  ['ICC6110', 'Emprendimiento e Innovación en Software', 'COMPUTACION'],
  ['ICE3104', 'Análisis de Circuitos', 'ELECTRICA'],
  ['ICE3105', 'Señales y Sistemas', 'ELECTRICA'],
  ['ICE3106', 'Sistemas Digitales', 'ELECTRICA'],
  ['ICE3201', 'Sistemas Electrónicos', 'ELECTRICA'],
  ['ICE3202', 'Procesamiento de Señales', 'ELECTRICA'],
  ['ICE3203', 'Optical Systems', 'ELECTRICA'],
  ['ICE3206', 'Diseño de Sistemas Embebidos', 'ELECTRICA'],
  ['ICE4104', 'Conversión de Energía', 'ELECTRICA'],
  ['ICE4105', 'Sistemas Electrónicos Avanzados', 'ELECTRICA'],
  ['ICE4106', 'Introducción a las Comunicaciones', 'ELECTRICA'],
  ['ICE4107', 'Diseño y Desarrollo de Sistemas IoT (HI)', 'ELECTRICA'],
  ['ICE4203', 'Potencia Eléctrica', 'ELECTRICA'],
  ['ICE4204', 'Comunicaciones Digitales', 'ELECTRICA'],
  ['ICE4205', 'Proyecto de Diseño Eléctrico', 'ELECTRICA'],
  ['ICE4206', 'Control Automático', 'ELECTRICA'],
  ['ICE5102', 'Redes de Comunicación', 'ELECTRICA'],
  ['ICE5105', 'Mercados Eléctricos', 'ELECTRICA'],
  ['ICE5106', 'Sistemas de Potencia', 'ELECTRICA'],
  ['ICE5107', 'Fundamentos de Energias Renovables', 'ELECTRICA'],
  ['ICE5108', 'Artificial Intelligence', 'ELECTRICA'],
  ['ICE5109', 'Electrónica de Potencia', 'ELECTRICA'],
  ['ICE5203', 'Protecciones Eléctricas', 'ELECTRICA'],
  ['ICI3000', 'Estudio de Casos en Gestión de Operaciones', 'INDUSTRIAL'],
  ['ICI3101', 'Optimización', 'INDUSTRIAL'],
  ['ICI3103', 'Métodos Estadísticos para la Gestión', 'INDUSTRIAL'],
  ['ICI3104', 'Métodos Estadísticos (HI)', 'INDUSTRIAL'],
  ['ICI3130', 'Contabilidad y Estados Financieros', 'INDUSTRIAL'],
  ['ICI3204', 'Microeconomía', 'INDUSTRIAL'],
  ['ICI3205', 'Modelos Estocásticos', 'INDUSTRIAL'],
  ['ICI3206', 'Programación Matemática', 'INDUSTRIAL'],
  ['ICI4110', 'Econometría', 'INDUSTRIAL'],
  ['ICI4120', 'Finanzas I', 'INDUSTRIAL'],
  ['ICI4202', 'Simulación', 'INDUSTRIAL'],
  ['ICI4203', 'Macroeconomía', 'INDUSTRIAL'],
  ['ICI4210', 'Diseño y Evaluación de Proyectos Industriales', 'INDUSTRIAL'],
  ['ICI4220', 'Gestión de Operaciones', 'INDUSTRIAL'],
  ['ICI4230', 'Finanzas II', 'INDUSTRIAL'],
  ['ICI5000', 'Business Analytics', 'INDUSTRIAL'],
  ['ICI5010', 'Series de Tiempo', 'INDUSTRIAL'],
  ['ICI5020', 'Modelamiento del Transporte', 'INDUSTRIAL'],
  ['ICI5030', 'Gestión Financiera', 'INDUSTRIAL'],
  ['ICI5100', 'Instituciones Financieras', 'INDUSTRIAL'],
  ['ICI5110', 'Organización Industrial', 'INDUSTRIAL'],
  ['ICI5120', 'Marketing', 'INDUSTRIAL'],
  ['ICI5130', 'Logistics', 'INDUSTRIAL'],
  ['ICI5200', 'Deep Learning', 'INDUSTRIAL'],
  ['ICI5210', 'Gestión Estratégica', 'INDUSTRIAL'],
  ['ICI5220', 'Gestión de Personas y Desarrollo Organizacional', 'INDUSTRIAL'],
  ['ICI6010', 'Tópicos en Finanzas', 'INDUSTRIAL'],
  ['ICI6100', 'Tecnologías para la Transformación Digital', 'INDUSTRIAL'],
  ['ICQ3101', 'Balances de Materia y Energía', 'QUIMICA'],
  ['ICQ3102', 'Termodinámica Aplicada', 'QUIMICA'],
  ['ICQ3201', 'Ecología, Medio Ambiente y Energía', 'QUIMICA'],
  ['ICQ3202', 'Transferencia de Calor', 'QUIMICA'],
  ['ICQ3203', 'Transferencia de Masa', 'QUIMICA'],
  ['ICQ4101', 'Ingeniería Biológica', 'QUIMICA'],
  ['ICQ4102', 'Microbiología Industrial', 'QUIMICA'],
  ['ICQ4103', 'Química Inorgánica y Orgánica', 'QUIMICA'],
  ['ICQ4201', 'Cinética y Diseño de Reactores Químicos', 'QUIMICA'],
  ['ICQ4202', 'Ingeniería de Bioprocesos', 'QUIMICA'],
  ['ICQ4203', 'Máquinas de Transformación', 'QUIMICA'],
  ['ICQ4204', 'Process Design and Optimization', 'QUIMICA'],
  ['ICQ5101', 'Dinamica y Control de Procesos', 'QUIMICA'],
  ['ICQ5102', 'Diseño de Reactores Avanzados', 'QUIMICA'],
  ['ICQ5103', 'Formulación y Evaluación de Proyectos', 'QUIMICA'],
  ['ICQ5104', 'Laboratorio de Procesos', 'QUIMICA'],
  ['ICQ5201', 'Gestión y Administración Industrial', 'QUIMICA'],
  ['ICQ5202', 'Plant Design for Chemical Engineering', 'QUIMICA'],
  ['ICQ6101', 'Legislación Laboral, Seguridad e Impacto Ambiental', 'QUIMICA'],
  ['ING1100', 'Álgebra e Introducción al Cálculo', 'MATEMATICA'],
  ['ING1102', 'Fundamentos de Química', 'AMBIENTAL'],
  ['ING1103', 'Programación', 'COMPUTACION'],
  ['ING1105', 'Taller de Proyectos de Ingeniería', 'FACULTAD'],
  ['ING1106', 'Antropología Filosófica', 'FACULTAD CEG'],
  ['ING1107', 'Introducción al Álgebra y Geometría', 'MATEMATICA'],
  ['ING1108', 'Introducción al Cálculo', 'MATEMATICA'],
  ['ING1204', 'Biología de los Microorganismos', 'AMBIENTAL'],
  ['ING1205', 'Álgebra Lineal', 'MATEMATICA'],
  ['ING1206', 'Cálculo I', 'MATEMATICA'],
  ['ING1207', 'Introducción a la Mecánica', 'FISICA'],
  ['ING1208', 'Fundamentos de Economía', 'INDUSTRIAL'],
  ['ING1400', 'Bases para el Estudio de Ingeniería', 'FACULTAD'],
  ['ING2101', 'Ecuaciones Diferenciales', 'MATEMATICA'],
  ['ING2102', 'Cálculo II', 'MATEMATICA'],
  ['ING2105', 'Mecánica y Ondas', 'FISICA'],
  ['ING2106', 'Teoría de Probabilidades', 'MATEMATICA'],
  ['ING2201', 'Probabilidades y Estadística', 'MATEMATICA'],
  ['ING2202', 'Electricidad y Magnetismo', 'ELECTRICA'],
  ['ING2204', 'Estática', 'OBRAS CIVILES'],
  ['ING2206', 'Estadística Aplicada', 'INDUSTRIAL'],
  ['ING2207', 'Termodinámica', 'FISICA'],
  ['ING3104', 'Ética', 'FACULTAD CEG'],
  ['ING3212', 'Taller de Diseño Digital y Fabricación 3D (HI)', 'COMPUTACION'],
  ['ING4105', 'Filosofía de las Ciencias', 'FACULTAD CEG'],
  ['ING4106', 'Pre-Professional Practice', 'FACULTAD'],
  ['ING4140', 'Pensamiento de Diseño Aplicado a Ingeniería', 'FACULTAD'],
  ['ING5203', 'Proyecto de Titulo 1', 'FACULTAD'],
  ['ING5206', 'Seminario de Ética Profesional', 'FACULTAD CEG'],
  ['ING6100', 'Requisito Inglés ALTE 3', 'FACULTAD'],
  ['ING6103', 'Proyecto de Titulo 2', 'FACULTAD'],
  ['ING6104', 'Professional Practice', 'FACULTAD'],
  ['IOC3020', 'Teoría de Tráfico Vehicular', 'OBRAS CIVILES'],
  ['IOC3101', 'Mecánica de Materiales', 'OBRAS CIVILES'],
  ['IOC3103', 'Métodos Numéricos (IOC, ICA, ICQ)', 'OBRAS CIVILES'],
  ['IOC3201', 'Análisis Estructural', 'OBRAS CIVILES'],
  ['IOC3203', 'Fluid Mechanics', 'OBRAS CIVILES'],
  ['IOC3204', 'Introducción a la Geomecánica', 'OBRAS CIVILES'],
  ['IOC3205', 'Métodos Numéricos (HI)', 'OBRAS CIVILES'],
  ['IOC3220', 'Topografía Aplicada', 'OBRAS CIVILES'],
  ['IOC4010', 'Ingeniería y Gestión del Tránsito', 'OBRAS CIVILES'],
  ['IOC4101', 'Hormigón Armado', 'OBRAS CIVILES'],
  ['IOC4102', 'Materiales de Construcción', 'OBRAS CIVILES'],
  ['IOC4103', 'Hidráulica', 'OBRAS CIVILES'],
  ['IOC4201', 'Métodos Computacionales en Obras Civiles', 'OBRAS CIVILES'],
  ['IOC4202', 'Métodos y Técnicas de Construcción', 'OBRAS CIVILES'],
  ['IOC4206', 'Proyecto de Vialidad Urbana', 'OBRAS CIVILES'],
  ['IOC4208', 'Hidrología', 'OBRAS CIVILES'],
  ['IOC4209', 'Sistemas de Transporte', 'OBRAS CIVILES'],
  ['IOC5100', 'Dynamics of Structures', 'OBRAS CIVILES'],
  ['IOC5104', 'Evaluación de Proyectos de Ingeniería', 'OBRAS CIVILES'],
  ['IOC5105', 'Hidráulica Urbana', 'OBRAS CIVILES'],
  ['IOC5106', 'Cost Engineering', 'OBRAS CIVILES'],
  ['IOC5107', 'Finite Elements', 'OBRAS CIVILES'],
  ['IOC5120', 'Diseño en Acero', 'OBRAS CIVILES'],
  ['IOC5150', 'Fundaciones', 'OBRAS CIVILES'],
  ['IOC5203', 'Tecnología del Hormigón', 'OBRAS CIVILES'],
  ['IOC5204', 'Diseño Sismorresistente', 'OBRAS CIVILES'],
  ['IOC5205', 'Hormigón Armado Avanzado', 'OBRAS CIVILES'],
  ['IOC5206', 'Administración y Control de Proyectos', 'OBRAS CIVILES'],
  ['IOC5207', 'Ingeniería Vial', 'OBRAS CIVILES'],
  ['IOC6101', 'Proyecto Civil (DPI)', 'OBRAS CIVILES'],
  ['IOC6102', 'Proyecto Civil (Estructuras)', 'OBRAS CIVILES']
];

/* ========================================================================= */
/*  DERIVACIÓN DE EQUIVALENCIAS DESDE EL CONSOLIDADO DE CATÁLOGOS             */
/*  (no usa ningún cálculo previo: solo catálogos, hojas de homologación      */
/*   y los pares NO_EQUIVALENTES definidos a mano)                            */
/* ========================================================================= */
/*
 *  Fuentes de vínculos (aristas) entre códigos:
 *    a) Hojas de homologación por carrera (ICC, IOC, ICA, ICE, ICI, ICQ):
 *       los códigos de una misma fila (PE 2027 / 2026 / 2025 / 2022 / 2016)
 *       quedan vinculados.
 *    b) Columnas "Homologación…" de los catálogos: los códigos citados en el
 *       texto (p. ej. "Álgebra Lineal (ING 1201)") se vinculan al código de esa fila.
 *    Se eliminan los vínculos entre los pares de NO_EQUIVALENTES.
 *
 *  Resolución:
 *    1. Cursos de referencia = catálogo del plan de referencia (CONFIG).
 *    2. Si dos cursos de referencia están vinculados por homologación y además
 *       se dictan en lista cruzada (Consolidado NRC) o tienen el mismo título,
 *       son un mismo curso con distinto código (p. ej. ICA4230 e ICQ4202) y su
 *       tasa es la conjunta. Código vigente: el que continúa en el plan
 *       siguiente; si empatan, el de plan más reciente y luego orden alfabético.
 *    3. Cada código antiguo se asigna al curso de referencia que alcanza
 *       recorriendo vínculos solo a través de códigos antiguos. Si alcanza
 *       más de uno, se desempata por título idéntico y luego por lista
 *       cruzada; si persiste la
 *       ambigüedad, queda en CONFLICTOS para que se resuelva a mano.
 *    4. Los grupos que no llegan a ningún curso de referencia forman cursos
 *       «NO VIGENTE» (planes anteriores) o «PLAN SIGUIENTE» (cursos nuevos).
 */

var RE_CODIGO = /\b([A-Z]{3})\s?(\d{4})\b/g;

function codigosEnTexto_(s) {
  var t = txt_(s).toUpperCase();
  var out = [], m;
  RE_CODIGO.lastIndex = 0;
  while ((m = RE_CODIGO.exec(t)) !== null) out.push(m[1] + m[2]);
  return out;
}

function normTitulo_(s) {
  return txt_(s).toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '')
    .replace(/[^a-z0-9()]+/g, ' ').trim();
}

function anioPlan_(s) {
  var m = txt_(s).match(/(20\d\d)/);
  return m ? parseInt(m[1], 10) : 0;
}

/** Lee una hoja de catálogo (encabezado con CODIGO/MATERIA/CURSO/TITULO en las primeras filas). */
function leerCatalogo_(matriz, nombre) {
  for (var i = 0; i < Math.min(6, matriz.length); i++) {
    var k = matriz[i].map(headerKey_);
    var iM = k.indexOf('MATERIA'), iC = k.indexOf('CURSO'), iT = k.indexOf('TITULO');
    if (iM >= 0 && iC >= 0 && iT >= 0) {
      var colsHom = [], colsSem = {};
      k.forEach(function (h, j) {
        if (h.indexOf('HOMOLOGACION') === 0) colsHom.push(j);
        if (['PLAN COMUN', 'ICI', 'IOC', 'ICE', 'ICC', 'ICA', 'ICQ'].indexOf(h) >= 0 && colsSem[h] === undefined) colsSem[h] = j;
      });
      var filas = [];
      for (var r = i + 1; r < matriz.length; r++) {
        var f = matriz[r];
        var cod = normCodigo_(txt_(f[iM]) + normCurso_(f[iC]));
        if (!/^[A-Z]{3}\d{4}$/.test(cod)) continue;
        var sem = {};
        Object.keys(colsSem).forEach(function (h) { sem[h] = txt_(f[colsSem[h]]); });
        filas.push({
          cod: cod, titulo: txt_(f[iT]), sem: sem, fila: r + 1,
          homologacion: colsHom.map(function (j) { return { col: txt_(matriz[i][j]).split('\n')[0], texto: txt_(f[j]) }; })
        });
      }
      return filas;
    }
  }
  throw new Error('No encontré el encabezado MATERIA/CURSO/TITULO en la hoja de catálogo "' + nombre + '".');
}

/** Lee una hoja de homologación (fila 1: planes; fila 2: CODIGO / Asignatura). */
function leerHomologacion_(matriz, nombre) {
  if (matriz.length < 3) return [];
  var hdr = matriz[1].map(headerKey_);
  var cols = [];
  hdr.forEach(function (h, j) {
    if (h === 'CODIGO') {
      var plan = txt_(matriz[0][j]) || txt_(matriz[0][j - 1]);
      cols.push({ j: j, plan: plan, anio: anioPlan_(plan) });
    }
  });
  var filas = [];
  for (var r = 2; r < matriz.length; r++) {
    var items = [];
    var combinados = [];
    cols.forEach(function (c) {
      var cods = codigosEnTexto_(matriz[r][c.j]);
      cods.forEach(function (cod) {
        items.push({ cod: cod, plan: c.plan, anio: c.anio, titulo: txt_(matriz[r][c.j + 1]) });
      });
      var texto = txt_(matriz[r][c.j]) + ' ' + txt_(matriz[r][c.j + 1]);
      if (cods.length > 1 && /[,+]|\by\b/i.test(texto)) combinados.push({ plan: c.plan, cods: cods, texto: texto });
    });
    if (items.length) filas.push({ fila: r + 1, items: items, combinados: combinados });
  }
  return filas;
}

/**
 * @param {Object} inp
 *   inp.hojas        {nombreHoja: matriz} del consolidado de catálogos
 *   inp.cfg          {planReferencia, planSiguiente, catalogosHistoricos:[...], hojasHomologacion:[...]}
 *   inp.noEquiv      [[codigosA, codigosB, descripcion], ...]
 *   inp.manuales     [{ORIGEN, VIGENTE, OBS}]  equivalencias forzadas (opcional)
 *   inp.paresLC      {'A|B': 'periodo LC'}  códigos dictados en una misma lista cruzada (opcional)
 */
function derivarEquivalencias(inp) {
  var cfg = inp.cfg;
  var titulos = {};      // cod -> {tituloNorm: tituloOriginal}
  var anio = {};         // cod -> año de plan más reciente en que aparece
  var aristas = {};      // cod -> {vecino: [fuentes]}
  var enCatalogo = {};   // cod -> [nombres de catálogo]
  var semestres = {};    // cod -> sem (del plan de referencia)
  var avisos = [];
  var combinadas = [];   // homologaciones de varios cursos → uno (candidatas a NO_EQUIVALENTES)

  function addTitulo(c, t) { if (!t) return; (titulos[c] = titulos[c] || {})[normTitulo_(t)] = t; }
  function addAnio(c, a) { if (a && (!anio[c] || a > anio[c])) anio[c] = a; }

  // Pares excluidos
  var excluidos = {};
  (inp.noEquiv || []).forEach(function (p) {
    var A = codigosEnTexto_(p[0]), B = codigosEnTexto_(p[1]);
    A.forEach(function (a) { B.forEach(function (b) { excluidos[a + '|' + b] = excluidos[b + '|' + a] = txt_(p[2]) || 'NO_EQUIVALENTES'; }); });
  });
  var aristasExcluidas = {};
  function addArista(a, b, fuente) {
    if (!a || !b || a === b) return;
    if (excluidos[a + '|' + b]) { aristasExcluidas[[a, b].sort().join(' ↔ ')] = fuente; return; }
    ((aristas[a] = aristas[a] || {})[b] = aristas[a][b] || []).push(fuente);
    ((aristas[b] = aristas[b] || {})[a] = aristas[b][a] || []).push(fuente);
  }

  // Catálogos
  var catalogos = [cfg.planReferencia, cfg.planSiguiente].concat(cfg.catalogosHistoricos || []).filter(String);
  var filasCat = {};
  catalogos.forEach(function (nombre) {
    if (!inp.hojas[nombre]) { avisos.push(['CATALOGO_NO_ENCONTRADO', nombre]); return; }
    var filas = leerCatalogo_(inp.hojas[nombre], nombre);
    filasCat[nombre] = filas;
    var a = anioPlan_(nombre);
    filas.forEach(function (f) {
      (enCatalogo[f.cod] = enCatalogo[f.cod] || []).push(nombre);
      addTitulo(f.cod, f.titulo);
      addAnio(f.cod, a);
      if (nombre === cfg.planReferencia) semestres[f.cod] = f.sem;
      f.homologacion.forEach(function (h) {
        codigosEnTexto_(h.texto).forEach(function (c) {
          addArista(f.cod, c, nombre + ' fila ' + f.fila + ' (' + h.col + ')');
        });
      });
    });
  });

  // Hojas de homologación
  (cfg.hojasHomologacion || []).forEach(function (nombre) {
    if (!inp.hojas[nombre]) { avisos.push(['HOJA_HOMOLOGACION_NO_ENCONTRADA', nombre]); return; }
    leerHomologacion_(inp.hojas[nombre], nombre).forEach(function (f) {
      f.items.forEach(function (it) { addTitulo(it.cod, it.titulo); addAnio(it.cod, it.anio); });
      f.combinados.forEach(function (cb) {
        var otros = f.items.filter(function (it) { return cb.cods.indexOf(it.cod) < 0; }).map(function (it) { return it.cod; })
          .filter(function (c, i, a) { return a.indexOf(c) === i; });
        combinadas.push([cb.cods.join(' + '), otros.join(', '), nombre + ' fila ' + f.fila + ' (' + cb.plan + ')', cb.texto]);
      });
      for (var x = 0; x < f.items.length; x++) {
        for (var y = x + 1; y < f.items.length; y++) {
          addArista(f.items[x].cod, f.items[y].cod, 'Homologación ' + nombre + ' fila ' + f.fila);
        }
      }
    });
  });

  var REF = {}, SIG = {};
  (filasCat[cfg.planReferencia] || []).forEach(function (f) { REF[f.cod] = true; });
  (filasCat[cfg.planSiguiente] || []).forEach(function (f) { SIG[f.cod] = true; });

  function comparten(a, b) {
    var ta = titulos[a] || {}, tb = titulos[b] || {};
    return Object.keys(ta).some(function (t) { return tb[t] !== undefined; });
  }
  function tituloDe(c) {
    var t = titulos[c] || {};
    // preferir el título del catálogo de referencia
    var fr = (filasCat[cfg.planReferencia] || []).filter(function (f) { return f.cod === c; })[0];
    if (fr) return fr.titulo;
    var k = Object.keys(t); return k.length ? t[k[0]] : '';
  }
  function mejor(lista) {   // elige código vigente dentro de un grupo
    return lista.slice().sort(function (a, b) {
      var sa = SIG[a] ? 1 : 0, sb = SIG[b] ? 1 : 0;
      if (sa !== sb) return sb - sa;
      var aa = anio[a] || 0, ab = anio[b] || 0;
      if (aa !== ab) return ab - aa;
      return a < b ? -1 : 1;
    })[0];
  }

  // Paso 2: alias entre cursos de referencia con el mismo título y vinculados
  var refCods = Object.keys(REF).sort();
  var parRef = {};
  function f_(x) { if (parRef[x] === undefined) parRef[x] = x; while (parRef[x] !== x) { parRef[x] = parRef[parRef[x]]; x = parRef[x]; } return x; }
  refCods.forEach(f_);
  // alcanzables entre referencias a través de códigos antiguos
  function alcanzaRef(origen) {
    var vistos = {}; vistos[origen] = true;
    var cola = [origen], refs = {};
    while (cola.length) {
      var c = cola.shift();
      Object.keys(aristas[c] || {}).forEach(function (v) {
        if (vistos[v]) return;
        vistos[v] = true;
        if (REF[v]) { refs[v] = true; return; }
        cola.push(v);
      });
    }
    return Object.keys(refs);
  }
  var manuales = {};
  (inp.manuales || []).forEach(function (m) {
    var o = normCodigo_(m.ORIGEN), v = normCodigo_(m.VIGENTE);
    if (o && v && o !== v) manuales[o] = v;
  });
  // Pares de códigos dictados en una misma lista cruzada (Consolidado NRC): 'A|B' -> 'periodo LC'
  var paresLC = inp.paresLC || {};
  function enLC(a, b) { return paresLC[a + '|' + b] || paresLC[b + '|' + a] || ''; }

  // Paso 2: dos cursos vigentes vinculados por homologación son el mismo curso si
  //   (a) además se dictan en lista cruzada (son el mismo curso con distinto código), o
  //   (b) tienen exactamente el mismo título.
  var aliasTraza = [], motivoAlias = {};
  refCods.forEach(function (r) {
    alcanzaRef(r).forEach(function (r2) {
      if (r2 <= r || excluidos[r + '|' + r2]) return;
      var lc = enLC(r, r2), mot = '';
      if (lc) mot = 'homologado con ' + '%OTRO%' + ' y dictado en lista cruzada (' + lc + ')';
      else if (comparten(r, r2)) mot = 'homologado con ' + '%OTRO%' + ' y con el mismo título';
      if (!mot) return;
      parRef[f_(r)] = f_(r2);
      aliasTraza.push([r, r2, lc ? 'LISTA CRUZADA ' + lc : 'TITULO']);
      motivoAlias[r] = motivoAlias[r] || mot.replace('%OTRO%', r2);
      motivoAlias[r2] = motivoAlias[r2] || mot.replace('%OTRO%', r);
    });
  });
  // Equivalencias manuales entre dos cursos vigentes (p. ej. IOC3205 → IOC3103): se unen en un solo curso
  var manualRef = {}, destinoManual = {};
  Object.keys(manuales).forEach(function (o) {
    var v = manuales[o];
    if (REF[o] && REF[v]) { parRef[f_(o)] = f_(v); manualRef[o] = true; destinoManual[v] = true; }
  });
  var grupoRef = {};
  refCods.forEach(function (r) { (grupoRef[f_(r)] = grupoRef[f_(r)] || []).push(r); });
  var vigenteDeRef = {};
  Object.keys(grupoRef).forEach(function (k) {
    var g = grupoRef[k];
    // Manda el destino de una equivalencia manual; si no hay, el que continúa en el plan siguiente
    var forzados = g.filter(function (r) { return destinoManual[r] && !manualRef[r]; });
    var v = forzados.length ? mejor(forzados) : mejor(g);
    g.forEach(function (r) { vigenteDeRef[r] = v; });
  });

  // Paso 3: códigos antiguos
  var equiv = [];      // [origen, vigente, metodo, traza]
  var conflictos = [];
  var asignado = {};
  refCods.forEach(function (r) {
    if (vigenteDeRef[r] !== r && manualRef[r]) {
      equiv.push([r, vigenteDeRef[r], 'MANUAL', 'Hoja EQUIVALENCIAS_MANUALES (dos cursos vigentes unidos en uno)']);
    } else if (vigenteDeRef[r] !== r) {
      var mot = motivoAlias[r] || '';
      equiv.push([r, vigenteDeRef[r], /lista cruzada/.test(mot) ? 'MISMO CURSO (HOMOLOGACION + LISTA CRUZADA)' : 'MISMO CURSO (HOMOLOGACION + TITULO)',
        'Vigentes ambos: ' + mot + '. Se reporta como ' + vigenteDeRef[r] + (SIG[vigenteDeRef[r]] ? ' (continúa en ' + cfg.planSiguiente + ')' : ' (el más reciente)')]);
    }
    asignado[r] = vigenteDeRef[r];
  });


  var todos = Object.keys(aristas).concat(Object.keys(enCatalogo)).filter(function (c, i, a) { return a.indexOf(c) === i; }).sort();
  todos.forEach(function (c) {
    if (REF[c]) return;
    if (manuales[c]) { asignado[c] = manuales[c]; equiv.push([c, manuales[c], 'MANUAL', 'Hoja EQUIVALENCIAS_MANUALES']); return; }
    var refs = alcanzaRef(c);
    var grupos = {};
    refs.forEach(function (r) { grupos[vigenteDeRef[r]] = true; });
    var g = Object.keys(grupos);
    if (g.length === 1) {
      asignado[c] = g[0];
      var dir = Object.keys(aristas[c] || {}).filter(function (v) { return REF[v]; });
      var fuente = dir.length ? (aristas[c][dir[0]][0]) : 'cadena de homologaciones vía ' + Object.keys(aristas[c] || {}).join(', ');
      equiv.push([c, g[0], 'HOMOLOGACION', fuente]);
    } else if (g.length > 1) {
      var porTitulo = g.filter(function (v) {
        return comparten(c, v) || grupoRef[f_(v)].some(function (r) { return comparten(c, r); });
      });
      var porLC = g.filter(function (v) {
        return grupoRef[f_(v)].some(function (r) { return enLC(c, r); });
      });
      if (porTitulo.length === 1) {
        asignado[c] = porTitulo[0];
        equiv.push([c, porTitulo[0], 'HOMOLOGACION + TITULO', 'Vinculado a ' + g.join(', ') + '; se eligió por título idéntico']);
      } else if (porLC.length === 1) {
        asignado[c] = porLC[0];
        equiv.push([c, porLC[0], 'HOMOLOGACION + LISTA CRUZADA', 'Vinculado a ' + g.join(', ') + '; se eligió porque se dictó en lista cruzada con ' + porLC[0]]);
      } else {
        conflictos.push([c, tituloDe(c), g.join(' / '), g.map(tituloDe).join(' / '),
          'Vinculado a más de un curso vigente. Resolver con EQUIVALENCIAS_MANUALES o NO_EQUIVALENTES']);
      }
    }
  });

  // Equivalencias manuales de códigos que no aparecen en el catálogo (p. ej. Plan 2011)
  Object.keys(manuales).forEach(function (o) {
    if (asignado[o] !== undefined || REF[o]) return;
    asignado[o] = manuales[o];
    equiv.push([o, manuales[o], 'MANUAL', 'Hoja EQUIVALENCIAS_MANUALES (código fuera del catálogo)']);
  });

  // Paso 4: grupos sin curso de referencia
  var sinRef = todos.filter(function (c) { return !REF[c] && asignado[c] === undefined && !conflictos.some(function (x) { return x[0] === c; }); });
  var par2 = {};
  function g_(x) { if (par2[x] === undefined) par2[x] = x; while (par2[x] !== x) { par2[x] = par2[par2[x]]; x = par2[x]; } return x; }
  sinRef.forEach(function (c) {
    g_(c);
    Object.keys(aristas[c] || {}).forEach(function (v) { if (sinRef.indexOf(v) >= 0) par2[g_(c)] = g_(v); });
  });
  var grupos2 = {};
  sinRef.forEach(function (c) { (grupos2[g_(c)] = grupos2[g_(c)] || []).push(c); });
  var estado = {};
  Object.keys(grupos2).forEach(function (k) {
    var g = grupos2[k], v = mejor(g);
    estado[v] = SIG[v] ? 'PLAN SIGUIENTE (' + cfg.planSiguiente + ')' : 'NO VIGENTE';
    g.forEach(function (c) {
      asignado[c] = v;
      if (c !== v) equiv.push([c, v, 'HOMOLOGACION (curso no vigente)', Object.keys(aristas[c] || {}).map(function (n) { return aristas[c][n][0]; })[0] || '']);
    });
  });

  // Maestro: cursos de referencia (vigentes) + grupos sin referencia
  var maestroHdr = ['CODIGO_VIGENTE', 'NOMBRE', 'ESTADO', 'CODIGOS_EQUIVALENTES', 'SEM PLAN COMUN', 'SEM ICI', 'SEM IOC', 'SEM ICE', 'SEM ICC', 'SEM ICA', 'SEM ICQ'];
  var equivPorVig = {};
  equiv.forEach(function (e) { (equivPorVig[e[1]] = equivPorVig[e[1]] || []).push(e[0]); });
  var vigentes = Object.keys(grupoRef).map(function (k) { return vigenteDeRef[grupoRef[k][0]]; });
  var filasMaestro = [];
  vigentes.sort(function (a, b) { return normTitulo_(tituloDe(a)) < normTitulo_(tituloDe(b)) ? -1 : 1; }).forEach(function (v) {
    var sem = {};
    grupoRef[f_(v)].forEach(function (r) {
      var s = semestres[r] || {};
      Object.keys(s).forEach(function (h) { if (s[h]) sem[h] = sem[h] ? sem[h] + ' / ' + s[h] : s[h]; });
    });
    filasMaestro.push([v, tituloDe(v), 'VIGENTE (' + cfg.planReferencia + ')', (equivPorVig[v] || []).sort().join(', '),
      sem['PLAN COMUN'] || '', sem.ICI || '', sem.IOC || '', sem.ICE || '', sem.ICC || '', sem.ICA || '', sem.ICQ || '']);
  });
  Object.keys(estado).sort(function (a, b) { return normTitulo_(tituloDe(a)) < normTitulo_(tituloDe(b)) ? -1 : 1; }).forEach(function (v) {
    filasMaestro.push([v, tituloDe(v), estado[v], (equivPorVig[v] || []).sort().join(', '), '', '', '', '', '', '', '']);
  });

  var excl = Object.keys(aristasExcluidas).map(function (k) { return [k, aristasExcluidas[k]]; });

  return {
    equivalencias: equiv.sort(function (a, b) { return a[0] < b[0] ? -1 : 1; }),
    conflictos: conflictos, maestroHdr: maestroHdr, maestro: filasMaestro,
    aristasExcluidas: excl, alias: aliasTraza, avisos: avisos,
    conocidos: todos.reduce(function (o, c) { o[c] = true; return o; }, {}),
    combinadas: combinadas.filter(function (c) {
      var A = c[0].split(' + '), B = c[1].split(', ');
      return !A.every(function (a) { return B.every(function (b) { return excluidos[a + '|' + b]; }); });
    })
  };
}

/*  NÚCLEO DE CÁLCULO (compartido con la versión 1)  */

/* ------------------------------------------------------------------------- */
/*  Utilidades de normalización                                              */
/* ------------------------------------------------------------------------- */

function txt_(v) {
  if (v === null || v === undefined) return '';
  if (typeof v === 'number') return (Math.round(v) === v) ? String(v) : String(v);
  return String(v).replace(/\u00a0/g, ' ').trim();
}

function normPeriodo_(v) {
  var s = txt_(v).replace(/\.0+$/, '');
  return s;
}

function normNRC_(v) {
  return txt_(v).replace(/\.0+$/, '').toUpperCase();
}

function normCurso_(v) {
  var s = txt_(v).replace(/\.0+$/, '');
  if (/^\d+$/.test(s) && s.length < 4) s = ('0000' + s).slice(-4);
  return s.toUpperCase();
}

function normCodigo_(v) {
  return txt_(v).replace(/\s+/g, '').toUpperCase();
}

function num_(v) {
  if (v === null || v === undefined || v === '') return 0;
  if (typeof v === 'number') return v;
  var n = parseFloat(String(v).replace(',', '.'));
  return isNaN(n) ? 0 : n;
}

function headerKey_(h) {
  return txt_(h).toUpperCase()
    .normalize('NFD').replace(/[\u0300-\u036f]/g, '')
    .replace(/[^A-Z0-9%]+/g, ' ').trim();
}

/**
 * Convierte una matriz (con filas de título opcionales) en objetos,
 * localizando la fila de encabezado por las columnas requeridas.
 * alias: { campo: ['NOMBRE COLUMNA', 'OTRO NOMBRE'] }
 */
function tablaAObjetos_(matriz, alias, requeridos, nombreHoja) {
  var filaHdr = -1, mapa = null;
  var limite = Math.min(matriz.length, 30);
  for (var i = 0; i < limite && filaHdr < 0; i++) {
    var keys = matriz[i].map(headerKey_);
    var m = {};
    Object.keys(alias).forEach(function (campo) {
      for (var a = 0; a < alias[campo].length; a++) {
        var idx = keys.indexOf(headerKey_(alias[campo][a]));
        if (idx >= 0) { m[campo] = idx; break; }
      }
    });
    var ok = requeridos.every(function (c) { return m[c] !== undefined; });
    if (ok) { filaHdr = i; mapa = m; }
  }
  if (filaHdr < 0) {
    throw new Error('No encontré el encabezado en la hoja "' + nombreHoja +
      '". Columnas requeridas: ' + requeridos.join(', '));
  }
  var out = [];
  for (var r = filaHdr + 1; r < matriz.length; r++) {
    var fila = matriz[r];
    var vacia = true;
    for (var c = 0; c < fila.length; c++) { if (fila[c] !== '' && fila[c] !== null) { vacia = false; break; } }
    if (vacia) continue;
    var o = {};
    Object.keys(mapa).forEach(function (campo) { o[campo] = fila[mapa[campo]]; });
    out.push(o);
  }
  return out;
}

var ALIAS = {
  UG206: {
    PERIODO: ['PERIODO'], ESCUELA: ['ESCUELA'], NRC: ['NRC'], MATERIA: ['MATERIA'],
    CURSO: ['CURSO'], SECCION: ['SECCION', 'SECC'], NOMBRE: ['NOMBRE RAMO', 'TITULO'],
    PROFESOR: ['PROFESOR'], TOTAL: ['TOTAL'], APROBADOS: ['APROBADOS'],
    REPROBADOS: ['REPROBADOS'], PROMEDIO: ['PROMEDIO']
  },
  NRC: {
    PERIODO: ['PERIODO'], ESCUELA: ['ESCUELA'], NRC: ['NRC'],
    LC: ['LISTA CRUZADA', 'LC'], MATERIA: ['MATERIA'], CURSO: ['CURSO'],
    SECCION: ['SECC', 'SECCION'], TITULO: ['TITULO'], INSCRITOS: ['INSCRITOS'],
    CALIFICABLE: ['CALIFICABLE']
  },
  EQUIV: {
    ORIGEN: ['CODIGO_ORIGEN'], VIGENTE: ['CODIGO_VIGENTE'],
    DESDE: ['PERIODO_DESDE'], HASTA: ['PERIODO_HASTA'],
    FUENTE: ['FUENTE'], OBS: ['OBSERVACION']
  },
  EXCEP: {
    PERIODO: ['PERIODO'], NRC: ['NRC'], ORIGEN: ['CODIGO_ORIGEN'],
    VIGENTE: ['CODIGO_VIGENTE'], OBS: ['OBSERVACION']
  }
};

/* ------------------------------------------------------------------------- */
/*  NÚCLEO DE CÁLCULO (puro: no usa SpreadsheetApp)                          */
/* ------------------------------------------------------------------------- */

/**
 * @param {Object} inp
 *   inp.config   {periodoInicio, sufijos:[...], escuela, periodosRevision}
 *   inp.maestro  {encabezado:[...], filas:[[...]], colCodigo:int, colNombre:int}
 *   inp.ug206    [objetos UG206]
 *   inp.nrc      [objetos NRC]
 *   inp.equiv    [objetos EQUIVALENCIAS]
 *   inp.excep    [objetos EXCEPCIONES]
 *   inp.anterior {'COD|PER': [aprob, reprob]}  resultados de la corrida anterior
 */
function calcular(inp) {
  var cfg = inp.config;
  // Tipos de periodo: cada vista agrupa terminaciones (10/20 regular, 65 verano, 18 invierno)
  var vistas = cfg.vistas || [{ nombre: 'REGULAR', sufijos: cfg.sufijos }];
  var sufijos = [], tipoDeSufijo = {};
  vistas.forEach(function (v) { v.sufijos.forEach(function (x) { sufijos.push(x); tipoDeSufijo[x] = v.nombre; }); });
  function tipoDe(per) { return tipoDeSufijo[per.slice(-2)] || ''; }
  var conocidos = inp.codigosConocidos || null;          // códigos presentes en catálogos/homologaciones
  var periodosPrevios = inp.periodosAnteriores || {};     // periodos de la corrida anterior
  var primeraCorrida = Object.keys(periodosPrevios).length === 0;
  var escuelas = txt_(cfg.escuela || '').toUpperCase().split(/[,; ]+/).filter(String);
  var patronLC = new RegExp(cfg.patronElectivos || '^[A-Z]{3}0\\d{3}$');
  var alertas = [];

  // ---- Maestro --------------------------------------------------------------
  var maestro = {};            // codigo vigente -> {nombre, fila}
  var ordenMaestro = [];
  inp.maestro.filas.forEach(function (f) {
    var cod = normCodigo_(f[inp.maestro.colCodigo]);
    if (!cod) return;
    if (maestro[cod]) {
      alertas.push(['MAESTRO_DUPLICADO', '', '', cod, '', 'El código vigente aparece dos veces en CURSOS_MAESTRO', '']);
      return;
    }
    maestro[cod] = { nombre: txt_(f[inp.maestro.colNombre]), fila: f };
    ordenMaestro.push(cod);
  });

  // ---- Equivalencias --------------------------------------------------------
  var equiv = {};              // origen -> [{vigente, desde, hasta}]
  inp.equiv.forEach(function (e) {
    var o = normCodigo_(e.ORIGEN), v = normCodigo_(e.VIGENTE);
    if (!o || !v) return;
    (equiv[o] = equiv[o] || []).push({
      vigente: v, desde: normPeriodo_(e.DESDE) || '000000', hasta: normPeriodo_(e.HASTA) || '999999'
    });
  });
  function buscarEquiv(cod, per) {
    var l = equiv[cod];
    if (!l) return null;
    var hits = l.filter(function (x) { return per >= x.desde && per <= x.hasta; });
    if (hits.length === 0) return null;
    return hits[0].vigente;
  }
  // Validación: destinos que no existen en el maestro
  Object.keys(equiv).forEach(function (o) {
    equiv[o].forEach(function (x) {
      if (!maestro[x.vigente] && x.vigente !== o) {
        alertas.push(['EQUIV_DESTINO_FUERA_MAESTRO', '', '', o, x.vigente,
          'La equivalencia apunta a un código que no está en CURSOS_MAESTRO', '']);
      }
    });
  });

  // ---- Excepciones ----------------------------------------------------------
  var excep = {};              // per|nrc|cod  y  per|nrc|*
  inp.excep.forEach(function (e) {
    var p = normPeriodo_(e.PERIODO), n = normNRC_(e.NRC), v = normCodigo_(e.VIGENTE);
    if (!p || !n || !v) return;
    var o = normCodigo_(e.ORIGEN) || '*';
    excep[p + '|' + n + '|' + o] = v;
  });

  // ---- Listas cruzadas desde el Consolidado NRC -----------------------------
  var nrcInfo = {};            // per|nrc -> {lc, cod}
  var lcMiembros = {};         // per|lc  -> {cod: true}
  var nrcConsolidado = {};     // per|nrc|cod -> {titulo, inscritos}
  inp.nrc.forEach(function (r) {
    var per = normPeriodo_(r.PERIODO), n = normNRC_(r.NRC);
    if (!per || !n) return;
    if (escuelas.length && r.ESCUELA !== undefined && escuelas.indexOf(txt_(r.ESCUELA).toUpperCase()) < 0) return;
    var cod = normCodigo_(txt_(r.MATERIA) + normCurso_(r.CURSO));
    var lc = txt_(r.LC).toUpperCase();
    var k = per + '|' + n;
    if (!nrcInfo[k]) nrcInfo[k] = { lc: lc, cod: cod };
    else if (lc && !nrcInfo[k].lc) nrcInfo[k].lc = lc;
    if (lc) { var kk = per + '|' + lc; (lcMiembros[kk] = lcMiembros[kk] || {})[cod] = true; }
    var kc = k + '|' + cod;
    var ins = num_(r.INSCRITOS);
    if (txt_(r.CALIFICABLE).toUpperCase() === 'N') return;   // secciones no calificables no se esperan en UG206
    if (!nrcConsolidado[kc]) nrcConsolidado[kc] = { titulo: txt_(r.TITULO), inscritos: ins, per: per, nrc: n, cod: cod };
    else nrcConsolidado[kc].inscritos = Math.max(nrcConsolidado[kc].inscritos, ins);
  });

  function vigenteDeCodigo(cod, per) {
    var e = buscarEquiv(cod, per);
    if (e) return e;
    if (maestro[cod]) return cod;
    return null;
  }

  // ---- Asignación del código vigente a cada fila de UG206 -------------------
  var base = [];
  var periodosSet = {};
  var sinRegla = {};
  inp.ug206.forEach(function (r) {
    var per = normPeriodo_(r.PERIODO);
    if (!per || per < cfg.periodoInicio) return;
    if (sufijos.indexOf(per.slice(-2)) < 0) return;
    var n = normNRC_(r.NRC);
    var cod = normCodigo_(txt_(r.MATERIA) + normCurso_(r.CURSO));
    var vig = null, metodo = '', detalle = '';

    var ex = excep[per + '|' + n + '|' + cod] || excep[per + '|' + n + '|*'];
    if (ex) { vig = ex; metodo = 'EXCEPCION'; }
    if (!vig) {
      var e = buscarEquiv(cod, per);
      if (e) { vig = e; metodo = (e === cod) ? 'EQUIVALENCIA (propio)' : 'EQUIVALENCIA'; }
    }
    if (!vig && maestro[cod]) { vig = cod; metodo = 'PROPIO'; }
    if (!vig && patronLC.test(cod)) {
      var info = nrcInfo[per + '|' + n];
      if (info && info.lc) {
        var miembros = Object.keys(lcMiembros[per + '|' + info.lc] || {});
        var cands = {};
        miembros.forEach(function (m) {
          var v = vigenteDeCodigo(m, per);
          if (v && maestro[v]) cands[v] = true;
        });
        var lista = Object.keys(cands);
        if (lista.length === 1) {
          vig = lista[0]; metodo = 'LISTA_CRUZADA'; detalle = info.lc + ': ' + miembros.join(', ');
        } else if (lista.length > 1) {
          detalle = info.lc + ': ' + miembros.join(', ');
          alertas.push(['LC_AMBIGUA', per, n, cod, lista.join(' / '),
            'La lista cruzada tiene más de un curso del maestro; defina una EXCEPCION', detalle]);
        }
      }
    }
    if (!vig) {
      vig = cod; metodo = 'SIN_REGLA';
      var ks = per + '|' + cod;
      if (!sinRegla[ks]) sinRegla[ks] = { per: per, cod: cod, nombre: txt_(r.NOMBRE), total: 0, nrcs: [] };
      sinRegla[ks].total += num_(r.TOTAL);
      sinRegla[ks].nrcs.push(n);
    }
    periodosSet[per] = true;
    base.push({
      PERIODO: per, TIPO_PERIODO: tipoDe(per), ESCUELA: txt_(r.ESCUELA), NRC: n, CODIGO: cod, CODIGO_VIGENTE: vig,
      EN_MAESTRO: maestro[vig] ? 'SI' : 'NO', METODO: metodo, DETALLE: detalle,
      SECCION: txt_(r.SECCION), NOMBRE: txt_(r.NOMBRE), PROFESOR: txt_(r.PROFESOR),
      TOTAL: num_(r.TOTAL), APROBADOS: num_(r.APROBADOS), REPROBADOS: num_(r.REPROBADOS),
      PROMEDIO: num_(r.PROMEDIO)
    });
  });

  var periodos = Object.keys(periodosSet).sort();
  var ultimo = periodos[periodos.length - 1];
  var regulares = periodos.filter(function (p) { return tipoDe(p) === vistas[0].nombre; });
  var ultimoRegular = regulares[regulares.length - 1];
  var periodosNuevos = primeraCorrida ? [] : periodos.filter(function (p) { return !periodosPrevios[p]; });
  var nRev = cfg.periodosRevision || 1;
  // Se revisan los periodos agregados desde la corrida anterior; si no hay, los últimos N
  var periodosRevision = periodosNuevos.length ? periodosNuevos : periodos.slice(-nRev);
  periodosNuevos.forEach(function (p) {
    alertas.push(['PERIODO_NUEVO', p, '', '', '', 'Periodo incorporado en esta corrida (' + tipoDe(p) + ')', '']);
  });

  // ---- Agregación -----------------------------------------------------------
  var agg = {};                // cod|per -> {...}
  base.forEach(function (b) {
    var k = b.CODIGO_VIGENTE + '|' + b.PERIODO;
    var a = agg[k] || (agg[k] = { cod: b.CODIGO_VIGENTE, per: b.PERIODO, secc: 0, total: 0, ap: 0, rep: 0, sumProm: 0, origenes: {} });
    a.secc += 1; a.total += b.TOTAL; a.ap += b.APROBADOS; a.rep += b.REPROBADOS;
    a.sumProm += b.PROMEDIO * b.TOTAL;
    a.origenes[b.CODIGO] = true;
  });

  var resultados = Object.keys(agg).map(function (k) { return agg[k]; })
    .filter(function (a) { return !!maestro[a.cod]; })
    .sort(function (x, y) { return x.cod < y.cod ? -1 : x.cod > y.cod ? 1 : (x.per < y.per ? -1 : 1); })
    .map(function (a) {
      var den = a.ap + a.rep;
      return {
        CODIGO_VIGENTE: a.cod, NOMBRE: maestro[a.cod].nombre, PERIODO: a.per, TIPO_PERIODO: tipoDe(a.per),
        SECCIONES: a.secc, TOTAL: a.total, APROBADOS: a.ap, REPROBADOS: a.rep,
        PCT_APROBADOS: den ? a.ap / den : '', PCT_REPROBADOS: den ? a.rep / den : '',
        PROMEDIO: a.total ? Math.round(a.sumProm / a.total * 10) / 10 : '',
        CODIGOS_ORIGEN: Object.keys(a.origenes).sort().join(', ')
      };
    });

  // ---- Vistas anchas (una por tipo de periodo) ----------------------------
  // Cada fila trae, por periodo, [aprob, %aprob, reprob, %reprob] o null si el curso no se dictó.
  var cursosPorVista = {};
  vistas.forEach(function (v, iv) {
    var pv = periodos.filter(function (p) { return tipoDe(p) === v.nombre; });
    var filas = [];
    ordenMaestro.forEach(function (cod) {
      var hay = false;
      var bloques = pv.map(function (p) {
        var a = agg[cod + '|' + p];
        if (!a) return null;
        hay = true;
        var den = a.ap + a.rep;
        return [a.ap, den ? a.ap / den : 0, a.rep, den ? a.rep / den : 0];
      });
      // La vista regular muestra todo el maestro; verano e invierno solo cursos dictados alguna vez
      if (iv === 0 || hay) filas.push({ cod: cod, fila: maestro[cod].fila, bloques: bloques });
    });
    cursosPorVista[v.nombre] = { periodos: pv, filas: filas };
  });
  var cursos = null;

  // ---- Alertas de revisión --------------------------------------------------
  // (a) Códigos sin regla en los periodos de revisión
  Object.keys(sinRegla).forEach(function (k) {
    var s = sinRegla[k];
    if (periodosRevision.indexOf(s.per) < 0) return;
    if (conocidos && !conocidos[s.cod]) return;   // cubierto por CODIGO_FUERA_DE_CATALOGO
    alertas.push(['SIN_REGLA', s.per, s.nrcs.join(', '), s.cod, '',
      'Código del catálogo sin curso vigente asignado (ver CONFLICTOS): no llega a CURSOS (' + s.total + ' alumnos)', s.nombre]);
  });

  // (a2) Códigos que no existen en catálogos ni homologaciones (todo el histórico)
  var fueraLista = [];
  if (conocidos) {
    var fuera = {};
    base.forEach(function (b) {
      if (conocidos[b.CODIGO]) return;
      var f = fuera[b.CODIGO] || (fuera[b.CODIGO] = { nombre: b.NOMBRE, per: {}, tipos: {}, secc: 0, alumnos: 0, destino: {} });
      f.per[b.PERIODO] = true; f.tipos[b.TIPO_PERIODO] = true; f.secc++; f.alumnos += b.TOTAL;
      f.destino[b.EN_MAESTRO === 'SI' ? b.CODIGO_VIGENTE + ' (' + b.METODO + ')' : 'No se reporta'] = true;
    });
    var anteriores = inp.codigosAnteriores || null;
    Object.keys(fuera).sort().forEach(function (cod) {
      var f = fuera[cod], pers = Object.keys(f.per).sort();
      var nuevosAqui = pers.filter(function (p) { return periodosNuevos.indexOf(p) >= 0; });
      var estado = primeraCorrida ? 'INVENTARIO INICIAL'
        : (anteriores && !anteriores[cod]) ? 'NUEVO'
        : nuevosAqui.length ? 'REAPARECE' : 'YA INFORMADO';
      fueraLista.push([estado, cod, f.nombre, pers[pers.length - 1], pers.join(', '), Object.keys(f.tipos).join(', '),
        f.secc, f.alumnos, Object.keys(f.destino).join(' / ')]);
      if (estado === 'NUEVO' || estado === 'REAPARECE') {
        alertas.push(['CODIGO_FUERA_DE_CATALOGO', (nuevosAqui.length ? nuevosAqui : pers.slice(-1)).join(', '), f.secc + ' secc.', cod,
          Object.keys(f.destino).join(' / '),
          (estado === 'NUEVO' ? 'Código nuevo' : 'Código ya conocido que vuelve a dictarse') +
          ' que no está en catálogos ni homologaciones (' + f.alumnos + ' alumnos en el histórico). Si es homologable, agréguelo al consolidado de catálogos o a EQUIVALENCIAS_MANUALES', f.nombre]);
      }
    });
    var orden_ = { 'NUEVO': 0, 'REAPARECE': 1, 'INVENTARIO INICIAL': 2, 'YA INFORMADO': 3 };
    fueraLista.sort(function (x, y) { return (orden_[x[0]] - orden_[y[0]]) || (y[7] - x[7]); });
    if (primeraCorrida && fueraLista.length) {
      alertas.push(['CODIGO_FUERA_DE_CATALOGO', '', '', '', '', 'Primera corrida: ' + fueraLista.length +
        ' códigos del histórico no están en catálogos ni homologaciones. Inventario completo en la hoja CODIGOS_SIN_HOMOLOGACION', '']);
    }
  }

  // (b) NRC del Consolidado que no aparecen en UG206 (solo cursos del maestro)
  var enUG = {};
  base.forEach(function (b) { enUG[b.PERIODO + '|' + b.NRC] = true; });
  Object.keys(nrcConsolidado).forEach(function (k) {
    var c = nrcConsolidado[k];
    if (periodosRevision.indexOf(c.per) < 0) return;
    if (c.inscritos <= 0) return;
    if (enUG[c.per + '|' + c.nrc]) return;
    var v = vigenteDeCodigo(c.cod, c.per);
    if (!v || !maestro[v]) return;
    alertas.push(['NRC_FALTANTE_EN_UG206', c.per, c.nrc, c.cod, v,
      'El NRC tiene ' + c.inscritos + ' inscritos en el Consolidado pero no aparece en UG206 ' +
      '(¿notas pendientes o materia no incluida en la exportación?)', c.titulo]);
  });

  // (c) Cambios respecto de la corrida anterior
  var anterior = inp.anterior || {};
  if (Object.keys(anterior).length) {
    var vistos = {};
    resultados.forEach(function (r) {
      var k = r.CODIGO_VIGENTE + '|' + r.PERIODO;
      vistos[k] = true;
      var prev = anterior[k];
      if (!prev) {
        if (periodosPrevios[r.PERIODO]) {
          alertas.push(['CAMBIO_VS_ANTERIOR', r.PERIODO, '', r.CODIGO_VIGENTE, '',
            'Dato nuevo en periodo ya existente: ' + r.APROBADOS + ' aprob. / ' + r.REPROBADOS + ' reprob.', r.NOMBRE]);
        }
        return;
      }
      if (prev[0] !== r.APROBADOS || prev[1] !== r.REPROBADOS) {
        alertas.push(['CAMBIO_VS_ANTERIOR', r.PERIODO, '', r.CODIGO_VIGENTE, '',
          'Aprobados ' + prev[0] + ' → ' + r.APROBADOS + '; Reprobados ' + prev[1] + ' → ' + r.REPROBADOS, r.NOMBRE]);
      }
    });
    Object.keys(anterior).forEach(function (k) {
      if (vistos[k]) return;
      var p = k.split('|');
      alertas.push(['CAMBIO_VS_ANTERIOR', p[1], '', p[0], '',
        'El dato desapareció (antes ' + anterior[k][0] + ' aprob. / ' + anterior[k][1] + ' reprob.)', '']);
    });
  }

  // (d) Cursos vigentes sin datos en el último periodo regular (informativo)
  var colEstado = inp.maestro.colEstado;
  ordenMaestro.forEach(function (cod) {
    if (colEstado !== undefined && txt_(maestro[cod].fila[colEstado]).indexOf('VIGENTE') !== 0) return;
    if (ultimoRegular && !agg[cod + '|' + ultimoRegular]) {
      alertas.push(['SIN_DATOS_ULTIMO_PERIODO', ultimoRegular, '', cod, '',
        'Informativo: el curso no registra alumnos en el último periodo', maestro[cod].nombre]);
    }
  });

  var orden = ['PERIODO_NUEVO', 'MAESTRO_DUPLICADO', 'EQUIV_DESTINO_FUERA_MAESTRO', 'CODIGO_FUERA_DE_CATALOGO', 'LC_AMBIGUA',
    'NRC_FALTANTE_EN_UG206', 'SIN_REGLA', 'CAMBIO_VS_ANTERIOR', 'SIN_DATOS_ULTIMO_PERIODO'];
  function prioridad(a) {   // dentro de CODIGO_FUERA_DE_CATALOGO, primero lo nuevo
    if (a[0] !== 'CODIGO_FUERA_DE_CATALOGO') return 0;
    return /^Código nuevo/.test(a[5]) ? 0 : 1;
  }
  alertas.sort(function (a, b) {
    var d = orden.indexOf(a[0]) - orden.indexOf(b[0]);
    if (d) return d;
    d = prioridad(a) - prioridad(b);
    if (d) return d;
    return (a[1] + a[3]) < (b[1] + b[3]) ? -1 : 1;
  });

  var resumenMetodos = {};
  base.forEach(function (b) { resumenMetodos[b.METODO] = (resumenMetodos[b.METODO] || 0) + 1; });

  return {
    base: base, resultados: resultados, cursos: cursos, cursosPorVista: cursosPorVista, alertas: alertas,
    fueraDeCatalogo: fueraLista,
    periodos: periodos, periodosNuevos: periodosNuevos, ultimo: ultimo, resumenMetodos: resumenMetodos
  };
}


