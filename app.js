/* Panel de Seguimiento — PWA estática
   Los datos viven solo en localStorage de este dispositivo.
   Detección del tipo de archivo por COLUMNAS, no por nombre. */
'use strict';

var LS_KEY = 'panelSeguimiento.v1';
var RANGOS = ['0-3', '4-7', '8-15', '16-30', '+30'];
var COLORES_RANGO = ['#1d4ed8', '#60a5fa', '#93c5fd', '#fb923c', '#ea580c'];

/* ---------------- utilidades ---------------- */
function num(v) {
  if (v === null || v === undefined || v === '') return 0;
  if (typeof v === 'number') return isFinite(v) ? v : 0;
  var s = String(v).replace(/[$,\s]/g, '').replace(/ /g, '');
  var n = parseFloat(s);
  return isNaN(n) ? 0 : n;
}
function str(v) { return (v === null || v === undefined) ? '' : String(v).trim(); }
function pad2(n) { return (n < 10 ? '0' : '') + n; }
function isoDeFecha(d) { return d.getFullYear() + '-' + pad2(d.getMonth() + 1) + '-' + pad2(d.getDate()); }
function hoyISO() { return isoDeFecha(new Date()); }

/* Acepta: Date, serial de Excel, texto DD.MM.AAAA, DD/MM/AAAA, AAAA-MM-DD */
function parseFecha(v) {
  if (v === null || v === undefined || v === '') return null;
  if (v instanceof Date && !isNaN(v.getTime())) return isoDeFecha(v);
  if (typeof v === 'number' && v > 20000 && v < 80000) {
    var d = new Date(Math.round((v - 25569) * 86400 * 1000));
    return isoDeFecha(d);
  }
  var s = String(v).trim();
  var m = s.match(/^(\d{1,2})[.\/](\d{1,2})[.\/](\d{4})/);
  if (m) return m[3] + '-' + pad2(+m[2]) + '-' + pad2(+m[1]);
  m = s.match(/^(\d{4})[.\/-](\d{1,2})[.\/-](\d{1,2})/);
  if (m) return m[1] + '-' + pad2(+m[2]) + '-' + pad2(+m[3]);
  var d2 = new Date(s);
  if (!isNaN(d2.getTime())) return isoDeFecha(d2);
  return null;
}
function diasEntre(aISO, bISO) {
  if (!aISO || !bISO) return null;
  var a = new Date(aISO + 'T00:00:00');
  var b = new Date(bISO + 'T00:00:00');
  return Math.round((b - a) / 86400000);
}
function rangoDe(dias) {
  if (dias === null || dias === undefined) return '+30';
  if (dias <= 3) return '0-3';
  if (dias <= 7) return '4-7';
  if (dias <= 15) return '8-15';
  if (dias <= 30) return '16-30';
  return '+30';
}
function fmtDinero(v) {
  return '$' + num(v).toLocaleString('es-MX', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
}
function fmtNum(v, dec) {
  return num(v).toLocaleString('es-MX', { minimumFractionDigits: dec || 0, maximumFractionDigits: dec || 0 });
}
function fmtFecha(iso) {
  if (!iso) return '—';
  var p = iso.split('-');
  return p[2] + '/' + p[1] + '/' + p[0];
}
function esc(s) {
  return String(s === null || s === undefined ? '' : s)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;').replace(/'/g, '&#39;');
}

/* ---------------- lectura de hojas ---------------- */
function filasDeHoja(wb, nombreHoja) {
  var ws = wb.Sheets[nombreHoja];
  if (!ws) return [];
  var rows = XLSX.utils.sheet_to_json(ws, { defval: '', raw: true });
  return rows.map(function (r) {
    var o = {};
    Object.keys(r).forEach(function (k) { o[String(k).trim()] = r[k]; });
    return o;
  });
}
function encabezadosDe(wb, nombreHoja) {
  var ws = wb.Sheets[nombreHoja];
  if (!ws) return [];
  var rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });
  if (!rows.length) return [];
  return rows[0].map(function (c) { return String(c).trim(); });
}
function tiene(cols, nombre) {
  return cols.some(function (c) { return c.toLowerCase() === nombre.toLowerCase(); });
}

/* ---------------- chequeo de mercado: columnas flexibles ---------------- */
/* Normaliza un nombre de columna para comparar sin acentos ni puntuación. */
function normCol(s) {
  return String(s === null || s === undefined ? '' : s).toLowerCase()
    .normalize('NFD').replace(/[\u0300-\u036f]/g, '')
    .replace(/[°º]/g, '').replace(/[^a-z0-9]+/g, ' ').trim();
}
/* Valor de un renglón buscando la columna por cualquiera de sus variantes. */
function valDe(r, variantes) {
  var keys = Object.keys(r || {});
  for (var i = 0; i < keys.length; i++) {
    var n = normCol(keys[i]);
    for (var j = 0; j < variantes.length; j++) if (n === normCol(variantes[j])) return r[keys[i]];
  }
  return undefined;
}
function filasArray(wb, nombreHoja) {
  var ws = wb.Sheets[nombreHoja];
  if (!ws) return [];
  return XLSX.utils.sheet_to_json(ws, { header: 1, defval: '', raw: true });
}
/* Busca en una hoja la fila de encabezados de chequeo (puede estar a mitad
   de hoja, como en los .xls de comprobación/valija). Devuelve
   {fila, cols, kind} con kind 'comp' | 'valija' | 'sap', o null. */
function buscarFilaEncabezadoCheq(wb, nombreHoja) {
  var rows = filasArray(wb, nombreHoja);
  for (var i = 0; i < rows.length; i++) {
    var norms = rows[i].map(function (c) { return normCol(c); });
    var tieneDocCompra = norms.indexOf('doc compra') >= 0 || norms.indexOf('documento compra') >= 0 || norms.indexOf('documento de compra') >= 0;
    var tieneDocRecibo = norms.indexOf('doc recibo') >= 0 || norms.indexOf('documento recibo') >= 0 || norms.indexOf('documento de recibo') >= 0;
    var tienePedido = norms.indexOf('pedido') >= 0 || norms.indexOf('n de pedido') >= 0 || norms.indexOf('num de pedido') >= 0 || norms.indexOf('numero de pedido') >= 0 || norms.indexOf('no de pedido') >= 0;
    var tieneRecibo = norms.indexOf('recibo') >= 0 || norms.indexOf('n de recibo') >= 0 || norms.indexOf('num de recibo') >= 0 || norms.indexOf('numero de recibo') >= 0 || norms.indexOf('no de recibo') >= 0;
    var tieneMonto = norms.indexOf('monto') >= 0 || norms.indexOf('importe') >= 0 || norms.indexOf('imp bruto') >= 0 || norms.indexOf('importe bruto') >= 0;
    if (tieneDocCompra && tieneDocRecibo) return { fila: i, cols: rows[i], kind: 'comp' };
    if (tienePedido && tieneRecibo && tieneMonto) {
      var esValija = norms.indexOf('emisor fact') >= 0 || norms.indexOf('texto') >= 0 || norms.indexOf('referencia') >= 0;
      return { fila: i, cols: rows[i], kind: esValija ? 'valija' : 'sap' };
    }
    if (tienePedido && tieneRecibo) return { fila: i, cols: rows[i], kind: 'sap' };
  }
  return null;
}
/* Renglones de una hoja a partir de su fila de encabezados. Los encabezados
   duplicados o vacíos se vuelven __colN para no perder valores. */
function filasDesdeEncabezado(wb, nombreHoja, filaEnc) {
  var rows = filasArray(wb, nombreHoja);
  if (filaEnc >= rows.length) return [];
  var vistos = {};
  var cols = rows[filaEnc].map(function (c, j) {
    var s = String(c === null || c === undefined ? '' : c).trim();
    if (!s || vistos[s]) s = '__col' + j;
    vistos[s] = true;
    return s;
  });
  var out = [];
  for (var i = filaEnc + 1; i < rows.length; i++) {
    var r = rows[i], o = {}, vacia = true;
    cols.forEach(function (c, j) {
      var v = (r[j] === undefined || r[j] === null) ? '' : r[j];
      o[c] = v;
      if (v !== '' && v !== null && v !== undefined) vacia = false;
    });
    if (!vacia) out.push(o);
  }
  return out;
}
/* Datos del bloque superior de un archivo de chequeo (SUC, NOMBRE, CUENTA)
   que están antes de la fila de encabezados. Se lee celda por celda para
   no mezclar el nombre con la cuenta que viene después. */
function metaCheqDe(wb, nombreHoja, filaEnc) {
  var rows = filasArray(wb, nombreHoja);
  var out = { sucursal: '', nombre: '', cuenta: '' };
  for (var i = 0; i < filaEnc && i < rows.length; i++) {
    var cells = rows[i];
    for (var j = 0; j < cells.length; j++) {
      var c = String(cells[j] === null || cells[j] === undefined ? '' : cells[j]).trim();
      var m;
      if (!out.sucursal && (m = c.match(/SUC[:\s]*(\d{3,4})/i))) out.sucursal = m[1];
      if (!out.cuenta && (m = c.match(/CUENTA[:\s]*(\d+)/i))) out.cuenta = m[1];
      if (!out.nombre && /^NOMBRE:/i.test(c)) {
        var resto = c.replace(/^NOMBRE:/i, '').trim();
        if (resto) out.nombre = resto;
        else {
          for (var k = j + 1; k < cells.length; k++) {
            var nx = String(cells[k] === null || cells[k] === undefined ? '' : cells[k]).trim();
            if (nx) { out.nombre = nx; break; }
          }
        }
      }
    }
  }
  return out;
}
/* Un documento válido es un número de al menos 6 dígitos (doc. compra,
   doc. recibo, pedido). Descarta renglones como el conteo "4" de la valija
   o las filas de totales. */
function esDocValido(s) {
  var d = String(s === null || s === undefined ? '' : s).replace(/\D/g, '');
  return d.length >= 6;
}

/* ---------------- detección por columnas ---------------- */
var COLUMNAS_ESPERADAS =
  'MERMA: Centro, Fecha de entrada, Documento material, Material, Texto breve material, Ctd.en UM entrada, Costo Unitario, Costo Total.\n' +
  'TRANSFERENCIAS (DESTINO): Doc.Interno, Fecha Embarque, Tda.Origen, Descripción, Destino, Descripción, Piezas Embarcadas, Piezas Recibidas, Dif. Final, Costo Total, Dias Transcurridos.\n' +
  'TRANSFERENCIAS (DETALLADO): Doc.Interno, Fecha Embarque, Tda.Origen, Descripción, DOC.CL.MOVTO.303, Fecha Doc.303, Articulo, Destino, Descripción, Texto, Costo, Costo, Fecha Doc.305, Piezas Embarcadas, Piezas Recibidas, Dif.de Piezas, DOC.CL.MOVTO.304, Dif. Final, Dias Transcurridos. En renglones viejos (fecha como texto DD.MM.AAAA) las piezas embarcadas vienen en la columna Fecha Doc.305 y las piezas pendientes en DOC.CL.MOVTO.304; el monto siempre es el primer Costo.\n' +
  'TRANSFERENCIAS (SAP): hoja REPORTE con ZONA, SUCURSAL ORIGEN, DOCUMENTO CONTABLE, FECHA CONTABLE, DIAS TRANSCURRIDOS, IMPORTE, SUCURSAL DESTINO, ESTATUS.\n' +
  'BLOQUEADO (CONCENTRADO): hoja CONCENTRADO con Centro, Material, EAN/UPC, Denomin., Unidad, Jerarquía 2, Almacén, Bloqueado, V. Stock bloq. (y hoja RESUMEN con Centro, Importe bloqueado).\n' +
  'BLOQUEADO (original): Hoja1 con ZONA, Material, Centro, Sucursal, Almacen, Libre Util, Stock Bloq, Cto, Importe, FORMATO, Descripción, Departamento, Clase.\n' +
  'ROTATIVOS: SUC, ART, TEO, FIS, DIFU, DIFP, FCN, ROL (solo se siguen las sucursales 127, 331, 333, 334, 336 y 1060; la semana va de jueves a miércoles).\n' +
  'AJUSTES JD: Centro, Almacén, Fe.contabilización, Material, Texto breve de material, Clase de movimiento, Cantidad, Impte.mon.local, Documento material, Nombre del usuario. Los renglones con Centro vacío son totales de SAP y se ignoran.\n' +
  'CHEQUEO DE MERCADO: comprobación con DOC. COMPRA, DOC.RECIBO, FACTURA, MONTO y FECHA; valija con N° DE PEDIDO, N° DE RECIBO, TEXTO, REFERENCIA, IMP. BRUTO y fecha; SAP 9200183 (comprobaciones) y 9200625 (valija) como lista .txt tabulada estilo FBL1N (Acreedor, N° doc., Clase VF, Fecha doc., Importe en ML negativo, Texto) o como .xlsx con pedido/doc. compra, recibo/doc. recibo, importe/monto y fecha. También se puede subir UN archivo combinado con hojas 9200625 (valija) y 9200183 (comprobaciones): llena los dos lados de una sola vez. El cruce es por FACTURA (comprobaciones) o por TEXTO+REFERENCIA (valija) con |importe|; la fecha no se usa porque puede diferir entre la comprobación y SAP. Diferencias de monto de $0.05 o menos por redondeo de centavos se cuentan como compensadas. Los archivos SAP .xlsx protegidos con IRM no se pueden leer: sube el .txt que exporta SAP o copias sin protección.';

/* Archivo combinado de comprobaciones: hojas nombradas por acreedor con
   columnas de comprobación (9200183: FACTURA, MONTO, DOC. COMPRA) o de
   valija (9200625: N° DE PEDIDO, REFERENCIA, TEXTO, IMP. BRUTO). Las
   hojas pueden venir en cualquier orden; si falta una, se carga solo la
   presente. Devuelve {comp, filaComp, valija, filaValija, falta} o null
   si ninguna hoja coincide. */
function detectarCombinado(wb) {
  var hojas = wb.SheetNames || [];
  var comp = null, filaComp = -1, valija = null, filaValija = -1;
  hojas.forEach(function (h) {
    var n = String(h || '').trim();
    if (n !== '9200183' && n !== '9200625') return;
    var enc = buscarFilaEncabezadoCheq(wb, h);
    if (!enc) return;
    if (n === '9200183' && enc.kind === 'comp') { comp = h; filaComp = enc.fila; }
    if (n === '9200625' && enc.kind === 'valija') { valija = h; filaValija = enc.fila; }
  });
  if (!comp && !valija) return null;
  return { comp: comp, filaComp: filaComp, valija: valija, filaValija: filaValija,
    falta: !comp ? '9200183 (comprobaciones)' : (!valija ? '9200625 (valija)' : null) };
}

function detectarTipo(wb, nombreArchivo) {
  var hojas = wb.SheetNames || [];
  var nombreLower = String(nombreArchivo || '').toLowerCase();
  /* Archivo combinado de comprobaciones: se detecta por sus hojas
     (9200625/9200183) antes que por el nombre del archivo. */
  var comb = detectarCombinado(wb);
  if (comb) return { tipo: 'cheq', formato: 'combinado', hojaComp: comb.comp, filaComp: comb.filaComp, hojaValija: comb.valija, filaValija: comb.filaValija, faltaHoja: comb.falta };
  /* Un archivo con columnas de comprobación o valija nunca es SAP, aunque
     su nombre traiga 9200183/9200625 (p. ej. el combinado renombrado):
     la detección por nombre de SAP solo aplica si ninguna hoja trae
     columnas de comprobación/valija. */
  var traeCheq = false;
  for (var i = 0; i < hojas.length; i++) {
    var e0 = buscarFilaEncabezadoCheq(wb, hojas[i]);
    if (e0 && (e0.kind === 'comp' || e0.kind === 'valija')) { traeCheq = true; break; }
  }
  /* Archivos SAP de chequeo de mercado: se distinguen por el número
     (9200183 = comprobaciones, 9200625 = valija). El parseo confirma las
     columnas; si no las trae, el corte queda marcado como no reconocido. */
  if (!traeCheq) {
    if (nombreLower.indexOf('9200183') >= 0) return { tipo: 'cheq', formato: 'sap-comp' };
    if (nombreLower.indexOf('9200625') >= 0) return { tipo: 'cheq', formato: 'sap-valija' };
  }
  // 1) Bloqueado CONCENTRADO: hoja CONCENTRADO con V. Stock bloq.
  if (hojas.indexOf('CONCENTRADO') >= 0) {
    var cCols = encabezadosDe(wb, 'CONCENTRADO');
    if (tiene(cCols, 'V. Stock bloq.') && tiene(cCols, 'Bloqueado')) return { tipo: 'bloq', formato: 'concentrado' };
  }
  if (hojas.indexOf('RESUMEN') >= 0) {
    var rCols = encabezadosDe(wb, 'RESUMEN');
    if (tiene(rCols, 'Importe bloqueado')) return { tipo: 'bloq', formato: 'concentrado' };
  }
  // 2) Transferencias SAP: hoja REPORTE con DOCUMENTO CONTABLE (antes que DESTINO,
  //    porque la Hoja1 del SAP trae el layout destino a nivel artículo)
  if (hojas.indexOf('REPORTE') >= 0) {
    var repCols = encabezadosDe(wb, 'REPORTE');
    if (tiene(repCols, 'DOCUMENTO CONTABLE') && tiene(repCols, 'IMPORTE')) return { tipo: 'transf', formato: 'sap' };
  }
  if (hojas.indexOf('RESUMEN_SUCURSAL') >= 0) return { tipo: 'transf', formato: 'sap' };
  // 3) Por columnas en cualquier hoja
  for (var i = 0; i < hojas.length; i++) {
    var cols = encabezadosDe(wb, hojas[i]);
    /* Chequeo de mercado: los encabezados pueden estar a mitad de hoja
       (los .xls de comprobación/valija traen un bloque superior con
       nombre, cuenta o sucursal). Se busca la fila de encabezados. */
    var encCheq = buscarFilaEncabezadoCheq(wb, hojas[i]);
    if (encCheq) {
      if (encCheq.kind === 'comp') return { tipo: 'cheq', formato: 'comp', hoja: hojas[i], filaEnc: encCheq.fila };
      if (encCheq.kind === 'valija') return { tipo: 'cheq', formato: 'valija', hoja: hojas[i], filaEnc: encCheq.fila };
      /* kind 'sap': SAP sin número en el nombre. Se distingue por columnas:
         emisor/texto/referencia -> valija; factura/competencia/motivo ->
         comprobaciones; sin pista, comprobaciones con advertencia. */
      var sapCols = encCheq.cols.map(function (c) { return normCol(c); });
      var esValijaSAP = sapCols.indexOf('emisor fact') >= 0 || sapCols.indexOf('texto') >= 0 || sapCols.indexOf('referencia') >= 0;
      var esCompSAP = sapCols.indexOf('factura') >= 0 || sapCols.indexOf('competencia') >= 0 || sapCols.indexOf('motivo') >= 0;
      return { tipo: 'cheq', formato: esValijaSAP ? 'sap-valija' : 'sap-comp', hoja: hojas[i], filaEnc: encCheq.fila, sapAmbiguo: !esValijaSAP && !esCompSAP };
    }
    if (!cols.length) continue;
    // Rotativos: conteos por sucursal (SUC, ART, TEO, FIS, DIFU, DIFP, FCN, ROL).
    // La hoja que sube el usuario ya no trae Hoja2; todo se calcula de esta hoja.
    if (tiene(cols, 'SUC') && tiene(cols, 'ART') && tiene(cols, 'FCN') && tiene(cols, 'ROL') &&
        tiene(cols, 'DIFU') && tiene(cols, 'DIFP')) {
      return { tipo: 'rot', formato: 'rotativos', hoja: hojas[i] };
    }
    // Ajustes JD: Centro, Fe.contabilización, Material, Clase de movimiento,
    // Cantidad, Impte.mon.local. No confundir con merma (que trae Fecha de
    // entrada y Costo Total) ni con bloqueado (Stock Bloq).
    if (tiene(cols, 'Centro') && tiene(cols, 'Fe.contabilización') && tiene(cols, 'Material') &&
        tiene(cols, 'Clase de movimiento') && tiene(cols, 'Cantidad') && tiene(cols, 'Impte.mon.local')) {
      return { tipo: 'ajus', formato: 'ajustes', hoja: hojas[i] };
    }
    if (tiene(cols, 'Stock Bloq') && tiene(cols, 'Importe') && tiene(cols, 'Libre Util')) {
      return { tipo: 'bloq', formato: 'original', hoja: hojas[i] };
    }
    if (tiene(cols, 'Fecha de entrada') && tiene(cols, 'Costo Total') && tiene(cols, 'Documento material')) {
      return { tipo: 'merma', formato: 'merma', hoja: hojas[i] };
    }
    if (tiene(cols, 'Doc.Interno') && tiene(cols, 'Destino') && tiene(cols, 'Dif. Final') &&
        tiene(cols, 'Costo Total') && tiene(cols, 'Dias Transcurridos') && !tiene(cols, 'Articulo')) {
      return { tipo: 'transf', formato: 'destino', hoja: hojas[i] };
    }
    if (tiene(cols, 'DOCUMENTO CONTABLE')) return { tipo: 'transf', formato: 'sap', hoja: hojas[i] };
    // Transferencias DETALLADO: detalle por artículo en una sola hoja (el archivo
    // TRANSFERENCIAS_PENDIENTES_DESTINO nuevo). Tiene Articulo + Dias Transcurridos
    // y NO trae hoja REPORTE (esa ya se descartó arriba). Va antes del SAP genérico.
    if (tiene(cols, 'Articulo') && tiene(cols, 'Doc.Interno') && tiene(cols, 'Dias Transcurridos')) {
      return { tipo: 'transf', formato: 'detallado', hoja: hojas[i] };
    }
    if (tiene(cols, 'Articulo') && tiene(cols, 'Doc.Interno')) return { tipo: 'transf', formato: 'sap', hoja: hojas[i] };
  }
  return { tipo: null, formato: null, error: 'No reconocí el archivo. Columnas esperadas por formato:\n' + COLUMNAS_ESPERADAS };
}

/* ---------------- parseo por formato ---------------- */
function parseMerma(filas) {
  var out = [];
  filas.forEach(function (r) {
    if (!str(r['Centro']) && !str(r['Material'])) return;
    out.push({
      centro: str(r['Centro']),
      fechaEntrada: parseFecha(r['Fecha de entrada']),
      docMaterial: str(r['Documento material']),
      material: str(r['Material']),
      texto: str(r['Texto breve material']),
      cantidad: num(r['Ctd.en UM entrada']),
      costoUnit: num(r['Costo Unitario']),
      costoTotal: num(r['Costo Total']),
      usuario: str(r['Nombre del usuario'])
    });
  });
  return out;
}

function parseTransfDestino(filas) {
  var out = [];
  filas.forEach(function (r) {
    if (!str(r['Doc.Interno'])) return;
    var desc = r['Descripción'];
    var origenDesc = '', destinoDesc = '';
    if (Array.isArray(desc)) { origenDesc = str(desc[0]); destinoDesc = str(desc[1]); }
    else { origenDesc = str(desc); destinoDesc = str(r['Descripción_1']); /* columna duplicada: SheetJS la nombra Descripción_1 */ }
    out.push({
      doc: str(r['Doc.Interno']),
      fechaEmb: parseFecha(r['Fecha Embarque']),
      origen: str(r['Tda.Origen']),
      origenDesc: origenDesc,
      destino: str(r['Destino']),
      destinoDesc: destinoDesc,
      piezasEmb: num(r['Piezas Embarcadas']),
      piezasRec: num(r['Piezas Recibidas']),
      difFinal: num(r['Dif. Final']),
      costoTotal: num(r['Costo Total']),
      dias: num(r['Dias Transcurridos'])
    });
  });
  return out;
}

function parseTransfSAP(wb) {
  var filas = [];
  if (wb.SheetNames.indexOf('REPORTE') >= 0) {
    filasDeHoja(wb, 'REPORTE').forEach(function (r) {
      if (!str(r['DOCUMENTO CONTABLE'])) return;
      filas.push({
        doc: str(r['DOCUMENTO CONTABLE']),
        fechaCont: parseFecha(r['FECHA CONTABLE']),
        origen: str(r['SUCURSAL ORIGEN']),
        origenDesc: str(r['DESCRIPCION SUC. ORIGEN']),
        destino: str(r['SUCURSAL DESTINO']),
        destinoDesc: str(r['DESCRIPCION SUC. DESTINO']),
        importe: num(r['IMPORTE']),
        dias: num(r['DIAS TRANSCURRIDOS']),
        anio: str(r['ANIO']),
        mes: str(r['MES']),
        estatus: str(r['ESTATUS'])
      });
    });
  }
  if (!filas.length) {
    // Fallback: Hoja1 con detalle por artículo, agrupar por documento
    var det = filasDeHoja(wb, 'Hoja1');
    var porDoc = {};
    det.forEach(function (r) {
      var doc = str(r['Doc.Interno']);
      if (!doc) return;
      if (!porDoc[doc]) {
        porDoc[doc] = {
          doc: doc, fechaCont: parseFecha(r['Fecha Embarque']),
          origen: str(r['Tda.Origen']), origenDesc: str(r['Descripción']),
          destino: str(r['Destino']), destinoDesc: '',
          importe: 0, dias: num(r['Dias Transcurridos']), anio: '', mes: '', estatus: 'PENDIENTE'
        };
      }
      porDoc[doc].importe += num(r['Costo']);
      if (num(r['Dias Transcurridos']) > porDoc[doc].dias) porDoc[doc].dias = num(r['Dias Transcurridos']);
    });
    Object.keys(porDoc).forEach(function (k) { filas.push(porDoc[k]); });
  }
  return filas;
}

/* Devuelve el número si el valor es numérico (número o texto puramente numérico);
   null en cualquier otro caso (vacío, texto, fecha). Sirve para distinguir las
   columnas desplazadas del formato detallado. */
function valorNumerico(v) {
  if (v === null || v === undefined || v === '') return null;
  if (typeof v === 'number') return isFinite(v) ? v : null;
  var s = String(v).trim();
  if (/^-?\d+(\.\d+)?$/.test(s)) return parseFloat(s);
  return null;
}

/* Transferencias DETALLADO (archivo nuevo, detalle por artículo).
   QUIRK de columnas desplazadas en los renglones viejos (fecha como texto
   DD.MM.AAAA): las piezas embarcadas vienen en la columna "Fecha Doc.305" y
   las piezas pendientes en "DOC.CL.MOVTO.304", y el monto del renglón viene
   en la columna "Dif. Final". En los renglones nuevos (fecha real de Excel)
   todo va en sus columnas. Reglas por renglón:
   - monto = primer Costo (siempre)
   - piezas embarcadas = Fecha Doc.305 si tiene valor numérico, si no Piezas Embarcadas
   - piezas pendientes = DOC.CL.MOVTO.304 si tiene valor numérico, si no Dif. Final */
function parseTransfDetallado(filas) {
  var out = [];
  filas.forEach(function (r) {
    if (!str(r['Doc.Interno'])) return;
    var desc = r['Descripción'];
    var origenDesc = '', destinoDesc = '';
    if (Array.isArray(desc)) { origenDesc = str(desc[0]); destinoDesc = str(desc[1]); }
    else { origenDesc = str(desc); destinoDesc = str(r['Descripción_1']); /* columna duplicada */ }
    var piezasEmb = valorNumerico(r['Fecha Doc.305']);
    if (piezasEmb === null) piezasEmb = num(r['Piezas Embarcadas']);
    var piezasPend = valorNumerico(r['DOC.CL.MOVTO.304']);
    if (piezasPend === null) piezasPend = num(r['Dif. Final']);
    out.push({
      doc: str(r['Doc.Interno']),
      fechaEmb: parseFecha(r['Fecha Embarque']),
      origen: str(r['Tda.Origen']),
      origenDesc: origenDesc,
      articulo: str(r['Articulo']),
      destino: str(r['Destino']),
      destinoDesc: destinoDesc,
      texto: str(r['Texto']),
      costo: num(r['Costo']),
      piezasEmb: piezasEmb,
      piezasRec: num(r['Piezas Recibidas']),
      piezasPend: piezasPend,
      dias: num(r['Dias Transcurridos'])
    });
  });
  return out;
}

function computeTransfDetallado(filas) {
  var porDoc = {}, importeTotal = 0, piezasEmb = 0, piezasPend = 0;
  filas.forEach(function (f) {
    importeTotal += f.costo; piezasEmb += f.piezasEmb; piezasPend += f.piezasPend;
    var d = porDoc[f.doc] || { doc: f.doc, fechaEmb: f.fechaEmb, origen: f.origen, origenDesc: f.origenDesc,
      destino: f.destino, destinoDesc: f.destinoDesc, articulos: 0, importe: 0, piezasEmb: 0, piezasPend: 0, dias: f.dias };
    d.articulos++; d.importe += f.costo; d.piezasEmb += f.piezasEmb; d.piezasPend += f.piezasPend;
    if (f.dias > d.dias) d.dias = f.dias;
    if (f.fechaEmb && (!d.fechaEmb || f.fechaEmb < d.fechaEmb)) d.fechaEmb = f.fechaEmb;
    porDoc[f.doc] = d;
  });
  var docs = Object.keys(porDoc).map(function (k) { return porDoc[k]; });
  var ant = {}, porOrigen = {}, porDestino = {}, masAntiguo = null;
  RANGOS.forEach(function (r) { ant[r] = { n: 0, monto: 0, piezas: 0 }; });
  docs.forEach(function (d) {
    var rg = rangoDe(d.dias);
    ant[rg].n++; ant[rg].monto += d.importe; ant[rg].piezas += d.piezasPend;
    var o = porOrigen[d.origen] || { clave: d.origen, nombre: nombreTienda(d.origen, d.origenDesc), docs: 0, importe: 0, piezas: 0 };
    o.docs++; o.importe += d.importe; o.piezas += d.piezasPend; porOrigen[d.origen] = o;
    var t = porDestino[d.destino] || { clave: d.destino, nombre: nombreTienda(d.destino, d.destinoDesc), docs: 0, importe: 0, piezas: 0 };
    t.docs++; t.importe += d.importe; t.piezas += d.piezasPend; porDestino[d.destino] = t;
    if (!masAntiguo || d.dias > masAntiguo.dias) masAntiguo = d;
  });
  function aLista(m) { return Object.keys(m).map(function (k) { return m[k]; }).sort(function (a, b) { return b.importe - a.importe; }); }
  docs.sort(function (a, b) { return b.dias - a.dias; });
  var topArticulos = filas.slice().sort(function (a, b) { return b.costo - a.costo; }).slice(0, 10);
  return { documentos: docs.length, registros: filas.length, importeTotal: importeTotal,
    piezasEmb: piezasEmb, piezasPend: piezasPend, porDoc: docs,
    porOrigen: aLista(porOrigen), porDestino: aLista(porDestino),
    antiguedad: ant, masAntiguo: masAntiguo, topArticulos: topArticulos };
}

function parseBloqConcentrado(wb) {
  var filas = [];
  filasDeHoja(wb, 'CONCENTRADO').forEach(function (r) {
    if (!str(r['Centro']) && !str(r['Material'])) return;
    filas.push({
      centro: str(r['Centro']),
      material: str(r['Material']),
      ean: str(r['EAN/UPC']),
      denom: str(r['Denomin.']),
      unidad: str(r['Unidad']),
      jerarquia: str(r['Jerarquía 2']),
      almacen: str(r['Almacén']),
      bloqueado: num(r['Bloqueado']),
      valor: num(r['V. Stock bloq.'])
    });
  });
  var resumen = null;
  if (wb.SheetNames.indexOf('RESUMEN') >= 0) {
    var tot = 0, n = 0;
    filasDeHoja(wb, 'RESUMEN').forEach(function (r) {
      if (str(r['Centro'])) { tot += num(r['Importe bloqueado']); n++; }
    });
    if (n) resumen = { total: tot, centros: n };
  }
  return { filas: filas, resumen: resumen };
}

function parseBloqOriginal(filas) {
  var out = [];
  filas.forEach(function (r) {
    if (!str(r['Material']) && !str(r['Centro'])) return;
    out.push({
      zona: str(r['ZONA']),
      material: str(r['Material']),
      centro: str(r['Centro']),
      sucursal: str(r['Sucursal']),
      almacen: str(r['Almacen']),
      libreUtil: num(r['Libre Util']),
      stockBloq: num(r['Stock Bloq']),
      cto: num(r['Cto']),
      importe: num(r['Importe']),
      formato: str(r['FORMATO']),
      descripcion: str(r['Descripción']),
      departamento: str(r['Departamento']),
      clase: str(r['Clase']),
      descClase: str(r['Descr. Clase'])
    });
  });
  return out;
}

/* Fecha de corte sugerida: fecha en el nombre del archivo, si no la fecha máxima del archivo, si no hoy */
function sugerirCorte(nombre, fechasISO) {
  var m = nombre.match(/(\d{1,2})[.\-_](\d{1,2})[.\-_](\d{4})/);
  if (m) return m[3] + '-' + pad2(+m[2]) + '-' + pad2(+m[1]);
  m = nombre.match(/(\d{4})[.\-_](\d{1,2})[.\-_](\d{1,2})/);
  if (m) return m[1] + '-' + pad2(+m[2]) + '-' + pad2(+m[3]);
  var validas = (fechasISO || []).filter(function (f) { return !!f; }).sort();
  if (validas.length) return validas[validas.length - 1];
  return hoyISO();
}

/* ---------------- cálculo de paneles ---------------- */
function nivelMerma(dias, monto) {
  if (dias !== null && dias > 30) return 'CRITICO';
  if (monto >= 4000) return 'CRITICO';
  if ((dias !== null && dias >= 8) || monto >= 500) return 'SEGUIMIENTO';
  return 'CONTROLADO';
}
function accionNivel(nivel) {
  if (nivel === 'CRITICO') return 'Liberación inmediata y escalamiento';
  if (nivel === 'SEGUIMIENTO') return 'Seguimiento diario';
  return 'Mantener control';
}

function computeMerma(filas, fechaCorte) {
  var total = 0, porCentro = {}, ant = {}, evol = {};
  RANGOS.forEach(function (r) { ant[r] = { n: 0, monto: 0 }; });
  filas.forEach(function (f) {
    total += f.costoTotal;
    var dias = diasEntre(f.fechaEntrada, fechaCorte);
    var rg = rangoDe(dias);
    ant[rg].n++; ant[rg].monto += f.costoTotal;
    if (f.fechaEntrada) evol[f.fechaEntrada] = (evol[f.fechaEntrada] || 0) + f.costoTotal;
    var c = porCentro[f.centro] || { centro: f.centro, monto: 0, registros: 0, entradaMasAntigua: f.fechaEntrada };
    c.monto += f.costoTotal; c.registros++;
    if (f.fechaEntrada && (!c.entradaMasAntigua || f.fechaEntrada < c.entradaMasAntigua)) c.entradaMasAntigua = f.fechaEntrada;
    porCentro[f.centro] = c;
  });
  var lista = Object.keys(porCentro).map(function (k) {
    var c = porCentro[k];
    c.dias = diasEntre(c.entradaMasAntigua, fechaCorte);
    c.nivel = nivelMerma(c.dias, c.monto);
    c.accion = accionNivel(c.nivel);
    c.pct = total ? (c.monto / total * 100) : 0;
    return c;
  }).sort(function (a, b) { return b.monto - a.monto; });
  var evolucion = Object.keys(evol).sort().map(function (f) { return { fecha: f, monto: evol[f] }; });
  return { total: total, registros: filas.length, porCentro: lista, antiguedad: ant, evolucion: evolucion };
}

function computeTransfDestino(filas) {
  var docs = filas.length, piezasEmb = 0, piezasPend = 0, costoTotal = 0;
  var porOrigen = {}, porDestino = {}, ant = {}, masAntiguo = null;
  RANGOS.forEach(function (r) { ant[r] = { n: 0, piezas: 0 }; });
  filas.forEach(function (f) {
    piezasEmb += f.piezasEmb; piezasPend += f.difFinal; costoTotal += f.costoTotal;
    var rg = rangoDe(f.dias);
    ant[rg].n++; ant[rg].piezas += f.difFinal;
    var o = porOrigen[f.origen] || { clave: f.origen, nombre: nombreTienda(f.origen, f.origenDesc), docs: 0, piezas: 0 };
    o.docs++; o.piezas += f.difFinal; porOrigen[f.origen] = o;
    var d = porDestino[f.destino] || { clave: f.destino, nombre: nombreTienda(f.destino, f.destinoDesc), docs: 0, piezas: 0 };
    d.docs++; d.piezas += f.difFinal; porDestino[f.destino] = d;
    if (!masAntiguo || f.dias > masAntiguo.dias) masAntiguo = f;
  });
  function aLista(m) { return Object.keys(m).map(function (k) { return m[k]; }).sort(function (a, b) { return b.piezas - a.piezas; }); }
  return { documentos: docs, piezasEmb: piezasEmb, piezasPend: piezasPend, costoTotal: costoTotal,
    porOrigen: aLista(porOrigen), porDestino: aLista(porDestino), antiguedad: ant, masAntiguo: masAntiguo };
}

function computeTransfSAP(filas) {
  var total = 0, porOrigen = {}, ant = {}, masAntiguo = null;
  RANGOS.forEach(function (r) { ant[r] = { n: 0, monto: 0 }; });
  filas.forEach(function (f) {
    total += f.importe;
    var rg = rangoDe(f.dias);
    ant[rg].n++; ant[rg].monto += f.importe;
    var o = porOrigen[f.origen] || { clave: f.origen, nombre: nombreTienda(f.origen, f.origenDesc), docs: 0, importe: 0 };
    o.docs++; o.importe += f.importe; porOrigen[f.origen] = o;
    if (!masAntiguo || f.dias > masAntiguo.dias) masAntiguo = f;
  });
  var lista = Object.keys(porOrigen).map(function (k) { return porOrigen[k]; }).sort(function (a, b) { return b.importe - a.importe; });
  return { documentos: filas.length, importeTotal: total, porOrigen: lista, antiguedad: ant, masAntiguo: masAntiguo };
}

/* ---- fuera de política (transferencias) ---- */
/* Política: una transferencia debe liberarse en máximo 3 días.
   Documento fuera de política: Dias Transcurridos > 3. */
var POLITICA_DIAS_MAX = 3;

/* Normaliza el fuera de política para los 3 formatos de transferencias:
   { documentos, piezas, importe, tienePiezas, tieneImporte,
     porDestino: [{clave, nombre, docs, piezas, importe}],
     detalle: [{doc, fechaEmb, origen, origenDesc, destino, destinoDesc, dias, piezas, importe}] }
   El detalle va ordenado del más antiguo al más reciente (más días primero).
   SAP no trae piezas (tienePiezas false); DESTINO trae Costo Total en 0, por
   lo que tieneImporte es false cuando el importe total es 0. */
function fueraPoliticaTransf(carga) {
  var docs = [], tienePiezas = true;
  if (carga.formato === 'detallado') {
    var d = computeTransfDetallado(carga.filas);
    docs = d.porDoc.filter(function (x) { return x.dias > POLITICA_DIAS_MAX; }).map(function (x) {
      return { doc: x.doc, fechaEmb: x.fechaEmb, origen: x.origen, origenDesc: x.origenDesc,
        destino: x.destino, destinoDesc: x.destinoDesc, dias: x.dias, piezas: x.piezasPend, importe: x.importe };
    });
  } else if (carga.formato === 'destino') {
    docs = carga.filas.filter(function (f) { return f.dias > POLITICA_DIAS_MAX; }).map(function (f) {
      return { doc: f.doc, fechaEmb: f.fechaEmb, origen: f.origen, origenDesc: f.origenDesc,
        destino: f.destino, destinoDesc: f.destinoDesc, dias: f.dias, piezas: f.difFinal, importe: f.costoTotal };
    });
    docs.sort(function (a, b) { return b.dias - a.dias || ((a.fechaEmb || '') < (b.fechaEmb || '') ? -1 : 1); });
  } else {
    tienePiezas = false;
    docs = carga.filas.filter(function (f) { return f.dias > POLITICA_DIAS_MAX; }).map(function (f) {
      return { doc: f.doc, fechaEmb: f.fechaCont, origen: f.origen, origenDesc: f.origenDesc,
        destino: f.destino, destinoDesc: f.destinoDesc, dias: f.dias, piezas: 0, importe: f.importe };
    });
    docs.sort(function (a, b) { return b.dias - a.dias || ((a.fechaEmb || '') < (b.fechaEmb || '') ? -1 : 1); });
  }
  var porDestino = {};
  docs.forEach(function (x) {
    var t = porDestino[x.destino] || { clave: x.destino, nombre: nombreTienda(x.destino, x.destinoDesc), docs: 0, piezas: 0, importe: 0 };
    t.docs++; t.piezas += x.piezas; t.importe += x.importe; porDestino[x.destino] = t;
  });
  function aLista(m) { return Object.keys(m).map(function (k) { return m[k]; }).sort(function (a, b) { return (b.importe - a.importe) || (b.piezas - a.piezas); }); }
  var piezas = 0, importe = 0;
  docs.forEach(function (x) { piezas += x.piezas; importe += x.importe; });
  return { documentos: docs.length, piezas: piezas, importe: importe,
    tienePiezas: tienePiezas, tieneImporte: importe > 0,
    porDestino: aLista(porDestino), detalle: docs };
}

function computeBloqConc(filas, resumenHoja) {
  var total = 0, unidades = 0, porCentro = {}, porJer = {};
  filas.forEach(function (f) {
    total += f.valor; unidades += f.bloqueado;
    var c = porCentro[f.centro] || { clave: f.centro, registros: 0, unidades: 0, valor: 0 };
    c.registros++; c.unidades += f.bloqueado; c.valor += f.valor; porCentro[f.centro] = c;
    var j = porJer[f.jerarquia || 'Sin jerarquía'] || { clave: f.jerarquia || 'Sin jerarquía', registros: 0, valor: 0 };
    j.registros++; j.valor += f.valor; porJer[f.jerarquia || 'Sin jerarquía'] = j;
  });
  var top = filas.slice().sort(function (a, b) { return Math.abs(b.valor) - Math.abs(a.valor); }).slice(0, 10);
  var advertencia = null;
  if (resumenHoja && Math.abs(resumenHoja.total - total) > 0.01) {
    advertencia = 'La hoja RESUMEN suma ' + fmtDinero(resumenHoja.total) + ' y el concentrado suma ' + fmtDinero(total) + '. Revisa el archivo.';
  }
  function aLista(m) { return Object.keys(m).map(function (k) { return m[k]; }).sort(function (a, b) { return b.valor - a.valor; }); }
  return { total: total, registros: filas.length, unidades: unidades,
    porCentro: aLista(porCentro), porJerarquia: aLista(porJer), top: top, advertencia: advertencia };
}

function computeBloqOrig(filas) {
  var neto = 0, impacto = 0, pos = 0, neg = 0, posN = 0, negN = 0;
  var porSuc = {}, porDepto = {};
  filas.forEach(function (f) {
    neto += f.importe; impacto += Math.abs(f.importe);
    if (f.stockBloq > 0) { pos += f.stockBloq; posN++; }
    if (f.stockBloq < 0) { neg += f.stockBloq; negN++; }
    var s = porSuc[f.centro] || { clave: f.centro, nombre: nombreTienda(f.centro, f.sucursal), registros: 0, importe: 0, impacto: 0 };
    s.registros++; s.importe += f.importe; s.impacto += Math.abs(f.importe); porSuc[f.centro] = s;
    var d = porDepto[f.departamento || 'Sin departamento'] || { clave: f.departamento || 'Sin departamento', registros: 0, importe: 0 };
    d.registros++; d.importe += f.importe; porDepto[f.departamento || 'Sin departamento'] = d;
  });
  var top = filas.slice().sort(function (a, b) { return Math.abs(b.importe) - Math.abs(a.importe); }).slice(0, 10);
  function aLista(m, key) { return Object.keys(m).map(function (k) { return m[k]; }).sort(function (a, b) { return b[key] - a[key]; }); }
  return { neto: neto, impacto: impacto, registros: filas.length,
    stockPos: pos, stockPosN: posN, stockNeg: neg, stockNegN: negN,
    porSucursal: aLista(porSuc, 'impacto'), porDepartamento: aLista(porDepto, 'importe'), top: top };
}

/* ---------------- rotativos (conteos semanales por sucursal) ---------------- */
var ROT_SUC = ['127', '331', '333', '334', '336', '1060'];
var ROT_META = { '127': 200, '331': 50, '333': 50, '334': 100, '336': 50, '1060': 50 };

/* Catálogo de tiendas del usuario (catalogo_tiendas.xlsx). Se usa el nombre
   completo en todos los lugares donde el panel muestra una sucursal. */
var CATALOGO_TIENDAS = {
  '127': 'CHEDRAUI SELECTO LA PAZ COLIMA',
  '331': 'SUPERCITO MAS ARAMBURO LA PAZ 16 DE SEP',
  '333': 'SUPERCITO SELECTO ARAMBURO LA PAZ MADERO',
  '334': 'SUPER CHEDRAUI ARAMBURO LA PAZ OCAMPO',
  '336': 'SUPERCITO MAS ARAMBURO LA PAZ MARQUES DE LEON',
  '1060': 'SUPERCITO LA PAZ EL CENTENARIO'
};
function nombreTienda(codigo, fallback) {
  var c = sucNormalizada(codigo);
  if (CATALOGO_TIENDAS[c]) return CATALOGO_TIENDAS[c];
  return (fallback !== undefined && fallback !== null && fallback !== '') ? fallback : str(codigo);
}

function sucNormalizada(v) {
  var s = str(v).replace(/^0+/, '');
  return s === '' ? '0' : s;
}

/* La semana de rotativos va de JUEVES a MIÉRCOLES. Devuelve el jueves (ISO)
   de la semana que contiene la fecha dada. */
function juevesDe(iso) {
  var d = new Date(iso + 'T00:00:00');
  var desdeJueves = (d.getDay() - 4 + 7) % 7; /* getDay: domingo=0, jueves=4 */
  d.setDate(d.getDate() - desdeJueves);
  return isoDeFecha(d);
}
function miercolesDe(juevesISO) {
  var d = new Date(juevesISO + 'T00:00:00');
  d.setDate(d.getDate() + 6);
  return isoDeFecha(d);
}
function etiquetaSemana(juevesISO) {
  var m = miercolesDe(juevesISO);
  return 'Semana ' + juevesISO.slice(8, 10) + '/' + juevesISO.slice(5, 7) +
    '–' + m.slice(8, 10) + '/' + m.slice(5, 7) + '/' + m.slice(0, 4);
}

/* Solo se siguen las 6 sucursales de ROT_SUC; los demás SUC del archivo se ignoran.
   FCN puede venir como fecha de Excel o como texto DD.MM.AAAA (parseFecha lo cubre). */
function parseRotativos(filas) {
  var out = [];
  filas.forEach(function (r) {
    var suc = sucNormalizada(r['SUC']);
    if (ROT_SUC.indexOf(suc) < 0) return;
    out.push({
      suc: suc,
      fecha: parseFecha(r['FCN']),
      rol: str(r['ROL']),
      articulo: str(r['ART']),
      descripcion: str(r['DSC']),
      teo: num(r['TEO']),
      fis: num(r['FIS']),
      difu: num(r['DIFU']),
      difp: num(r['DIFP'])
    });
  });
  return out;
}

/* Agrupa por semana (jueves-miércoles) y sucursal. Las sucursales sin renglones
   en una semana que otras sí tienen aparecen con 0 artículos y estatus Pendiente. */
function computeRotativos(filas) {
  var porSemana = {}; /* juevesISO -> suc -> stats */
  var rolesTotales = {};
  var totalArticulos = 0;
  filas.forEach(function (f) {
    if (!f.fecha) return;
    totalArticulos++;
    if (f.rol) rolesTotales[f.rol] = 1;
    var sem = juevesDe(f.fecha);
    if (!porSemana[sem]) porSemana[sem] = {};
    var s = porSemana[sem][f.suc] || { articulos: 0, roles: {}, difu: 0, difp: 0, conDif: 0 };
    s.articulos++;
    if (f.rol) s.roles[f.rol] = 1;
    s.difu += f.difu; s.difp += f.difp;
    if (f.difu !== 0) s.conDif++;
    porSemana[sem][f.suc] = s;
  });
  var semanas = Object.keys(porSemana).sort().reverse();
  var rows = [];
  semanas.forEach(function (sem) {
    ROT_SUC.forEach(function (suc) {
      var s = porSemana[sem][suc] || { articulos: 0, roles: {}, difu: 0, difp: 0, conDif: 0 };
      var meta = ROT_META[suc];
      var cumpl = Math.min(100, s.articulos / meta * 100);
      rows.push({
        semana: sem, etiqueta: etiquetaSemana(sem), suc: suc,
        articulos: s.articulos, conteos: Object.keys(s.roles).length,
        meta: meta, cumplimiento: cumpl,
        estatus: cumpl >= 100 ? 'Cumplido' : 'Pendiente',
        difu: s.difu, difp: s.difp, conDif: s.conDif,
        exactitud: s.articulos ? ((s.articulos - s.conDif) / s.articulos * 100) : 0
      });
    });
  });
  return { filas: rows, semanas: semanas, totalArticulos: totalArticulos,
    totalConteos: Object.keys(rolesTotales).length };
}

/* Mayores diferencias del último corte de rotativos: top 10 faltantes
   (diferencia más negativa) y top 10 sobrantes (diferencia más positiva),
   en dinero (DIFP) y en piezas (DIFU). Si hay menos de 10, salen los que hay. */
function computeTopDiferencias(filas) {
  var faltDin = filas.filter(function (f) { return f.difp < 0; }).sort(function (a, b) { return a.difp - b.difp; }).slice(0, 10);
  var sobDin = filas.filter(function (f) { return f.difp > 0; }).sort(function (a, b) { return b.difp - a.difp; }).slice(0, 10);
  var faltPzas = filas.filter(function (f) { return f.difu < 0; }).sort(function (a, b) { return a.difu - b.difu; }).slice(0, 10);
  var sobPzas = filas.filter(function (f) { return f.difu > 0; }).sort(function (a, b) { return b.difu - a.difu; }).slice(0, 10);
  return { faltantesDinero: faltDin, sobrantesDinero: sobDin,
    faltantesPiezas: faltPzas, sobrantesPiezas: sobPzas };
}

/* ---------------- ajustes JD ---------------- */

/* Siembra inicial de perecederos (por número de artículo). Edgar puede
   marcar o quitar cualquiera con un toque; la marca persiste entre cargas. */
var PERECEDEROS_INICIAL = ['3102848', '3109877', '3718256', '3102823', '3104239',
  '3019255', '3628355', '3090922', '3724320', '3728377', '3311121', '3853689', '3017928'];

/* Los renglones con Centro vacío son los totales de SAP al final del archivo
   y se ignoran: solo cuentan los renglones con Centro. */
function parseAjustes(filas) {
  var out = [];
  filas.forEach(function (r) {
    var centro = str(r['Centro']);
    if (!centro) return;
    out.push({
      centro: centro,
      almacen: str(r['Almacén']),
      fecha: parseFecha(r['Fe.contabilización']),
      articulo: str(r['Material']),
      descripcion: str(r['Texto breve de material']),
      movimiento: str(r['Clase de movimiento']),
      cantidad: num(r['Cantidad']),
      importe: num(r['Impte.mon.local']),
      documento: str(r['Documento material']),
      usuario: str(r['Nombre del usuario'])
    });
  });
  return out;
}

/* ---------------- chequeo de mercado ---------------- */
/* Comprobación de chequeo: DOC. COMPRA, DOC.RECIBO, FACTURA, MONTO, FECHA.
   La fila de TOTAL y las firmas no traen documentos y se ignoran. */
function parseCheqComp(filas) {
  var out = [];
  filas.forEach(function (r) {
    var docCompra = str(valDe(r, ['DOC. COMPRA', 'DOC COMPRA', 'DOCUMENTO COMPRA', 'DOCUMENTO DE COMPRA']));
    var docRecibo = str(valDe(r, ['DOC.RECIBO', 'DOC RECIBO', 'DOCUMENTO RECIBO', 'DOCUMENTO DE RECIBO']));
    if (!esDocValido(docCompra) && !esDocValido(docRecibo)) return;
    out.push({
      tipo: 'comp',
      fecha: parseFecha(valDe(r, ['FECHA'])),
      docCompra: docCompra, docRecibo: docRecibo,
      factura: str(valDe(r, ['FACTURA'])),
      competencia: str(valDe(r, ['COMPETENCIA'])),
      motivo: str(valDe(r, ['MOTIVO'])),
      texto: '',
      monto: num(valDe(r, ['MONTO', 'IMPORTE'])),
      acreedor: '9200183',
      sucursal: '', tarjeta: ''
    });
  });
  return out;
}
/* Valija: N° DE PEDIDO, N° DE RECIBO, EMISOR FACT, TEXTO, IMP. BRUTO.
   La fecha viene en una columna sin encabezado (después de IMP. BRUTO):
   se busca un valor de texto con formato de fecha en el renglón. */
function parseCheqValija(filas, sucursal) {
  var out = [];
  filas.forEach(function (r) {
    var docCompra = str(valDe(r, ['N° DE PEDIDO', 'N. DE PEDIDO', 'NUM. DE PEDIDO', 'NÚM. DE PEDIDO', 'PEDIDO']));
    var docRecibo = str(valDe(r, ['N° DE RECIBO', 'N. DE RECIBO', 'NUM. DE RECIBO', 'RECIBO']));
    if (!esDocValido(docCompra) && !esDocValido(docRecibo)) return; /* fila de TOTAL o del conteo */
    var fecha = parseFecha(valDe(r, ['FECHA']));
    if (!fecha) {
      Object.keys(r).forEach(function (k) {
        if (fecha) return;
        var v = r[k];
        if (typeof v === 'string' && /^\d{1,2}[.\/]\d{1,2}[.\/]\d{4}/.test(v.trim())) fecha = parseFecha(v);
        else if (v instanceof Date) fecha = parseFecha(v);
      });
    }
    out.push({
      tipo: 'valija',
      fecha: fecha,
      docCompra: docCompra, docRecibo: docRecibo,
      factura: str(valDe(r, ['EMISOR FACT', 'EMISOR'])),
      competencia: '',
      motivo: '',
      texto: str(valDe(r, ['TEXTO'])),
      referencia: str(valDe(r, ['REFERENCIA', 'REF'])),
      monto: num(valDe(r, ['IMP. BRUTO', 'IMP BRUTO', 'IMPORTE', 'MONTO'])),
      acreedor: '9200625',
      sucursal: sucursal || '',
      tarjeta: str(valDe(r, ['N. DE TARJETA', 'N DE TARJETA', 'TARJETA']))
    });
  });
  return out;
}
/* SAP de chequeo: parseo flexible por nombre de columna (insensible a
   mayúsculas y acentos). Devuelve {reconocido, filas, encabezados}. Si el
   archivo no trae columnas reconocibles, el corte se marca como formato
   no reconocido mostrando los encabezados que trae. */
function parseCheqSAP(wb, formato) {
  var tipo = formato === 'sap-valija' ? 'valija' : 'comp';
  var acreedorDef = formato === 'sap-valija' ? '9200625' : '9200183';
  var hojas = wb.SheetNames || [];
  var encabezados = [];
  for (var h = 0; h < hojas.length; h++) {
    var rows = filasArray(wb, hojas[h]);
    if (!encabezados.length) {
      for (var ri = 0; ri < rows.length; ri++) {
        var noVacia = rows[ri].map(function (c) { return String(c === null || c === undefined ? '' : c).trim(); }).filter(function (c) { return !!c; });
        if (noVacia.length) { encabezados = noVacia; break; }
      }
    }
    var enc = buscarFilaEncabezadoCheq(wb, hojas[h]);
    if (!enc) continue;
    var filas = filasDesdeEncabezado(wb, hojas[h], enc.fila);
    var out = [];
    filas.forEach(function (r) {
      var docCompra = str(valDe(r, ['PEDIDO', 'N° DE PEDIDO', 'N. DE PEDIDO', 'NUM. DE PEDIDO', 'DOC. COMPRA', 'DOC COMPRA', 'DOCUMENTO COMPRA', 'DOCUMENTO DE COMPRA']));
      var docRecibo = str(valDe(r, ['RECIBO', 'N° DE RECIBO', 'N. DE RECIBO', 'NUM. DE RECIBO', 'DOC.RECIBO', 'DOC RECIBO', 'DOCUMENTO RECIBO']));
      if (!esDocValido(docCompra) && !esDocValido(docRecibo)) return;
      /* Los importes SAP son negativos: el cruce usa el valor absoluto
         (monto) y el firmado se guarda en importeRaw para los totales. */
      var impRaw = num(valDe(r, ['IMPORTE', 'MONTO', 'IMP. BRUTO', 'IMP BRUTO', 'IMPORTE BRUTO', 'IMPORTE EN ML']));
      out.push({
        tipo: tipo,
        fecha: parseFecha(valDe(r, ['FECHA', 'FE. CONTABILIZACIÓN', 'FECHA CONTABLE', 'FECHA DOC'])),
        docCompra: docCompra, docRecibo: docRecibo,
        factura: str(valDe(r, ['FACTURA'])),
        competencia: str(valDe(r, ['COMPETENCIA'])),
        motivo: str(valDe(r, ['MOTIVO'])),
        texto: str(valDe(r, ['TEXTO'])),
        referencia: str(valDe(r, ['REFERENCIA', 'REF'])),
        monto: Math.abs(impRaw),
        importeRaw: impRaw,
        acreedor: str(valDe(r, ['ACREEDOR', 'N° ACREEDOR', 'COD. ACREEDOR', 'CUENTA ACREEDOR'])) || acreedorDef,
        sucursal: str(valDe(r, ['SUCURSAL', 'CENTRO', 'SUC'])),
        tarjeta: str(valDe(r, ['N. DE TARJETA', 'TARJETA']))
      });
    });
    if (out.length) return { reconocido: true, filas: out, encabezados: encabezados };
  }
  return { reconocido: false, filas: [], encabezados: encabezados };
}
/* SAP de chequeo en .txt: lista SAP tabulada estilo FBL1N (ISO-8859-1).
   Encabezado: Acreedor, Sociedad, Nombre. Columnas: St, Asignación,
   N° doc., Clase, Fecha doc., I, Ve, Importe en ML, ML, Doc.comp., Texto.
   Los importes son negativos; el cruce usa el valor absoluto (monto) y
   el firmado queda en importeRaw. El pie trae "Acreedor *" y un renglón
   "***" con el total: se ignoran (se toma el PRIMER Acreedor). */
function parseCheqSAPTXT(texto, formato) {
  var tipo = formato === 'sap-valija' ? 'valija' : 'comp';
  var acreedorDef = formato === 'sap-valija' ? '9200625' : '9200183';
  var lineas = String(texto || '').split(/\r?\n/);
  var acreedor = '';
  var idxCol = null, filas = [];
  lineas.forEach(function (ln) {
    var celdas = ln.split('\t').map(function (c) { return String(c).trim(); });
    if (!acreedor) {
      for (var i = 0; i < celdas.length; i++) {
        if (celdas[i].toLowerCase() === 'acreedor') {
          for (var k = celdas.length - 1; k > i; k--) { if (celdas[k]) { acreedor = celdas[k]; break; } }
          break;
        }
      }
    }
    if (!idxCol) {
      var norms = celdas.map(function (c) { return normCol(c); });
      var iDoc = norms.indexOf('n doc');
      var iImp = norms.indexOf('importe en ml');
      var iTex = norms.indexOf('texto');
      var iFec = norms.indexOf('fecha doc');
      var iCla = norms.indexOf('clase');
      if (iDoc >= 0 && iImp >= 0 && iTex >= 0) idxCol = { doc: iDoc, imp: iImp, tex: iTex, fec: iFec, cla: iCla };
      return;
    }
    var doc = celdas[idxCol.doc] || '';
    if (!/^\d{10}$/.test(doc)) return; /* pie "***", totales, etc. */
    if (idxCol.cla >= 0 && celdas[idxCol.cla] && celdas[idxCol.cla] !== 'VF') return;
    var impRaw = num(celdas[idxCol.imp]);
    filas.push({
      tipo: tipo,
      fecha: idxCol.fec >= 0 ? parseFecha(celdas[idxCol.fec]) : null,
      docCompra: doc, docRecibo: doc,
      factura: '', competencia: '', motivo: '',
      texto: celdas[idxCol.tex] || '',
      referencia: '',
      monto: Math.abs(impRaw),
      importeRaw: impRaw,
      acreedor: acreedor || acreedorDef,
      sucursal: '', tarjeta: ''
    });
  });
  if (!idxCol) return { reconocido: false, filas: [], encabezados: [], acreedor: '' };
  return { reconocido: true, filas: filas, encabezados: [], acreedor: acreedor || acreedorDef };
}
/* Clave de cruce de chequeo: comprobaciones por FACTURA, valija por
   TEXTO+REFERENCIA (sin el monto: si el monto difiere, el renglón va a
   "diferencia de monto" en vez de a pendiente). La fecha NO se usa:
   puede diferir entre la comprobación y SAP (la valija trae 25.11 y
   SAP trae 26.11). Los documentos de compra/recibo NO existen en la
   lista SAP .txt. Los importes SAP son negativos: el cruce compara
   valores absolutos. Tolerancia de redondeo: el archivo de comprobaciones
   redondea los montos a pesos enteros y SAP trae centavos; una diferencia
   de $0.05 o menos con el mismo identificador se cuenta como compensada. */
function claveCheqSap(f) {
  var base = (f.tipo === 'valija')
    ? String((f.texto || '') + (f.referencia || '')).toUpperCase().trim()
    : String(f.factura || f.texto || '').toUpperCase().trim();
  if (!base) return 'sin-clave|' + String(f.docCompra || '') + '|' + String(f.docRecibo || '');
  return (f.tipo === 'valija' ? 'valija|' : 'comp|') + base;
}
/* Clave única de un renglón para marcarlo como Reversa (persiste). */
function claveCheqRev(f) {
  return String(f.acreedor || '') + '|' + String(f.docCompra || '') + '|' + String(f.docRecibo || '') + '|' +
    String(f.fecha || '') + '|' + num(f.monto);
}
/* Dedupe para fusionar cortes de chequeo (p. ej. el archivo combinado con
   el corte anterior): comprobaciones por FACTURA+MONTO, valija por
   TEXTO+REFERENCIA+MONTO. */
function claveFusionCheq(f) {
  if (f.tipo === 'valija') return 'valija|' + String((f.texto || '') + (f.referencia || '')).toUpperCase().trim() + '|' + num(f.monto).toFixed(2);
  return 'comp|' + String(f.factura || f.texto || '').toUpperCase().trim() + '|' + num(f.monto).toFixed(2);
}
/* El botón "Importar todo" solo aparece con más de 2 archivos en la
   lista de pendientes de importar. */
function mostrarBotonImportarTodo(nPendientes) { return nPendientes > 2; }
/* Cruce de chequeo de mercado. c: {sapComp, sapVal, comp, valija} (cada una
   es una carga o null). Un renglón de comprobación/valija está en SAP
   cuando coinciden su clave (factura o texto+referencia) y |importe|; si
   el monto difiere más de $0.05 va a "diferencia de monto" (las
   diferencias de $0.05 o menos son redondeo de centavos y se cuentan
   como compensadas). El emparejo es uno a uno en orden de fecha: si una
   misma clave aparece varias veces en SAP, cada renglón SAP solo se usa
   una vez y los duplicados se reportan. Los renglones SAP sin
   comprobación cargada no son pendientes: solo se cuentan en sapSinComp
   (informativo). */
function computeChequeo(c) {
  function poolDe(filas) {
    var pool = {};
    (filas || []).forEach(function (f) {
      var k = claveCheqSap(f);
      (pool[k] = pool[k] || []).push(f);
    });
    Object.keys(pool).forEach(function (k) {
      pool[k].sort(function (a, b) { return (a.fecha || '') < (b.fecha || '') ? -1 : (a.fecha || '') > (b.fecha || '') ? 1 : 0; });
    });
    return pool;
  }
  var sapCompPool = poolDe(c.sapComp ? c.sapComp.filas : []);
  var sapValPool = poolDe(c.sapVal ? c.sapVal.filas : []);
  /* Duplicados SAP: mismo (Texto, |Importe|) más de una vez. Se cuentan
     aparte de la clave de cruce (que no lleva el monto, para que una
     diferencia de monto caiga en su sección y no en Pendiente). */
  var nSapDuplicados = 0;
  (function () {
    var vistos = {};
    (c.sapComp ? c.sapComp.filas : []).concat(c.sapVal ? c.sapVal.filas : []).forEach(function (f) {
      var k2 = claveCheqSap(f) + '|' + Math.abs(num(f.monto)).toFixed(2);
      if (vistos[k2]) nSapDuplicados++;
      else vistos[k2] = true;
    });
  })();
  var compensar = [], diferencia = [], pendiente = [];
  function clasificar(filas, pool) {
    (filas || []).forEach(function (f) {
      var arr = pool[claveCheqSap(f)];
      if (!arr || !arr.length) { pendiente.push(f); return; }
      /* Preferir el renglón SAP con el mismo |importe| (tolerancia $0.05
         por redondeo de centavos); si no lo hay, el más antiguo (uno a
         uno en orden de fecha). */
      var idx = -1;
      for (var i = 0; i < arr.length; i++) {
        if (Math.abs(num(arr[i].monto) - num(f.monto)) <= 0.05) { idx = i; break; }
      }
      if (idx < 0) idx = 0;
      var s = arr.splice(idx, 1)[0];
      if (Math.abs(num(f.monto) - num(s.monto)) <= 0.05) compensar.push({ f: f, sap: s });
      else diferencia.push({ f: f, sap: s, diferencia: num(f.monto) - num(s.monto) });
    });
  }
  clasificar(c.comp ? c.comp.filas : [], sapCompPool);
  clasificar(c.valija ? c.valija.filas : [], sapValPool);
  function suma(arr, fn) { return arr.reduce(function (a, x) { return a + num(fn(x)); }, 0); }
  function quedan(pool) {
    var n = 0, total = 0;
    Object.keys(pool).forEach(function (k) { pool[k].forEach(function (f) { n++; total += Math.abs(num(f.monto)); }); });
    return { n: n, total: total };
  }
  var qC = quedan(sapCompPool), qV = quedan(sapValPool);
  var fechas = [];
  ['sapComp', 'sapVal', 'comp', 'valija'].forEach(function (k) {
    (c[k] ? c[k].filas : []).forEach(function (f) { if (f.fecha) fechas.push(f.fecha); });
  });
  return {
    compensar: compensar, diferencia: diferencia, pendiente: pendiente,
    nComp: (c.comp ? c.comp.filas.length : 0), nVal: (c.valija ? c.valija.filas.length : 0),
    nSapComp: (c.sapComp ? c.sapComp.filas.length : 0), nSapVal: (c.sapVal ? c.sapVal.filas.length : 0),
    totalCompensar: suma(compensar, function (x) { return x.f.monto; }),
    totalDiferencia: suma(diferencia, function (x) { return x.diferencia; }),
    totalPendiente: suma(pendiente, function (f) { return f.monto; }),
    fechas: fechas,
    haySap: !!(c.sapComp || c.sapVal),
    nSapDuplicados: nSapDuplicados,
    sapSinComp: { n: qC.n + qV.n, total: qC.total + qV.total }
  };
}
/* Días sin registros: del día más antiguo con registros hasta AYER
   (hoy no se cuenta, sigue en curso), sin contar los domingos. */
function diasSinRegistros(fechasISO, refISO) {
  var validas = (fechasISO || []).filter(function (f) { return !!f; }).sort();
  if (!validas.length) return [];
  var inicio = new Date(validas[0] + 'T00:00:00');
  var hoy = new Date((refISO || hoyISO()) + 'T00:00:00');
  var fin = new Date(hoy); fin.setDate(fin.getDate() - 1);
  var conRegistro = {};
  validas.forEach(function (d) { conRegistro[d] = true; });
  var out = [];
  for (var d = new Date(inicio); d <= fin; d.setDate(d.getDate() + 1)) {
    if (d.getDay() === 0) continue; /* domingo: no hay chequeo */
    var iso = isoDeFecha(d);
    if (!conRegistro[iso]) out.push(iso);
  }
  return out;
}
/* Resumen de reversas marcadas en pendientes: cuántas y su total en $. */
function resumenReversas(pendiente, mapa) {
  var n = 0, total = 0;
  (pendiente || []).forEach(function (f) {
    if ((mapa || {})[claveCheqRev(f)]) { n++; total += num(f.monto); }
  });
  return { n: n, total: total };
}

/* La semana de ajustes va de LUNES a DOMINGO. Devuelve el lunes (ISO)
   de la semana que contiene la fecha dada. */
function lunesDe(iso) {
  var d = new Date(iso + 'T00:00:00');
  var desdeLunes = (d.getDay() - 1 + 7) % 7; /* getDay: domingo=0, lunes=1 */
  d.setDate(d.getDate() - desdeLunes);
  return isoDeFecha(d);
}
function domingoDe(lunesISO) {
  var d = new Date(lunesISO + 'T00:00:00');
  d.setDate(d.getDate() + 6);
  return isoDeFecha(d);
}
function etiquetaSemanaLun(lunesISO) {
  var dom = domingoDe(lunesISO);
  return 'Semana ' + lunesISO.slice(8, 10) + '/' + lunesISO.slice(5, 7) +
    '–' + dom.slice(8, 10) + '/' + dom.slice(5, 7) + '/' + dom.slice(0, 4);
}

/* Pares corregidos: mismo artículo, misma sucursal y misma fecha con un
   renglón 701 y uno 702 de signos opuestos. El efecto neto del par es la
   suma de ambos importes. */
function computeParesCorregidos(filas) {
  var grupos = {};
  filas.forEach(function (f) {
    if (!f.fecha || !f.articulo) return;
    var k = f.centro + '|' + f.articulo + '|' + f.fecha;
    if (!grupos[k]) grupos[k] = { centro: f.centro, articulo: f.articulo, descripcion: f.descripcion, fecha: f.fecha, salidas: [], reversas: [] };
    if (f.movimiento === '701') grupos[k].salidas.push(f);
    else if (f.movimiento === '702') grupos[k].reversas.push(f);
  });
  var pares = [];
  Object.keys(grupos).forEach(function (k) {
    var g = grupos[k];
    if (!g.salidas.length || !g.reversas.length) return;
    g.salidas.sort(function (a, b) { return Math.abs(b.importe) - Math.abs(a.importe); });
    g.reversas.sort(function (a, b) { return Math.abs(b.importe) - Math.abs(a.importe); });
    var n = Math.min(g.salidas.length, g.reversas.length);
    for (var i = 0; i < n; i++) {
      pares.push({ centro: g.centro, articulo: g.articulo, descripcion: g.descripcion, fecha: g.fecha,
        imp701: g.salidas[i].importe, imp702: g.reversas[i].importe,
        efecto: g.salidas[i].importe + g.reversas[i].importe });
    }
  });
  pares.sort(function (a, b) { return Math.abs(b.efecto) - Math.abs(a.efecto); });
  return pares;
}

function computeAjustes(filas) {
  var neto = 0;
  var porMov = {};
  var porSuc = {};
  var porArt = {};
  var porSemana = {};
  var porSemanaSuc = {};
  var fechaMin = null, fechaMax = null;
  filas.forEach(function (f) {
    neto += f.importe;
    var mv = porMov[f.movimiento] || (porMov[f.movimiento] = { mov: f.movimiento, n: 0, importe: 0, cantidad: 0 });
    mv.n++; mv.importe += f.importe; mv.cantidad += f.cantidad;
    var s = porSuc[f.centro] || (porSuc[f.centro] = { centro: f.centro, ajustes: 0, neto: 0, m701: { n: 0, importe: 0 }, m702: { n: 0, importe: 0 } });
    s.ajustes++; s.neto += f.importe;
    if (f.movimiento === '701') { s.m701.n++; s.m701.importe += f.importe; }
    if (f.movimiento === '702') { s.m702.n++; s.m702.importe += f.importe; }
    var a = porArt[f.articulo] || (porArt[f.articulo] = { articulo: f.articulo, descripcion: f.descripcion, ajustes: 0, importe: 0, movs: {} });
    a.ajustes++; a.importe += f.importe;
    a.movs[f.movimiento] = (a.movs[f.movimiento] || 0) + 1;
    if (f.fecha) {
      if (!fechaMin || f.fecha < fechaMin) fechaMin = f.fecha;
      if (!fechaMax || f.fecha > fechaMax) fechaMax = f.fecha;
      var sem = lunesDe(f.fecha);
      var w = porSemana[sem] || (porSemana[sem] = { semana: sem, etiqueta: etiquetaSemanaLun(sem), ajustes: 0, imp701: 0, imp702: 0, neto: 0 });
      w.ajustes++; w.neto += f.importe;
      if (f.movimiento === '701') w.imp701 += f.importe;
      if (f.movimiento === '702') w.imp702 += f.importe;
      var ks = sem + '|' + f.centro;
      var ws = porSemanaSuc[ks] || (porSemanaSuc[ks] = { semana: sem, suc: f.centro, ajustes: 0, imp701: 0, imp702: 0, neto: 0 });
      ws.ajustes++; ws.neto += f.importe;
      if (f.movimiento === '701') ws.imp701 += f.importe;
      if (f.movimiento === '702') ws.imp702 += f.importe;
    }
  });
  function porAbsImporte(a, b) { return Math.abs(b.importe) - Math.abs(a.importe); }
  var porSucursal = Object.keys(porSuc).map(function (k) {
    var s = porSuc[k];
    s.nombre = nombreTienda(s.centro);
    return s;
  }).sort(function (a, b) { return Math.abs(b.neto) - Math.abs(a.neto); });
  var topPesos = {}, topPiezas = {};
  Object.keys(porSuc).forEach(function (cen) {
    var rows = filas.filter(function (f) { return f.centro === cen; });
    topPesos[cen] = rows.slice().sort(porAbsImporte).slice(0, 10);
    topPiezas[cen] = rows.slice().sort(function (a, b) { return Math.abs(b.cantidad) - Math.abs(a.cantidad); }).slice(0, 10);
  });
  var articulos = Object.keys(porArt).map(function (k) { return porArt[k]; });
  var topArticulos = articulos.slice().sort(porAbsImporte).slice(0, 10);
  var repetitivos = articulos.filter(function (a) { return a.ajustes >= 2; })
    .sort(function (a, b) { return (b.ajustes - a.ajustes) || porAbsImporte(a, b); });
  var semanas = Object.keys(porSemana).map(function (k) { return porSemana[k]; })
    .sort(function (a, b) { return (a.semana < b.semana) ? -1 : 1; });
  return { total: neto, ajustes: filas.length,
    porMovimiento: Object.keys(porMov).map(function (k) { return porMov[k]; }).sort(function (a, b) { return a.mov < b.mov ? -1 : 1; }),
    porSucursal: porSucursal, topPesos: topPesos, topPiezas: topPiezas,
    topArticulos: topArticulos, repetitivos: repetitivos,
    porArticulo: articulos,
    repetitivosCount: repetitivos.length, articulosDistintos: articulos.length,
    semanas: semanas, porSemanaSuc: porSemanaSuc,
    corregidos: computeParesCorregidos(filas),
    fechaMin: fechaMin, fechaMax: fechaMax,
    sucursales: Object.keys(porSuc).sort() };
}

/* Agregación semanal de TODOS los cortes de ajustes. Por cada par
   (semana, sucursal) manda el corte más nuevo que tenga renglones de ese
   par; si ningún corte trae renglones del par, queda en 0. Así las semanas
   no se duplican entre cortes y no se pierde el historial. */
function computeAjustesMulti(cortes) {
  var porPar = {};
  var semanasSet = {};
  var sucsSet = {};
  var orden = (cortes || []).slice().sort(function (a, b) { return (a.fechaCorte < b.fechaCorte) ? -1 : 1; });
  orden.forEach(function (c) {
    var p = computeAjustes(c.filas);
    Object.keys(p.porSemanaSuc).forEach(function (k) {
      var x = p.porSemanaSuc[k];
      if (x.ajustes > 0) porPar[k] = x;
      semanasSet[x.semana] = 1;
      sucsSet[x.suc] = 1;
    });
  });
  var semanas = Object.keys(semanasSet).sort().reverse();
  var sucs = Object.keys(sucsSet).sort();
  var filas = [];
  semanas.forEach(function (sem) {
    sucs.forEach(function (suc) {
      var x = porPar[sem + '|' + suc];
      if (x) filas.push({ semana: sem, etiqueta: etiquetaSemanaLun(sem), suc: suc, ajustes: x.ajustes, imp701: x.imp701, imp702: x.imp702, neto: x.neto });
      else filas.push({ semana: sem, etiqueta: etiquetaSemanaLun(sem), suc: suc, ajustes: 0, imp701: 0, imp702: 0, neto: 0 });
    });
  });
  var porSemana = semanas.map(function (sem) {
    var tot = { semana: sem, etiqueta: etiquetaSemanaLun(sem), ajustes: 0, imp701: 0, imp702: 0, neto: 0 };
    filas.forEach(function (x) { if (x.semana === sem) { tot.ajustes += x.ajustes; tot.imp701 += x.imp701; tot.imp702 += x.imp702; tot.neto += x.neto; } });
    return tot;
  }).sort(function (a, b) { return (a.semana < b.semana) ? -1 : 1; });
  return { filas: filas, semanas: semanas, sucursales: sucs, porSemana: porSemana };
}

/* Agregación semanal de TODOS los cortes de rotativos. Por cada par
   (semana, sucursal) manda el corte más nuevo que tenga renglones de ese
   par; si ningún corte trae renglones del par, queda en 0/Pendiente. Así
   las semanas no se duplican entre cortes y no se pierde el historial. */
function computeRotativosMulti(cortes) {
  var porPar = {};
  var semanasSet = {};
  var orden = (cortes || []).slice().sort(function (a, b) { return (a.fechaCorte < b.fechaCorte) ? -1 : 1; });
  orden.forEach(function (c) {
    var rp = computeRotativos(c.filas);
    rp.filas.forEach(function (x) {
      if (x.articulos > 0) porPar[x.semana + '|' + x.suc] = x;
      semanasSet[x.semana] = 1;
    });
  });
  var semanas = Object.keys(semanasSet).sort().reverse();
  var filas = [];
  semanas.forEach(function (sem) {
    ROT_SUC.forEach(function (suc) {
      var x = porPar[sem + '|' + suc];
      if (x) filas.push(x);
      else filas.push({ semana: sem, etiqueta: etiquetaSemana(sem), suc: suc,
        articulos: 0, conteos: 0, meta: ROT_META[suc], cumplimiento: 0,
        estatus: 'Pendiente', difu: 0, difp: 0, conDif: 0, exactitud: 0 });
    });
  });
  return { filas: filas, semanas: semanas };
}

/* Sección fuera de política para la hoja Panel de la exportación de transferencias. */
/* Clave única de un renglón de ajuste: corte + documento material +
   material + fecha + clase de movimiento (+ cantidad/importe para distinguir
   líneas del mismo documento y artículo). La clasificación es por renglón,
   no por artículo. */
function claveAjuste(corte, f) {
  return (corte.fechaCorte || '') + '|' + f.documento + '|' + f.articulo + '|' +
    (f.fecha || '') + '|' + f.movimiento + '|' + f.cantidad + '|' + f.importe;
}
/* Contador de "Preguntar al JD" para una sucursal del corte: cuántos ajustes
   y su importe total. `mapa` es clave -> 'rebote' | 'pregunta'. */
function resumenPreguntaJD(corte, suc, mapa) {
  var n = 0, total = 0;
  (corte.filas || []).forEach(function (f) {
    if (f.centro !== suc) return;
    if ((mapa || {})[claveAjuste(corte, f)] === 'pregunta') { n++; total += f.importe; }
  });
  return { n: n, total: total };
}
/* Sucursal por defecto del módulo: la de más ajustes del corte. */
function sucursalDefault(porSucursal) {
  if (!porSucursal || !porSucursal.length) return null;
  return porSucursal.slice().sort(function (a, b) { return b.ajustes - a.ajustes; })[0].centro;
}
/* DIFP con signo explícito: "-$14,045.24", "+$7,466.10", "$0.00". */
function fmtDifp(v) {
  v = num(v);
  var signo = v < 0 ? '-$' : v > 0 ? '+$' : '$';
  return signo + Math.abs(v).toLocaleString('es-MX', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
}
/* Exportación para Node (verificación) */
if (typeof module !== 'undefined' && module.exports) {
  module.exports = {
    parseFecha: parseFecha, num: num, valorNumerico: valorNumerico, detectarTipo: detectarTipo,
    parseMerma: parseMerma, parseTransfDestino: parseTransfDestino,
    parseTransfDetallado: parseTransfDetallado, computeTransfDetallado: computeTransfDetallado,
    parseTransfSAP: parseTransfSAP, parseBloqConcentrado: parseBloqConcentrado,
    parseBloqOriginal: parseBloqOriginal, sugerirCorte: sugerirCorte,
    computeMerma: computeMerma, computeTransfDestino: computeTransfDestino,
    computeTransfSAP: computeTransfSAP, computeBloqConc: computeBloqConc,
    computeBloqOrig: computeBloqOrig, filasDeHoja: filasDeHoja,
    parseRotativos: parseRotativos, computeRotativos: computeRotativos,
    computeTopDiferencias: computeTopDiferencias, computeRotativosMulti: computeRotativosMulti,
    parseAjustes: parseAjustes, computeAjustes: computeAjustes,
    computeAjustesMulti: computeAjustesMulti, computeParesCorregidos: computeParesCorregidos,
    claveAjuste: claveAjuste, resumenPreguntaJD: resumenPreguntaJD, sucursalDefault: sucursalDefault,
    lunesDe: lunesDe, etiquetaSemanaLun: etiquetaSemanaLun,
    PERECEDEROS_INICIAL: PERECEDEROS_INICIAL,
    nombreTienda: nombreTienda, CATALOGO_TIENDAS: CATALOGO_TIENDAS,
    juevesDe: juevesDe, etiquetaSemana: etiquetaSemana,
    fmtDifp: fmtDifp,
    fueraPoliticaTransf: fueraPoliticaTransf,
    POLITICA_DIAS_MAX: POLITICA_DIAS_MAX,
    normCol: normCol, valDe: valDe, filasArray: filasArray,
    buscarFilaEncabezadoCheq: buscarFilaEncabezadoCheq,
    filasDesdeEncabezado: filasDesdeEncabezado, metaCheqDe: metaCheqDe,
    parseCheqComp: parseCheqComp, parseCheqValija: parseCheqValija,
    parseCheqSAP: parseCheqSAP, parseCheqSAPTXT: parseCheqSAPTXT, computeChequeo: computeChequeo,
    diasSinRegistros: diasSinRegistros, claveCheqSap: claveCheqSap,
    claveCheqRev: claveCheqRev, resumenReversas: resumenReversas,
    detectarCombinado: detectarCombinado, claveFusionCheq: claveFusionCheq,
    mostrarBotonImportarTodo: mostrarBotonImportarTodo
  };
}

/* ================= UI (solo navegador) ================= */
if (typeof window !== 'undefined' && typeof document !== 'undefined') {

var state = { cargas: [], seguimiento: {}, perecederos: PERECEDEROS_INICIAL.slice(), clasificaciones: {}, cheqReversas: {} };
var pendientes = [];
var resumenTodo = null; /* resumen de la última importación masiva */
var tabActual = 'merma';
var soloFPTransf = false; /* filtro del detalle por artículo de transferencias: solo fuera de política */
var ajusSuc = null; /* sucursal seleccionada (global) en Ajustes JD */
var ajusModo = 'pesos'; /* 'pesos' o 'piezas' en Top 10 de ajustes */
var ajusSemanaSel = null; /* semana (lunes ISO) seleccionada en Ajustes JD */
var soloPreguntaJD = false; /* filtro del Top 10 de ajustes: solo "Preguntar al JD" */

function cargarEstado() {
  try {
    var raw = localStorage.getItem(LS_KEY);
    if (raw) { var s = JSON.parse(raw); if (s && s.cargas) state = s; }
  } catch (e) { state = { cargas: [], seguimiento: {} }; }
  if (!state.seguimiento) state.seguimiento = {};
  if (!state.cargas) state.cargas = [];
  if (!state.perecederos || !Array.isArray(state.perecederos)) state.perecederos = PERECEDEROS_INICIAL.slice();
  if (!state.clasificaciones || typeof state.clasificaciones !== 'object') state.clasificaciones = {};
  if (!state.cheqReversas || typeof state.cheqReversas !== 'object') state.cheqReversas = {};
  if (typeof state.ajusSuc !== 'string') state.ajusSuc = null;
}
function guardarEstado() {
  try { localStorage.setItem(LS_KEY, JSON.stringify(state)); }
  catch (e) { toast('No se pudo guardar en este dispositivo (espacio lleno). Borra cortes viejos en Cargas.'); }
}
function toast(msg) {
  var t = document.getElementById('toast');
  t.textContent = msg; t.classList.remove('hidden');
  setTimeout(function () { t.classList.add('hidden'); }, 4000);
}
function $ (id) { return document.getElementById(id); }
function ultimaCarga(tipo) {
  var cs = state.cargas.filter(function (c) { return c.tipo === tipo; });
  cs.sort(function (a, b) { return (a.fechaCorte < b.fechaCorte) ? 1 : -1; });
  return cs.length ? cs[0] : null;
}
function cortesDe(tipo) {
  return state.cargas.filter(function (c) { return c.tipo === tipo; })
    .sort(function (a, b) { return (a.fechaCorte < b.fechaCorte) ? -1 : 1; });
}
function nombreTipo(tipo) {
  return tipo === 'merma' ? 'Merma' : tipo === 'transf' ? 'Transferencias' : tipo === 'rot' ? 'Rotativos' : tipo === 'ajus' ? 'Ajustes JD' : tipo === 'cheq' ? 'Chequeo de Mercado' : 'Bloqueado';
}
function ultimaCargaFormato(tipo, formato) {
  var cs = state.cargas.filter(function (c) { return c.tipo === tipo && c.formato === formato; });
  cs.sort(function (a, b) {
    if (a.fechaCorte !== b.fechaCorte) return (a.fechaCorte < b.fechaCorte) ? 1 : -1;
    /* Misma fecha de corte: gana el corte cargado más reciente. */
    return (String(a.fechaCarga || '') < String(b.fechaCarga || '')) ? 1 : -1;
  });
  return cs.length ? cs[0] : null;
}

/* ---- gráficas simples ---- */
function dibujarBarras(canvas, items, fmt) {
  if (!canvas) return;
  var dpr = window.devicePixelRatio || 1;
  var W = canvas.clientWidth || 320, H = 180;
  canvas.width = W * dpr; canvas.height = H * dpr;
  var ctx = canvas.getContext('2d');
  ctx.scale(dpr, dpr);
  ctx.clearRect(0, 0, W, H);
  if (!items.length) { ctx.fillStyle = '#5a6b7c'; ctx.font = '13px sans-serif'; ctx.fillText('Sin datos', 10, 30); return; }
  var max = Math.max.apply(null, items.map(function (i) { return i.valor; })) || 1;
  var bw = Math.min(48, (W - 20) / items.length - 10);
  var grad = ctx.createLinearGradient(0, 0, 0, H);
  grad.addColorStop(0, '#1d4ed8');
  grad.addColorStop(1, '#f97316');
  items.forEach(function (it, i) {
    var h = Math.max(2, (it.valor / max) * (H - 52));
    var x = 10 + i * ((W - 20) / items.length) + ((W - 20) / items.length - bw) / 2;
    ctx.fillStyle = grad;
    ctx.fillRect(x, H - 30 - h, bw, h);
    ctx.fillStyle = '#1c2b3a'; ctx.font = '11px sans-serif'; ctx.textAlign = 'center';
    ctx.fillText(fmt ? fmt(it.valor) : fmtNum(it.valor), x + bw / 2, H - 34 - h);
    ctx.fillText(it.etiqueta, x + bw / 2, H - 12);
  });
}
function donutHTML(ant, total, esPiezas) {
  var acc = 0, partes = [], leyenda = '';
  RANGOS.forEach(function (r, i) {
    var v = ant[r];
    var val = esPiezas ? v.piezas : v.monto;
    var pct = total ? (val / total * 100) : 0;
    var ini = acc; acc += pct;
    partes.push(COLRES_RANGO_SAFE(i) + ' ' + ini.toFixed(1) + '% ' + acc.toFixed(1) + '%');
    leyenda += '<div><span class="punto" style="background:' + COLORES_RANGO[i] + '"></span>' + r + ' días: ' +
      (esPiezas ? fmtNum(val) + ' piezas' : fmtDinero(val)) + ' (' + pct.toFixed(1) + '%)</div>';
  });
  var bg = partes.length ? 'conic-gradient(' + partes.join(', ') + ')' : '#e8eef4';
  return '<div class="donut-wrap"><div class="donut" style="background:' + bg + '"></div><div class="leyenda">' + leyenda + '</div></div>';
}
function COLRES_RANGO_SAFE(i) { return COLORES_RANGO[i]; }
function barrasHTML(titulo, items, fmt) {
  if (!items.length) return '';
  var max = Math.max.apply(null, items.map(function (i) { return i.valor; })) || 1;
  var html = '<div class="grafica"><h3>' + esc(titulo) + '</h3>';
  items.forEach(function (it) {
    var pct = (it.valor / max * 100).toFixed(1);
    html += '<div class="barra-fila"><span class="blabel">' + esc(it.etiqueta) + '</span>' +
      '<span class="btrack"><span class="bfill" style="display:block;width:' + pct + '%"></span></span>' +
      '<span class="bvalor">' + (fmt ? fmt(it.valor) : fmtNum(it.valor)) + '</span></div>';
  });
  return html + '</div>';
}
/* Barras horizontales con signo: la longitud es por |valor|, azul si el
   valor es positivo o cero, naranja si es negativo. */
function barrasSignoHTML(titulo, items, fmt) {
  if (!items.length) return '';
  var max = Math.max.apply(null, items.map(function (i) { return Math.abs(i.valor); })) || 1;
  var html = '<div class="grafica"><h3>' + esc(titulo) + '</h3>';
  items.forEach(function (it) {
    var pct = (Math.abs(it.valor) / max * 100).toFixed(1);
    var color = it.valor < 0 ? '#f97316' : '#1d4ed8';
    html += '<div class="barra-fila"><span class="blabel">' + esc(it.etiqueta) + '</span>' +
      '<span class="btrack"><span class="bfill" style="display:block;width:' + pct + '%;background:' + color + '"></span></span>' +
      '<span class="bvalor">' + (fmt ? fmt(it.valor) : fmtNum(it.valor)) + '</span></div>';
  });
  return html + '</div>';
}
/* Barras verticales (canvas) con signo: altura por |valor|, azul si el valor
   es positivo o cero, naranja si es negativo. */
function dibujarBarrasSigno(canvas, items, fmt) {
  if (!canvas) return;
  var dpr = window.devicePixelRatio || 1;
  var W = canvas.clientWidth || 320, H = 180;
  canvas.width = W * dpr; canvas.height = H * dpr;
  var ctx = canvas.getContext('2d');
  ctx.scale(dpr, dpr);
  ctx.clearRect(0, 0, W, H);
  if (!items.length) { ctx.fillStyle = '#5a6b7c'; ctx.font = '13px sans-serif'; ctx.fillText('Sin datos', 10, 30); return; }
  var max = Math.max.apply(null, items.map(function (i) { return Math.abs(i.valor); })) || 1;
  var bw = Math.min(48, (W - 20) / items.length - 10);
  items.forEach(function (it, i) {
    var h = Math.max(2, (Math.abs(it.valor) / max) * (H - 52));
    var x = 10 + i * ((W - 20) / items.length) + ((W - 20) / items.length - bw) / 2;
    ctx.fillStyle = it.valor < 0 ? '#f97316' : '#1d4ed8';
    ctx.fillRect(x, H - 30 - h, bw, h);
    ctx.fillStyle = '#1c2b3a'; ctx.font = '11px sans-serif'; ctx.textAlign = 'center';
    ctx.fillText(fmt ? fmt(it.valor) : fmtNum(it.valor), x + bw / 2, H - 34 - h);
    ctx.fillText(it.etiqueta, x + bw / 2, H - 12);
  });
}
/* Perecederos: la marca es por número de artículo y persiste entre cargas. */
function esPerecedero(articulo) {
  return state.perecederos.indexOf(String(articulo)) >= 0;
}
function btnPer(articulo) {
  var marcado = esPerecedero(articulo);
  return '<button class="btn-per' + (marcado ? ' marcado' : '') + '" data-per="' + esc(articulo) + '" type="button">' +
    (marcado ? '🌿 Perecedero ✓' : 'Marcar perecedero') + '</button>';
}
function togglePerecedero(articulo) {
  var a = String(articulo);
  var i = state.perecederos.indexOf(a);
  if (i >= 0) state.perecederos.splice(i, 1);
  else state.perecederos.push(a);
  guardarEstado();
  renderAjustes();
  toast(i >= 0 ? 'Artículo ' + a + ' ya no es perecedero.' : 'Artículo ' + a + ' marcado como perecedero.');
}
/* Clasificación por RENGLÓN de ajuste (no por artículo): el mismo artículo
   puede tener un ajuste "Preguntar al JD" y otro sin clasificar. La clave
   única está en claveAjuste (ver sección de cómputo) y persiste entre cargas
   como los perecederos. */
function clasificacionAjuste(corte, f) {
  return state.clasificaciones[claveAjuste(corte, f)] || '';
}
function selectClasificacion(corte, f) {
  var cur = clasificacionAjuste(corte, f);
  var cls = cur === 'pregunta' ? ' val-pregunta' : cur === 'rebote' ? ' val-rebote' : '';
  function opt(v, t) { return '<option value="' + v + '"' + (cur === v ? ' selected' : '') + '>' + t + '</option>'; }
  return '<select class="sel-clas' + cls + '" data-clas="' + esc(claveAjuste(corte, f)) + '">' +
    opt('', 'Sin clasificar') + opt('rebote', 'Rebote de inventario') + opt('pregunta', 'Preguntar al JD') + '</select>';
}
function tablaHTML(headers, rowsHTML, totalRowHTML) {
  var h = headers.map(function (x) { return '<th class="' + (x.num ? 'num' : '') + '">' + esc(x.t) + '</th>'; }).join('');
  return '<div class="tabla-scroll"><table><thead><tr>' + h + '</tr></thead><tbody>' + rowsHTML +
    (totalRowHTML ? '<tr class="total-row">' + totalRowHTML + '</tr>' : '') + '</tbody></table></div>';
}
function segControl(tipo, clave, estadoActual, notaActual) {
  var s = state.seguimiento[clave] || {};
  var est = s.estado || estadoActual || 'Pendiente';
  var nota = (s.nota !== undefined) ? s.nota : (notaActual || '');
  var opts = ['Pendiente', 'En seguimiento', 'Liberado', 'Escalado'].map(function (o) {
    return '<option value="' + o + '"' + (o === est ? ' selected' : '') + '>' + o + '</option>';
  }).join('');
  return '<select class="estado" data-seg="' + esc(clave) + '" data-campo="estado">' + opts + '</select>' +
    '<br><input class="nota" data-seg="' + esc(clave) + '" data-campo="nota" placeholder="Nota…" value="' + esc(nota) + '">';
}
function variacionHTML(actual, anterior, invertida) {
  if (anterior === null || anterior === undefined) return '<div class="variacion igual">Primer corte</div>';
  var dif = actual - anterior;
  if (Math.abs(dif) < 0.005) return '<div class="variacion igual">Sin cambio vs corte anterior</div>';
  var pct = anterior ? (dif / Math.abs(anterior) * 100) : 0;
  var baja = dif < 0;
  var buena = invertida ? baja : !baja;
  var cls = buena ? 'baja' : 'sube';
  return '<div class="variacion ' + cls + '">' + (baja ? '▼' : '▲') + ' ' + fmtDinero(Math.abs(dif)) +
    ' (' + Math.abs(pct).toFixed(1) + '%) vs corte anterior</div>';
}

/* ---- render de paneles ---- */
function renderMerma() {
  var c = ultimaCarga('merma');
  var el = $('merma-panel'), info = $('merma-corte');
  if (!c) { info.textContent = ''; el.innerHTML = '<p class="vacio">Aún no hay merma cargada. Sube el archivo de merma arriba.</p>'; return; }
  var p = computeMerma(c.filas, c.fechaCorte);
  var cortes = cortesDe('merma');
  var ant = cortes.length > 1 ? computeMerma(cortes[cortes.length - 2].filas, cortes[cortes.length - 2].fechaCorte).total : null;
  info.textContent = 'Corte: ' + fmtFecha(c.fechaCorte) + ' · Archivo: ' + c.nombre + ' · ' + c.filas.length + ' registros';
  var html = '<div class="totales">' +
    '<div class="total-card destacado"><div class="etiqueta">Monto pendiente</div><div class="valor">' + fmtDinero(p.total) + '</div>' + variacionHTML(p.total, ant, true) + '</div>' +
    '<div class="total-card"><div class="etiqueta">Registros</div><div class="valor">' + p.registros + '</div></div>' +
    '<div class="total-card"><div class="etiqueta">Sucursales</div><div class="valor">' + p.porCentro.length + '</div></div>' +
    '<div class="total-card"><div class="etiqueta">Críticos</div><div class="valor">' + p.porCentro.filter(function (x) { return x.nivel === 'CRITICO'; }).length + '</div></div></div>';
  html += '<div class="grafica"><h3>Evolución por fecha de entrada</h3><canvas id="cv-merma"></canvas></div>';
  html += '<div class="grafica"><h3>Distribución por antigüedad</h3>' + donutHTML(p.antiguedad, p.total, false) + '</div>';
  html += barrasHTML('Top sucursales por monto', p.porCentro.slice(0, 6).map(function (x) { return { etiqueta: x.centro, valor: x.monto }; }), fmtDinero);
  var rows = p.porCentro.map(function (x) {
    var clave = 'merma:' + x.centro;
    return '<tr><td>' + esc(x.centro) + ' ' + esc(nombreTienda(x.centro)) + '</td><td class="num">' + fmtDinero(x.monto) + '</td><td class="num">' + x.pct.toFixed(1) + '%</td>' +
      '<td class="num">' + x.registros + '</td><td>' + fmtFecha(x.entradaMasAntigua) + '</td><td class="num">' + (x.dias === null ? '—' : x.dias) + '</td>' +
      '<td><span class="nivel ' + x.nivel.toLowerCase() + '">' + x.nivel + '</span></td><td>' + esc(x.accion) + '</td>' +
      '<td>' + segControl('merma', clave) + '</td></tr>';
  }).join('');
  html += '<h3>Detalle por sucursal</h3>' + tablaHTML(
    [{ t: 'Sucursal' }, { t: 'Monto', num: true }, { t: '%', num: true }, { t: 'Reg.', num: true }, { t: 'Entrada más antigua' }, { t: 'Días', num: true }, { t: 'Nivel' }, { t: 'Acción' }, { t: 'Seguimiento' }],
    rows, '<td>Total</td><td class="num">' + fmtDinero(p.total) + '</td><td class="num">100%</td><td class="num">' + p.registros + '</td><td></td><td></td><td></td><td></td><td></td>');
  el.innerHTML = html;
  dibujarBarras($('cv-merma'), p.evolucion.map(function (e) { return { etiqueta: e.fecha.slice(5), valor: e.monto }; }), fmtDinero);
  var ev = cortes.map(function (cc) { return { fecha: cc.fechaCorte, monto: computeMerma(cc.filas, cc.fechaCorte).total }; });
  if (ev.length > 1) {
    el.insertAdjacentHTML('beforeend', '<div class="grafica"><h3>Evolución por corte</h3><canvas id="cv-merma-cortes"></canvas></div>');
    dibujarBarras($('cv-merma-cortes'), ev.map(function (e) { return { etiqueta: e.fecha.slice(5), valor: e.monto }; }), fmtDinero);
  }
}

/* Sección "Fuera de política (más de 3 días)" al inicio del panel de
   Transferencias: totales, desglose por sucursal destino y detalle de
   documentos, del más antiguo al más reciente. */
function fueraPoliticaHTML(c) {
  var fp = fueraPoliticaTransf(c);
  var totalDocs = c.formato === 'detallado' ? computeTransfDetallado(c.filas).documentos : c.filas.length;
  var html = '<div class="fp-box"><h3 class="fp-titulo">⚠ Fuera de política (más de 3 días)</h3>';
  html += '<div class="totales">' +
    '<div class="total-card fp-destacado"><div class="etiqueta">Documentos fuera de política</div><div class="valor">' + fp.documentos + '</div><div class="sub">de ' + totalDocs + ' documentos</div></div>' +
    '<div class="total-card"><div class="etiqueta">Piezas pendientes</div><div class="valor">' + (fp.tienePiezas ? fmtNum(fp.piezas) : '—') + '</div></div>' +
    '<div class="total-card"><div class="etiqueta">Importe fuera de política</div><div class="valor">' + (fp.tieneImporte ? fmtDinero(fp.importe) : '—') + '</div>' + ((c.formato === 'destino' && !fp.tieneImporte) ? '<div class="sub">El archivo trae Costo Total en 0</div>' : '') + '</div></div>';
  if (!fp.documentos) {
    html += '<p class="hint">Ningún documento fuera de política. Todos están dentro de los 3 días.</p></div>';
    return html;
  }
  var bdHeaders = [{ t: 'Destino' }, { t: 'Documentos', num: true }];
  if (fp.tienePiezas) bdHeaders.push({ t: 'Piezas pend.', num: true });
  if (fp.tieneImporte) bdHeaders.push({ t: 'Importe', num: true });
  var bdRows = fp.porDestino.map(function (x) {
    return '<tr><td>' + esc(x.clave) + ' ' + esc(x.nombre) + '</td><td class="num">' + x.docs + '</td>' +
      (fp.tienePiezas ? '<td class="num">' + fmtNum(x.piezas) + '</td>' : '') +
      (fp.tieneImporte ? '<td class="num">' + fmtDinero(x.importe) + '</td>' : '') + '</tr>';
  }).join('');
  var bdTotal = '<td>Total</td><td class="num">' + fp.documentos + '</td>' +
    (fp.tienePiezas ? '<td class="num">' + fmtNum(fp.piezas) + '</td>' : '') +
    (fp.tieneImporte ? '<td class="num">' + fmtDinero(fp.importe) + '</td>' : '');
  html += '<h3>Por sucursal destino</h3>' + tablaHTML(bdHeaders, bdRows, bdTotal);
  var detHeaders = [{ t: 'Documento' }, { t: 'Fecha embarque' }, { t: 'Origen' }, { t: 'Destino' }, { t: 'Días', num: true }];
  if (fp.tienePiezas) detHeaders.push({ t: 'Piezas pend.', num: true });
  if (fp.tieneImporte) detHeaders.push({ t: 'Importe', num: true });
  detHeaders.push({ t: 'Seguimiento' });
  var detRows = fp.detalle.map(function (x) {
    var clave = 'transf:' + x.doc;
    return '<tr><td>' + esc(x.doc) + '</td><td>' + fmtFecha(x.fechaEmb) + '</td><td>' + esc(x.origen) + ' ' + esc(nombreTienda(x.origen, x.origenDesc)) + '</td>' +
      '<td>' + esc(x.destino) + ' ' + esc(nombreTienda(x.destino, x.destinoDesc)) + '</td><td class="num">' + x.dias + '</td>' +
      (fp.tienePiezas ? '<td class="num">' + fmtNum(x.piezas) + '</td>' : '') +
      (fp.tieneImporte ? '<td class="num">' + fmtDinero(x.importe) + '</td>' : '') +
      '<td>' + segControl('transf', clave) + '</td></tr>';
  }).join('');
  var detTotal = '<td>Total</td><td></td><td></td><td></td><td></td>' +
    (fp.tienePiezas ? '<td class="num">' + fmtNum(fp.piezas) + '</td>' : '') +
    (fp.tieneImporte ? '<td class="num">' + fmtDinero(fp.importe) + '</td>' : '') + '<td></td>';
  html += '<h3>Detalle de documentos fuera de política</h3>' + tablaHTML(detHeaders, detRows, detTotal);
  html += '</div>';
  return html;
}

function renderTransf() {
  var c = ultimaCarga('transf');
  var el = $('transf-panel'), info = $('transf-corte');
  if (!c) { info.textContent = ''; el.innerHTML = '<p class="vacio">Aún no hay transferencias cargadas. Sube el archivo de transferencias arriba.</p>'; return; }
  info.textContent = 'Corte: ' + fmtFecha(c.fechaCorte) + ' · Archivo: ' + c.nombre + ' · Formato: ' + (c.formato === 'destino' ? 'Destino' : c.formato === 'detallado' ? 'Detallado' : 'SAP');
  var html = fueraPoliticaHTML(c);
  if (c.formato === 'detallado') {
    var d = computeTransfDetallado(c.filas);
    html += '<div class="totales">' +
      '<div class="total-card destacado"><div class="etiqueta">Importe pendiente</div><div class="valor">' + fmtDinero(d.importeTotal) + '</div></div>' +
      '<div class="total-card"><div class="etiqueta">Documentos</div><div class="valor">' + d.documentos + '</div></div>' +
      '<div class="total-card"><div class="etiqueta">Piezas pendientes</div><div class="valor">' + fmtNum(d.piezasPend) + '</div></div>' +
      '<div class="total-card"><div class="etiqueta">Más antiguo</div><div class="valor">' + (d.masAntiguo ? d.masAntiguo.dias + ' días' : '—') + '</div></div></div>';
    html += '<div class="grafica"><h3>Distribución por antigüedad</h3>' + donutHTML(d.antiguedad, d.importeTotal, false) + '</div>';
    html += barrasHTML('Pendiente por sucursal origen', d.porOrigen.slice(0, 6).map(function (x) { return { etiqueta: x.clave, valor: x.importe }; }), fmtDinero);
    html += barrasHTML('Pendiente por sucursal destino', d.porDestino.slice(0, 6).map(function (x) { return { etiqueta: x.clave, valor: x.importe }; }), fmtDinero);
    var topRows = d.topArticulos.map(function (f) {
      var clave = 'transf:art:' + f.doc + ':' + f.articulo;
      return '<tr><td>' + esc(f.articulo) + '</td><td>' + esc(f.texto) + '</td><td>' + esc(f.doc) + '</td><td class="num">' + fmtDinero(f.costo) + '</td><td class="num">' + fmtNum(f.piezasPend) + '</td><td class="num">' + f.dias + '</td><td>' + segControl('transf', clave) + '</td></tr>';
    }).join('');
    html += '<h3>Artículos más críticos</h3>' + tablaHTML(
      [{ t: 'Artículo' }, { t: 'Texto' }, { t: 'Documento' }, { t: 'Costo', num: true }, { t: 'Piezas pend.', num: true }, { t: 'Días', num: true }, { t: 'Seguimiento' }], topRows, '');
    var docRows = d.porDoc.map(function (x) {
      var clave = 'transf:' + x.doc;
      return '<tr><td>' + esc(x.doc) + '</td><td>' + fmtFecha(x.fechaEmb) + '</td><td>' + esc(x.origen) + ' ' + esc(nombreTienda(x.origen, x.origenDesc)) + '</td>' +
        '<td>' + esc(x.destino) + ' ' + esc(nombreTienda(x.destino, x.destinoDesc)) + '</td><td class="num">' + x.articulos + '</td><td class="num">' + fmtDinero(x.importe) + '</td>' +
        '<td class="num">' + fmtNum(x.piezasPend) + '</td><td class="num">' + x.dias + '</td><td>' + segControl('transf', clave) + '</td></tr>';
    }).join('');
    html += '<h3>Detalle por documento</h3>' + tablaHTML(
      [{ t: 'Documento' }, { t: 'Fecha embarque' }, { t: 'Origen' }, { t: 'Destino' }, { t: 'Artículos', num: true }, { t: 'Importe', num: true }, { t: 'Piezas pend.', num: true }, { t: 'Días', num: true }, { t: 'Seguimiento' }],
      docRows, '<td>Total</td><td></td><td></td><td></td><td class="num">' + d.registros + '</td><td class="num">' + fmtDinero(d.importeTotal) + '</td><td class="num">' + fmtNum(d.piezasPend) + '</td><td></td><td></td>');
    var artFilas = c.filas.slice().sort(function (a, b) { return b.costo - a.costo; });
    if (soloFPTransf) artFilas = artFilas.filter(function (f) { return f.dias > POLITICA_DIAS_MAX; });
    var artRows = artFilas.map(function (f) {
      var clave = 'transf:art:' + f.doc + ':' + f.articulo;
      return '<tr><td>' + esc(f.articulo) + '</td><td>' + esc(f.texto) + '</td><td>' + esc(f.doc) + '</td><td>' + esc(nombreTienda(f.origen, f.origenDesc)) + ' → ' + esc(nombreTienda(f.destino, f.destinoDesc)) + '</td><td class="num">' + fmtDinero(f.costo) + '</td><td class="num">' + fmtNum(f.piezasEmb) + '</td><td class="num">' + fmtNum(f.piezasPend) + '</td><td class="num">' + f.dias + '</td><td>' + segControl('transf', clave) + '</td></tr>';
    }).join('');
    html += '<h3>Detalle por artículo' + (soloFPTransf ? ' — solo fuera de política (' + artFilas.length + ' de ' + c.filas.length + ' renglones)' : '') + '</h3>' +
      '<div class="filtro-fp"><label><input type="checkbox" data-filtro-fp="transf"' + (soloFPTransf ? ' checked' : '') + '> Solo fuera de política (más de 3 días)</label></div>' + tablaHTML(
      [{ t: 'Artículo' }, { t: 'Texto' }, { t: 'Documento' }, { t: 'Origen → Destino' }, { t: 'Costo', num: true }, { t: 'Piezas emb.', num: true }, { t: 'Piezas pend.', num: true }, { t: 'Días', num: true }, { t: 'Seguimiento' }],
      artRows, '');
    if (d.masAntiguo) html += '<p class="hint">Documento más antiguo: ' + esc(d.masAntiguo.doc) + ' de ' + esc(nombreTienda(d.masAntiguo.origen, d.masAntiguo.origenDesc)) + ' a ' + esc(nombreTienda(d.masAntiguo.destino, d.masAntiguo.destinoDesc)) + ' (' + d.masAntiguo.dias + ' días, ' + fmtDinero(d.masAntiguo.importe) + ', ' + fmtNum(d.masAntiguo.piezasPend) + ' piezas).</p>';
  } else if (c.formato === 'destino') {
    var p = computeTransfDestino(c.filas);
    html += '<div class="totales">' +
      '<div class="total-card destacado"><div class="etiqueta">Documentos pendientes</div><div class="valor">' + p.documentos + '</div></div>' +
      '<div class="total-card"><div class="etiqueta">Piezas embarcadas</div><div class="valor">' + fmtNum(p.piezasEmb) + '</div></div>' +
      '<div class="total-card"><div class="etiqueta">Piezas pendientes</div><div class="valor">' + fmtNum(p.piezasPend) + '</div></div>' +
      '<div class="total-card"><div class="etiqueta">Importe</div><div class="valor">' + (p.costoTotal ? fmtDinero(p.costoTotal) : '—') + '</div><div class="sub">' + (p.costoTotal ? '' : 'El archivo trae Costo Total en 0') + '</div></div></div>';
    html += '<div class="grafica"><h3>Distribución por antigüedad (piezas pendientes)</h3>' + donutHTML(p.antiguedad, p.piezasPend, true) + '</div>';
    html += barrasHTML('Pendiente por sucursal origen (piezas)', p.porOrigen.slice(0, 6).map(function (x) { return { etiqueta: x.clave, valor: x.piezas }; }), fmtNum);
    html += barrasHTML('Pendiente por sucursal destino (piezas)', p.porDestino.slice(0, 6).map(function (x) { return { etiqueta: x.clave, valor: x.piezas }; }), fmtNum);
    var rows = c.filas.slice().sort(function (a, b) { return b.dias - a.dias; }).map(function (f) {
      var clave = 'transf:' + f.doc;
      return '<tr><td>' + esc(f.doc) + '</td><td>' + fmtFecha(f.fechaEmb) + '</td><td>' + esc(f.origen) + ' ' + esc(nombreTienda(f.origen, f.origenDesc)) + '</td>' +
        '<td>' + esc(f.destino) + ' ' + esc(nombreTienda(f.destino, f.destinoDesc)) + '</td><td class="num">' + fmtNum(f.piezasEmb) + '</td><td class="num">' + fmtNum(f.difFinal) + '</td>' +
        '<td class="num">' + f.dias + '</td><td>' + segControl('transf', clave) + '</td></tr>';
    }).join('');
    html += '<h3>Detalle por documento</h3>' + tablaHTML(
      [{ t: 'Documento' }, { t: 'Fecha embarque' }, { t: 'Origen' }, { t: 'Destino' }, { t: 'Piezas emb.', num: true }, { t: 'Piezas pend.', num: true }, { t: 'Días', num: true }, { t: 'Seguimiento' }],
      rows, '<td>Total</td><td></td><td></td><td></td><td class="num">' + fmtNum(p.piezasEmb) + '</td><td class="num">' + fmtNum(p.piezasPend) + '</td><td></td><td></td>');
    if (p.masAntiguo) html += '<p class="hint">Documento más antiguo: ' + esc(p.masAntiguo.doc) + ' de ' + esc(nombreTienda(p.masAntiguo.origen, p.masAntiguo.origenDesc)) + ' (' + p.masAntiguo.dias + ' días).</p>';
  } else {
    var q = computeTransfSAP(c.filas);
    html += '<div class="totales">' +
      '<div class="total-card destacado"><div class="etiqueta">Importe pendiente</div><div class="valor">' + fmtDinero(q.importeTotal) + '</div></div>' +
      '<div class="total-card"><div class="etiqueta">Documentos</div><div class="valor">' + q.documentos + '</div></div>' +
      '<div class="total-card"><div class="etiqueta">Sucursales origen</div><div class="valor">' + q.porOrigen.length + '</div></div>' +
      '<div class="total-card"><div class="etiqueta">Más antiguo</div><div class="valor">' + (q.masAntiguo ? q.masAntiguo.dias + ' días' : '—') + '</div></div></div>';
    html += '<div class="grafica"><h3>Distribución por antigüedad</h3>' + donutHTML(q.antiguedad, q.importeTotal, false) + '</div>';
    html += barrasHTML('Pendiente por sucursal origen', q.porOrigen.slice(0, 6).map(function (x) { return { etiqueta: x.clave, valor: x.importe }; }), fmtDinero);
    var rows2 = c.filas.slice().sort(function (a, b) { return b.dias - a.dias; }).map(function (f) {
      var clave = 'transf:' + f.doc;
      return '<tr><td>' + esc(f.doc) + '</td><td>' + fmtFecha(f.fechaCont) + '</td><td>' + esc(f.origen) + ' ' + esc(nombreTienda(f.origen, f.origenDesc)) + '</td>' +
        '<td>' + esc(f.destino) + ' ' + esc(nombreTienda(f.destino, f.destinoDesc)) + '</td><td class="num">' + fmtDinero(f.importe) + '</td>' +
        '<td class="num">' + f.dias + '</td><td>' + esc(f.estatus || '') + '</td><td>' + segControl('transf', clave) + '</td></tr>';
    }).join('');
    html += '<h3>Detalle por documento</h3>' + tablaHTML(
      [{ t: 'Documento' }, { t: 'Fecha contable' }, { t: 'Origen' }, { t: 'Destino' }, { t: 'Importe', num: true }, { t: 'Días', num: true }, { t: 'Estatus' }, { t: 'Seguimiento' }],
      rows2, '<td>Total</td><td></td><td></td><td></td><td class="num">' + fmtDinero(q.importeTotal) + '</td><td></td><td></td><td></td>');
  }
  el.innerHTML = html;
}

function renderBloq() {
  var c = ultimaCarga('bloq');
  var el = $('bloq-panel'), info = $('bloq-corte');
  if (!c) { info.textContent = ''; el.innerHTML = '<p class="vacio">Aún no hay stock bloqueado cargado. Sube el archivo de bloqueados arriba.</p>'; return; }
  info.textContent = 'Corte: ' + fmtFecha(c.fechaCorte) + ' · Archivo: ' + c.nombre + ' · Formato: ' + (c.formato === 'concentrado' ? 'Concentrado' : 'Bloq original');
  var html = '';
  if (c.advertencia) html += '<div class="alerta">' + esc(c.advertencia) + '</div>';
  if (c.formato === 'concentrado') {
    var p = computeBloqConc(c.filas, c.resumenHoja);
    html += '<div class="totales">' +
      '<div class="total-card destacado"><div class="etiqueta">Importe bloqueado</div><div class="valor">' + fmtDinero(p.total) + '</div></div>' +
      '<div class="total-card"><div class="etiqueta">Registros</div><div class="valor">' + p.registros + '</div></div>' +
      '<div class="total-card"><div class="etiqueta">Unidades bloqueadas</div><div class="valor">' + fmtNum(p.unidades, 3) + '</div></div>' +
      '<div class="total-card"><div class="etiqueta">Centros</div><div class="valor">' + p.porCentro.length + '</div></div></div>';
    html += barrasHTML('Importe por centro', p.porCentro.map(function (x) { return { etiqueta: x.clave, valor: x.valor }; }), fmtDinero);
    html += barrasHTML('Por Jerarquía 2', p.porJerarquia.map(function (x) { return { etiqueta: x.clave, valor: x.valor }; }), fmtDinero);
    var rows = p.porCentro.map(function (x) {
      var clave = 'bloq:centro:' + x.clave;
      return '<tr><td>' + esc(x.clave) + ' ' + esc(nombreTienda(x.clave)) + '</td><td class="num">' + x.registros + '</td><td class="num">' + fmtNum(x.unidades, 3) + '</td><td class="num">' + fmtDinero(x.valor) + '</td><td>' + segControl('bloq', clave) + '</td></tr>';
    }).join('');
    html += '<h3>Detalle por centro</h3>' + tablaHTML(
      [{ t: 'Centro' }, { t: 'Registros', num: true }, { t: 'Unidades', num: true }, { t: 'Importe', num: true }, { t: 'Seguimiento' }],
      rows, '<td>Total</td><td class="num">' + p.registros + '</td><td class="num">' + fmtNum(p.unidades, 3) + '</td><td class="num">' + fmtDinero(p.total) + '</td><td></td>');
    var topRows = p.top.map(function (f) {
      var clave = 'bloq:' + f.centro + ':' + f.material;
      return '<tr><td>' + esc(f.centro) + ' ' + esc(nombreTienda(f.centro)) + '</td><td>' + esc(f.material) + '</td><td>' + esc(f.denom) + '</td><td>' + esc(f.jerarquia) + '</td><td class="num">' + fmtNum(f.bloqueado, 3) + '</td><td class="num">' + fmtDinero(f.valor) + '</td><td>' + segControl('bloq', clave) + '</td></tr>';
    }).join('');
    html += '<h3>Artículos más críticos</h3>' + tablaHTML(
      [{ t: 'Centro' }, { t: 'Material' }, { t: 'Denominación' }, { t: 'Jerarquía' }, { t: 'Bloqueado', num: true }, { t: 'Valor', num: true }, { t: 'Seguimiento' }], topRows, '');
  } else {
    var q = computeBloqOrig(c.filas);
    html += '<div class="totales">' +
      '<div class="total-card destacado"><div class="etiqueta">Impacto absoluto</div><div class="valor">' + fmtDinero(q.impacto) + '</div></div>' +
      '<div class="total-card"><div class="etiqueta">Importe neto</div><div class="valor">' + fmtDinero(q.neto) + '</div></div>' +
      '<div class="total-card"><div class="etiqueta">Registros</div><div class="valor">' + q.registros + '</div></div>' +
      '<div class="total-card"><div class="etiqueta">Stock + / −</div><div class="valor" style="font-size:17px">' + fmtNum(q.stockPos, 1) + ' / ' + fmtNum(q.stockNeg, 1) + '</div><div class="sub">' + q.stockPosN + ' positivos · ' + q.stockNegN + ' negativos</div></div></div>';
    html += barrasHTML('Impacto por sucursal', q.porSucursal.slice(0, 6).map(function (x) { return { etiqueta: x.clave, valor: x.impacto }; }), fmtDinero);
    html += barrasHTML('Por departamento', q.porDepartamento.slice(0, 6).map(function (x) { return { etiqueta: x.clave, valor: Math.abs(x.importe) }; }), fmtDinero);
    var rows2 = q.porSucursal.map(function (x) {
      var clave = 'bloq:centro:' + x.clave;
      return '<tr><td>' + esc(x.clave) + ' ' + esc(x.nombre) + '</td><td class="num">' + x.registros + '</td><td class="num">' + fmtDinero(x.importe) + '</td><td class="num">' + fmtDinero(x.impacto) + '</td><td>' + segControl('bloq', clave) + '</td></tr>';
    }).join('');
    html += '<h3>Detalle por sucursal</h3>' + tablaHTML(
      [{ t: 'Sucursal' }, { t: 'Registros', num: true }, { t: 'Importe neto', num: true }, { t: 'Impacto', num: true }, { t: 'Seguimiento' }],
      rows2, '<td>Total</td><td class="num">' + q.registros + '</td><td class="num">' + fmtDinero(q.neto) + '</td><td class="num">' + fmtDinero(q.impacto) + '</td><td></td>');
    var topRows2 = q.top.map(function (f) {
      var clave = 'bloq:' + f.centro + ':' + f.material;
      return '<tr><td>' + esc(f.centro) + ' ' + esc(nombreTienda(f.centro)) + '</td><td>' + esc(f.material) + '</td><td>' + esc(f.descripcion) + '</td><td>' + esc(f.departamento) + '</td><td class="num">' + fmtNum(f.stockBloq, 2) + '</td><td class="num">' + fmtDinero(f.importe) + '</td><td>' + segControl('bloq', clave) + '</td></tr>';
    }).join('');
    html += '<h3>Artículos más críticos</h3>' + tablaHTML(
      [{ t: 'Centro' }, { t: 'Material' }, { t: 'Descripción' }, { t: 'Departamento' }, { t: 'Stock bloq.', num: true }, { t: 'Importe', num: true }, { t: 'Seguimiento' }], topRows2, '');
  }
  el.innerHTML = html;
}

function tablaRotativos(rows) {
  var html = rows.map(function (x) {
    return '<tr><td>' + esc(x.etiqueta) + '</td><td>' + esc(x.suc) + ' ' + esc(nombreTienda(x.suc)) + '</td>' +
      '<td class="num">' + x.articulos + '</td><td class="num">' + x.meta + '</td>' +
      '<td class="num">' + Math.round(x.cumplimiento) + '%</td>' +
      '<td class="num">' + x.conteos + '</td>' +
      '<td class="num">' + fmtNum(x.difu) + '</td><td class="num">' + fmtDinero(x.difp) + '</td>' +
      '<td class="num">' + x.conDif + '</td>' +
      '<td class="num">' + (x.articulos ? x.exactitud.toFixed(1) + '%' : '—') + '</td>' +
      '<td><span class="nivel ' + (x.estatus === 'Cumplido' ? 'controlado' : 'seguimiento') + '">' + x.estatus + '</span></td></tr>';
  }).join('');
  return tablaHTML(
    [{ t: 'Semana' }, { t: 'Sucursal' }, { t: 'Artículos', num: true }, { t: 'Meta', num: true }, { t: '% cumpl.', num: true },
     { t: 'Conteos', num: true }, { t: 'DIFU', num: true }, { t: 'DIFP', num: true }, { t: 'Art. con dif.', num: true },
     { t: 'Exactitud', num: true }, { t: 'Estatus' }],
    html, '');
}

function tablaTopDiferencias(titulo, filasTop) {
  if (!filasTop.length) return '<h3>' + esc(titulo) + '</h3><p class="hint">Sin renglones en este corte.</p>';
  var rows = filasTop.map(function (f) {
    return '<tr><td>' + esc(f.suc) + ' ' + esc(nombreTienda(f.suc)) + '</td>' +
      '<td>' + esc(f.articulo) + '</td><td>' + esc(f.descripcion) + '</td>' +
      '<td class="num">' + fmtNum(f.teo) + '</td><td class="num">' + fmtNum(f.fis) + '</td>' +
      '<td class="num">' + fmtNum(f.difu) + '</td><td class="num">' + fmtDifp(f.difp) + '</td></tr>';
  }).join('');
  return '<h3>' + esc(titulo) + '</h3>' + tablaHTML(
    [{ t: 'Sucursal' }, { t: 'Artículo' }, { t: 'Descripción' }, { t: 'TEO', num: true }, { t: 'FIS', num: true }, { t: 'Dif. pzas', num: true }, { t: 'Dif. $', num: true }],
    rows, '');
}

function renderRotativos() {
  var c = ultimaCarga('rot');
  var el = $('rot-panel'), info = $('rot-corte');
  if (!c) { info.textContent = ''; el.innerHTML = '<p class="vacio">Aún no hay rotativos cargados. Sube el archivo de rotativos arriba.</p>'; return; }
  var p = computeRotativos(c.filas);
  var multi = computeRotativosMulti(cortesDe('rot'));
  var top = computeTopDiferencias(c.filas);
  info.textContent = 'Corte: ' + fmtFecha(c.fechaCorte) + ' · Archivo: ' + c.nombre + ' · ' + p.totalArticulos + ' artículos en ' + p.totalConteos + ' conteos · Semana de jueves a miércoles';
  var html = '';
  if (multi.semanas.length) {
    var ult = multi.semanas[0];
    var ultRows = multi.filas.filter(function (x) { return x.semana === ult; });
    html += '<h3>Última semana: ' + esc(etiquetaSemana(ult)) + '</h3><div class="totales">';
    ultRows.forEach(function (x) {
      var color = x.cumplimiento >= 100 ? '#1d4ed8' : '#f97316';
      html += '<div class="total-card semana-blanca">' +
        '<div class="etiqueta">' + esc(x.suc) + ' ' + esc(nombreTienda(x.suc)) + '</div>' +
        '<div class="valor">' + Math.round(x.cumplimiento) + '%</div>' +
        '<div class="barra-fila"><span class="btrack"><span class="bfill" style="display:block;width:' + Math.round(x.cumplimiento) + '%;background:' + color + '"></span></span></div>' +
        '<div class="sub">' + x.articulos + ' / ' + x.meta + ' artículos · ' + x.conteos + ' conteos</div>' +
        '<div class="sub">DIFU ' + fmtNum(x.difu) + ' · DIFP ' + fmtDinero(x.difp) + '</div>' +
        '<div class="sub"><span class="nivel neutro">' + x.estatus + '</span></div></div>';
    });
    html += '</div>';
  }
  html += '<h3>Mayores diferencias en $</h3>';
  html += tablaTopDiferencias('Faltantes — Top 10', top.faltantesDinero);
  html += tablaTopDiferencias('Sobrantes — Top 10', top.sobrantesDinero);
  html += '<h3>Mayores diferencias en piezas</h3>';
  html += tablaTopDiferencias('Faltantes — Top 10', top.faltantesPiezas);
  html += tablaTopDiferencias('Sobrantes — Top 10', top.sobrantesPiezas);
  html += '<h3>Productividad semanal por sucursal</h3>' + tablaRotativos(multi.filas);
  el.innerHTML = html;
}

function renderAjustes() {
  var c = ultimaCarga('ajus');
  var el = $('ajus-panel'), info = $('ajus-corte');
  if (!c) { info.textContent = ''; el.innerHTML = '<p class="vacio">Aún no hay ajustes cargados. Sube el archivo AJUSTE_JD arriba.</p>'; return; }
  var p = computeAjustes(c.filas);
  var multi = computeAjustesMulti(cortesDe('ajus'));
  /* Selector global de sucursal: por defecto la de más ajustes del corte; la
     selección se recuerda. NO hay opción "Todas": el módulo muestra solo la
     sucursal seleccionada, sin concentrado. */
  if (!ajusSuc || !p.topPesos[ajusSuc]) {
    ajusSuc = (state.ajusSuc && p.topPesos[state.ajusSuc]) ? state.ajusSuc : sucursalDefault(p.porSucursal);
  }
  var filasSuc = c.filas.filter(function (f) { return f.centro === ajusSuc; });
  var ps = computeAjustes(filasSuc);
  var sucSel = null;
  p.porSucursal.forEach(function (x) { if (x.centro === ajusSuc) sucSel = x; });
  info.textContent = 'Corte: ' + fmtFecha(c.fechaCorte) + ' · Archivo: ' + c.nombre + ' · ' + ps.ajustes + ' ajustes · ' + fmtFecha(ps.fechaMin) + ' – ' + fmtFecha(ps.fechaMax) + ' · Semana de lunes a domingo';
  function corta(s, n) { s = str(s); return s.length > n ? s.slice(0, n) + '…' : s; }
  function movDe(mov) { for (var i = 0; i < ps.porMovimiento.length; i++) if (ps.porMovimiento[i].mov === mov) return ps.porMovimiento[i]; return { mov: mov, n: 0, importe: 0, cantidad: 0 }; }
  var m701 = movDe('701'), m702 = movDe('702');
  var html = '';
  /* Selector de sucursal (global para todo el módulo) */
  html += '<div class="sel-suc"><span class="sel-suc-label">Sucursal:</span><div class="pills">' + p.porSucursal.map(function (x) {
    return '<button class="mini-pill' + (x.centro === ajusSuc ? ' active' : '') + '" data-ajus-suc="' + esc(x.centro) + '" type="button">' + esc(x.centro) + ' ' + esc(x.nombre) + '</button>';
  }).join('') + '</div></div>';
  /* 1. Resumen (solo la sucursal seleccionada) */
  html += '<div class="totales">' +
    '<div class="total-card destacado"><div class="etiqueta">Neto</div><div class="valor">' + fmtDifp(ps.total) + '</div></div>' +
    '<div class="total-card"><div class="etiqueta">Ajustes</div><div class="valor">' + ps.ajustes + '</div></div>' +
    '<div class="total-card"><div class="etiqueta">Artículos distintos</div><div class="valor">' + ps.articulosDistintos + '</div></div>' +
    '<div class="total-card"><div class="etiqueta">Artículos repetitivos</div><div class="valor">' + ps.repetitivosCount + '</div></div></div>';
  /* 2. Total por movimiento (solo la sucursal seleccionada) */
  html += '<h3>Total por movimiento</h3>';
  html += barrasSignoHTML('Importe por movimiento', [
    { etiqueta: '701 Salidas (' + m701.n + ' aj)', valor: m701.importe },
    { etiqueta: '702 Reversas (' + m702.n + ' aj)', valor: m702.importe }
  ], fmtDinero);
  /* 3. Top 10 por sucursal (sigue el selector global; sin píldoras propias) */
  html += '<h3>Top 10 por sucursal</h3>';
  html += '<div class="pills"><button class="mini-pill' + (ajusModo === 'pesos' ? ' active' : '') + '" data-ajus-modo="pesos" type="button">En pesos</button>' +
    '<button class="mini-pill' + (ajusModo === 'piezas' ? ' active' : '') + '" data-ajus-modo="piezas" type="button">En piezas</button></div>';
  /* Filtro "Solo preguntar al JD": la herramienta principal para armar la
     lista de ajustes a cuestionar. El contador queda siempre a la vista. */
  var jd = resumenPreguntaJD(c, ajusSuc, state.clasificaciones);
  html += '<div class="filtro-jd-row"><label class="filtro-jd"><input type="checkbox" data-filtro-jd' + (soloPreguntaJD ? ' checked' : '') + '> Solo preguntar al JD</label>' +
    '<span class="jd-contador' + (soloPreguntaJD ? ' activo' : '') + '">' + jd.n + ' para preguntar · ' + fmtDifp(jd.total) + '</span></div>';
  if (sucSel) {
    var topRows = ajusModo === 'pesos' ? ps.topPesos[ajusSuc] : ps.topPiezas[ajusSuc];
    if (soloPreguntaJD) topRows = topRows.filter(function (f) { return clasificacionAjuste(c, f) === 'pregunta'; });
    html += barrasSignoHTML((soloPreguntaJD ? 'Preguntar al JD — ' : 'Top 10 — ') + sucSel.centro + ' ' + sucSel.nombre + ' (' + (ajusModo === 'pesos' ? 'en pesos' : 'en piezas') + ')',
      topRows.map(function (f) { return { etiqueta: corta(f.descripcion, 20), valor: ajusModo === 'pesos' ? f.importe : f.cantidad }; }),
      ajusModo === 'pesos' ? fmtDinero : function (v) { return fmtNum(v, 3); });
    if (!topRows.length) {
      html += '<p class="hint">Ningún ajuste marcado "Preguntar al JD" en esta sucursal.</p>';
    } else {
      var topTable = topRows.map(function (f) {
        return '<tr><td>' + esc(f.articulo) + '</td><td>' + esc(f.descripcion) + '</td><td>' + fmtFecha(f.fecha) + '</td><td>' + esc(f.movimiento) + '</td>' +
          '<td class="num">' + fmtNum(f.cantidad, 3) + '</td><td class="num">' + fmtDifp(f.importe) + '</td><td>' + btnPer(f.articulo) + '</td><td>' + selectClasificacion(c, f) + '</td></tr>';
      }).join('');
      html += tablaHTML(
        [{ t: 'Artículo' }, { t: 'Descripción' }, { t: 'Fecha' }, { t: 'Clase' }, { t: 'Cantidad', num: true }, { t: 'Importe', num: true }, { t: 'Perecedero' }, { t: 'Clasificación' }],
        topTable, '');
    }
  }
  /* 4. Artículos más representativos (solo la sucursal seleccionada) */
  html += '<h3>Artículos más representativos</h3>';
  html += barrasSignoHTML('Top 10 artículos por importe total',
    ps.topArticulos.map(function (a) { return { etiqueta: corta(a.descripcion, 20), valor: a.importe }; }), fmtDinero);
  var topArtRows = ps.topArticulos.map(function (a) {
    return '<tr><td>' + esc(a.articulo) + '</td><td>' + esc(a.descripcion) + '</td><td class="num">' + a.ajustes + '</td>' +
      '<td class="num">' + fmtDifp(a.importe) + '</td><td>' + Object.keys(a.movs).sort().map(function (m) { return m + ' ×' + a.movs[m]; }).join(', ') + '</td><td>' + btnPer(a.articulo) + '</td></tr>';
  }).join('');
  html += tablaHTML(
    [{ t: 'Artículo' }, { t: 'Descripción' }, { t: 'Ajustes', num: true }, { t: 'Importe total', num: true }, { t: 'Movimientos' }, { t: 'Perecedero' }],
    topArtRows, '');
  /* 5. Artículos repetitivos (solo la sucursal seleccionada) */
  html += '<h3>Artículos repetitivos</h3>';
  html += barrasHTML('Top 10 por número de ajustes',
    ps.repetitivos.slice(0, 10).map(function (a) { return { etiqueta: corta(a.descripcion, 20), valor: a.ajustes }; }), fmtNum);
  var repRows = ps.repetitivos.map(function (a) {
    return '<tr><td>' + esc(a.articulo) + '</td><td>' + esc(a.descripcion) + '</td><td class="num">' + a.ajustes + '</td>' +
      '<td class="num">' + fmtDifp(a.importe) + '</td><td>' + Object.keys(a.movs).sort().map(function (m) { return m + ' ×' + a.movs[m]; }).join(', ') + '</td><td>' + btnPer(a.articulo) + '</td></tr>';
  }).join('');
  html += tablaHTML(
    [{ t: 'Artículo' }, { t: 'Descripción' }, { t: 'Ajustes', num: true }, { t: 'Importe total', num: true }, { t: 'Movimientos' }, { t: 'Perecedero' }],
    repRows, '');
  /* 6. Perecederos (solo la sucursal seleccionada) */
  var perList = ps.porArticulo.filter(function (a) { return esPerecedero(a.articulo); })
    .sort(function (a, b) { return Math.abs(b.importe) - Math.abs(a.importe); });
  var perTotal = perList.reduce(function (acc, a) { return acc + a.importe; }, 0);
  html += '<h3>🌿 Perecederos</h3>';
  if (!perList.length) {
    html += '<p class="hint">Ningún artículo marcado como perecedero en este corte. Marca artículos con el botón "Marcar perecedero" de las tablas de arriba; la marca se guarda y se mantiene en las siguientes cargas.</p>';
  } else {
    html += '<div class="totales"><div class="total-card destacado"><div class="etiqueta">Importe total perecederos</div><div class="valor">' + fmtDifp(perTotal) + '</div><div class="sub">' + perList.length + ' artículos marcados · ' + perList.reduce(function (acc, a) { return acc + a.ajustes; }, 0) + ' ajustes</div></div></div>';
    var perRows = perList.map(function (a) {
      return '<tr><td>' + esc(a.articulo) + '</td><td>' + esc(a.descripcion) + '</td><td class="num">' + a.ajustes + '</td>' +
        '<td class="num">' + fmtDifp(a.importe) + '</td><td><span class="per-tag">PERECEDERO</span></td><td>' + btnPer(a.articulo) + '</td></tr>';
    }).join('');
    html += tablaHTML(
      [{ t: 'Artículo' }, { t: 'Descripción' }, { t: 'Ajustes', num: true }, { t: 'Importe total', num: true }, { t: 'Marca' }, { t: 'Quitar' }],
      perRows, '<td>Total</td><td></td><td class="num">' + perList.reduce(function (acc, a) { return acc + a.ajustes; }, 0) + '</td><td class="num">' + fmtDifp(perTotal) + '</td><td></td><td></td>');
  }
  /* 7. Por semana (lun–dom, solo la sucursal seleccionada; combina con el
     selector de sucursal) */
  html += '<h3>Por semana (lunes a domingo)</h3>';
  var semSuc = multi.filas.filter(function (x) { return x.suc === ajusSuc && x.ajustes > 0; });
  var semAsc = semSuc.slice().sort(function (a, b) { return (a.semana < b.semana) ? -1 : 1; });
  var semanasDesc = semSuc.slice().sort(function (a, b) { return (a.semana < b.semana) ? 1 : -1; });
  if (!ajusSemanaSel || !semSuc.some(function (w) { return w.semana === ajusSemanaSel; })) ajusSemanaSel = semanasDesc.length ? semanasDesc[0].semana : null;
  html += '<label class="sel-semana">Semana: <select data-ajus-semana>' + semanasDesc.map(function (w) {
    return '<option value="' + w.semana + '"' + (w.semana === ajusSemanaSel ? ' selected' : '') + '>' + esc(w.etiqueta) + '</option>';
  }).join('') + '</select></label>';
  html += '<div class="grafica"><h3>Neto por semana</h3><canvas id="cv-ajus-semana"></canvas></div>';
  var semRows = semAsc.map(function (w) {
    return '<tr><td>' + esc(w.etiqueta) + '</td><td class="num">' + w.ajustes + '</td><td class="num">' + fmtDifp(w.imp701) + '</td><td class="num">' + fmtDifp(w.imp702) + '</td><td class="num">' + fmtDifp(w.neto) + '</td></tr>';
  }).join('');
  html += tablaHTML(
    [{ t: 'Semana' }, { t: 'Ajustes', num: true }, { t: '701 $', num: true }, { t: '702 $', num: true }, { t: 'Neto', num: true }],
    semRows, '');
  if (ajusSemanaSel) {
    var detSem = semSuc.filter(function (x) { return x.semana === ajusSemanaSel; });
    var detRows = detSem.map(function (x) {
      return '<tr><td>' + esc(x.suc) + ' ' + esc(nombreTienda(x.suc)) + '</td><td class="num">' + x.ajustes + '</td><td class="num">' + fmtDifp(x.imp701) + '</td><td class="num">' + fmtDifp(x.imp702) + '</td><td class="num">' + fmtDifp(x.neto) + '</td></tr>';
    }).join('');
    html += '<h3>Detalle de la semana seleccionada</h3>' + tablaHTML(
      [{ t: 'Sucursal' }, { t: 'Ajustes', num: true }, { t: '701 $', num: true }, { t: '702 $', num: true }, { t: 'Neto', num: true }],
      detRows, '');
  }
  /* 8. Ajustes corregidos (solo la sucursal seleccionada) */
  html += '<h3>Ajustes corregidos (par 701/702 del mismo artículo, sucursal y fecha)</h3>';
  if (!ps.corregidos.length) {
    html += '<p class="hint">No hay pares 701/702 del mismo artículo, sucursal y fecha en este corte.</p>';
  } else {
    var corRows = ps.corregidos.map(function (x) {
      return '<tr><td>' + esc(x.centro) + ' ' + esc(nombreTienda(x.centro)) + '</td><td>' + esc(x.articulo) + '</td><td>' + esc(x.descripcion) + '</td><td>' + fmtFecha(x.fecha) + '</td>' +
        '<td class="num">' + fmtDifp(x.imp701) + '</td><td class="num">' + fmtDifp(x.imp702) + '</td><td class="num">' + fmtDifp(x.efecto) + '</td></tr>';
    }).join('');
    var corTotal = ps.corregidos.reduce(function (acc, x) { return acc + x.efecto; }, 0);
    html += '<p class="hint">' + ps.corregidos.length + ' pares corregidos en este corte. El efecto neto de los pares es ' + fmtDifp(corTotal) + '.</p>';
    html += tablaHTML(
      [{ t: 'Sucursal' }, { t: 'Artículo' }, { t: 'Descripción' }, { t: 'Fecha' }, { t: '701 $', num: true }, { t: '702 $', num: true }, { t: 'Efecto neto', num: true }],
      corRows, '');
  }
  el.innerHTML = html;
  dibujarBarrasSigno($('cv-ajus-semana'), semAsc.map(function (w) {
    return { etiqueta: w.semana.slice(8, 10) + '/' + w.semana.slice(5, 7), valor: w.neto };
  }), fmtDinero);
}

/* ---- render de chequeo de mercado ---- */
function renderChequeo() {
  var el = $('cheq-panel'), info = $('cheq-corte');
  var cComp = ultimaCargaFormato('cheq', 'comp');
  var cVal = ultimaCargaFormato('cheq', 'valija');
  var cSapC = ultimaCargaFormato('cheq', 'sap-comp');
  var cSapV = ultimaCargaFormato('cheq', 'sap-valija');
  if (!cComp && !cVal && !cSapC && !cSapV) {
    info.textContent = '';
    el.innerHTML = '<p class="vacio">Aún no hay archivos de chequeo de mercado. Sube 3 archivos: SAP comprobaciones (9200183), SAP valija (9200625) y el combinado de comprobaciones (hojas 9200625 y 9200183); o los 4 archivos por separado (Comprobación Chequeo y Valija).</p>';
    return;
  }
  var p = computeChequeo({ sapComp: cSapC, sapVal: cSapV, comp: cComp, valija: cVal });
  var partes = [];
  if (cSapC) partes.push('SAP comprobaciones: corte ' + fmtFecha(cSapC.fechaCorte) + ' (' + cSapC.filas.length + ' registros)');
  if (cSapV) partes.push('SAP valija: corte ' + fmtFecha(cSapV.fechaCorte) + ' (' + cSapV.filas.length + ' registros)');
  if (cComp) partes.push('Comprobación' + (cComp.meta && cComp.meta.nombre ? ' (' + cComp.meta.nombre + ')' : '') + ': corte ' + fmtFecha(cComp.fechaCorte) + ' (' + cComp.filas.length + ' registros)');
  if (cVal) partes.push('Valija' + (cVal.meta && cVal.meta.sucursal ? ' (suc ' + cVal.meta.sucursal + ')' : '') + ': corte ' + fmtFecha(cVal.fechaCorte) + ' (' + cVal.filas.length + ' registros)');
  info.textContent = partes.join(' · ');
  var html = '';
  /* Aviso cuando faltan los SAP: sin ellos todo queda en Pendiente. */
  if (!p.haySap) {
    html += '<div class="alerta"><strong>Faltan los archivos SAP para el cruce.</strong> Sube el SAP de comprobaciones (9200183) y el SAP de valija (9200625) sin protección para ver qué se puede compensar. Mientras tanto, todo lo de comprobación y valija aparece en Pendiente.</div>';
  }
  /* Cortes SAP con formato no reconocido: mostrar los encabezados que trae. */
  [cSapC, cSapV].forEach(function (c) {
    if (c && c.formatoNoReconocido) {
      html += '<div class="error"><strong>El archivo SAP ' + esc(c.nombre) + ' no trae columnas reconocibles.</strong> Encabezados que trae: ' + esc((c.encabezados || []).join(' · ')) + '. Dime los nombres de columna y lo ajusto.</div>';
    }
  });
  /* 1. Días sin registros (del día más antiguo con registros hasta ayer,
     sin contar domingos; hoy sigue en curso y no se cuenta). */
  var diasSin = diasSinRegistros(p.fechas);
  html += '<div class="cheq-dias"><h3 class="fp-titulo">Días sin registros</h3>';
  if (!diasSin.length) html += '<p>Sin días sin registros en el periodo cubierto por los archivos cargados.</p>';
  else html += '<p><strong>Sin registros ni comprobaciones:</strong> ' + diasSin.map(fmtFecha).join(', ') + '.</p>';
  html += '<p class="hint">Días sin registros en los archivos cargados, sin contar domingos (los domingos no hay chequeo). Hoy no se cuenta, sigue en curso.</p></div>';
  /* 2. Totales */
  var rev = resumenReversas(p.pendiente, state.cheqReversas);
  var pendSinRev = p.pendiente.filter(function (f) { return !state.cheqReversas[claveCheqRev(f)]; });
  var totalPendSinRev = pendSinRev.reduce(function (a, f) { return a + num(f.monto); }, 0);
  html += '<div class="totales">' +
    '<div class="total-card destacado"><div class="etiqueta">Para compensar</div><div class="valor">' + fmtDinero(p.totalCompensar) + '</div><div class="sub">' + p.compensar.length + ' renglones</div></div>' +
    '<div class="total-card"><div class="etiqueta">Diferencia de monto</div><div class="valor">' + fmtDifp(p.totalDiferencia) + '</div><div class="sub">' + p.diferencia.length + ' renglones</div></div>' +
    '<div class="total-card"><div class="etiqueta">Pendiente por cuestionar</div><div class="valor">' + fmtDinero(totalPendSinRev) + '</div><div class="sub">' + pendSinRev.length + ' renglones (sin reversas)</div></div>' +
    '<div class="total-card"><div class="etiqueta">Reversas</div><div class="valor">' + fmtDinero(rev.total) + '</div><div class="sub">' + rev.n + ' renglones marcados</div></div></div>';
  /* SAP trae renglones de días anteriores sin comprobación cargada: no son
     pendientes, solo se cuentan (informativo). Duplicados de clave SAP. */
  if (p.sapSinComp && p.sapSinComp.n) html += '<p class="hint">SAP trae además ' + p.sapSinComp.n + ' registros sin comprobación cargada (' + fmtDinero(p.sapSinComp.total) + ') de días anteriores.</p>';
  if (p.nSapDuplicados) html += '<p class="hint">' + p.nSapDuplicados + ' renglones SAP comparten la misma clave (Texto + importe); se emparejaron uno a uno en orden de fecha.</p>';
  /* 3. Para compensar (con el monto SAP y la diferencia en centavos:
     las diferencias de $0.05 o menos son redondeo y ya se cuentan aquí). */
  html += '<h3>Para compensar — sí están en SAP</h3>';
  if (!p.compensar.length) {
    html += '<p class="hint">Nada por compensar todavía. ' + (p.haySap ? 'Ningún renglón de comprobación o valija coincide con SAP.' : 'Sube los archivos SAP para hacer el cruce.') + '</p>';
  } else {
    var compRows = p.compensar.map(function (x) {
      var etiqueta = esc(x.f.tipo === 'comp' ? ((x.f.factura || '') + (x.f.competencia ? ' · ' + x.f.competencia : '')) : (((x.f.texto || '') + (x.f.referencia || '')) || x.f.factura || ''));
      if (x.f.origen === 'anterior') etiqueta += ' <span class="rev-tag">corte anterior</span>';
      var difComp = num(x.f.monto) - num(x.sap.monto);
      return '<tr><td>' + fmtFecha(x.f.fecha) + '</td><td>' + esc(x.f.docCompra) + '</td><td>' + esc(x.f.docRecibo) + '</td><td>' + esc(x.f.acreedor) + '</td><td>' + etiqueta + '</td><td class="num">' + fmtDinero(x.f.monto) + '</td><td class="num">' + fmtDinero(x.sap.monto) + '</td><td class="num">' + fmtDifp(difComp) + '</td></tr>';
    }).join('');
    html += tablaHTML(
      [{ t: 'Fecha' }, { t: 'Doc. compra' }, { t: 'Doc. recibo' }, { t: 'Acreedor' }, { t: 'Factura / Texto' }, { t: 'Monto comprobación', num: true }, { t: 'Monto SAP', num: true }, { t: 'Dif.', num: true }],
      compRows, '<td>Total</td><td></td><td></td><td></td><td></td><td class="num">' + fmtDinero(p.totalCompensar) + '</td><td></td><td></td>');
  }
  /* 4. Diferencia de monto */
  html += '<h3>Diferencia de monto</h3>';
  if (!p.diferencia.length) {
    html += '<p class="hint">Sin diferencias de monto: todos los documentos que coinciden en SAP tienen el mismo importe (las diferencias de centavos por redondeo ya se cuentan como compensadas).</p>';
  } else {
    var difRows = p.diferencia.map(function (x) {
      return '<tr><td>' + fmtFecha(x.f.fecha) + '</td><td>' + esc(x.f.docCompra) + '</td><td>' + esc(x.f.docRecibo) + '</td><td>' + esc(x.f.acreedor) + '</td><td class="num">' + fmtDinero(x.f.monto) + '</td><td class="num">' + fmtDinero(x.sap.monto) + '</td><td class="num">' + fmtDifp(x.diferencia) + '</td></tr>';
    }).join('');
    html += tablaHTML(
      [{ t: 'Fecha' }, { t: 'Doc. compra' }, { t: 'Doc. recibo' }, { t: 'Acreedor' }, { t: 'Monto comprobación', num: true }, { t: 'Monto SAP', num: true }, { t: 'Diferencia', num: true }],
      difRows, '');
  }
  /* 5. Pendiente — cuestionar */
  html += '<h3>Pendiente — cuestionar (no están en SAP)</h3>';
  if (!p.pendiente.length) {
    html += '<p class="hint">Nada pendiente: todo lo de comprobación y valija está en SAP.</p>';
  } else {
    var pendRows = p.pendiente.map(function (x) {
      var k = claveCheqRev(x);
      var esRev = !!state.cheqReversas[k];
      var btn = esRev
        ? '<span class="rev-tag">REVERSA</span> <button class="btn-rev" data-rev="' + esc(k) + '" type="button">Quitar reversa</button>'
        : '<button class="btn-rev" data-rev="' + esc(k) + '" type="button">Marcar como Reversa</button>';
      var etiquetaP = esc(x.tipo === 'comp' ? ((x.factura || '') + (x.competencia ? ' · ' + x.competencia : '')) : (((x.texto || '') + (x.referencia || '')) || x.factura || ''));
      if (x.origen === 'anterior') etiquetaP += ' <span class="rev-tag">corte anterior</span>';
      return '<tr><td>' + fmtFecha(x.fecha) + '</td><td>' + esc(x.docCompra) + '</td><td>' + esc(x.docRecibo) + '</td><td>' + esc(x.acreedor) + '</td><td>' + etiquetaP + '</td><td class="num">' + fmtDinero(x.monto) + '</td><td>' + btn + '</td></tr>';
    }).join('');
    html += tablaHTML(
      [{ t: 'Fecha' }, { t: 'Doc. compra' }, { t: 'Doc. recibo' }, { t: 'Acreedor' }, { t: 'Factura / Texto' }, { t: 'Monto', num: true }, { t: 'Reversa' }],
      pendRows, '<td>Total por cuestionar</td><td></td><td></td><td></td><td></td><td class="num">' + fmtDinero(totalPendSinRev) + '</td><td>' + rev.n + ' reversas · ' + fmtDinero(rev.total) + '</td>');
  }
  el.innerHTML = html;
}

function renderCargas() {
  var el = $('cargas-lista');
  if (!state.cargas.length) { el.innerHTML = '<p class="vacio">No hay cargas todavía.</p>'; return; }
  var cs = state.cargas.slice().sort(function (a, b) { return (a.fechaCorte < b.fechaCorte) ? 1 : -1; });
  el.innerHTML = cs.map(function (c) {
    return '<div class="carga"><h3>' + nombreTipo(c.tipo) + ' — corte ' + fmtFecha(c.fechaCorte) + '</h3>' +
      '<p>Archivo: ' + esc(c.nombre) + '</p>' +
      '<p>Formato: ' + esc(c.formato) + ' · ' + c.filas.length + ' registros · Cargado: ' + esc(new Date(c.fechaCarga).toLocaleString('es-MX')) + '</p>' +
      '<div class="acciones"><button class="btn btn-danger" data-borrar="' + c.id + '" type="button">Borrar corte</button></div></div>';
  }).join('');
}

function renderTodo() { renderMerma(); renderTransf(); renderBloq(); renderRotativos(); renderAjustes(); renderChequeo(); renderCargas(); }

/* ---- subida e importación ---- */
/* Archivos SAP .txt: lista tabulada estilo FBL1N (ISO-8859-1). El formato
   se distingue por el número en el nombre (9200183/9200625) o, si no lo
   trae, por el Acreedor que trae el propio archivo. */
function leerArchivoTxt(file) {
  return new Promise(function (resolve, reject) {
    var reader = new FileReader();
    reader.onload = function (e) {
      try {
        var nombreLower = String(file.name || '').toLowerCase();
        var formato = nombreLower.indexOf('9200625') >= 0 ? 'sap-valija' : nombreLower.indexOf('9200183') >= 0 ? 'sap-comp' : null;
        var res = parseCheqSAPTXT(e.target.result, formato || 'sap-comp');
        if (!formato) {
          if (res.acreedor === '9200625') formato = 'sap-valija';
          else if (res.acreedor === '9200183') formato = 'sap-comp';
          else { resolve({ nombre: file.name, error: 'El archivo .txt no es una lista SAP de chequeo (no trae Acreedor 9200183 ni 9200625).' }); return; }
          if (formato === 'sap-valija') res.filas.forEach(function (f) { f.tipo = 'valija'; });
        }
        if (!res.reconocido) { resolve({ nombre: file.name, error: 'El archivo .txt no trae la lista SAP esperada (columnas N° doc., Fecha doc., Importe en ML, Texto).' }); return; }
        var filas = res.filas;
        if (!filas.length) { resolve({ nombre: file.name, error: 'El archivo SAP .txt no trae renglones con datos.' }); return; }
        resolve({
          id: 'p' + Date.now() + Math.floor(Math.random() * 1000),
          nombre: file.name, tipo: 'cheq', formato: formato,
          fechaCorte: sugerirCorte(file.name, filas.map(function (f) { return f.fecha; })),
          filas: filas, resumenHoja: null, advertencia: null,
          meta: null, formatoNoReconocido: false, encabezados: null
        });
      } catch (err) { reject(err); }
    };
    reader.onerror = function () { reject(new Error('No se pudo leer el archivo.')); };
    reader.readAsText(file, 'ISO-8859-1');
  });
}
function leerArchivo(file) {
  if (/\.txt$/i.test(file.name)) return leerArchivoTxt(file);
  return new Promise(function (resolve, reject) {
    var reader = new FileReader();
    reader.onload = function (e) {
      try {
        var wb = XLSX.read(e.target.result, { type: 'array', cellDates: true });
        var det = detectarTipo(wb, file.name);
        if (!det.tipo) { resolve({ nombre: file.name, error: det.error }); return; }
        /* Archivo combinado de comprobaciones: un solo archivo llena los
           dos lados (valija + comprobaciones). Devuelve un arreglo con
           un pendiente por lado presente; procesarArchivos los agrega
           todos a la lista. */
        if (det.tipo === 'cheq' && det.formato === 'combinado') {
          var salidas = [];
          var advFalta = det.faltaHoja ? 'Falta la hoja ' + det.faltaHoja + ' en el archivo combinado; solo se cargó la parte presente.' : null;
          if (det.hojaValija) {
            var metaV = metaCheqDe(wb, det.hojaValija, det.filaValija);
            var filasV = parseCheqValija(filasDesdeEncabezado(wb, det.hojaValija, det.filaValija), metaV.sucursal);
            if (filasV.length) salidas.push({
              id: 'p' + Date.now() + 'v' + Math.floor(Math.random() * 1000),
              nombre: file.name, tipo: 'cheq', formato: 'valija',
              fechaCorte: sugerirCorte(file.name, filasV.map(function (f) { return f.fecha; })),
              filas: filasV, resumenHoja: null, advertencia: advFalta,
              meta: metaV, formatoNoReconocido: false, encabezados: null, combinado: true
            });
          }
          if (det.hojaComp) {
            var filasC = parseCheqComp(filasDesdeEncabezado(wb, det.hojaComp, det.filaComp));
            if (filasC.length) salidas.push({
              id: 'p' + Date.now() + 'c' + Math.floor(Math.random() * 1000),
              nombre: file.name, tipo: 'cheq', formato: 'comp',
              fechaCorte: sugerirCorte(file.name, filasC.map(function (f) { return f.fecha; })),
              filas: filasC, resumenHoja: null, advertencia: advFalta,
              meta: null, formatoNoReconocido: false, encabezados: null, combinado: true
            });
          }
          if (!salidas.length) { resolve({ nombre: file.name, error: 'El archivo combinado no trae renglones con datos en sus hojas 9200625/9200183.' }); return; }
          resolve(salidas);
          return;
        }
        var filas = [], fechas = [], advertencia = null, resumenHoja = null, meta = null, formatoNoReconocido = false, encabezadosSap = null;
        if (det.tipo === 'cheq' && (det.formato === 'comp' || det.formato === 'valija')) {
          var filasCheq = filasDesdeEncabezado(wb, det.hoja, det.filaEnc);
          meta = metaCheqDe(wb, det.hoja, det.filaEnc);
          if (det.formato === 'comp') filas = parseCheqComp(filasCheq);
          else filas = parseCheqValija(filasCheq, meta.sucursal);
          fechas = filas.map(function (f) { return f.fecha; });
        } else if (det.tipo === 'cheq') {
          var resSap = parseCheqSAP(wb, det.formato);
          filas = resSap.filas;
          fechas = filas.map(function (f) { return f.fecha; });
          if (!resSap.reconocido) { formatoNoReconocido = true; encabezadosSap = resSap.encabezados; }
          if (det.sapAmbiguo) advertencia = 'No pude distinguir si este SAP es de comprobaciones o de valija; lo traté como ' + (det.formato === 'sap-valija' ? 'valija (9200625)' : 'comprobaciones (9200183)') + '. Si es del otro tipo, renombra el archivo con el número 9200183 o 9200625 y vuelve a subirlo.';
        } else if (det.tipo === 'merma') {
          filas = parseMerma(filasDeHoja(wb, det.hoja));
          fechas = filas.map(function (f) { return f.fechaEntrada; });
        } else if (det.tipo === 'transf' && det.formato === 'destino') {
          filas = parseTransfDestino(filasDeHoja(wb, det.hoja));
          fechas = filas.map(function (f) { return f.fechaEmb; });
        } else if (det.tipo === 'transf' && det.formato === 'detallado') {
          filas = parseTransfDetallado(filasDeHoja(wb, det.hoja));
          fechas = filas.map(function (f) { return f.fechaEmb; });
        } else if (det.tipo === 'rot') {
          filas = parseRotativos(filasDeHoja(wb, det.hoja));
          fechas = filas.map(function (f) { return f.fecha; });
        } else if (det.tipo === 'ajus') {
          filas = parseAjustes(filasDeHoja(wb, det.hoja));
          fechas = filas.map(function (f) { return f.fecha; });
        } else if (det.tipo === 'transf') {
          filas = parseTransfSAP(wb);
          fechas = filas.map(function (f) { return f.fechaCont; });
        } else if (det.tipo === 'bloq' && det.formato === 'concentrado') {
          var pc = parseBloqConcentrado(wb);
          filas = pc.filas; resumenHoja = pc.resumen;
          var tot = filas.reduce(function (a, f) { return a + f.valor; }, 0);
          if (resumenHoja && Math.abs(resumenHoja.total - tot) > 0.01) {
            advertencia = 'La hoja RESUMEN suma ' + fmtDinero(resumenHoja.total) + ' y el concentrado suma ' + fmtDinero(tot) + '. Revisa el archivo.';
          }
        } else {
          filas = parseBloqOriginal(filasDeHoja(wb, det.hoja));
        }
        if (!filas.length && !formatoNoReconocido) { resolve({ nombre: file.name, error: 'El archivo se reconoció como ' + nombreTipo(det.tipo) + ' (' + det.formato + '), pero no trae renglones con datos.' }); return; }
        resolve({
          id: 'p' + Date.now() + Math.floor(Math.random() * 1000),
          nombre: file.name, tipo: det.tipo, formato: det.formato,
          fechaCorte: sugerirCorte(file.name, fechas),
          filas: filas, resumenHoja: resumenHoja, advertencia: advertencia,
          meta: meta, formatoNoReconocido: formatoNoReconocido, encabezados: encabezadosSap
        });
      } catch (err) { reject(err); }
    };
    reader.onerror = function () { reject(new Error('No se pudo leer el archivo.')); };
    reader.readAsArrayBuffer(file);
  });
}

function resumenPendiente(p) {
  if (p.tipo === 'cheq') {
    if (p.formatoNoReconocido) return 'Formato no reconocido · encabezados: ' + (p.encabezados || []).join(', ');
    var totCheq = p.filas.reduce(function (a, f) {
      /* Los totales SAP se muestran con su signo original (negativos en SAP). */
      var v = (p.formato === 'sap-comp' || p.formato === 'sap-valija') && f.importeRaw !== undefined && f.importeRaw !== null ? f.importeRaw : f.monto;
      return a + num(v);
    }, 0);
    if (p.formato === 'comp') return p.filas.length + ' comprobaciones · Total ' + fmtDinero(totCheq);
    if (p.formato === 'valija') return p.filas.length + ' renglones de valija · Total ' + fmtDinero(totCheq);
    return p.filas.length + ' registros SAP (' + (p.formato === 'sap-valija' ? 'valija 9200625' : 'comprobaciones 9200183') + ') · Total ' + fmtDinero(totCheq);
  }
  if (p.tipo === 'ajus') {
    var pa = computeAjustes(p.filas);
    return pa.ajustes + ' ajustes · Neto ' + fmtDinero(pa.total) + ' · ' + pa.porSucursal.length + ' sucursales · ' + fmtFecha(pa.fechaMin) + ' – ' + fmtFecha(pa.fechaMax);
  }
  if (p.tipo === 'rot') {
    var roles = {};
    p.filas.forEach(function (f) { if (f.rol) roles[f.rol] = 1; });
    return p.filas.length + ' artículos · ' + Object.keys(roles).length + ' conteos · sucursales 127, 331, 333, 334, 336 y 1060';
  }
  if (p.tipo === 'merma') return 'Total: ' + fmtDinero(p.filas.reduce(function (a, f) { return a + f.costoTotal; }, 0)) + ' · ' + p.filas.length + ' registros';
  if (p.tipo === 'transf' && p.formato === 'destino') {
    var pe = p.filas.reduce(function (a, f) { return a + f.piezasEmb; }, 0);
    var pp = p.filas.reduce(function (a, f) { return a + f.difFinal; }, 0);
    return p.filas.length + ' documentos · ' + fmtNum(pe) + ' piezas embarcadas · ' + fmtNum(pp) + ' pendientes';
  }
  if (p.tipo === 'transf' && p.formato === 'detallado') {
    var im = p.filas.reduce(function (a, f) { return a + f.costo; }, 0);
    var pd = p.filas.reduce(function (a, f) { return a + f.piezasPend; }, 0);
    var docs = {};
    p.filas.forEach(function (f) { docs[f.doc] = 1; });
    return Object.keys(docs).length + ' documentos · ' + fmtDinero(im) + ' · ' + fmtNum(pd) + ' piezas pendientes · ' + p.filas.length + ' renglones';
  }
  if (p.tipo === 'transf') return 'Total: ' + fmtDinero(p.filas.reduce(function (a, f) { return a + f.importe; }, 0)) + ' · ' + p.filas.length + ' documentos';
  if (p.formato === 'concentrado') return 'Total: ' + fmtDinero(p.filas.reduce(function (a, f) { return a + f.valor; }, 0)) + ' · ' + p.filas.length + ' registros';
  return 'Impacto: ' + fmtDinero(p.filas.reduce(function (a, f) { return a + Math.abs(f.importe); }, 0)) + ' · ' + p.filas.length + ' registros';
}

function renderPendientes() {
  var el = $('pendientes');
  var html = '';
  if (mostrarBotonImportarTodo(pendientes.length)) {
    html += '<div class="acciones" style="margin-bottom:8px"><button class="btn btn-primary" data-importar-todo type="button">Importar todo (' + pendientes.length + ' archivos)</button></div>' +
      '<p class="hint">Importa todos los archivos de la lista, cada uno como su propio corte con su fecha de corte. Los que tengan error se saltan sin detener los demás.</p>';
  }
  if (resumenTodo) html += '<div class="pendiente"><h3>Importación terminada</h3><div>' + resumenTodo + '</div></div>';
  if (!pendientes.length) { el.innerHTML = html; return; }
  el.innerHTML = html + pendientes.map(function (p) {
    if (p.error) {
      return '<div class="pendiente"><h3>' + esc(p.nombre) + '</h3><div class="error">' + esc(p.error).replace(/\n/g, '<br>') + '</div>' +
        '<div class="acciones"><button class="btn" data-quitar="' + p.id + '" type="button">Quitar</button></div></div>';
    }
    return '<div class="pendiente"><h3>' + esc(p.nombre) + '</h3>' +
      '<div class="tipo">Detectado: ' + nombreTipo(p.tipo) + ' · formato ' + esc(p.formato) + '</div>' +
      '<div class="totales">' + esc(resumenPendiente(p)) + '</div>' +
      (p.advertencia ? '<div class="alerta">' + esc(p.advertencia) + '</div>' : '') +
      '<label>Fecha de corte: <input type="date" data-corte="' + p.id + '" value="' + p.fechaCorte + '"></label>' +
      '<div class="acciones"><button class="btn btn-primary" data-importar="' + p.id + '" type="button">Importar como corte</button>' +
      '<button class="btn" data-quitar="' + p.id + '" type="button">Cancelar</button></div></div>';
  }).join('');
}

function importarPendiente(id, fechaCorteForzada) {
  var p = pendientes.find(function (x) { return x.id === id; });
  if (!p || p.error) return;
  var input = document.querySelector('[data-corte="' + id + '"]');
  var fechaCorte = fechaCorteForzada || ((input && input.value) ? input.value : p.fechaCorte);
  /* Archivo combinado: el corte nuevo no cubre fechas posteriores a su
     última fecha; los renglones del corte anterior con fecha posterior
     se conservan (no se pierden), sin duplicar los que ya trae el
     archivo nuevo. Se marcan con origen 'anterior'. */
  var filasFinal = p.filas.slice();
  if (p.combinado) {
    var prevs = state.cargas.filter(function (c) { return c.tipo === 'cheq' && c.formato === p.formato; });
    prevs.sort(function (a, b) { return (a.fechaCorte < b.fechaCorte) ? 1 : -1; });
    var prev = prevs.length ? prevs[0] : null;
    if (prev) {
      var maxF = '';
      filasFinal.forEach(function (f) { if (f.fecha && f.fecha > maxF) maxF = f.fecha; });
      var claves = {};
      filasFinal.forEach(function (f) { claves[claveFusionCheq(f)] = true; });
      prev.filas.forEach(function (f) {
        if (f.fecha && maxF && f.fecha > maxF && !claves[claveFusionCheq(f)]) {
          var g = {};
          Object.keys(f).forEach(function (k) { g[k] = f[k]; });
          g.origen = 'anterior';
          filasFinal.push(g);
          claves[claveFusionCheq(g)] = true;
          if (g.fecha > fechaCorte) fechaCorte = g.fecha;
        }
      });
    }
    /* El corte nuevo reemplaza al anterior: su fecha de corte no puede
       ser anterior a la del corte que reemplaza, o el panel seguiría
       mostrando el corte viejo (que tiene fecha de corte posterior). */
    if (prev && prev.fechaCorte && prev.fechaCorte > fechaCorte) fechaCorte = prev.fechaCorte;
  }
  state.cargas.push({
    id: 'c' + Date.now() + Math.floor(Math.random() * 1000),
    tipo: p.tipo, formato: p.formato, nombre: p.nombre,
    fechaCorte: fechaCorte, fechaCarga: new Date().toISOString(),
    filas: filasFinal, resumenHoja: p.resumenHoja || null, advertencia: p.advertencia || null,
    meta: p.meta || null, formatoNoReconocido: !!p.formatoNoReconocido, encabezados: p.encabezados || null
  });
  // Máximo 12 cortes por tipo para no llenar el localStorage
  ['merma', 'transf', 'bloq', 'rot', 'ajus', 'cheq'].forEach(function (t) {
    var cs = state.cargas.filter(function (c) { return c.tipo === t; })
      .sort(function (a, b) { return (a.fechaCorte < b.fechaCorte) ? -1 : 1; });
    if (cs.length > 12) {
      var viejos = cs.slice(12).map(function (c) { return c.id; });
      state.cargas = state.cargas.filter(function (c) { return viejos.indexOf(c.id) < 0; });
    }
  });
  pendientes = pendientes.filter(function (x) { return x.id !== id; });
  guardarEstado(); renderPendientes(); renderTodo();
  toast(nombreTipo(p.tipo) + ' importado: corte ' + fmtFecha(fechaCorte) + '.');
}

async function procesarArchivos(files) {
  resumenTodo = null;
  for (var i = 0; i < files.length; i++) {
    var f = files[i];
    if (!/\.xlsx?$/i.test(f.name) && !/\.txt$/i.test(f.name)) { toast('El archivo ' + f.name + ' no es Excel (.xlsx) ni lista SAP (.txt).'); continue; }
    try {
      var p = await leerArchivo(f);
      /* El archivo combinado devuelve un pendiente por lado (valija +
         comprobaciones); los demás devuelven uno solo. */
      var lista = Array.isArray(p) ? p : [p];
      lista.forEach(function (x) { x.id = x.id || ('p' + Date.now() + i); pendientes.push(x); });
    } catch (e) { pendientes.push({ id: 'p' + Date.now() + i, nombre: f.name, error: 'No se pudo leer el archivo: ' + e.message }); }
  }
  renderPendientes();
}

/* Importa todos los pendientes de una vez (solo visible con más de 2
   archivos). Los que traen error se saltan sin detener los demás; al
   final se muestra el resumen. El archivo combinado crea sus dos
   cortes (valija + comprobaciones). */
function importarTodo() {
  if (!mostrarBotonImportarTodo(pendientes.length)) return;
  var lista = pendientes.slice();
  var fechas = {};
  lista.forEach(function (p) {
    var inp = document.querySelector('[data-corte="' + p.id + '"]');
    if (inp && inp.value) fechas[p.id] = inp.value;
  });
  var ok = [], saltados = [];
  lista.forEach(function (p) {
    if (p.error) { saltados.push({ nombre: p.nombre, razon: p.error }); return; }
    try { importarPendiente(p.id, fechas[p.id]); ok.push(p); }
    catch (e) { saltados.push({ nombre: p.nombre, razon: (e && e.message) || 'Error al importar.' }); }
  });
  var html = '<p><strong>Importados: ' + ok.length + '.</strong>' +
    (ok.length ? ' ' + ok.map(function (p) { return esc(p.nombre) + ' (' + esc(p.formato) + ')'; }).join(', ') + '.' : '') + '</p>';
  if (saltados.length) html += '<p><strong>Saltados: ' + saltados.length + '.</strong> ' +
    saltados.map(function (s) { return esc(s.nombre) + ' — ' + esc(s.razon); }).join('; ') + '</p>';
  resumenTodo = html;
  renderPendientes();
  toast('Importación terminada: ' + ok.length + ' importados, ' + saltados.length + ' saltados.');
}

/* ---- eventos ---- */
function init() {
  cargarEstado();
  var dz = $('dropzone'), fi = $('file-input');
  $('btn-elegir').addEventListener('click', function (e) { e.stopPropagation(); fi.click(); });
  dz.addEventListener('click', function () { fi.click(); });
  dz.addEventListener('keydown', function (e) { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); fi.click(); } });
  fi.addEventListener('change', function () { procesarArchivos(fi.files); fi.value = ''; });
  ['dragenter', 'dragover'].forEach(function (ev) { dz.addEventListener(ev, function (e) { e.preventDefault(); dz.classList.add('drag'); }); });
  ['dragleave', 'drop'].forEach(function (ev) { dz.addEventListener(ev, function (e) { e.preventDefault(); dz.classList.remove('drag'); }); });
  dz.addEventListener('drop', function (e) { procesarArchivos(e.dataTransfer.files); });
  document.querySelectorAll('.tab').forEach(function (btn) {
    btn.addEventListener('click', function () {
      tabActual = btn.getAttribute('data-tab');
      document.querySelectorAll('.tab').forEach(function (b) { b.classList.toggle('active', b === btn); });
      ['merma', 'transf', 'bloq', 'rot', 'ajus', 'cheq', 'cargas'].forEach(function (t) { $('tab-' + t).classList.toggle('hidden', t !== tabActual); });
      if (tabActual === 'cargas') renderCargas();
    });
  });
  document.addEventListener('click', function (e) {
    var per = e.target.closest('[data-per]');
    if (per) { togglePerecedero(per.getAttribute('data-per')); return; }
    var rv = e.target.closest('[data-rev]');
    if (rv) {
      var rk = rv.getAttribute('data-rev');
      if (state.cheqReversas[rk]) delete state.cheqReversas[rk]; else state.cheqReversas[rk] = true;
      guardarEstado(); renderChequeo(); return;
    }
    var as = e.target.closest('[data-ajus-suc]');
    if (as) { ajusSuc = as.getAttribute('data-ajus-suc'); state.ajusSuc = ajusSuc; guardarEstado(); renderAjustes(); return; }
    var am = e.target.closest('[data-ajus-modo]');
    if (am) { ajusModo = am.getAttribute('data-ajus-modo'); renderAjustes(); return; }
    var imp = e.target.closest('[data-importar]');
    if (imp) { importarPendiente(imp.getAttribute('data-importar')); return; }
    var todo = e.target.closest('[data-importar-todo]');
    if (todo) { importarTodo(); return; }
    var q = e.target.closest('[data-quitar]');
    if (q) { pendientes = pendientes.filter(function (x) { return x.id !== q.getAttribute('data-quitar'); }); renderPendientes(); return; }
    var b = e.target.closest('[data-borrar]');
    if (b) {
      var id = b.getAttribute('data-borrar');
      state.cargas = state.cargas.filter(function (c) { return c.id !== id; });
      guardarEstado(); renderCargas(); renderTodo();
      toast('Corte borrado.');
    }
  });
  document.addEventListener('change', function (e) {
    var cl = e.target.closest('[data-clas]');
    if (cl) {
      var k = cl.getAttribute('data-clas');
      if (cl.value) state.clasificaciones[k] = cl.value; else delete state.clasificaciones[k];
      guardarEstado(); renderAjustes(); return;
    }
    var fj = e.target.closest('[data-filtro-jd]');
    if (fj) { soloPreguntaJD = fj.checked; renderAjustes(); return; }
    var asem = e.target.closest('[data-ajus-semana]');
    if (asem) { ajusSemanaSel = asem.value; renderAjustes(); return; }
    var fpf = e.target.closest('[data-filtro-fp]');
    if (fpf) { soloFPTransf = fpf.checked; renderTransf(); return; }
    var s = e.target.closest('[data-seg]');
    if (!s) return;
    var clave = s.getAttribute('data-seg');
    if (!state.seguimiento[clave]) state.seguimiento[clave] = { estado: 'Pendiente', nota: '' };
    state.seguimiento[clave][s.getAttribute('data-campo')] = s.value;
    guardarEstado();
  });
  renderTodo();
  if ('serviceWorker' in navigator) {
    navigator.serviceWorker.register('./sw.js').catch(function () {});
  }
}

if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', init);
else init();
}
