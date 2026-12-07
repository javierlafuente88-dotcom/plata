/**
 * Plata — puente entre la app y la planilla.
 *
 * Pegá este código en Extensiones > Apps Script de tu planilla,
 * publicalo como aplicación web y pegá la dirección en la app.
 *
 * Las hojas se crean solas la primera vez.
 */

var HOJAS = {
  movs: {
    nombre: 'Plata · Movimientos',
    cols: ['id', 'tipo', 'fecha', 'monto', 'detalle', 'compania', 'categoria', 'medio', 'tarjetaId', 'cuotas', 'recurrente', 'mod']
  },
  tarjetas: {
    nombre: 'Plata · Tarjetas',
    cols: ['id', 'nombre', 'banco', 'cierre', 'vence', 'limite', 'mod']
  },
  inversiones: {
    nombre: 'Plata · Inversiones',
    cols: ['id', 'nombre', 'tipo', 'donde', 'monto', 'tna', 'fecha', 'vence', 'notas', 'mod']
  },
  objetivos: {
    nombre: 'Plata · Metas',
    cols: ['id', 'nombre', 'meta', 'fecha', 'aportes', 'mod']
  },
  borrados: {
    nombre: 'Plata · Borrados',
    cols: ['id', 'tabla', 'mod']
  }
};

/* ---------- utilidades de hoja ---------- */

function hoja_(clave) {
  var def = HOJAS[clave];
  if (def.nombre.indexOf('Plata') !== 0) {
    throw new Error('Plata solo escribe en sus propias hojas.');
  }
  var libro = SpreadsheetApp.getActiveSpreadsheet();
  var h = libro.getSheetByName(def.nombre);
  if (!h) {
    h = libro.insertSheet(def.nombre);
    h.getRange(1, 1, 1, def.cols.length).setValues([def.cols]);
    h.getRange(1, 1, 1, def.cols.length).setFontWeight('bold');
    h.setFrozenRows(1);
  }
  if (h.getLastRow() === 0) {
    h.getRange(1, 1, 1, def.cols.length).setValues([def.cols]);
    h.setFrozenRows(1);
  }
  return h;
}

function aTexto_(v) {
  if (v === null || v === undefined) return '';
  if (v instanceof Date) {
    return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  return String(v).trim();
}

function aNumero_(v) {
  if (typeof v === 'number') return v;
  var s = aTexto_(v).replace(/\$/g, '').replace(/\s/g, '');
  if (s === '') return 0;

  if (s.indexOf(',') > -1) {
    // formato argentino: 1.250.000,50 — el punto separa miles
    s = s.replace(/\./g, '').replace(',', '.');
  } else if (/^-?\d{1,3}(\.\d{3})+$/.test(s)) {
    // 1.250.000 — puntos de miles, sin decimales
    s = s.replace(/\./g, '');
  }
  // cualquier otro caso (1250000 o 1250000.50) ya viene listo
  var n = parseFloat(s);
  return isNaN(n) ? 0 : n;
}

function leerHoja_(clave) {
  var def = HOJAS[clave];
  var h = hoja_(clave);
  var ultima = h.getLastRow();
  if (ultima < 2) return [];
  var valores = h.getRange(2, 1, ultima - 1, def.cols.length).getValues();
  var filas = [];
  for (var i = 0; i < valores.length; i++) {
    var fila = {};
    var vacia = true;
    for (var c = 0; c < def.cols.length; c++) {
      var val = valores[i][c];
      if (aTexto_(val) !== '') vacia = false;
      fila[def.cols[c]] = val;
    }
    if (!vacia) filas.push(normalizar_(clave, fila, i + 2));
  }
  return filas;
}

/* Convierte una fila de la planilla al formato que usa la app. */
function normalizar_(clave, f, numeroFila) {
  var mod = aNumero_(f.mod);
  var base = { mod: mod > 0 ? mod : 1 };

  if (clave === 'movs') {
    return {
      id: aTexto_(f.id) || ('sheet-' + numeroFila),
      tipo: aTexto_(f.tipo).toLowerCase() === 'ingreso' ? 'ingreso' : 'gasto',
      fecha: aTexto_(f.fecha),
      monto: aNumero_(f.monto),
      desc: aTexto_(f.detalle),
      cia: aTexto_(f.compania),
      cat: aTexto_(f.categoria),
      medio: aTexto_(f.medio) || 'efectivo',
      tarjetaId: aTexto_(f.tarjetaId),
      cuotas: Math.max(1, aNumero_(f.cuotas) || 1),
      recurrente: /^(si|sí|true|verdadero|x|1)$/i.test(aTexto_(f.recurrente)),
      mod: base.mod
    };
  }
  if (clave === 'tarjetas') {
    return {
      id: aTexto_(f.id) || ('sheet-' + numeroFila),
      nombre: aTexto_(f.nombre),
      banco: aTexto_(f.banco),
      cierre: aNumero_(f.cierre) || 25,
      vence: aNumero_(f.vence) || 10,
      limite: aNumero_(f.limite) || '',
      mod: base.mod
    };
  }
  if (clave === 'inversiones') {
    return {
      id: aTexto_(f.id) || ('sheet-' + numeroFila),
      nombre: aTexto_(f.nombre),
      tipo: aTexto_(f.tipo) || 'otro',
      donde: aTexto_(f.donde),
      monto: aNumero_(f.monto),
      tna: aNumero_(f.tna),
      fecha: aTexto_(f.fecha),
      vence: aTexto_(f.vence),
      notas: aTexto_(f.notas),
      mod: base.mod
    };
  }
  if (clave === 'objetivos') {
    var aportes = [];
    var crudo = aTexto_(f.aportes);
    if (crudo) {
      // formato: 2026-08-01:200000 | 2026-09-01:150000
      var partes = crudo.split('|');
      for (var i = 0; i < partes.length; i++) {
        var p = partes[i].trim();
        if (!p) continue;
        var corte = p.lastIndexOf(':');
        if (corte > 0) {
          aportes.push({ fecha: p.slice(0, corte).trim(), monto: aNumero_(p.slice(corte + 1)) });
        }
      }
    }
    return {
      id: aTexto_(f.id) || ('sheet-' + numeroFila),
      nombre: aTexto_(f.nombre),
      meta: aNumero_(f.meta),
      fecha: aTexto_(f.fecha),
      aportes: aportes,
      mod: base.mod
    };
  }
  // borrados
  return { id: aTexto_(f.id), tabla: aTexto_(f.tabla), mod: base.mod };
}

/* Convierte un registro de la app a fila de planilla. */
function aFila_(clave, r) {
  if (clave === 'movs') {
    return [r.id, r.tipo, r.fecha, r.monto, r.desc || '', r.cia || '', r.cat || '',
            r.medio || '', r.tarjetaId || '', r.cuotas || 1, r.recurrente ? 'si' : '', r.mod || 1];
  }
  if (clave === 'tarjetas') {
    return [r.id, r.nombre || '', r.banco || '', r.cierre || 25, r.vence || 10, r.limite || '', r.mod || 1];
  }
  if (clave === 'inversiones') {
    return [r.id, r.nombre || '', r.tipo || '', r.donde || '', r.monto || 0, r.tna || 0,
            r.fecha || '', r.vence || '', r.notas || '', r.mod || 1];
  }
  if (clave === 'objetivos') {
    var ap = (r.aportes || []).map(function (a) { return a.fecha + ':' + a.monto; }).join(' | ');
    return [r.id, r.nombre || '', r.meta || 0, r.fecha || '', ap, r.mod || 1];
  }
  return [r.id, r.tabla || '', r.mod || 1];
}

function escribirHoja_(clave, filas) {
  var def = HOJAS[clave];
  var h = hoja_(clave);
  var ultima = h.getLastRow();
  if (ultima > 1) h.getRange(2, 1, ultima - 1, def.cols.length).clearContent();
  if (!filas.length) return;
  var datos = filas.map(function (r) { return aFila_(clave, r); });
  h.getRange(2, 1, datos.length, def.cols.length).setValues(datos);
}

/* ---------- fusión ---------- */

function fusionar_(locales, remotos, borrados, tabla) {
  var porId = {};
  var i, r;

  for (i = 0; i < remotos.length; i++) {
    r = remotos[i];
    if (!r.id) continue;
    porId[r.id] = r;
  }
  for (i = 0; i < locales.length; i++) {
    r = locales[i];
    if (!r.id) continue;
    var actual = porId[r.id];
    // gana el más nuevo
    if (!actual || (r.mod || 1) > (actual.mod || 1)) porId[r.id] = r;
  }
  // aplicar borrados
  for (i = 0; i < borrados.length; i++) {
    var b = borrados[i];
    if (b.tabla !== tabla) continue;
    var reg = porId[b.id];
    if (reg && (b.mod || 1) >= (reg.mod || 1)) delete porId[b.id];
  }

  var salida = [];
  for (var k in porId) if (porId.hasOwnProperty(k)) salida.push(porId[k]);
  return salida;
}

/* ---------- puntos de entrada ---------- */

function responder_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  try {
    var datos = {
      ok: true,
      movs: leerHoja_('movs'),
      tarjetas: leerHoja_('tarjetas'),
      inversiones: leerHoja_('inversiones'),
      objetivos: leerHoja_('objetivos'),
      borrados: leerHoja_('borrados'),
      servidor: new Date().getTime()
    };
    return responder_(datos);
  } catch (err) {
    return responder_({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(25000);
  } catch (err) {
    return responder_({ ok: false, error: 'La planilla está ocupada, probá de nuevo.' });
  }
  try {
    var entrada = JSON.parse(e.postData.contents);
    var locales = entrada.datos || {};

    var borradosRemotos = leerHoja_('borrados');
    var borradosLocales = (locales.borrados || []).map(function (b) {
      return { id: b.id, tabla: b.tabla, mod: b.mod || 1 };
    });
    var borrados = fusionarBorrados_(borradosLocales, borradosRemotos);

    var resultado = { ok: true, borrados: borrados, servidor: new Date().getTime() };
    var tablas = ['movs', 'tarjetas', 'inversiones', 'objetivos'];

    /* Lo que anotó a mano en la hoja de carga entra como un movimiento más. */
    var cargas = leerCargasNuevas_();

    for (var i = 0; i < tablas.length; i++) {
      var t = tablas[i];
      var desdeHoja = leerHoja_(t);
      if (t === 'movs' && cargas.movs.length) desdeHoja = desdeHoja.concat(cargas.movs);
      var unidos = fusionar_(locales[t] || [], desdeHoja, borrados, t);
      escribirHoja_(t, unidos);
      resultado[t] = unidos;
    }
    escribirHoja_('borrados', borrados);

    /* Recién acá, con todo guardado, marco las filas como cargadas. */
    marcarCargas_(cargas.filas, '✓ cargado');
    resultado.cargadas = cargas.movs.length;

    /* Y reescribo el cuadro del año para poder mirarlo de un vistazo. */
    try {
      var anio = new Date().getFullYear();
      /* El año en curso y el que viene: las cuotas de diciembre caen
         en el año siguiente y conviene verlas antes de que llegue. */
      escribirResumen_(resultado.movs, resultado.tarjetas, anio);
      escribirResumen_(resultado.movs, resultado.tarjetas, anio + 1);
      resultado.resumen = anio + ' y ' + (anio + 1);
    } catch (errResumen) {
      resultado.avisoResumen = String(errResumen);   // el resumen no puede romper la sincronización
    }

    return responder_(resultado);
  } catch (err) {
    return responder_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function fusionarBorrados_(a, b) {
  var porId = {};
  var todos = a.concat(b);
  for (var i = 0; i < todos.length; i++) {
    var x = todos[i];
    if (!x.id || !x.tabla) continue;
    var clave = x.tabla + '::' + x.id;
    if (!porId[clave] || (x.mod || 1) > (porId[clave].mod || 1)) porId[clave] = x;
  }
  var salida = [];
  for (var k in porId) if (porId.hasOwnProperty(k)) salida.push(porId[k]);
  return salida;
}

/* Corré esta función una vez desde el editor para crear las hojas. */
function prepararPlanilla() {
  ['movs', 'tarjetas', 'inversiones', 'objetivos', 'borrados'].forEach(function (k) { hoja_(k); });
  hojaCargar_();
  SpreadsheetApp.getActiveSpreadsheet().toast('Hojas listas.', 'Plata', 5);
}

/* Para rehacer los cuadros a mano, sin esperar a que sincronice el celular.
   Hace el año en curso y el que viene. */
function rehacerResumen() {
  var movs = leerHoja_('movs'), tarjetas = leerHoja_('tarjetas');
  var anio = new Date().getFullYear();
  var h = escribirResumen_(movs, tarjetas, anio);
  escribirResumen_(movs, tarjetas, anio + 1);
  SpreadsheetApp.getActiveSpreadsheet().setActiveSheet(h);
  SpreadsheetApp.getActiveSpreadsheet()
    .toast('Cuadros de ' + anio + ' y ' + (anio + 1) + ' actualizados.', 'Plata', 5);
}
/* ============================================================
   Plata · Cargar — para anotar desde la compu
   ============================================================
   Una fila por gasto o ingreso. Escribís y la próxima vez que
   la app sincronice, entra como un movimiento más y la fila
   queda marcada. No hace falta tocar nada más.
*/

var CARGAR = {
  nombre: 'Plata · Cargar',
  cols: ['Fecha', 'Tipo', 'Detalle', 'Categoría', 'Monto', 'Medio', 'Cuotas', 'Es fijo', 'Estado']
};

function hojaCargar_() {
  var libro = SpreadsheetApp.getActiveSpreadsheet();
  var h = libro.getSheetByName(CARGAR.nombre);
  if (h) return h;

  h = libro.insertSheet(CARGAR.nombre);   // al final, para no moverle las pestañas
  h.getRange(1, 1, 1, CARGAR.cols.length).setValues([CARGAR.cols])
    .setFontWeight('bold').setBackground('#1F3A2E').setFontColor('#FFFFFF');
  h.setFrozenRows(1);

  var anchos = [95, 85, 230, 150, 120, 110, 75, 75, 120];
  for (var i = 0; i < anchos.length; i++) h.setColumnWidth(i + 1, anchos[i]);

  h.getRange('A2:A').setNumberFormat('dd/mm/yyyy');
  h.getRange('E2:E').setNumberFormat('$#,##0.00');

  /* Listas desplegables, para no tener que acordarse de los nombres. */
  ponerLista_(h, 'B2:B', ['gasto', 'ingreso']);
  ponerLista_(h, 'F2:F', ['efectivo', 'débito', 'transferencia', 'tarjeta']);
  ponerLista_(h, 'H2:H', ['sí', 'no']);

  h.getRange('A2:I2').setValues([[
    new Date(), 'gasto', 'Ejemplo: borrá esta fila', 'Supermercado', 15000, 'efectivo', 1, 'no', ''
  ]]);
  h.getRange('A2:I2').setFontColor('#9AA69F').setFontStyle('italic');

  return h;
}

function ponerLista_(hoja, rango, opciones) {
  var regla = SpreadsheetApp.newDataValidation()
    .requireValueInList(opciones, true).setAllowInvalid(true).build();
  hoja.getRange(rango).setDataValidation(regla);
}

/* Lee las filas sin marcar y las devuelve como movimientos nuevos.
   Las marca recién cuando la sincronización terminó bien. */
function leerCargasNuevas_() {
  var h = hojaCargar_();
  var ultima = h.getLastRow();
  if (ultima < 2) return { movs: [], filas: [] };

  var valores = h.getRange(2, 1, ultima - 1, CARGAR.cols.length).getValues();
  var movs = [];
  var filas = [];

  for (var i = 0; i < valores.length; i++) {
    var v = valores[i];
    var estado = aTexto_(v[8]);
    var monto = aNumero_(v[4]);
    var detalle = aTexto_(v[2]);

    if (estado !== '') continue;                       // ya entró antes
    if (monto <= 0) continue;                          // fila vacía o sin plata
    if (detalle.indexOf('Ejemplo:') === 0) continue;   // la fila de muestra

    var fecha = aFechaISO_(v[0]);
    if (!fecha) { marcarFila_(h, i + 2, '✗ falta la fecha'); continue; }

    var medio = normalizarMedio_(aTexto_(v[5]));
    var cuotas = Math.max(1, aNumero_(v[6]) || 1);

    movs.push({
      id: 'hoja-' + fecha.replace(/-/g, '') + '-' + (i + 2) + '-' + Math.floor(monto),
      tipo: aTexto_(v[1]).toLowerCase().indexOf('ingres') === 0 ? 'ingreso' : 'gasto',
      fecha: fecha,
      monto: monto,
      desc: detalle,
      cia: '',
      cat: aTexto_(v[3]),
      medio: medio,
      tarjetaId: '',
      cuotas: medio === 'tarjeta' ? cuotas : 1,
      recurrente: /^(s[ií]|true|x|1)$/i.test(aTexto_(v[7])),
      mod: new Date().getTime()
    });
    filas.push(i + 2);
  }
  return { movs: movs, filas: filas };
}

function marcarCargas_(filas, texto) {
  if (!filas.length) return;
  var h = hojaCargar_();
  for (var i = 0; i < filas.length; i++) marcarFila_(h, filas[i], texto);
}

function marcarFila_(hoja, fila, texto) {
  hoja.getRange(fila, 9).setValue(texto);
  hoja.getRange(fila, 1, 1, 9).setFontColor(texto.indexOf('✗') === 0 ? '#A03232' : '#9AA69F');
}

/* La app guarda las fechas como texto yyyy-mm-dd; la planilla, como fecha. */
function aFechaISO_(v) {
  if (v instanceof Date && !isNaN(v.getTime())) {
    return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  var s = aTexto_(v);
  if (!s) return '';
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;

  var m = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{2,4})$/);   // 05/11/2026
  if (m) {
    var anio = m[3].length === 2 ? '20' + m[3] : m[3];
    return anio + '-' + dosDig_(m[2]) + '-' + dosDig_(m[1]);
  }
  return '';
}

function dosDig_(n) { return ('0' + String(n)).slice(-2); }

function normalizarMedio_(s) {
  var t = s.toLowerCase();
  if (t.indexOf('tarj') === 0 || t.indexOf('créd') === 0 || t.indexOf('cred') === 0) return 'tarjeta';
  if (t.indexOf('transf') === 0) return 'transferencia';
  if (t.indexOf('déb') === 0 || t.indexOf('deb') === 0) return 'debito';
  return 'efectivo';
}
/* ============================================================
   Plata · Resumen — el cuadro del año, llenado solo
   ============================================================
   Mismo formato que venís usando: los meses en columnas y los
   conceptos en filas. Lo reescribe la app en cada sincronización,
   así que no conviene escribir a mano acá: para anotar algo está
   la hoja "Plata · Cargar".
*/

var MESES_GS = ['Enero', 'Febrero', 'Marzo', 'Abril', 'Mayo', 'Junio',
                'Julio', 'Agosto', 'Septiembre', 'Octubre', 'Noviembre', 'Diciembre'];

/* En los bloques de detalle los doce meses entran en una fila: con el nombre
   entero hay que arrastrar la barra para llegar a diciembre. */
var MESES_CORTOS = ['Ene', 'Feb', 'Mar', 'Abr', 'May', 'Jun',
                    'Jul', 'Ago', 'Sep', 'Oct', 'Nov', 'Dic'];

/* Las mismas categorías que usa la app: lo que vuelve todos los meses
   va por un lado y el día a día por otro. */
var CAT_FIJOS_GS = ['Celular', 'Internet', 'Empleada', 'Almacén', 'Luz', 'Gas',
                    'Nafta', 'Crédito casa', 'Seguro de retiro', 'Deportes',
                    'Juan Pablo', 'Impuestos'];

/* Las tarjetas tienen bloque propio: ahí se ve qué se compró en cuotas,
   cuántas van y cuántas faltan. */
var CAT_TARJETAS_GS = ['Tarjeta Naranja', 'Tarjeta BBVA', 'Tarjeta Galicia'];

function esDeTarjetaGS_(cat) {
  for (var i = 0; i < CAT_TARJETAS_GS.length; i++) {
    if (CAT_TARJETAS_GS[i] === cat) return true;
  }
  return false;
}
var CAT_VARIOS_GS = ['Súper', 'Comida', 'Transporte', 'Café', 'Salidas',
                     'Farmacia', 'Salud', 'Casa', 'Ropa', 'Regalos',
                     'Mascota', 'Otros'];

/* Lo cargado antes traía otras categorías. Las traduzco al vuelo para que
   el cuadro se lea parejo, sin tocar los movimientos ya guardados. */
var EQUIVALENCIAS = {
  'Combustible': 'Nafta',
  'Supermercado': 'Almacén',
  'Comida y salidas': 'Salidas',
  'Ocio': 'Salidas',
  'Servicios': 'Otros',
  'Auto': 'Transporte',
  'Tecnología': 'Otros',
  'Educación': 'Otros'
};

function categoriaDe_(mv) {
  var c = mv.cat || '';
  if (EQUIVALENCIAS[c]) return EQUIVALENCIAS[c];
  return c || 'Otros';
}

function esFijaGS_(cat) {
  for (var i = 0; i < CAT_FIJOS_GS.length; i++) {
    if (CAT_FIJOS_GS[i] === cat) return true;
  }
  return false;
}

var VERDE = '#1F3A2E', ARENA = '#F4F1EA', LINEA = '#D8D4C8', GRIS = '#9AA69F';
/* BANDA: una fila sí y otra no, para no perder el renglón con doce columnas.
   FOCO: la columna del mes en curso. TENUE: los ceros, que están pero no gritan. */
var BANDA = '#FBFAF6', FOCO = '#FCF3DC', TENUE = '#C9C6BC', ROJO = '#A03232';

/* Además de la planilla de datos, el cuadro se copia a la planilla de siempre,
   la que mirás todos los días. Siempre en una hoja nueva: no toca las tuyas.
   Dejalo en '' si alguna vez querés que escriba solo acá. */
var PLANILLA_DE_SIEMPRE = '13pVUsT9CfNvuDGu8bmsL_mg8dwtAQ29nnpfKu5TK0g4';

/* Reparte un gasto en cuotas sobre los meses en que realmente vence. */
function cuotasDelMov_(mov, tarjetas) {
  var n = Math.max(1, Number(mov.cuotas) || 1);
  var partes = mov.fecha.split('-');
  var Y = Number(partes[0]), M = Number(partes[1]), D = Number(partes[2]);
  if (!Y || !M) return [];

  if (mov.medio !== 'tarjeta' || n === 1) {
    return [{ y: Y, m: M - 1, monto: Number(mov.monto) || 0 }];
  }

  var cierre = 25;
  for (var i = 0; i < tarjetas.length; i++) {
    if (tarjetas[i].id === mov.tarjetaId) { cierre = Number(tarjetas[i].cierre) || 25; break; }
  }

  var salto = D <= cierre ? 1 : 2;
  var valor = (Number(mov.monto) || 0) / n;
  var salida = [];
  for (var k = 0; k < n; k++) {
    var total = (M - 1) + salto + k;
    salida.push({ y: Y + Math.floor(total / 12), m: ((total % 12) + 12) % 12, monto: valor });
  }
  return salida;
}

/* Arma el cuadro del año a partir de los movimientos. */
function armarResumen_(movs, tarjetas, anio) {
  var vacio = function () { var a = []; for (var i = 0; i < 12; i++) a.push(0); return a; };

  var ingresos = vacio(), fijos = vacio(), varios = vacio(), tarjeta = vacio();
  var porFijo = {}, porVario = {}, porCia = {}, porTarjeta = {};
  var cuotas = [];   // una por compra en cuotas, para el detalle

  for (var i = 0; i < movs.length; i++) {
    var mv = movs[i];
    if (!mv.fecha) continue;

    var trozos = cuotasDelMov_(mv, tarjetas);
    for (var t = 0; t < trozos.length; t++) {
      var tr = trozos[t];
      if (tr.y !== anio) continue;
      var m = tr.m, monto = tr.monto;

      if (mv.tipo === 'ingreso') {
        ingresos[m] += monto;
        var cia = mv.cia || 'Sin compañía';
        if (!porCia[cia]) porCia[cia] = vacio();
        porCia[cia][m] += monto;
        continue;
      }

      var cat = categoriaDe_(mv);

      /* Todo lo de tarjeta va al bloque de tarjetas: la compra en cuotas
         y también el pago del resumen que anotás a mano. */
      if (mv.medio === 'tarjeta' || esDeTarjetaGS_(cat)) {
        tarjeta[m] += monto;
        var nombreTj = mv.medio === 'tarjeta' ? nombreDeTarjeta_(mv, tarjetas) : cat;
        if (!porTarjeta[nombreTj]) porTarjeta[nombreTj] = vacio();
        porTarjeta[nombreTj][m] += monto;
        continue;
      }

      if (esFijaGS_(cat)) {
        fijos[m] += monto;
        if (!porFijo[cat]) porFijo[cat] = vacio();
        porFijo[cat][m] += monto;
      } else if (mv.recurrente) {
        /* Marcado como fijo pero sin una categoría de la lista. */
        fijos[m] += monto;
        if (!porFijo['Otros fijos']) porFijo['Otros fijos'] = vacio();
        porFijo['Otros fijos'][m] += monto;
      } else {
        varios[m] += monto;
        if (!porVario[cat]) porVario[cat] = vacio();
        porVario[cat][m] += monto;
      }
    }
  }

  /* El detalle de cada compra en cuotas, con cuántas ya pagaste. */
  for (var c = 0; c < movs.length; c++) {
    var cm = movs[c];
    if (cm.tipo === 'ingreso' || cm.medio !== 'tarjeta') continue;
    var n = Math.max(1, Number(cm.cuotas) || 1);
    if (n < 2) continue;

    var partes = cuotasDelMov_(cm, tarjetas);
    var esteAnio = vacio();
    var caeAcá = false;
    for (var q = 0; q < partes.length; q++) {
      if (partes[q].y !== anio) continue;
      esteAnio[partes[q].m] += partes[q].monto;
      caeAcá = true;
    }
    if (!caeAcá) continue;

    cuotas.push({
      tarjeta: nombreDeTarjeta_(cm, tarjetas),
      que: cm.desc || cm.cat || 'Compra',
      total: n,
      pagadas: cuotasPagadas_(partes),
      porMes: (Number(cm.monto) || 0) / n,
      meses: esteAnio
    });
  }
  cuotas.sort(function (a, b) { return (b.total - b.pagadas) - (a.total - a.pagadas); });

  return {
    ingresos: ingresos, fijos: fijos, varios: varios, tarjeta: tarjeta,
    porFijo: porFijo, porVario: porVario, porCia: porCia,
    porTarjeta: porTarjeta, cuotas: cuotas
  };
}

/* El nombre que le pusiste a la tarjeta; si no la encuentro, uno genérico. */
function nombreDeTarjeta_(mov, tarjetas) {
  for (var i = 0; i < tarjetas.length; i++) {
    if (tarjetas[i].id === mov.tarjetaId) return tarjetas[i].nombre || 'Tarjeta';
  }
  return 'Tarjeta';
}

/* Cuántas cuotas ya vencieron, contando hasta el mes en curso. */
function cuotasPagadas_(partes) {
  var hoy = new Date();
  var limite = hoy.getFullYear() * 12 + hoy.getMonth();
  var pagadas = 0;
  for (var i = 0; i < partes.length; i++) {
    if (partes[i].y * 12 + partes[i].m <= limite) pagadas++;
  }
  return pagadas;
}

/* Las filas del cuadro: siempre las mismas y en el mismo orden, aunque un mes
   dé cero. Así la estructura del año se lee de un vistazo. Lo que aparezca
   fuera de la lista se agrega al final, para no esconder nada. */
function filasEnOrden_(mapa, orden) {
  var vacio = function () { var a = []; for (var i = 0; i < 12; i++) a.push(0); return a; };
  var filas = [];
  var puestas = {};

  for (var i = 0; i < orden.length; i++) {
    var nombre = orden[i];
    var meses = mapa[nombre] || vacio();
    var total = 0;
    for (var m = 0; m < 12; m++) total += meses[m];
    filas.push({ nombre: nombre, meses: meses, total: total });
    puestas[nombre] = true;
  }

  var sueltas = [];
  for (var k in mapa) {
    if (!mapa.hasOwnProperty(k) || puestas[k]) continue;
    var t = 0;
    for (var j = 0; j < 12; j++) t += mapa[k][j];
    if (t > 0) sueltas.push({ nombre: k, meses: mapa[k], total: t });
  }
  sueltas.sort(function (a, b) { return b.total - a.total; });

  return filas.concat(sueltas);
}

/* Ordena los conceptos por cuánto pesan en el año. */
function ordenarPorPeso_(mapa) {
  var filas = [];
  for (var k in mapa) {
    if (!mapa.hasOwnProperty(k)) continue;
    var total = 0;
    for (var i = 0; i < 12; i++) total += mapa[k][i];
    if (total > 0) filas.push({ nombre: k, meses: mapa[k], total: total });
  }
  filas.sort(function (a, b) { return b.total - a.total; });
  return filas;
}

function escribirResumen_(movs, tarjetas, anio) {
  var h = resumenEnLibro_(SpreadsheetApp.getActiveSpreadsheet(), movs, tarjetas, anio);

  /* La copia en la planilla de siempre no puede voltear la sincronización. */
  if (PLANILLA_DE_SIEMPRE) {
    try {
      resumenEnLibro_(SpreadsheetApp.openById(PLANILLA_DE_SIEMPRE), movs, tarjetas, anio);
    } catch (err) {
      Logger.log('No pude copiar el cuadro a la planilla de siempre: ' + err);
    }
  }
  return h;
}

function resumenEnLibro_(libro, movs, tarjetas, anio) {
  var nombre = 'Plata · Resumen ' + anio;
  var h = libro.getSheetByName(nombre);
  if (!h) h = libro.insertSheet(nombre);
  h.clear();
  h.clearConditionalFormatRules();

  var r = armarResumen_(movs, tarjetas, anio);
  var filas = [];

  /* --- Encabezado --- */
  filas.push(['Plata · ' + anio, '', '', '', '', '', '', '', '', '', '', '', '', '']);
  filas.push(['Se llena solo con lo que cargás en la app o en la hoja "Plata · Cargar". '
              + 'Actualizado el ' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'd/MM/yyyy') + '.',
              '', '', '', '', '', '', '', '', '', '', '', '', '']);
  filas.push(new Array(14).join(',').split(','));

  /* --- El año mes por mes --- */
  var cab = ['Mes', 'Ingresos', 'Gastos fijos', 'Gastos varios', 'Tarjetas',
             'Total gastos', 'Resultado', 'Quedó acumulado'];
  while (cab.length < 14) cab.push('');
  filas.push(cab);

  var acumulado = 0;
  var totIng = 0, totFij = 0, totVar = 0, totTar = 0;
  for (var m = 0; m < 12; m++) {
    var gastos = r.fijos[m] + r.varios[m] + r.tarjeta[m];
    var resultado = r.ingresos[m] - gastos;
    acumulado += resultado;
    totIng += r.ingresos[m]; totFij += r.fijos[m];
    totVar += r.varios[m]; totTar += r.tarjeta[m];

    var fila = [MESES_GS[m], r.ingresos[m], r.fijos[m], r.varios[m], r.tarjeta[m],
                gastos, resultado, acumulado];
    while (fila.length < 14) fila.push('');
    filas.push(fila);
  }

  var totGas = totFij + totVar + totTar;
  var filaTot = ['Total del año', totIng, totFij, totVar, totTar, totGas, totIng - totGas, ''];
  while (filaTot.length < 14) filaTot.push('');
  filas.push(filaTot);

  /* --- Los bloques de detalle --- */
  /* El mes en curso se pinta aparte: es el que se mira. */
  var marcas = { anioDesde: 5, anioHasta: 16, total: 17,
                 mesActual: anio === new Date().getFullYear() ? new Date().getMonth() : -1 };
  var cursor = filas.length + 1;   // 1 fila en blanco entre bloques

  cursor = agregarBloque_(filas, 'Gastos fijos', filasEnOrden_(r.porFijo, CAT_FIJOS_GS), marcas, 'fijos');
  cursor = agregarBloque_(filas, 'Gastos varios', filasEnOrden_(r.porVario, CAT_VARIOS_GS), marcas, 'varios');
  cursor = agregarBloque_(filas, 'Tarjetas', filasDeTarjetas_(r), marcas, 'tarjetas');
  cursor = agregarBloque_(filas, 'Ingresos por compañía', ordenarPorPeso_(r.porCia), marcas, 'cias');

  h.getRange(1, 1, filas.length, 14).setValues(filas);
  pintarResumen_(h, filas.length, marcas);
  return h;
}

/* El bloque de tarjetas: primero cuánto cae por tarjeta cada mes y después,
   indentado, qué compra es cada cuota y cuántas faltan. */
function filasDeTarjetas_(r) {
  var filas = [];
  var nombres = [];
  for (var k in r.porTarjeta) {
    if (r.porTarjeta.hasOwnProperty(k)) nombres.push(k);
  }
  nombres.sort();

  for (var i = 0; i < nombres.length; i++) {
    var nombre = nombres[i];
    var meses = r.porTarjeta[nombre];
    var total = 0;
    for (var m = 0; m < 12; m++) total += meses[m];
    filas.push({ nombre: nombre, meses: meses, total: total });

    /* Debajo de cada tarjeta, sus compras en cuotas. */
    for (var c = 0; c < r.cuotas.length; c++) {
      var cu = r.cuotas[c];
      if (cu.tarjeta !== nombre) continue;
      var faltan = cu.total - cu.pagadas;
      var etiqueta = '    ' + cu.que + ' · cuota ' + cu.pagadas + ' de ' + cu.total +
                     (faltan > 0 ? '' : ', terminada');
      var sumaCuota = 0;
      for (var m2 = 0; m2 < 12; m2++) sumaCuota += cu.meses[m2];
      filas.push({ nombre: etiqueta, meses: cu.meses, total: sumaCuota, detalle: true });
    }
  }

  if (!filas.length) {
    var cero = []; for (var z = 0; z < 12; z++) cero.push(0);
    filas.push({ nombre: 'Todavía no hay nada de tarjeta', meses: cero, total: 0 });
  }
  return filas;
}

/* Un bloque: título con los meses, una fila por concepto, y el sub-total. */
function agregarBloque_(filas, titulo, items, marcas, clave) {
  filas.push(new Array(14).join(',').split(','));

  var cab = [titulo].concat(MESES_CORTOS).concat(['Total']);
  filas.push(cab);
  marcas[clave + 'Cab'] = filas.length;

  if (!items.length) {
    var nada = ['Todavía no hay nada acá'];
    while (nada.length < 14) nada.push('');
    filas.push(nada);
    marcas[clave + 'Desde'] = filas.length;
    marcas[clave + 'Hasta'] = filas.length;
    return filas.length;
  }

  marcas[clave + 'Desde'] = filas.length + 1;
  marcas[clave + 'Vacias'] = [];     // conceptos que este año dieron cero
  marcas[clave + 'Detalle'] = [];    // las cuotas, que van indentadas
  var sub = [];
  for (var i = 0; i < 12; i++) sub.push(0);

  for (var k = 0; k < items.length; k++) {
    var it = items[k];
    var fila = [it.nombre];
    for (var m = 0; m < 12; m++) {
      fila.push(it.meses[m]);
      /* El detalle de una cuota ya está contado en el total de su tarjeta. */
      if (!it.detalle) sub[m] += it.meses[m];
    }
    fila.push(it.total);
    filas.push(fila);
    if (it.detalle) marcas[clave + 'Detalle'].push(filas.length);
    else if (!it.total) marcas[clave + 'Vacias'].push(filas.length);
  }
  marcas[clave + 'Hasta'] = filas.length;

  var filaSub = ['Sub-total'];
  var totalSub = 0;
  for (var m2 = 0; m2 < 12; m2++) { filaSub.push(sub[m2]); totalSub += sub[m2]; }
  filaSub.push(totalSub);
  filas.push(filaSub);
  marcas[clave + 'Sub'] = filas.length;

  return filas.length;
}

/* Una matriz de colores para pintar un bloque de una sola vez: fila sí, fila
   no. Doce columnas de números sin bandas se leen cruzado. */
function bandas_(filas, cols, desdePar) {
  var m = [];
  for (var f = 0; f < filas; f++) {
    var color = (f % 2 === (desdePar ? 0 : 1)) ? BANDA : '#FFFFFF';
    var fila = [];
    for (var c = 0; c < cols; c++) fila.push(color);
    m.push(fila);
  }
  return m;
}

function reglaCero_(rangos) {
  return SpreadsheetApp.newConditionalFormatRule()
    .whenNumberEqualTo(0).setFontColor(TENUE).setRanges(rangos).build();
}

function pintarResumen_(h, largo, marcas) {
  /* Los ceros se muestran como una rayita: con doce meses por fila, una
     pantalla llena de "$0" tapa los tres números que importan. */
  var PLATA = '$#,##0;[Red]-$#,##0;"–"';
  var colMes = marcas.mesActual >= 0 ? marcas.mesActual + 2 : 0;
  var ceros = [];

  h.setFrozenColumns(1);
  h.setColumnWidth(1, 250);
  for (var c = 2; c <= 14; c++) h.setColumnWidth(c, 96);
  h.getRange(1, 1, largo, 14).setFontFamily('Roboto').setFontSize(10)
    .setVerticalAlignment('middle');

  /* --- el título --- */
  h.setRowHeight(1, 38);
  h.getRange(1, 1).setFontSize(17).setFontWeight('bold').setFontColor(VERDE);
  h.getRange(2, 1, 1, 8).setFontSize(9).setFontColor(GRIS);

  /* --- el año mes por mes --- */
  h.setRowHeight(4, 28);
  h.getRange(4, 1, 1, 8).setFontWeight('bold').setBackground(VERDE)
    .setFontColor('#FFFFFF').setHorizontalAlignment('right');
  h.getRange(4, 1).setHorizontalAlignment('left');
  h.getRange(5, 1, 12, 8).setBackgrounds(bandas_(12, 8));
  h.getRange(5, 2, 13, 7).setNumberFormat(PLATA);
  ceros.push(h.getRange(5, 2, 12, 7));

  /* El mes en curso, resaltado: es el renglón que se busca al abrir. */
  if (marcas.mesActual >= 0) {
    h.getRange(5 + marcas.mesActual, 1, 1, 8).setBackground(FOCO).setFontWeight('bold');
  }
  h.getRange(17, 1, 1, 8).setFontWeight('bold').setBackground(ARENA)
    .setBorder(true, null, true, null, null, null, VERDE, SpreadsheetApp.BorderStyle.SOLID);
  h.getRange(5, 6, 13, 1)
    .setBorder(null, true, null, null, null, null, LINEA, SpreadsheetApp.BorderStyle.SOLID);

  /* --- los bloques de detalle --- */
  var bloques = ['fijos', 'varios', 'tarjetas', 'cias'];
  for (var i = 0; i < bloques.length; i++) {
    var b = bloques[i];
    var cab = marcas[b + 'Cab'], desde = marcas[b + 'Desde'], sub = marcas[b + 'Sub'];
    if (!cab) continue;

    h.setRowHeight(cab, 26);
    h.getRange(cab, 1, 1, 14).setFontWeight('bold').setBackground(VERDE)
      .setFontColor('#FFFFFF').setHorizontalAlignment('right');
    h.getRange(cab, 1).setHorizontalAlignment('left');

    if (desde) {
      var alto = (marcas[b + 'Hasta'] || desde) - desde + 1;
      h.getRange(desde, 1, alto, 14).setBackgrounds(bandas_(alto, 14));
      h.getRange(desde, 2, alto, 13).setNumberFormat(PLATA);
      ceros.push(h.getRange(desde, 2, alto, 13));

      /* La columna del mes en curso, de punta a punta del bloque. */
      if (colMes) h.getRange(desde, colMes, alto, 1).setBackground(FOCO);

      /* El total del año, separado de los meses. */
      h.getRange(desde, 14, alto, 1).setFontWeight('bold')
        .setBorder(null, true, null, null, null, null, LINEA, SpreadsheetApp.BorderStyle.SOLID);

      /* Lo que este año dio cero queda escrito pero en gris: la lista completa
         se sigue leyendo de un vistazo y no compite con lo que sí pasó. */
      var vacias = marcas[b + 'Vacias'] || [];
      for (var v = 0; v < vacias.length; v++) {
        h.getRange(vacias[v], 1, 1, 14).setFontColor(TENUE);
      }
      /* Las cuotas van en bastardilla, para distinguirlas de la tarjeta. */
      var det = marcas[b + 'Detalle'] || [];
      for (var d = 0; d < det.length; d++) {
        h.getRange(det[d], 1, 1, 14).setFontStyle('italic').setFontColor(GRIS);
      }
    }
    if (sub) {
      h.getRange(sub, 1, 1, 14).setFontWeight('bold').setBackground(ARENA)
        .setNumberFormat(PLATA)
        .setBorder(true, null, null, null, null, null, VERDE, SpreadsheetApp.BorderStyle.SOLID);
      h.getRange(sub, 1).setNumberFormat('@');
    }
  }

  /* Primero los ceros apagados y después el rojo: en Sheets manda la primera
     regla que da, y un cero no es un número en rojo. */
  var reglas = [reglaCero_(ceros)];
  reglas.push(SpreadsheetApp.newConditionalFormatRule()
    .whenNumberLessThan(0).setFontColor(ROJO)
    .setRanges([h.getRange(5, 7, 13, 2)]).build());
  h.setConditionalFormatRules(reglas);
}
