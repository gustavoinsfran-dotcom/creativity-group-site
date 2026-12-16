/**
 * Panel de productividad — Diseño · Creativity Group
 * Backend en Google Apps Script. Los datos viven en la planilla a la que está vinculado este script.
 * Instalación: ver panel-diseno/INSTALAR.md
 */

var HOJAS = {
  Tareas: ['id', 'titulo', 'marca', 'tipo', 'solicitante', 'prioridad', 'estado', 'creado', 'vence', 'hechoEn', 'objetivo', 'detalle', 'entregadoEn'],
  Checkins: ['id', 'semana', 'hizo', 'sigue', 'frena', 'creado'],
  Objetivos: ['mes', 'orden', 'item', 'fecha', 'hecho'],
  Reportes: ['mes', 'logros', 'pendientes', 'bloqueos', 'propuesta', 'entregado', 'actualizado'],
  Config: ['clave', 'valor'],
  Foco: ['fecha', 'ids', 'creado'],
  Calidad: ['mes', 'nota', 'comentario', 'actualizado']
};
var PESOS = { objetivo: 40, aTiempo: 30, disciplina: 15, calidad: 15 };
var INICIO_DEF = '2027-01-04';
var ESTADOS = ['Pedido', 'En curso', 'En revisión', 'Hecho'];

function doGet() {
  asegurarHojas_();
  return HtmlService.createTemplateFromFile('Index').evaluate()
    .setTitle('Panel de Diseño · Creativity Group')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* ---------- Instalación ---------- */

function instalar() {
  asegurarHojas_();
  var cfg = hoja_('Config');
  if (cfg.getLastRow() < 2) {
    cfg.getRange(2, 1, 4, 2).setValues([
      ['email_disenador', ''],
      ['email_lider', Session.getEffectiveUser().getEmail()],
      ['nombre_disenador', 'Thiago'],
      ['url_panel', '']
    ]);
  }
  sembrarObjetivos_();
  if (!cfg_().inicio) escribirFila_(hoja_('Config'), 'Config', { clave: 'inicio', valor: INICIO_DEF }, 'clave');
  crearFormulario();
  actualizarFormulario_();
  instalarRecordatorios();
}

var FORM_DESC = 'Pedí con al menos 3 días hábiles de anticipación; lo urgente se habla con Gustavo Insfran. ' +
  'Para que salga bien a la primera, sumá los textos finales, el formato o medidas y las referencias o logos que haya que usar.';
var FORM_AYUDA = {
  titulo: 'Ej.: mail de bienvenida para los ingresos de marzo',
  vence: 'Mínimo 3 días hábiles desde hoy.',
  detalle: 'Textos finales, formato o medidas, dónde se va a usar y cualquier indicación de estilo.',
  links: 'Carpeta de Drive con referencias, logos de otras marcas, fotos o piezas anteriores que sirvan de base.'
};
var TIPOS = ['Pieza gráfica', 'Mail', 'Pantalla', 'Presentación', 'Kit de marca', 'Video', 'Otro'];

var MARCAS_FORM = ['Creativity Group', 'Humana', 'Infinity Pharma', 'Innovate Pharma', 'Prodigy Lots', 'Comunicación interna', 'Marca empleadora', 'Otra'];

function actualizarFormulario_() {
  var fid = PropertiesService.getScriptProperties().getProperty('form_id');
  if (!fid) return;
  var form = FormApp.openById(fid);
  form.setDescription(FORM_DESC);
  form.getItems().forEach(function (it) {
    Object.keys(FORM_AYUDA).forEach(function (k) { if (it.getTitle() === F[k]) it.setHelpText(FORM_AYUDA[k]); });
    if (it.getTitle() === F.tipo && it.getType() === FormApp.ItemType.LIST) it.asListItem().setChoiceValues(TIPOS);
    if (it.getTitle() === F.marca && it.getType() === FormApp.ItemType.LIST) it.asListItem().setChoiceValues(MARCAS_FORM);
  });
}

function asegurarHojas_() {
  var ss = SpreadsheetApp.getActive();
  Object.keys(HOJAS).forEach(function (n) {
    var sh = ss.getSheetByName(n);
    if (!sh) {
      sh = ss.insertSheet(n);
      sh.getRange(1, 1, 1, HOJAS[n].length).setValues([HOJAS[n]]).setFontWeight('bold');
      sh.setFrozenRows(1);
      sh.getRange('A:Z').setNumberFormat('@'); // todo como texto: evita que Sheets convierta fechas
    } else {
      var h = sh.getRange(1, 1, 1, Math.max(1, sh.getLastColumn())).getValues()[0].map(String);
      HOJAS[n].forEach(function (k, i) { if (h[i] !== k) sh.getRange(1, i + 1).setValue(k).setFontWeight('bold'); });
    }
  });
  var h1 = ss.getSheetByName('Hoja 1') || ss.getSheetByName('Sheet1');
  if (h1 && h1.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(h1);
}

function sembrarObjetivos_() {
  var sh = hoja_('Objetivos');
  if (sh.getLastRow() > 1) return;
  var f = [
    ['2027-01', 0, 'OBJETIVO: Drive madre de marcas del grupo, listo para compartir', '2027-01-29'],
    ['2027-01', 1, 'Estructura del Drive madre creada (una carpeta por marca: Logos / Tipografías / Colores) y compartida en lectura con toda la organización', '2027-01-08'],
    ['2027-01', 2, 'Kit Creativity Group: logo en PNG transparente y SVG (positivo, negativo, isotipo), tipografías, paleta HEX/RGB/CMYK y una hoja de uso', '2027-01-15'],
    ['2027-01', 3, 'Kit Infinity Pharma: logo en formatos, tipografía y colores', '2027-01-22'],
    ['2027-01', 4, 'Kit Innovate Pharma: logo en formatos, tipografía y colores', '2027-01-27'],
    ['2027-01', 5, 'Kit Prodigy Lots: logo en formatos, tipografía y colores', '2027-01-29'],
    ['2027-01', 6, 'Borrador del mail que anuncia el Drive madre, enviado a Gustavo para aprobar', '2027-01-29'],
    ['2027-02', 0, 'OBJETIVO: Propuesta de pantalla 2027', '2027-02-26'],
    ['2027-02', 1, 'Relevamiento: qué se pasa hoy en la pantalla y qué no funciona', '2027-02-05'],
    ['2027-02', 2, 'Dos conceptos visuales presentados a Gustavo', '2027-02-12'],
    ['2027-02', 3, 'Plantillas editables del concepto elegido', '2027-02-22'],
    ['2027-02', 4, 'Calendario de rotación de contenidos (marzo a diciembre)', '2027-02-26'],
    ['2027-03', 0, 'OBJETIVO: Presentaciones institucionales del grupo actualizadas', '2027-03-31'],
    ['2027-03', 1, 'Inventario de presentaciones existentes y cuál queda como base', '2027-03-05'],
    ['2027-03', 2, 'Presentación institucional Creativity Group mejorada', '2027-03-19'],
    ['2027-03', 3, 'Plantilla de presentación por marca, cargada en el Drive madre', '2027-03-31'],
    ['2027-04', 0, 'OBJETIVO: Calendario anual de comunicación interna 2027', '2027-04-30'],
    ['2027-04', 1, 'Fechas clave del año (efemérides, cumpleaños, hitos del grupo) relevadas', '2027-04-09'],
    ['2027-04', 2, 'Calendario mayo a diciembre con campaña y pieza por fecha', '2027-04-23'],
    ['2027-04', 3, 'Plantillas base de comunicación interna en el Drive madre', '2027-04-30']
  ].map(function (r) { return r.concat(['']); });
  sh.getRange(2, 1, f.length, 5).setValues(f);
}

/* ---------- Lectura ---------- */

function getDatos() {
  asegurarHojas_();
  return {
    tareas: leer_('Tareas'),
    checkins: leer_('Checkins'),
    objetivos: leer_('Objetivos'),
    reportes: leer_('Reportes'),
    config: leer_('Config').reduce(function (o, r) { o[r.clave] = r.valor; return o; }, {}),
    foco: leer_('Foco'),
    calidad: leer_('Calidad'),
    puntajes: puntajes_(),
    esLider: esLider_(),
    hoy: hoy_()
  };
}

function esLider_() {
  var u = '';
  try { u = Session.getActiveUser().getEmail(); } catch (e) {}
  var c = leer_('Config').reduce(function (o, r) { o[r.clave] = r.valor; return o; }, {});
  return !!u && u.toLowerCase() === String(c.email_lider || '').toLowerCase();
}

/* ---------- Escritura ---------- */

function guardarTarea(t) {
  var lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    var sh = hoja_('Tareas'), filas = leer_('Tareas');
    var previa = null;
    if (!t.id) { t.id = Utilities.getUuid().slice(0, 8); t.creado = hoy_(); }
    else previa = filas.filter(function (r) { return r.id === t.id; })[0];
    if (!t.creado) t.creado = previa ? previa.creado : hoy_();
    if (ESTADOS.indexOf(t.estado) < 0) t.estado = 'Pedido';
    if (t.estado === 'Hecho' && !(previa && previa.hechoEn)) t.hechoEn = hoy_();
    else if (t.estado !== 'Hecho') t.hechoEn = '';
    else t.hechoEn = previa.hechoEn;
    t.objetivo = t.objetivo ? 'sí' : '';
    var prevEnt = previa ? previa.entregadoEn : '';
    if (prevEnt) t.entregadoEn = prevEnt;
    else if (t.estado === 'En revisión' || t.estado === 'Hecho') t.entregadoEn = hoy_();
    else t.entregadoEn = '';
    escribirFila_(sh, 'Tareas', t, 'id');
    return t;
  } finally { lock.releaseLock(); }
}

function borrarTarea(id) {
  var sh = hoja_('Tareas'), ids = sh.getRange(1, 1, sh.getLastRow(), 1).getValues();
  for (var i = ids.length - 1; i >= 1; i--) if (String(ids[i][0]) === id) sh.deleteRow(i + 1);
  return true;
}

function guardarCheckin(c) {
  c.id = Utilities.getUuid().slice(0, 8);
  c.creado = hoy_();
  escribirFila_(hoja_('Checkins'), 'Checkins', c, 'id');
  return c;
}

function marcarObjetivo(mes, orden, hecho) {
  var sh = hoja_('Objetivos'), v = sh.getDataRange().getValues();
  for (var i = 1; i < v.length; i++) {
    if (String(v[i][0]) === mes && String(v[i][1]) === String(orden)) {
      sh.getRange(i + 1, 5).setValue(hecho ? hoy_() : '');
    }
  }
  return true;
}

function guardarReporte(r, entregar) {
  r.actualizado = hoy_();
  var previo = leer_('Reportes').filter(function (x) { return x.mes === r.mes; })[0];
  r.entregado = previo ? previo.entregado : '';
  if (entregar) r.entregado = hoy_();
  escribirFila_(hoja_('Reportes'), 'Reportes', r, 'mes');
  if (entregar) avisarReporte_(r);
  return r;
}

function guardarFoco(ids) {
  var f = { fecha: hoy_(), ids: (ids || []).slice(0, 3).join(','), creado: new Date().toISOString() };
  escribirFila_(hoja_('Foco'), 'Foco', f, 'fecha');
  return f;
}

function guardarCalidad(mes, nota, comentario) {
  if (!esLider_()) throw new Error('Solo Gustavo puede cargar la nota de calidad.');
  var n = Math.max(1, Math.min(5, Number(nota) || 0));
  var r = { mes: mes, nota: String(n), comentario: comentario || '', actualizado: hoy_() };
  escribirFila_(hoja_('Calidad'), 'Calidad', r, 'mes');
  return r;
}

/* ---------- Puntaje mensual ---------- */

function fmt_(d) { return Utilities.formatDate(d, tz_(), 'yyyy-MM-dd'); }
function diasHabiles_(desde, hasta) { // lista yyyy-MM-dd de lunes a viernes entre dos fechas inclusive
  var out = [], d = new Date(desde + 'T12:00:00'), h = new Date(hasta + 'T12:00:00');
  while (d <= h) { var w = d.getDay(); if (w > 0 && w < 6) out.push(fmt_(d)); d.setDate(d.getDate() + 1); }
  return out;
}
function sumarHabiles_(desde, n) {
  var d = new Date(desde + 'T12:00:00');
  while (n > 0) { d.setDate(d.getDate() + 1); var w = d.getDay(); if (w > 0 && w < 6) n--; }
  return fmt_(d);
}
function lunesDe_(f) { var d = new Date(f + 'T12:00:00'); d.setDate(d.getDate() - ((d.getDay() + 6) % 7)); return fmt_(d); }
function finDeMes_(m) { var d = new Date(Number(m.slice(0, 4)), Number(m.slice(5, 7)), 0, 12); return fmt_(d); }

function puntaje_(m, datos) {
  var hoy = hoy_(), inicio = datos.inicio, fin = finDeMes_(m);
  var corte = hoy < fin ? hoy : fin;
  var desde = (m + '-01') > inicio ? m + '-01' : inicio;
  var comp = {};
  var obj = datos.objetivos.filter(function (o) { return o.mes === m && String(o.orden) !== '0'; });
  if (obj.length) {
    var ok = obj.filter(function (o) { return o.hecho; }).length;
    comp.objetivo = { pct: ok / obj.length, det: ok + ' de ' + obj.length + ' entregables' };
  }
  var venc = datos.tareas.filter(function (t) { return t.vence && t.vence.slice(0, 7) === m && t.vence <= corte && t.vence >= inicio; });
  if (venc.length) {
    var at = venc.filter(function (t) { var e = t.entregadoEn || t.hechoEn; return e && e <= t.vence; }).length;
    comp.aTiempo = { pct: at / venc.length, det: at + ' de ' + venc.length + ' a tiempo' };
  }
  if (desde <= corte) {
    var dias = diasHabiles_(desde, corte), partes = [], txt = [];
    var focos = {}; datos.foco.forEach(function (f) { if (f.ids) focos[f.fecha] = 1; });
    var diasFoco = dias.filter(function (d) { return d < hoy || focos[d]; });
    if (diasFoco.length) { var cf = diasFoco.filter(function (d) { return focos[d]; }).length; partes.push([cf / diasFoco.length, 0.4]); txt.push('foco ' + cf + '/' + diasFoco.length + ' días'); }
    var viernes = dias.filter(function (d) { return new Date(d + 'T12:00:00').getDay() === 5 && d < hoy; });
    if (viernes.length) {
      var sem = {}; datos.checkins.forEach(function (c) { sem[c.semana] = 1; });
      var ck = viernes.filter(function (v) { return sem[lunesDe_(v)]; }).length;
      partes.push([ck / viernes.length, 0.4]); txt.push('check-ins ' + ck + '/' + viernes.length);
    }
    var ant = Utilities.formatDate(new Date(Number(m.slice(0, 4)), Number(m.slice(5, 7)) - 2, 1, 12), tz_(), 'yyyy-MM');
    if (ant + '-01' >= inicio.slice(0, 7) + '-01' && (m + '-05') <= hoy) {
      var rep = datos.reportes.filter(function (r) { return r.mes === ant; })[0];
      var enFecha = rep && rep.entregado && rep.entregado <= m + '-05';
      partes.push([enFecha ? 1 : 0, 0.2]); txt.push('reporte ' + (enFecha ? 'en fecha' : 'fuera de fecha'));
    }
    if (partes.length) {
      var w = partes.reduce(function (a, p) { return a + p[1]; }, 0);
      comp.disciplina = { pct: partes.reduce(function (a, p) { return a + p[0] * p[1]; }, 0) / w, det: txt.join(' · ') };
    }
  }
  var cal = datos.calidad.filter(function (c) { return c.mes === m; })[0];
  if (cal && cal.nota) comp.calidad = { pct: Number(cal.nota) / 5, det: 'nota ' + cal.nota + ' de 5' };
  var tot = 0, peso = 0, out = { mes: m, partes: {} };
  Object.keys(PESOS).forEach(function (k) {
    if (comp[k]) { tot += comp[k].pct * PESOS[k]; peso += PESOS[k]; out.partes[k] = { pts: Math.round(comp[k].pct * PESOS[k] * 10) / 10, max: PESOS[k], det: comp[k].det }; }
    else out.partes[k] = { pts: null, max: PESOS[k], det: k === 'calidad' ? 'falta la nota de Gustavo' : 'sin datos todavía' };
  });
  out.total = peso ? Math.round(tot / peso * 100) : null;
  out.provisorio = hoy <= fin || !comp.calidad;
  out.estado = out.total == null ? '' : out.total >= 80 ? 'Cumple' : out.total >= 60 ? 'En observación' : 'No cumple';
  return out;
}

function puntajes_() {
  var c = leer_('Config').reduce(function (o, r) { o[r.clave] = r.valor; return o; }, {});
  var datos = { inicio: c.inicio || INICIO_DEF, objetivos: leer_('Objetivos'), tareas: leer_('Tareas'), checkins: leer_('Checkins'),
    reportes: leer_('Reportes'), foco: leer_('Foco'), calidad: leer_('Calidad') };
  var meses = {}, hoyM = hoy_().slice(0, 7), ini = datos.inicio.slice(0, 7);
  if (hoyM >= ini) meses[hoyM] = 1;
  datos.objetivos.forEach(function (o) { if (o.mes >= ini && o.mes <= hoyM) meses[o.mes] = 1; });
  return Object.keys(meses).sort().map(function (m) { return puntaje_(m, datos); });
}

/* ---------- Mails automáticos ---------- */

function instalarRecordatorios() {
  ScriptApp.getProjectTriggers().forEach(function (t) { ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('recordatorioCheckin').timeBased().onWeekDay(ScriptApp.WeekDay.FRIDAY).atHour(15).create();
  ScriptApp.newTrigger('resumenLunes').timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(8).create();
  ScriptApp.newTrigger('controlMensual').timeBased().everyDays(1).atHour(9).create();
  ScriptApp.newTrigger('recordatorioFoco').timeBased().everyDays(1).atHour(10).create();
  var fid = PropertiesService.getScriptProperties().getProperty('form_id');
  if (fid) ScriptApp.newTrigger('alRecibirPedido').forForm(FormApp.openById(fid)).onFormSubmit().create();
}

/* ---------- Formulario de pedidos ---------- */

var F = {
  titulo: '¿Qué necesitás?',
  marca: 'Marca',
  tipo: 'Tipo de pieza',
  solicitante: 'Tu nombre y área',
  vence: '¿Para cuándo lo necesitás?',
  detalle: 'Detalle del pedido',
  links: 'Links a textos, fotos o referencias'
};

function crearFormulario() {
  var props = PropertiesService.getScriptProperties();
  if (props.getProperty('form_id')) return;
  var form = FormApp.create('Pedidos a Diseño · Creativity Group');
  form.setDescription(FORM_DESC);
  form.setConfirmationMessage('¡Listo! Tu pedido ya está en el tablero de Diseño.');
  try { form.setRequireLogin(false); } catch (e) {}
  form.setCollectEmail(false);
  form.addTextItem().setTitle(F.titulo).setHelpText(FORM_AYUDA.titulo).setRequired(true);
  form.addListItem().setTitle(F.marca).setChoiceValues(MARCAS_FORM).setRequired(true);
  form.addListItem().setTitle(F.tipo).setChoiceValues(TIPOS).setRequired(true);
  form.addTextItem().setTitle(F.solicitante).setRequired(true);
  form.addDateItem().setTitle(F.vence).setRequired(true);
  form.addParagraphTextItem().setTitle(F.detalle).setHelpText(FORM_AYUDA.detalle).setRequired(true);
  form.addTextItem().setTitle(F.links).setHelpText(FORM_AYUDA.links);
  props.setProperty('form_id', form.getId());
  escribirFila_(hoja_('Config'), 'Config', { clave: 'url_formulario', valor: form.getPublishedUrl() }, 'clave');
  escribirFila_(hoja_('Config'), 'Config', { clave: 'editar_formulario', valor: form.getEditUrl() }, 'clave');
}

function alRecibirPedido(e) {
  var r = {};
  e.response.getItemResponses().forEach(function (ir) { r[ir.getItem().getTitle()] = ir.getResponse(); });
  var det = (r[F.detalle] || '') + (r[F.links] ? '\n\nLinks: ' + r[F.links] : '');
  var vence = r[F.vence] || '', minimo = sumarHabiles_(hoy_(), 3);
  if (!vence || vence < minimo) {
    det = 'Fecha pedida: ' + (vence || 'sin fecha') + '. Se corrió a ' + minimo + ' (mínimo 3 días hábiles; lo urgente se habla con Gustavo).\n\n' + det;
    vence = minimo;
  }
  var t = guardarTarea({
    titulo: r[F.titulo] || 'Pedido sin título', marca: r[F.marca] || 'Otra', tipo: r[F.tipo] || 'Otro',
    solicitante: r[F.solicitante] || '', vence: vence, prioridad: 'Normal', estado: 'Pedido',
    detalle: det, objetivo: false
  });
  var c = cfg_();
  if (c.email_disenador) {
    mail_(c.email_disenador, 'Nuevo pedido: ' + t.titulo,
      'Entró un pedido por el formulario.\n\n' + t.titulo + ' (' + t.marca + ' · ' + t.tipo + ')\nPide: ' + t.solicitante +
      '\nPara: ' + t.vence + '\n\n' + det + '\n\nYa está en tu tablero: ' + (c.url_panel || ''));
  }
}

function recordatorioCheckin() {
  var c = cfg_();
  if (!c.email_disenador) return;
  mail_(c.email_disenador, 'Check-in semanal de Diseño',
    'Hola ' + (c.nombre_disenador || '') + ',\n\nAntes de cerrar la semana, cargá tu check-in en el panel: qué hiciste, qué sigue y qué te frena. Son tres líneas.\n\n' +
    'Revisá también que todos los pedidos de la semana estén cargados y con el estado al día.\n\n' + (c.url_panel || ''));
}

function recordatorioFoco() {
  var c = cfg_(), d = new Date(), w = d.getDay(), hoy = hoy_();
  if (!c.email_disenador || w === 0 || w === 6 || hoy < (c.inicio || INICIO_DEF)) return;
  var f = leer_('Foco').filter(function (x) { return x.fecha === hoy && x.ids; })[0];
  if (f) return;
  mail_(c.email_disenador, 'Elegí tu foco de hoy',
    'Hola ' + (c.nombre_disenador || '') + ',\n\nTodavía no elegiste el foco de hoy. Entrá al panel, en Mi día elegí de 1 a 3 tareas y guardalo. Cuenta para tu puntaje de disciplina.\n\n' + (c.url_panel || ''));
}

function controlMensual() {
  var c = cfg_(), d = new Date(), dia = d.getDate();
  var mesPasado = Utilities.formatDate(new Date(d.getFullYear(), d.getMonth() - 1, 1), tz_(), 'yyyy-MM');
  var rep = leer_('Reportes').filter(function (r) { return r.mes === mesPasado; })[0];
  if (dia === 1 && c.email_disenador) {
    mail_(c.email_disenador, 'Reporte mensual de Diseño: vence el día 5',
      'Hola ' + (c.nombre_disenador || '') + ',\n\nArrancó el mes. Tenés hasta el día 5 para entregar el reporte de ' + nombreMes_(mesPasado) +
      ' desde el panel (pestaña Reporte). Los números se completan solos con lo que cargaste en el tablero; vos sumás logros, pendientes, bloqueos y propuesta.\n\n' + (c.url_panel || ''));
  }
  if (dia === 6 && !(rep && rep.entregado) && c.email_lider) {
    mail_(c.email_lider, 'Diseño: no se entregó el reporte de ' + nombreMes_(mesPasado),
      'El reporte mensual de ' + nombreMes_(mesPasado) + ' no se entregó en el plazo (días 1 al 5).\n\n' + (c.url_panel || ''));
  }
}

function resumenLunes() {
  var c = cfg_();
  if (!c.email_lider) return;
  var t = leer_('Tareas'), hoy = hoy_();
  var abiertas = t.filter(function (x) { return x.estado !== 'Hecho'; });
  var vencidas = abiertas.filter(function (x) { return x.estado !== 'En revisión' && x.vence && x.vence < hoy; });
  var hace7 = Utilities.formatDate(new Date(Date.now() - 7 * 864e5), tz_(), 'yyyy-MM-dd');
  var hechas = t.filter(function (x) { return x.hechoEn && x.hechoEn >= hace7; });
  var nuevas = t.filter(function (x) { return x.creado >= hace7; });
  var ck = leer_('Checkins').filter(function (x) { return x.creado >= hace7; }).pop();
  var mes = hoy.slice(0, 7), obj = leer_('Objetivos').filter(function (o) { return o.mes === mes && String(o.orden) !== '0'; });
  var ok = obj.filter(function (o) { return o.hecho; }).length;
  var lineas = [
    'Resumen semanal de Diseño',
    '',
    'Objetivo del mes: ' + ok + ' de ' + obj.length + ' entregables cumplidos.',
    'Pedidos nuevos (7 días): ' + nuevas.length,
    'Terminados (7 días): ' + hechas.length,
    'Abiertos: ' + abiertas.length + ' · Vencidos: ' + vencidas.length
  ];
  var pj = puntajes_().filter(function (p) { return p.mes === mes; })[0];
  if (pj && pj.total != null) lineas.splice(2, 0, 'Puntaje de ' + nombreMes_(mes) + ' a la fecha: ' + pj.total + '/100 (' + pj.estado + ', provisorio).');
  vencidas.forEach(function (x) { lineas.push('  - VENCIDO ' + x.vence + ': ' + x.titulo + ' (' + x.marca + ')'); });
  lineas.push('', ck ? ('Check-in: hizo: ' + ck.hizo + ' | sigue: ' + ck.sigue + ' | frena: ' + (ck.frena || '-')) : 'No hubo check-in la semana pasada.');
  lineas.push('', c.url_panel || '');
  mail_(c.email_lider, 'Diseño: resumen semanal', lineas.join('\n'));
}

function avisarReporte_(r) {
  var c = cfg_();
  var cuerpo = 'Reporte de Diseño · ' + nombreMes_(r.mes) + '\n\nLogros:\n' + r.logros + '\n\nPendientes:\n' + r.pendientes +
    '\n\nBloqueos:\n' + (r.bloqueos || '-') + '\n\nPropuesta para el mes siguiente:\n' + (r.propuesta || '-') + '\n\n' + (r.metricas || '') + '\n\n' + (c.url_panel || '');
  var pj = puntajes_().filter(function (p) { return p.mes === r.mes; })[0];
  if (pj && pj.total != null) cuerpo = 'Puntaje del mes: ' + pj.total + '/100 · ' + pj.estado + (pj.partes.calidad.pts == null ? ' (falta tu nota de calidad: cargala en la pestaña Reporte del panel)' : '') + '\n\n' + cuerpo;
  var para = [c.email_lider, c.email_disenador].filter(String).join(',');
  if (para) mail_(para, 'Reporte mensual de Diseño · ' + nombreMes_(r.mes), cuerpo);
}

/* ---------- Utilidades ---------- */

function hoja_(n) { return SpreadsheetApp.getActive().getSheetByName(n); }
function tz_() { return Session.getScriptTimeZone() || 'America/Argentina/Buenos_Aires'; }
function hoy_() { return Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd'); }
function cfg_() { return getDatos().config; }
function mail_(para, asunto, cuerpo) { MailApp.sendEmail({ to: para, subject: asunto, body: cuerpo, name: 'Panel de Diseño · Creativity Group' }); }
function nombreMes_(m) {
  var n = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto', 'septiembre', 'octubre', 'noviembre', 'diciembre'];
  return n[Number(m.slice(5, 7)) - 1] + ' ' + m.slice(0, 4);
}

function leer_(n) {
  var sh = hoja_(n), v = sh.getDataRange().getValues(), h = v[0];
  return v.slice(1).filter(function (r) { return r.join('') !== ''; }).map(function (r) {
    var o = {};
    h.forEach(function (k, i) {
      var x = r[i];
      o[k] = x instanceof Date ? Utilities.formatDate(x, tz_(), 'yyyy-MM-dd') : String(x);
    });
    return o;
  });
}

function escribirFila_(sh, n, obj, clave) {
  var h = HOJAS[n], fila = h.map(function (k) { return obj[k] == null ? '' : String(obj[k]); });
  var v = sh.getDataRange().getValues(), ci = h.indexOf(clave);
  for (var i = 1; i < v.length; i++) {
    if (String(v[i][ci]) === String(obj[clave])) { sh.getRange(i + 1, 1, 1, h.length).setValues([fila]); return; }
  }
  sh.appendRow(fila);
}
