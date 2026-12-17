/**
 * Them! · Sistema automático de suscripciones y envío del Scoring
 * ----------------------------------------------------------------
 * Este código va DENTRO de la Google Sheet "Them Mailing"
 * (Extensiones → Apps Script). Qué hace:
 *
 *  SUSCRIPCIONES (solo, cada 10 minutos)
 *   - Detecta suscripciones nuevas del plan de Mercado Pago.
 *   - Al aprobarse el primer pago: mail de bienvenida con el link a la comunidad + aviso para vos.
 *   - Anota suscriptores y cobros en la Sheet.
 *   - Si alguien cancela, pausa o le rechazan el cobro: te avisa.
 *   - Al cumplirse los meses del plan: le manda el mail para renovar.
 *
 *  SCORING MENSUAL (menú Them! → Enviar Scoring del mes)
 *   - Cada suscriptor activo recibe un mail con su código personal y un botón que entra directo.
 *   - La página de tu sitio verifica el código acá antes de mostrar el informe.
 *   - Queda anotado quién lo abrió y cuándo.
 *
 *  LANDING
 *   - Guarda las respuestas de la encuesta y las consultas de contacto.
 */

// ====== AJUSTES (podés editar estos textos) ======
var AJUSTES = {
  MAIL_AVISOS: 'them.mailing@gmail.com',      // a dónde te llegan los avisos de cada evento y las pruebas
  RESPONDER_A: 'them.mailing@gmail.com',   // a dónde responde el suscriptor
  COMUNIDAD_URL: 'https://chat.whatsapp.com/JmEzEWiD9uaEtqinNJP2Cv',
  SITIO_URL: 'https://themsocialdata.com.ar',
  MESES_PLAN: 3,
  NOMBRE_PLAN: 'Plan Fundadores · Scoring político Them!'
};

// Qué eventos te avisan por mail (todos quedan anotados igual en la pestaña "Eventos").
// Si alguno te llega demasiado seguido, cambiá true por false.
var AVISOS_POR_MAIL = {
  'Encuesta': true,
  'Contacto': true,
  'Suscripción iniciada': true,
  'Nuevo suscriptor': true,
  'Cobro aprobado': true,
  'Problema con suscripción': true,
  'Renovación enviada': true,
  'Scoring enviado': true,
  'Scoring abierto': true
};

var HOJAS = {
  SUSC: { nombre: 'Suscriptores', cols: ['preapproval_id', 'fecha_alta', 'nombre', 'email', 'estado_mp', 'semaforo',
    'cobros_aprobados', 'ultimo_cobro', 'proximo_cobro', 'bienvenida_enviada', 'renovacion_enviada', 'aviso_problema', 'notas', 'telefono', 'email_mercadopago'] },
  DATOS: { nombre: 'Datos de envío', cols: ['ref', 'fecha', 'email', 'telefono', 'preapproval_id'] },
  COBROS: { nombre: 'Cobros', cols: ['payment_id', 'preapproval_id', 'fecha', 'monto', 'estado', 'email', 'nombre'] },
  INFORMES: { nombre: 'Informes', cols: ['informe_id', 'mes', 'titulo', 'html_id', 'pdf_id', 'pdf_celular_id',
    'destacados', 'fecha_envio', 'enviados'] },
  CODIGOS: { nombre: 'Códigos', cols: ['codigo', 'informe_id', 'preapproval_id', 'email', 'nombre', 'fecha_envio',
    'aperturas', 'ultima_apertura'] },
  ENC: { nombre: 'Encuesta 2027', cols: ['fecha', 'voto', 'otro', 'seguridad', 'no_votaria', 'provincia', 'edad'] },
  CONTACTO: { nombre: 'Contacto', cols: ['fecha', 'nombre', 'email', 'organizacion', 'motivo', 'mensaje', 'respondido'] },
  EVENTOS: { nombre: 'Eventos', cols: ['fecha', 'evento', 'resumen', 'detalle'] }
};

// =================================================================
// 1) CONFIGURACIÓN: ejecutá configurar() una vez desde el editor.
// =================================================================
function configurar() {
  var props = PropertiesService.getScriptProperties();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('Este código tiene que estar dentro de la Sheet (Extensiones → Apps Script).');
  props.setProperty('SHEET_ID', ss.getId());

  if (!props.getProperty('MP_ACCESS_TOKEN')) {
    throw new Error('Falta MP_ACCESS_TOKEN. Cargalo en Configuración del proyecto (ícono de engranaje) → Propiedades de la secuencia de comandos.');
  }
  var plan = props.getProperty('MP_PLAN_ID') || '';
  var m = plan.match(/preapproval_plan_id=([A-Za-z0-9]+)/);
  if (m) { plan = m[1]; props.setProperty('MP_PLAN_ID', plan); }
  if (!plan) throw new Error('Falta MP_PLAN_ID: pegá el link de tu plan de Mercado Pago en Propiedades de la secuencia de comandos.');

  Object.keys(HOJAS).forEach(function (k) { hoja_(k); });
  var h1 = ss.getSheetByName('Hoja 1') || ss.getSheetByName('Sheet1');
  if (h1 && h1.getLastRow() === 0) ss.deleteSheet(h1);

  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'revisarSuscripciones') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('revisarSuscripciones').timeBased().everyMinutes(10).create();

  revisarSuscripciones();
  SpreadsheetApp.getActiveSpreadsheet().toast('Listo: el sistema revisa Mercado Pago cada 10 minutos.', 'Them!', 8);
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Them!')
    .addItem('Enviar Scoring del mes', 'abrirEnvio')
    .addSeparator()
    .addItem('Revisar Mercado Pago ahora', 'revisarSuscripciones')
    .addItem('Ver el mail de bienvenida (te llega a vos)', 'probarMailBienvenida')
    .addItem('Diagnóstico de suscripciones', 'diagnosticoSuscripciones')
    .addToUi();
}

// =================================================================
// 2) WEB APP: landing, página /scoring y aviso de Mercado Pago
// =================================================================
function doPost(e) {
  e = e || {};
  try {
    var body = {};
    try { body = JSON.parse((e.postData && e.postData.contents) || '{}'); } catch (x) { body = {}; }
    var p = e.parameter || {};

    if (body.accion === 'encuesta') return json_(guardarEncuesta_(body));
    if (body.accion === 'contacto') return json_(guardarContacto_(body));
    if (body.accion === 'acceso') return json_(acceso_(body));
    if (body.accion === 'presuscripcion') return json_(guardarDatosEnvio_(body));
    if (body.accion === 'vincular') return json_(vincular_(body));

    // Aviso (webhook) de Mercado Pago
    var tipo = body.type || body.topic || p.type || p.topic || '';
    var id = (body.data && body.data.id) || p['data.id'] || p.id || '';
    if (tipo && id) { procesarAviso_(String(tipo), String(id)); return json_({ ok: true }); }

    return json_({ ok: false, error: 'Acción no reconocida' });
  } catch (err) {
    console.error(err);
    return json_({ ok: false, error: 'Error interno' });
  }
}

function doGet() { return json_({ ok: true, servicio: 'Them!' }); }

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// ---------------- Encuesta ----------------
function guardarEncuesta_(d) {
  if (d['bot-field']) return { ok: true };
  var voto = corta_(d.voto, 60);
  if (!voto) return { ok: false, error: 'Falta el voto' };
  var fila = [new Date(), voto, corta_(d.otro, 60), corta_(d.seguridad, 30),
    corta_(d.no_votaria, 300), corta_(d.provincia, 40), corta_(d.edad, 20)];
  hoja_('ENC').appendRow(fila.map(seguro_));
  evento_('Encuesta', 'Nueva respuesta: ' + voto + (fila[2] ? ' (' + fila[2] + ')' : ''), {
    'Voto': voto, 'Otro': fila[2], 'Seguridad': fila[3], 'No votaría': fila[4], 'Provincia': fila[5], 'Edad': fila[6]
  });
  return { ok: true };
}

// ---------------- Contacto ----------------
function guardarContacto_(d) {
  if (d['bot-field']) return { ok: true };
  var email = corta_(d.email, 120);
  if (!corta_(d.nombre, 80) || !esMail_(email) || !corta_(d.mensaje, 2000)) return { ok: false, error: 'Faltan datos' };
  var f = [new Date(), corta_(d.nombre, 80), email, corta_(d.organizacion, 100), corta_(d.motivo, 40), corta_(d.mensaje, 2000), ''];
  hoja_('CONTACTO').appendRow(f.map(seguro_));
  evento_('Contacto', f[1] + ' · ' + (f[4] || 'sin motivo'), {
    'Nombre': f[1], 'Mail': email, 'Organización': f[3], 'Motivo': f[4], 'Mensaje': f[5]
  }, email);
  return { ok: true };
}

// =================================================================
// 3) ACCESO AL SCORING CON CÓDIGO PERSONAL
// =================================================================
function acceso_(d) {
  var codigo = String(d.codigo || '').toUpperCase().replace(/\s+/g, '').slice(0, 20);
  if (!/^THEM-[A-Z0-9]{6}$/.test(codigo)) return { ok: false, error: 'codigo' };

  var hc = hoja_('CODIGOS'), fila = buscarFila_(hc, codigo);
  if (!fila) return { ok: false, error: 'codigo' };
  var C = indices_(HOJAS.CODIGOS.cols);
  var cod = hc.getRange(fila, 1, 1, HOJAS.CODIGOS.cols.length).getValues()[0];

  // El suscriptor tiene que estar activo (las pruebas tuyas siempre entran)
  if (cod[C.preapproval_id] !== 'PRUEBA') {
    var hs = hoja_('SUSC'), fs = buscarFila_(hs, cod[C.preapproval_id]);
    var S = indices_(HOJAS.SUSC.cols);
    var est = fs ? hs.getRange(fs, S.estado_mp + 1).getValue() : '';
    if (est !== 'authorized') return { ok: false, error: 'inactivo' };
  }

  var hi = hoja_('INFORMES'), fi = buscarFila_(hi, cod[C.informe_id]);
  if (!fi) return { ok: false, error: 'codigo' };
  var I = indices_(HOJAS.INFORMES.cols);
  var inf = hi.getRange(fi, 1, 1, HOJAS.INFORMES.cols.length).getValues()[0];

  var tipo = d.tipo || 'html';
  if (tipo === 'html') {
    hc.getRange(fila, C.aperturas + 1).setValue((Number(cod[C.aperturas]) || 0) + 1);
    hc.getRange(fila, C.ultima_apertura + 1).setValue(new Date());
    evento_('Scoring abierto', (cod[C.nombre] || cod[C.email]) + ' abrió el Scoring de ' + inf[I.mes], {
      'Suscriptor': cod[C.nombre], 'Mail': cod[C.email], 'Código': codigo, 'Informe': inf[I.mes] + ' · ' + inf[I.titulo],
      'Veces que lo abrió': (Number(cod[C.aperturas]) || 0) + 1
    });
    var pdfs = [];
    if (inf[I.pdf_id]) pdfs.push({ tipo: 'pdf', label: 'Descargar PDF' });
    if (inf[I.pdf_celular_id]) pdfs.push({ tipo: 'pdf_celular', label: 'PDF para celular' });
    return {
      ok: true, titulo: inf[I.titulo], mes: inf[I.mes], pdfs: pdfs,
      html: DriveApp.getFileById(inf[I.html_id]).getBlob().getDataAsString('UTF-8')
    };
  }
  var idPdf = tipo === 'pdf_celular' ? inf[I.pdf_celular_id] : inf[I.pdf_id];
  if (!idPdf) return { ok: false, error: 'sin_pdf' };
  var blob = DriveApp.getFileById(idPdf).getBlob();
  return { ok: true, nombre: blob.getName() || 'Them_Scoring.pdf', pdf: Utilities.base64Encode(blob.getBytes()) };
}

function nuevoCodigo_() {
  var letras = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789', s = '';   // sin 0/O ni 1/I para no confundir
  var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, Utilities.getUuid() + Math.random());
  for (var i = 0; i < 6; i++) s += letras.charAt((bytes[i] + 256) % letras.length);
  return 'THEM-' + s;
}

// =================================================================
// 4) ENVÍO MENSUAL DEL SCORING (menú)
// =================================================================
function abrirEnvio() {
  var t = HtmlService.createTemplate(ENVIO_HTML);
  t.activos = suscriptoresActivos_().length;
  SpreadsheetApp.getUi().showModalDialog(t.evaluate().setWidth(560).setHeight(680), 'Enviar Scoring del mes');
}

/** Llamado desde el formulario. modo: 'prueba' o 'todos'. */
function enviarScoring(form, modo) {
  var datos = validarEnvio_(form);
  guardarInforme_(datos);

  if (modo === 'prueba') {
    var cod = crearCodigo_(datos.informe_id, 'PRUEBA', AJUSTES.MAIL_AVISOS, 'Prueba');
    mailScoring_(AJUSTES.MAIL_AVISOS, 'Gissy', cod, datos, 1);
    return 'Te mandé la prueba a ' + AJUSTES.MAIL_AVISOS + '. Revisala y después tocá "Enviar a todos".';
  }

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) throw new Error('Ya hay un envío en curso. Esperá un minuto.');
  try {
    var ya = {}, hc = hoja_('CODIGOS'), C = indices_(HOJAS.CODIGOS.cols);
    if (hc.getLastRow() > 1) {
      hc.getRange(2, 1, hc.getLastRow() - 1, HOJAS.CODIGOS.cols.length).getValues().forEach(function (r) {
        if (r[C.informe_id] === datos.informe_id) ya[r[C.preapproval_id]] = true;
      });
    }
    var enviados = 0, errores = [];
    suscriptoresActivos_().forEach(function (s) {
      if (ya[s.id]) return;                                    // no repite si volvés a tocar "Enviar"
      try {
        var c = crearCodigo_(datos.informe_id, s.id, s.email, s.nombre);
        mailScoring_(s.email, s.nombre, c, datos, Math.min(Math.max(s.cobros, 1), AJUSTES.MESES_PLAN));
        enviados++;
      } catch (err) { errores.push(s.email); }
    });
    var hi = hoja_('INFORMES'), fi = buscarFila_(hi, datos.informe_id), I = indices_(HOJAS.INFORMES.cols);
    if (fi) {
      hi.getRange(fi, I.fecha_envio + 1).setValue(new Date());
      hi.getRange(fi, I.enviados + 1).setValue((Number(hi.getRange(fi, I.enviados + 1).getValue()) || 0) + enviados);
    }
    var msg = 'Listo: se envió a ' + enviados + ' suscriptor(es).';
    if (enviados || errores.length) evento_('Scoring enviado', datos.mes + ' · enviado a ' + enviados + ' suscriptor(es)', {
      'Informe': datos.mes + ' · ' + datos.titulo, 'Enviados': enviados, 'Con error': errores.join(', ') || 'ninguno'
    });
    if (errores.length) msg += ' No se pudo enviar a: ' + errores.join(', ') + '. Volvé a tocar "Enviar a todos" más tarde y se reintenta solo a esos.';
    if (!enviados && !errores.length) msg = 'No había suscriptores nuevos para este informe: todos los activos ya lo recibieron.';
    return msg;
  } finally {
    lock.releaseLock();
  }
}

function validarEnvio_(f) {
  var d = {
    mes: corta_(f.mes, 40), titulo: corta_(f.titulo, 140),
    html_id: idDrive_(f.html), pdf_id: idDrive_(f.pdf), pdf_celular_id: idDrive_(f.pdf_celular),
    destacados: [f.d1, f.d2, f.d3].map(function (x) { return corta_(x, 220); }).filter(String)
  };
  if (!d.mes || !d.titulo) throw new Error('Completá el mes y el título.');
  if (!d.html_id) throw new Error('Pegá el link de Drive del informe HTML.');
  [['html_id', 'informe HTML'], ['pdf_id', 'PDF'], ['pdf_celular_id', 'PDF para celular']].forEach(function (x) {
    if (!d[x[0]]) return;
    try { DriveApp.getFileById(d[x[0]]).getName(); }
    catch (e) { throw new Error('No puedo abrir el ' + x[1] + '. Revisá que el link sea de un archivo de tu Drive.'); }
  });
  d.informe_id = 'inf-' + d.mes.toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/[^a-z0-9]+/g, '-').replace(/^-|-$/g, '');
  return d;
}

function guardarInforme_(d) {
  var h = hoja_('INFORMES');
  h.getRange('A:A').setNumberFormat('@');   // el id queda como texto (que la Sheet no lo convierta en fecha o número)
  var fila = buscarFila_(h, d.informe_id), I = indices_(HOJAS.INFORMES.cols);
  var previo = fila ? h.getRange(fila, 1, 1, HOJAS.INFORMES.cols.length).getValues()[0] : null;
  var row = [d.informe_id, d.mes, d.titulo, d.html_id, d.pdf_id, d.pdf_celular_id, d.destacados.join('\n'),
    previo ? previo[I.fecha_envio] : '', previo ? previo[I.enviados] : 0].map(seguro_);
  if (fila) h.getRange(fila, 1, 1, row.length).setValues([row]); else h.appendRow(row);
  SpreadsheetApp.flush();
}

function crearCodigo_(informeId, preapprovalId, email, nombre) {
  var h = hoja_('CODIGOS'), codigo;
  h.getRange('A:C').setNumberFormat('@');   // código, informe y suscriptor siempre como texto
  do { codigo = nuevoCodigo_(); } while (buscarFila_(h, codigo));
  h.appendRow([codigo, informeId, preapprovalId, email, nombre, new Date(), 0, ''].map(seguro_));
  return codigo;
}

function suscriptoresActivos_() {
  var h = hoja_('SUSC'), S = indices_(HOJAS.SUSC.cols), out = [];
  if (h.getLastRow() < 2) return out;
  h.getRange(2, 1, h.getLastRow() - 1, HOJAS.SUSC.cols.length).getValues().forEach(function (r) {
    if (r[S.estado_mp] === 'authorized' && r[S.bienvenida_enviada] && esMail_(r[S.email])) {
      out.push({ id: r[S.preapproval_id], email: r[S.email], nombre: r[S.nombre], cobros: Number(r[S.cobros_aprobados]) || 1 });
    }
  });
  return out;
}

function idDrive_(v) {
  v = String(v || '').trim();
  if (!v) return '';
  var m = v.match(/\/d\/([A-Za-z0-9_-]{20,})/) || v.match(/[?&]id=([A-Za-z0-9_-]{20,})/) || v.match(/^([A-Za-z0-9_-]{20,})$/);
  return m ? m[1] : '';
}

// =================================================================
// 5) SUSCRIPCIONES (Mercado Pago)
// =================================================================
function procesarAviso_(tipo, id) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return;
  try {
    if (tipo.indexOf('authorized_payment') >= 0) {
      var factura = mp_('/authorized_payments/' + encodeURIComponent(id));
      if (factura && factura.preapproval_id) procesarSuscripcion_(mp_('/preapproval/' + factura.preapproval_id));
    } else if (tipo.indexOf('preapproval') >= 0) {
      procesarSuscripcion_(mp_('/preapproval/' + encodeURIComponent(id)));
    }
  } finally { lock.releaseLock(); }
}

/** Revisa todas las suscripciones del plan. Corre sola cada 10 minutos. */
function revisarSuscripciones() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return;
  try {
    var plan = PropertiesService.getScriptProperties().getProperty('MP_PLAN_ID');
    var offset = 0, total = 1;
    while (offset < total) {
      var r = mp_('/preapproval/search?preapproval_plan_id=' + encodeURIComponent(plan) + '&limit=50&offset=' + offset);
      if (!r || !r.results) break;
      total = (r.paging && r.paging.total) || 0;
      r.results.forEach(function (s) { procesarSuscripcion_(s); });
      if (!r.results.length) break;
      offset += r.results.length;
    }
  } finally { lock.releaseLock(); }
}

function procesarSuscripcion_(s) {
  if (!s || !s.id) return;
  var plan = PropertiesService.getScriptProperties().getProperty('MP_PLAN_ID');
  if (plan && s.preapproval_plan_id !== plan) return;

  var hs = hoja_('SUSC'), fila = buscarFila_(hs, s.id), S = indices_(HOJAS.SUSC.cols), d;
  if (fila) d = hs.getRange(fila, 1, 1, HOJAS.SUSC.cols.length).getValues()[0];
  else { d = HOJAS.SUSC.cols.map(function () { return ''; }); d[0] = s.id; d[1] = s.date_created ? new Date(s.date_created) : new Date(); }
  var esNueva = !fila;

  var nombre = [s.payer_first_name, s.payer_last_name].filter(function (x) { return x; }).join(' ');
  if (nombre) d[S.nombre] = nombre;
  if (s.payer_email) d[S.email_mercadopago] = s.payer_email;
  // Mail y WhatsApp que cargó en la landing: mandan sobre el mail de Mercado Pago
  var datosEnvio = datosEnvio_(s);
  if (datosEnvio && esMail_(datosEnvio.email)) d[S.email] = datosEnvio.email;
  if (datosEnvio && datosEnvio.telefono) d[S.telefono] = datosEnvio.telefono;
  if (s.payer_email && !d[S.email] && !datosEnvio) d[S.email] = s.payer_email;
  d[S.estado_mp] = s.status || '';
  var semaforo = (s.summarized && s.summarized.semaphore) || '';
  d[S.semaforo] = semaforo;
  if (s.next_payment_date) d[S.proximo_cobro] = new Date(s.next_payment_date);

  if (esNueva) evento_('Suscripción iniciada', ([s.payer_first_name, s.payer_last_name].filter(function (x) { return x; }).join(' ') || 'Alguien') +
    ' inició una suscripción (estado: ' + (s.status || '?') + ')', { 'Nombre': [s.payer_first_name, s.payer_last_name].join(' '), 'Estado': s.status, 'ID': s.id });
  var cobros = registrarCobros_(s.id, d, S);
  d[S.cobros_aprobados] = cobros.cantidad;
  if (cobros.ultimo) d[S.ultimo_cobro] = cobros.ultimo;

  // Bienvenida y Scoring apenas la suscripción queda activa (no espera a que Mercado Pago registre el cobro)
  if ((s.status === 'authorized' || cobros.cantidad >= 1) && !d[S.bienvenida_enviada] && esMail_(d[S.email])) {
    mailBienvenida_(d[S.email], d[S.nombre]);
    d[S.bienvenida_enviada] = new Date();
    var envio = enviarUltimoScoring_(s.id, d[S.email], d[S.nombre]);
    avisar_('Nuevo suscriptor: ' + (d[S.nombre] || d[S.email]), 'La suscripción quedó activa y ya le llegó el mail de bienvenida con el link a la comunidad. ' +
      (envio ? 'También le mandamos el Scoring de ' + envio + ' con su código.' : 'Todavía no hay ningún Scoring cargado para mandarle: usá Them! → Enviar Scoring del mes.'), d, S);
  }

  if (cobros.cantidad >= AJUSTES.MESES_PLAN && !d[S.renovacion_enviada] && esMail_(d[S.email])) {
    mailRenovacion_(d[S.email], d[S.nombre]);
    d[S.renovacion_enviada] = new Date();
    evento_('Renovación enviada', (d[S.nombre] || d[S.email]) + ' cumplió ' + AJUSTES.MESES_PLAN + ' meses', { 'Nombre': d[S.nombre], 'Mail': d[S.email] });
  }

  var problema = s.status === 'cancelled' ? 'canceló la suscripción'
    : s.status === 'paused' ? 'pausó la suscripción'
    : semaforo === 'red' ? 'tiene un cobro rechazado' : '';
  if (problema && d[S.aviso_problema] !== problema && d[S.bienvenida_enviada]) {
    avisar_((d[S.nombre] || d[S.email]) + ' ' + problema, 'Ya no puede abrir el Scoring. Revisá si hay que sacarlo/a de la comunidad de WhatsApp.', d, S);
    d[S.aviso_problema] = problema;
  } else if (!problema && d[S.aviso_problema]) {
    d[S.aviso_problema] = '';
  }

  var salida = d.map(seguro_);
  if (fila) hs.getRange(fila, 1, 1, salida.length).setValues([salida]); else hs.appendRow(salida);
}

/** Le manda al suscriptor nuevo el último Scoring cargado (si hay uno y todavía no lo recibió). Devuelve el mes o ''. */
function enviarUltimoScoring_(preapprovalId, email, nombre) {
  try {
    var hi = hoja_('INFORMES'), I = indices_(HOJAS.INFORMES.cols);
    if (hi.getLastRow() < 2 || !esMail_(email)) return '';
    var filas = hi.getRange(2, 1, hi.getLastRow() - 1, HOJAS.INFORMES.cols.length).getValues()
      .filter(function (r) { return r[I.informe_id] && r[I.html_id]; });
    if (!filas.length) return '';
    var r = filas[filas.length - 1];
    var hc = hoja_('CODIGOS'), C = indices_(HOJAS.CODIGOS.cols);
    if (hc.getLastRow() > 1) {
      var ya = hc.getRange(2, 1, hc.getLastRow() - 1, HOJAS.CODIGOS.cols.length).getValues().some(function (c) {
        return c[C.informe_id] === r[I.informe_id] && String(c[C.preapproval_id]) === String(preapprovalId);
      });
      if (ya) return '';
    }
    var datos = { informe_id: r[I.informe_id], mes: String(r[I.mes]), titulo: String(r[I.titulo]),
      destacados: String(r[I.destacados] || '').split('\n').filter(String) };
    var cod = crearCodigo_(datos.informe_id, preapprovalId, email, nombre);
    mailScoring_(email, nombre, cod, datos, 1);
    var fi = buscarFila_(hi, datos.informe_id);
    if (fi) hi.getRange(fi, I.enviados + 1).setValue((Number(r[I.enviados]) || 0) + 1);
    return datos.mes;
  } catch (e) { console.error(e); return ''; }
}

function registrarCobros_(preapprovalId, d, S) {
  var hc = hoja_('COBROS'), previos = {};
  if (hc.getLastRow() > 1) {
    hc.getRange(2, 1, hc.getLastRow() - 1, 2).getValues().forEach(function (r) {
      if (String(r[1]) === String(preapprovalId)) previos[String(r[0])] = true;
    });
  }
  var cantidad = 0, ultimo = null, offset = 0, total = 1;
  while (offset < total) {
    var r = mp_('/authorized_payments/search?preapproval_id=' + encodeURIComponent(preapprovalId) + '&offset=' + offset);
    if (!r || !r.results) break;
    total = (r.paging && r.paging.total) || 0;
    r.results.forEach(function (f) {
      if (!f.payment || f.payment.status !== 'approved' || !f.payment.id) return;
      cantidad++;
      var fecha = new Date(f.debit_date || f.last_modified || f.date_created || new Date());
      if (!ultimo || fecha > ultimo) ultimo = fecha;
      var pid = String(f.payment.id);
      if (previos[pid]) return;
      var pago = mp_('/v1/payments/' + pid) || {};
      var email = (pago.payer && pago.payer.email) || '';
      if (esMail_(email) && !d[S.email]) d[S.email] = email;
      var monto = f.transaction_amount || pago.transaction_amount || '';
      hc.appendRow([pid, preapprovalId, fecha, monto, 'aprobado', d[S.email], d[S.nombre]].map(seguro_));
      evento_('Cobro aprobado', (d[S.nombre] || d[S.email] || 'Suscriptor') + (monto ? ' · $' + monto : ''), {
        'Nombre': d[S.nombre], 'Mail': d[S.email], 'Monto': monto, 'Fecha': fecha, 'Pago': pid });
      previos[pid] = true;
    });
    if (!r.results.length) break;
    offset += r.results.length;
  }
  return { cantidad: cantidad, ultimo: ultimo };
}

// =================================================================
// 6) MAILS
// =================================================================
function mailBienvenida_(email, nombre) {
  enviar_(email, '¡Bienvenido/a al Plan Fundadores de Them! 🎉', marco_(null,
    '<h1 style="font-size:24px;margin:0 0 14px">' + saludo_(nombre) + '</h1>' +
    '<p style="margin:0 0 14px">Tu suscripción está activa y ya sos parte del <b>' + esc_(AJUSTES.NOMBRE_PLAN) + '</b>.</p>' +
    '<p style="margin:0">Publicamos cada informe en nuestra comunidad de WhatsApp. Sumate desde acá:</p>' +
    boton_('Unirme a la comunidad', AJUSTES.COMUNIDAD_URL) +
    '<p style="margin:0 0 14px">Además, cada mes te llega por mail el Scoring con tu código de acceso personal. ' +
    'Durante ' + AJUSTES.MESES_PLAN + ' meses vas a recibir la actualización mensual, y antes de que termine el plan te avisamos para que puedas renovar.</p>' +
    '<p style="margin:0;font-size:15px;color:#45456B">Si el botón no funciona, abrí este link desde tu celular:<br>' +
    '<a href="' + AJUSTES.COMUNIDAD_URL + '">' + AJUSTES.COMUNIDAD_URL + '</a></p>',
    'Recibís este mail porque te suscribiste al Plan Fundadores de Them!'));
}

function mailRenovacion_(email, nombre) {
  enviar_(email, 'Se cumplieron tus ' + AJUSTES.MESES_PLAN + ' meses del Plan Fundadores', marco_(null,
    '<h1 style="font-size:24px;margin:0 0 14px">' + saludo_(nombre) + '</h1>' +
    '<p style="margin:0 0 14px">Gracias por acompañarnos estos ' + AJUSTES.MESES_PLAN + ' meses como suscriptor/a fundador/a de Them!</p>' +
    '<p style="margin:0">Si querés seguir recibiendo el Scoring político todos los meses, podés renovar desde acá:</p>' +
    boton_('Renovar mi suscripción', AJUSTES.SITIO_URL + '/#suscripciones') +
    '<p style="margin:0;font-size:15px;color:#45456B">¿Dudas? Respondé este mail y te contestamos.</p>',
    'Them! Social Data'));
}

function mailScoring_(email, nombre, codigo, d, mesPlan) {
  var link = AJUSTES.SITIO_URL + '/scoring/#c=' + codigo;
  var dest = d.destacados.length
    ? '<p style="margin:0 0 8px"><b>Lo más destacado del mes:</b></p><ul style="margin:0;padding-left:20px">' +
      d.destacados.map(function (x) { return '<li style="margin-bottom:6px">' + esc_(x) + '</li>'; }).join('') + '</ul>'
    : '';
  var cuerpo =
    '<h1 style="font-size:24px;margin:0 0 14px">' + saludo_(nombre) + '</h1>' +
    '<p style="margin:0 0 14px">Ya está disponible la actualización de ' + esc_(d.mes.split(' ')[0].toLowerCase()) + ' del Scoring político Them!</p>' + dest +
    '<div style="margin:26px 0;padding:22px;border:2px dashed #6A35F0;border-radius:14px;background:#F7F5FF">' +
    '<div style="font-size:13px;font-weight:700;letter-spacing:1.5px;text-transform:uppercase;color:#6A35F0">Tu código de acceso personal</div>' +
    '<div style="font-family:\'Courier New\',monospace;font-size:28px;font-weight:700;letter-spacing:4px;margin:8px 0 14px">' + codigo + '</div>' +
    '<a href="' + link + '" style="background:#14143A;color:#fff;text-decoration:none;font-weight:700;font-size:16px;padding:14px 24px;border-radius:999px;display:inline-block;margin-bottom:14px">Abrir el informe con mi código →</a>' +
    '<div style="font-size:14px;color:#45456B">El botón ya entra con tu código. Si lo abrís desde otro dispositivo, entrá a ' +
    esc_(AJUSTES.SITIO_URL.replace(/^https?:\/\//, '')) + '/scoring y escribí el código. Válido para el informe de ' + esc_(d.mes.toLowerCase()) +
    '; es personal, no lo compartas.</div></div>' +
    '<p style="margin:0 0 14px;font-size:16px;color:#45456B">Desde la página también podés descargar el PDF.</p>' +
    '<p style="margin:0;font-size:16px;color:#45456B">¿Problemas para entrar? Respondé este mail y te ayudamos.</p>';
  enviar_(email, 'Scoring político Them! · ' + d.mes + ' · ' + d.titulo,
    marco_({ kicker: 'Scoring político · ' + d.mes, titulo: d.titulo }, cuerpo,
      'Recibís este mail porque estás suscripto/a al Plan Fundadores de Them! · Mes ' + mesPlan + ' de ' + AJUSTES.MESES_PLAN + '.'));
}

function avisar_(asunto, texto, d, S) {
  var tipo = /^Nuevo suscriptor/.test(asunto) ? 'Nuevo suscriptor' : 'Problema con suscripción';
  evento_(tipo, asunto.replace(/^Nuevo suscriptor:\s*/, ''), { 'Qué pasó': texto, 'Nombre': d[S.nombre], 'Mail': d[S.email],
    'WhatsApp': d[S.telefono] || 'no lo cargó', 'Mail de Mercado Pago': d[S.email_mercadopago],
    'Estado en Mercado Pago': d[S.estado_mp], 'Cobros aprobados': d[S.cobros_aprobados] });
}

/** Anota el evento en la pestaña "Eventos" y, si está activado, te manda un mail. */
function evento_(tipo, resumen, detalle, responderA) {
  var lineas = Object.keys(detalle || {}).filter(function (k) { return detalle[k] !== '' && detalle[k] != null; })
    .map(function (k) { var v = detalle[k]; return k + ': ' + (v instanceof Date ? Utilities.formatDate(v, 'America/Argentina/Buenos_Aires', 'dd/MM/yyyy HH:mm') : v); });
  try { hoja_('EVENTOS').appendRow([new Date(), tipo, resumen, lineas.join('\n')].map(seguro_)); } catch (e) { console.error(e); }
  if (AVISOS_POR_MAIL[tipo] === false) return;
  try {
    var o = {
      to: AJUSTES.MAIL_AVISOS, name: 'Them! avisos',
      subject: '[Them!] ' + tipo + ' · ' + resumen,
      htmlBody: '<div style="font-family:Arial,Helvetica,sans-serif;color:#14143A;font-size:15px">' +
        '<p style="margin:0 0 10px;font-size:13px;font-weight:700;letter-spacing:1px;text-transform:uppercase;color:#6A35F0">' + esc_(tipo) + '</p>' +
        '<p style="margin:0 0 14px;font-size:18px;font-weight:700">' + esc_(resumen) + '</p>' +
        '<table style="border-collapse:collapse">' + lineas.map(function (l) {
          var k = l.split(': ')[0], v = l.slice(k.length + 2);
          return '<tr><td style="padding:4px 14px 4px 0;color:#45456B;vertical-align:top;white-space:nowrap">' + esc_(k) +
            '</td><td style="padding:4px 0;white-space:pre-wrap">' + esc_(v) + '</td></tr>';
        }).join('') + '</table>' +
        '<p style="margin:18px 0 0"><a href="' + libro_().getUrl() + '">Abrir la Sheet Them Mailing</a>' +
        (responderA ? ' · Respondé este mail y le llega directo a la persona.' : '') + '</p></div>'
    };
    if (responderA) o.replyTo = responderA;
    MailApp.sendEmail(o);
  } catch (e) { console.error(e); }
}

function enviar_(to, asunto, html) {
  MailApp.sendEmail({ to: to, name: 'Them!', replyTo: AJUSTES.RESPONDER_A, subject: asunto, htmlBody: html });
}

function marco_(cab, cuerpo, pie) {
  var top = '<div style="font-size:30px;font-weight:900">Them!</div>';
  if (cab) top += '<div style="font-size:13px;font-weight:700;letter-spacing:2px;text-transform:uppercase;margin-top:14px;opacity:.9">' + esc_(cab.kicker) + '</div>' +
    '<div style="font-size:26px;font-weight:900;line-height:1.15;margin-top:6px">' + esc_(cab.titulo) + '</div>';
  return '<div style="background:#F3F3FB;padding:32px 16px;font-family:Arial,Helvetica,sans-serif;color:#14143A">' +
    '<div style="max-width:560px;margin:0 auto;background:#fff;border-radius:16px;overflow:hidden">' +
    '<div style="background:linear-gradient(120deg,#2B4BFF 0%,#6A35F0 55%,#B321C8 100%);background-color:#6A35F0;padding:28px 32px;color:#fff">' + top + '</div>' +
    '<div style="padding:32px;font-size:17px;line-height:1.5">' + cuerpo +
    '<hr style="border:0;border-top:1px solid #D9D9EC;margin:28px 0 18px">' +
    '<p style="margin:0;font-size:14px;color:#45456B">' + esc_(pie) + '<br>Them! Social Data · Pulso. Inteligencia. Acción.</p>' +
    '</div></div></div>';
}

function boton_(texto, url) {
  return '<p style="margin:26px 0"><a href="' + url + '" style="background:#14143A;color:#fff;text-decoration:none;font-weight:700;padding:16px 28px;border-radius:999px;display:inline-block">' + esc_(texto) + '</a></p>';
}

function saludo_(nombre) {
  var n = String(nombre || '').trim().split(/\s+/)[0];
  return n ? '¡Hola ' + esc_(n) + '!' : '¡Hola!';
}

// =================================================================
// 7) UTILIDADES
// =================================================================
function mp_(ruta) {
  var token = PropertiesService.getScriptProperties().getProperty('MP_ACCESS_TOKEN');
  var r = UrlFetchApp.fetch('https://api.mercadopago.com' + ruta, { headers: { Authorization: 'Bearer ' + token }, muteHttpExceptions: true });
  if (r.getResponseCode() >= 300) {
    console.warn('Mercado Pago ' + r.getResponseCode() + ' en ' + ruta + ': ' + r.getContentText().slice(0, 300));
    return null;
  }
  return JSON.parse(r.getContentText());
}

function libro_() {
  var id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  return id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
}

function hoja_(clave) {
  var ss = libro_(), def = HOJAS[clave], h = ss.getSheetByName(def.nombre);
  if (!h) h = ss.insertSheet(def.nombre);
  if (h.getLastRow() === 0 || h.getLastColumn() < def.cols.length) {   // pestaña nueva, vacía o con columnas nuevas: pone los encabezados
    h.getRange(1, 1, 1, def.cols.length).setValues([def.cols]).setFontWeight('bold').setBackground('#14143A').setFontColor('#ffffff');
    h.setFrozenRows(1);
  }
  return h;
}

function buscarFila_(h, id) {
  if (!id || h.getLastRow() < 2) return 0;
  var ids = h.getRange(2, 1, h.getLastRow() - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return i + 2;
  return 0;
}

function indices_(cols) { var o = {}; cols.forEach(function (c, i) { o[c] = i; }); return o; }
function corta_(v, n) { return String(v == null ? '' : v).trim().slice(0, n); }
function esMail_(v) { return /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(String(v || '')); }

/** Evita que un texto que empieza con = + - @ se ejecute como fórmula en la Sheet. */
function seguro_(v) { return (typeof v === 'string' && /^[=+\-@]/.test(v)) ? "'" + v : v; }

function esc_(v) {
  return String(v == null ? '' : v).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

// ---------------- Suscriptores que ya existían ----------------
/** Ejecutala UNA vez si las personas que ya están en la Sheet ya tienen acceso a la comunidad
 *  y no querés que les llegue el mail de bienvenida. Les mandará igual el Scoring cada mes. */
function marcarActualesComoBienvenidos() {
  var h = hoja_('SUSC'), S = indices_(HOJAS.SUSC.cols), n = 0;
  if (h.getLastRow() < 2) return;
  var rango = h.getRange(2, 1, h.getLastRow() - 1, HOJAS.SUSC.cols.length), v = rango.getValues();
  v.forEach(function (r) { if (!r[S.bienvenida_enviada]) { r[S.bienvenida_enviada] = 'ya tenía acceso'; n++; } });
  rango.setValues(v);
  SpreadsheetApp.getActiveSpreadsheet().toast(n + ' suscriptor(es) marcados: no les va a llegar la bienvenida.', 'Them!', 8);
}

// ---------------- Pruebas ----------------
function probarMailBienvenida() {
  mailBienvenida_(AJUSTES.MAIL_AVISOS, 'Gissy Prueba');
  SpreadsheetApp.getActiveSpreadsheet().toast('Te mandé el mail de bienvenida a ' + AJUSTES.MAIL_AVISOS, 'Them!', 6);
}


// =================================================================
// FORMULARIO DE ENVÍO DEL SCORING (antes estaba en Envio.html)
// =================================================================
var ENVIO_HTML = "<!DOCTYPE html>\n<html>\n<head>\n<base target=\"_top\">\n<style>\n  body{font-family:Arial,Helvetica,sans-serif;color:#14143A;font-size:14px;margin:0;padding:4px 6px}\n  p.intro{margin:0 0 14px;color:#45456B}\n  .activos{background:#F3F3FB;border-radius:10px;padding:10px 12px;margin-bottom:14px}\n  label{display:block;font-weight:700;margin:12px 0 4px}\n  label small{font-weight:400;color:#45456B}\n  input,textarea{width:100%;box-sizing:border-box;font:inherit;padding:8px 10px;border:1.5px solid #D9D9EC;border-radius:8px}\n  input:focus,textarea:focus{outline:2px solid #6A35F0}\n  .row{display:flex;gap:10px}.row>div{flex:1}\n  .btns{display:flex;gap:10px;margin-top:18px;flex-wrap:wrap}\n  button{font:inherit;font-weight:700;border:0;border-radius:999px;padding:11px 18px;cursor:pointer}\n  .b1{background:#fff;border:2px solid #14143A;color:#14143A}\n  .b2{background:#14143A;color:#fff}\n  button:disabled{opacity:.5;cursor:default}\n  #msg{margin-top:14px;padding:10px 12px;border-radius:8px;display:none}\n  #msg.ok{display:block;background:#E8F7EE;color:#14532D}\n  #msg.err{display:block;background:#FDECEC;color:#8A1C1C}\n<\/style>\n<\/head>\n<body>\n  <p class=\"intro\">Subí el informe a tu Drive, pegá los links acá y mandate una prueba primero.<\/p>\n  <div class=\"activos\">Suscriptores activos hoy: <b><?= activos ?><\/b><\/div>\n  <form id=\"f\">\n    <div class=\"row\">\n      <div><label>Mes <small>(ej. Diciembre 2026)<\/small><\/label><input name=\"mes\" required><\/div>\n    <\/div>\n    <label>Título del informe<\/label><input name=\"titulo\" required placeholder=\"Carrera hacia 2027: quién crece y quién se estanca\">\n    <label>Link de Drive del informe HTML<\/label><input name=\"html\" required placeholder=\"https://drive.google.com/file/d/...\">\n    <div class=\"row\">\n      <div><label>Link del PDF <small>(opcional)<\/small><\/label><input name=\"pdf\"><\/div>\n      <div><label>PDF para celular <small>(opcional)<\/small><\/label><input name=\"pdf_celular\"><\/div>\n    <\/div>\n    <label>Lo más destacado del mes <small>(hasta 3 líneas, opcional)<\/small><\/label>\n    <input name=\"d1\"><input name=\"d2\" style=\"margin-top:6px\"><input name=\"d3\" style=\"margin-top:6px\">\n    <div class=\"btns\">\n      <button type=\"button\" class=\"b1\" id=\"prueba\">1 · Mandarme una prueba<\/button>\n      <button type=\"button\" class=\"b2\" id=\"todos\">2 · Enviar a todos<\/button>\n    <\/div>\n  <\/form>\n  <div id=\"msg\"><\/div>\n<script>\n  var f = document.getElementById('f'), msg = document.getElementById('msg');\n  var bp = document.getElementById('prueba'), bt = document.getElementById('todos');\n  function datos(){ var o = {}; Array.prototype.forEach.call(f.elements, function(e){ if (e.name) o[e.name] = e.value; }); return o; }\n  function estado(texto, ok){ msg.className = ok ? 'ok' : 'err'; msg.textContent = texto; bp.disabled = bt.disabled = false; }\n  function correr(modo){\n    if (!f.reportValidity()) return;\n    if (modo === 'todos' && !confirm('¿Enviar el Scoring a todos los suscriptores activos (<?= activos ?>)?')) return;\n    bp.disabled = bt.disabled = true; msg.className = 'ok'; msg.textContent = modo === 'todos' ? 'Enviando…' : 'Mandando la prueba…';\n    google.script.run.withSuccessHandler(function(t){ estado(t, true); })\n      .withFailureHandler(function(e){ estado(e.message || String(e), false); })\n      .enviarScoring(datos(), modo);\n  }\n  bp.onclick = function(){ correr('prueba'); };\n  bt.onclick = function(){ correr('todos'); };\n<\/script>\n<\/body>\n<\/html>\n";

/** Menú Them! → Diagnóstico de suscripciones: muestra qué ve el sistema en Mercado Pago. */
function diagnosticoSuscripciones() {
  var props = PropertiesService.getScriptProperties(), L = [];
  var token = props.getProperty('MP_ACCESS_TOKEN') || '', plan = props.getProperty('MP_PLAN_ID') || '';
  L.push('Token de Mercado Pago: ' + (!token ? 'FALTA' : token.indexOf('TEST-') === 0 ? 'es de PRUEBA (TEST-): no ve suscripciones reales' : 'cargado'));
  L.push('Plan configurado: ' + (plan || 'FALTA'));
  var trig = ScriptApp.getProjectTriggers().filter(function (t) { return t.getHandlerFunction() === 'revisarSuscripciones'; }).length;
  L.push('Revisión automática cada 10 min: ' + (trig ? 'activa' : 'NO ESTÁ ACTIVA (ejecutá configurar)'));
  if (token && plan) {
    var pl = mp_('/preapproval_plan/' + encodeURIComponent(plan));
    var vuelta = pl && pl.back_url ? pl.back_url : '(no se pudo leer)';
    L.push('Página de retorno del plan: ' + vuelta + (/gracias-suscripcion/.test(vuelta) ? '  ✔ correcta' : '  ✘ debería ser https://themsocialdata.com.ar/gracias-suscripcion.html'));
  }
  L.push('');
  if (token) {
    var r = UrlFetchApp.fetch('https://api.mercadopago.com/preapproval/search?limit=20&sort=date_created:desc',
      { headers: { Authorization: 'Bearer ' + token }, muteHttpExceptions: true });
    if (r.getResponseCode() >= 300) {
      L.push('Mercado Pago respondió error ' + r.getResponseCode() + ': ' + r.getContentText().slice(0, 200));
    } else {
      var res = JSON.parse(r.getContentText()).results || [];
      L.push('Últimas suscripciones en tu cuenta de Mercado Pago (' + res.length + '):');
      res.forEach(function (x) {
        L.push('• ' + Utilities.formatDate(new Date(x.date_created), 'America/Argentina/Buenos_Aires', 'dd/MM HH:mm') + ' · ' +
          ([x.payer_first_name, x.payer_last_name].filter(String).join(' ') || x.payer_email || 'sin nombre') +
          ' · estado: ' + x.status + ' · ' + (x.preapproval_plan_id === plan ? 'plan OK' : 'OTRO PLAN: ' + (x.preapproval_plan_id || 'sin plan')));
      });
    }
  }
  SpreadsheetApp.getUi().alert('Diagnóstico Them!', L.join('\n'), SpreadsheetApp.getUi().ButtonSet.OK);
}

// =================================================================
// DATOS DE ENVÍO (mail y WhatsApp que carga en la landing antes de pagar)
// =================================================================
function guardarDatosEnvio_(b) {
  var ref = corta_(b.ref, 40), email = corta_(b.email, 120), tel = corta_(b.telefono, 30);
  if (!/^R[a-z0-9]{6,30}$/.test(ref)) return { ok: false };
  if (email && !esMail_(email)) email = '';
  if (!email && !tel) return { ok: false };
  var h = hoja_('DATOS');
  h.getRange('E:E').setNumberFormat('@');
  if (buscarFila_(h, ref)) return { ok: true };
  h.appendRow([ref, new Date(), email, tel, ''].map(seguro_));
  return { ok: true };
}

/** Lo llama la página de gracias con el id de la suscripción que devuelve Mercado Pago. */
function vincular_(b) {
  var ref = corta_(b.ref, 40), id = corta_(b.preapproval_id, 60);
  if (!/^[A-Za-z0-9]{10,60}$/.test(id)) return { ok: false };
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) return { ok: false };
  try {
    if (!/^R[a-z0-9]{6,30}$/.test(ref)) {             // volvió de Mercado Pago sin datos cargados: se procesa ya
      var sola = mp_('/preapproval/' + encodeURIComponent(id));
      if (!sola || !sola.id) return { ok: false };
      procesarSuscripcion_(sola);
      return { ok: true };
    }
    var h = hoja_('DATOS'), D = indices_(HOJAS.DATOS.cols), fila = buscarFila_(h, ref);
    if (!fila) return { ok: false };
    var filas = h.getRange(2, 1, h.getLastRow() - 1, HOJAS.DATOS.cols.length).getValues();
    var yaUsado = filas.some(function (r, i) { return i + 2 !== fila && String(r[D.preapproval_id]) === id; });
    var actual = String(filas[fila - 2][D.preapproval_id] || '');
    if (yaUsado || (actual && actual !== id)) return { ok: false };
    var s = mp_('/preapproval/' + encodeURIComponent(id));
    if (!s || !s.id) return { ok: false };
    // La suscripción tiene que ser de hasta 6 horas después de que cargó los datos
    var t = new Date(filas[fila - 2][D.fecha]).getTime(), c = new Date(s.date_created).getTime();
    if (!(c >= t - 10 * 60 * 1000 && c <= t + 6 * 3600 * 1000)) return { ok: false };
    h.getRange(fila, D.preapproval_id + 1).setValue(id);
    procesarSuscripcion_(s);
    return { ok: true };
  } finally { lock.releaseLock(); }
}

/** Busca el mail y WhatsApp que cargó esta suscripción. Si no volvió a la página de gracias, lo empareja por horario. */
function datosEnvio_(s) {
  var h = hoja_('DATOS'), D = indices_(HOJAS.DATOS.cols);
  if (h.getLastRow() < 2) return null;
  var filas = h.getRange(2, 1, h.getLastRow() - 1, HOJAS.DATOS.cols.length).getValues();
  for (var i = 0; i < filas.length; i++) {
    if (String(filas[i][D.preapproval_id]) === String(s.id)) return { email: String(filas[i][D.email] || ''), telefono: String(filas[i][D.telefono] || '') };
  }
  // Emparejamiento por horario: un único registro sin vincular entre 3 horas antes y 15 minutos después de la suscripción
  var c = s.date_created ? new Date(s.date_created).getTime() : 0;
  if (!c) return null;
  var cand = [];
  filas.forEach(function (r, j) {
    var t = new Date(r[D.fecha]).getTime();
    if (!r[D.preapproval_id] && t >= c - 3 * 3600 * 1000 && t <= c + 15 * 60 * 1000) cand.push(j);
  });
  if (cand.length !== 1) return null;
  var r = filas[cand[0]];
  h.getRange(cand[0] + 2, D.preapproval_id + 1).setValue(String(s.id));
  return { email: String(r[D.email] || ''), telefono: String(r[D.telefono] || '') };
}
