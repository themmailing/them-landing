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
  MAIL_AVISOS: 'Them.socialdata@gmail.com',   // a dónde te llegan los avisos y las pruebas
  RESPONDER_A: 'Them.socialdata@gmail.com',   // a dónde responde el suscriptor
  COMUNIDAD_URL: 'https://chat.whatsapp.com/JmEzEWiD9uaEtqinNJP2Cv',
  SITIO_URL: 'https://them-landing.web.app',  // cambialo por tu dominio cuando lo conectes
  MESES_PLAN: 3,
  NOMBRE_PLAN: 'Plan Fundadores · Scoring político Them!'
};

var HOJAS = {
  SUSC: { nombre: 'Suscriptores', cols: ['preapproval_id', 'fecha_alta', 'nombre', 'email', 'estado_mp', 'semaforo',
    'cobros_aprobados', 'ultimo_cobro', 'proximo_cobro', 'bienvenida_enviada', 'renovacion_enviada', 'aviso_problema', 'notas'] },
  COBROS: { nombre: 'Cobros', cols: ['payment_id', 'preapproval_id', 'fecha', 'monto', 'estado', 'email', 'nombre'] },
  INFORMES: { nombre: 'Informes', cols: ['informe_id', 'mes', 'titulo', 'html_id', 'pdf_id', 'pdf_celular_id',
    'destacados', 'fecha_envio', 'enviados'] },
  CODIGOS: { nombre: 'Códigos', cols: ['codigo', 'informe_id', 'preapproval_id', 'email', 'nombre', 'fecha_envio',
    'aperturas', 'ultima_apertura'] },
  ENC: { nombre: 'Encuesta 2027', cols: ['fecha', 'voto', 'otro', 'seguridad', 'no_votaria', 'provincia', 'edad'] },
  CONTACTO: { nombre: 'Contacto', cols: ['fecha', 'nombre', 'email', 'organizacion', 'motivo', 'mensaje', 'respondido'] }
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
    .addToUi();
}

// =================================================================
// 2) WEB APP: landing, página /scoring y aviso de Mercado Pago
// =================================================================
function doPost(e) {
  try {
    var body = {};
    try { body = JSON.parse((e.postData && e.postData.contents) || '{}'); } catch (x) { body = {}; }
    var p = e.parameter || {};

    if (body.accion === 'encuesta') return json_(guardarEncuesta_(body));
    if (body.accion === 'contacto') return json_(guardarContacto_(body));
    if (body.accion === 'acceso') return json_(acceso_(body));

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
  hoja_('ENC').appendRow([new Date(), voto, corta_(d.otro, 60), corta_(d.seguridad, 30),
    corta_(d.no_votaria, 300), corta_(d.provincia, 40), corta_(d.edad, 20)].map(seguro_));
  return { ok: true };
}

// ---------------- Contacto ----------------
function guardarContacto_(d) {
  if (d['bot-field']) return { ok: true };
  var email = corta_(d.email, 120);
  if (!corta_(d.nombre, 80) || !esMail_(email) || !corta_(d.mensaje, 2000)) return { ok: false, error: 'Faltan datos' };
  var f = [new Date(), corta_(d.nombre, 80), email, corta_(d.organizacion, 100), corta_(d.motivo, 40), corta_(d.mensaje, 2000), ''];
  hoja_('CONTACTO').appendRow(f.map(seguro_));
  MailApp.sendEmail({
    to: AJUSTES.MAIL_AVISOS, replyTo: email,
    subject: 'Nueva consulta (' + (f[4] || 'sin motivo') + ') · ' + f[1],
    htmlBody: '<p><b>' + esc_(f[1]) + '</b> (' + esc_(email) + ')' + (f[3] ? ' · ' + esc_(f[3]) : '') + '</p>' +
      '<p><b>Motivo:</b> ' + esc_(f[4]) + '</p><p style="white-space:pre-wrap">' + esc_(f[5]) + '</p>' +
      '<p style="color:#666">Respondé este mail y le llega directo a la persona.</p>'
  });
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
  var t = HtmlService.createTemplateFromFile('Envio');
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
    hi.getRange(fi, I.fecha_envio + 1).setValue(new Date());
    hi.getRange(fi, I.enviados + 1).setValue((Number(hi.getRange(fi, I.enviados + 1).getValue()) || 0) + enviados);
    var msg = 'Listo: se envió a ' + enviados + ' suscriptor(es).';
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
  d.informe_id = d.mes.toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/[^a-z0-9]+/g, '-').replace(/^-|-$/g, '');
  return d;
}

function guardarInforme_(d) {
  var h = hoja_('INFORMES'), fila = buscarFila_(h, d.informe_id), I = indices_(HOJAS.INFORMES.cols);
  var previo = fila ? h.getRange(fila, 1, 1, HOJAS.INFORMES.cols.length).getValues()[0] : null;
  var row = [d.informe_id, d.mes, d.titulo, d.html_id, d.pdf_id, d.pdf_celular_id, d.destacados.join('\n'),
    previo ? previo[I.fecha_envio] : '', previo ? previo[I.enviados] : 0].map(seguro_);
  if (fila) h.getRange(fila, 1, 1, row.length).setValues([row]); else h.appendRow(row);
}

function crearCodigo_(informeId, preapprovalId, email, nombre) {
  var h = hoja_('CODIGOS'), codigo;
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

  var nombre = [s.payer_first_name, s.payer_last_name].filter(function (x) { return x; }).join(' ');
  if (nombre) d[S.nombre] = nombre;
  if (s.payer_email && !d[S.email]) d[S.email] = s.payer_email;
  d[S.estado_mp] = s.status || '';
  var semaforo = (s.summarized && s.summarized.semaphore) || '';
  d[S.semaforo] = semaforo;
  if (s.next_payment_date) d[S.proximo_cobro] = new Date(s.next_payment_date);

  var cobros = registrarCobros_(s.id, d, S);
  d[S.cobros_aprobados] = cobros.cantidad;
  if (cobros.ultimo) d[S.ultimo_cobro] = cobros.ultimo;

  if (cobros.cantidad >= 1 && !d[S.bienvenida_enviada] && esMail_(d[S.email])) {
    mailBienvenida_(d[S.email], d[S.nombre]);
    d[S.bienvenida_enviada] = new Date();
    avisar_('Nuevo suscriptor: ' + (d[S.nombre] || d[S.email]), 'Se aprobó el pago y ya le llegó el mail de bienvenida con el link a la comunidad.', d, S);
  }

  if (cobros.cantidad >= AJUSTES.MESES_PLAN && !d[S.renovacion_enviada] && esMail_(d[S.email])) {
    mailRenovacion_(d[S.email], d[S.nombre]);
    d[S.renovacion_enviada] = new Date();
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
      hc.appendRow([pid, preapprovalId, fecha, f.transaction_amount || pago.transaction_amount || '', 'aprobado', d[S.email], d[S.nombre]].map(seguro_));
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
    '<p style="margin:0 0 14px">Tu pago se aprobó y ya sos parte del <b>' + esc_(AJUSTES.NOMBRE_PLAN) + '</b>.</p>' +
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
  MailApp.sendEmail({
    to: AJUSTES.MAIL_AVISOS,
    subject: '[Them! suscripciones] ' + asunto,
    htmlBody: '<p>' + esc_(texto) + '</p><ul>' +
      '<li><b>Nombre:</b> ' + esc_(d[S.nombre]) + '</li><li><b>Mail:</b> ' + esc_(d[S.email]) + '</li>' +
      '<li><b>Estado en Mercado Pago:</b> ' + esc_(d[S.estado_mp]) + '</li><li><b>Cobros aprobados:</b> ' + esc_(d[S.cobros_aprobados]) + '</li></ul>' +
      '<p><a href="' + libro_().getUrl() + '">Abrir la Sheet</a></p>'
  });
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
  if (!h) {
    h = ss.insertSheet(def.nombre);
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
