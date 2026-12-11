/**
 * Web App — RG-06-01 Rev 05 · Hallazgos SGI
 */

const SHEET_ID_REV05  = '1uzI_at19LwjTtYUekEUJoXF2W_5vu32hrgSB4866Z1E';
const SHEET_NAME      = 'Planilla';
const REMITENTE_ALIAS = 'SGI Esinel — Hallazgos';
const DIAS_ALERTA_PREVIO = 30;

const CORREOS = {
  'thiago baira':        'coordinacion.sgi@esinel.com.ar',
  'mercedes nahas':      'mnahas@esinel.com.ar',
  'clarisa piccione':    'cpiccione@esinel.com.ar',
  'lisandro fissolo':    'lfissolo@esinel.com.ar',
  'martin diamanti':     'mdiamanti@esinel.com.ar',
  'marcelo piccione':    'mnpiccione@esinel.com.ar',
  'hernan giacobbe':     'giacobbeh@esinel.com.ar',
  'hernán giacobbe':     'giacobbeh@esinel.com.ar',
  'oscar schmuth':       'oschmuth@esinel.com.ar',
  'juan monti':          'jmonti@esinel.com.ar',
  'patricia rodriguez':  'prodriguez@esinel.com.ar',
  'patricia rodríguez':  'prodriguez@esinel.com.ar',
  'daniel lertora':      'compras@esinel.com.ar',
  'daniel lértora':      'compras@esinel.com.ar',
  'salud y seguridad':   'saludyseguridad@esinel.com.ar',
  'deposito esinel':     'deposito@esinel.com.ar',
  'depósito esinel':     'deposito@esinel.com.ar',
  'sergio donda':        'sdonda@esinel.com.ar',
  'diego fernandez':     'dfernandez@esinel.com.ar',
  'diego fernández':     'dfernandez@esinel.com.ar',
  'carlos de abrantes':  'cdeabrantes@esinel.com.ar',
  'andrea chavez':       'achavez@esinel.com.ar',
  'nahuel heredia':      'nheredia@esinel.com.ar',
  'anahi gonzalez':      'imagen@esinel.com.ar',
  'anahí gonzalez':      'imagen@esinel.com.ar',
  'emiliano san martin': 'esanmartin@esinel.com.ar',
  'emiliano san martín': 'esanmartin@esinel.com.ar',
  'tomas noblia':        'tnoblia@esinel.com.ar',
  'tomás noblia':        'tnoblia@esinel.com.ar',
  'hernan giorgetti':    'hgiorgetti@esinel.com.ar',
  'hernán giorgetti':    'hgiorgetti@esinel.com.ar',
  'florencia oyuela':    'foyuela@esinel.com.ar',
  // Agregados 03/12/2026
  'francisco briani':    'fbriani@esinel.com.ar',
  'facundo guerrero':    'fguerrero@esinel.com.ar',
  'marisa cercos':       'mcercos@esinel.com.ar'
};

function getHoja() {
  return SpreadsheetApp.openById(SHEET_ID_REV05).getSheetByName(SHEET_NAME);
}

function formatDateCell(val) {
  if (!val) return '';
  if (val instanceof Date) {
    const d = val.getDate().toString().padStart(2,'0');
    const m = (val.getMonth()+1).toString().padStart(2,'0');
    const y = val.getFullYear();
    return d+'/'+m+'/'+y;
  }
  return String(val).trim();
}

// Columnas A-Z (índices 0-25) + AA (26)
// A=tipo B=num C=detector D=fecha E=hallazgo F=accionInmediata G=analisis H=sector
// I=corresponde J=tipoAccion K=numAccion L=accionCorrectiva M=accionPreventiva
// N=accionMejora O=evaluacion P=responsable Q=fechaLimite R=fechaRealCierre
// S=responsableCierre T=evidenciaCierre U=fechaVerificacion V=resultadoEficacia
// W=evidenciaResultado X=requiereActualizar Y=fuenteEvidencia Z=estado
function rowToItem(row) {
  const tipo = String(row[0]  || '').trim();
  const num  = String(row[1]  || '').trim();
  return {
    tipoHallazgo:       tipo,
    numHallazgo:        tipo && num ? tipo + '-' + num : num,
    quienDetecto:       String(row[2]  || '').trim(),
    fechaDetection:     formatDateCell(row[3]),
    descripcion:        String(row[4]  || '').trim(),
    accionInmediata:    String(row[5]  || '').trim(),
    analisisCausa:      String(row[6]  || '').trim(),
    sectorResponsable:  String(row[7]  || '').trim(),
    correspondeAccion:  String(row[8]  || '').trim(),
    tipoAccion:         String(row[9]  || '').trim(),
    numAccion:          String(row[10] || '').trim(),
    accionCorrectiva:   String(row[11] || '').trim(),
    accionPreventiva:   String(row[12] || '').trim(),
    accionMejora:       String(row[13] || '').trim(),
    evaluacionResultado:String(row[14] || '').trim(),
    responsableAccion:  String(row[15] || '').trim(),
    fechaLimite:        formatDateCell(row[16]),
    fechaRealCierre:    formatDateCell(row[17]),
    responsableCierre:  String(row[18] || '').trim(),
    evidenciaCierre:    String(row[19] || '').trim(),
    fechaVerificacion:  formatDateCell(row[20]),
    resultadoEficacia:  String(row[21] || '').trim(),
    evidenciaResultado: String(row[22] || '').trim(),
    requiereActualizar: String(row[23] || '').trim(),
    fuenteEvidencia:    String(row[24] || '').trim(),
    estado:             String(row[25] || '').trim(),
    categoria:          String(row[26] || '').trim()
  };
}

function getAllData() {
  const hoja = getHoja();
  const vals = hoja.getDataRange().getValues();
  if (vals.length <= 1) return [];
  return vals.slice(1)
    .filter(r => r[0] || r[1] || r[4])
    .map(rowToItem);
}

function doGet(e) {
  const nocache = e && e.parameter && e.parameter.nocache;
  const cache   = CacheService.getScriptCache();
  let data;
  if (!nocache) {
    const cached = cache.get('hallazgos_rev05');
    if (cached) { data = JSON.parse(cached); }
  }
  if (!data) {
    data = getAllData();
    try { cache.put('hallazgos_rev05', JSON.stringify(data), 300); } catch(ex) {}
  }
  return ContentService.createTextOutput(JSON.stringify({ status: 'success', data: data }))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  try {
    const body   = JSON.parse(e.postData.contents);
    const action = body.action || '';

    // La planilla web es de solo lectura: el alta y la edicion se hacen en Google Sheets.
    if (action === 'notificar') {
      return jsonOut(notificarHallazgo(body));
    }
    return jsonOut({ status: 'error', message: 'Solo lectura: la planilla se edita en Google Sheets' });

  } catch(err) {
    return jsonOut({ status: 'error', message: err.message });
  }
}

function jsonOut(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// ── Notificacion manual desde la web: nuevo hallazgo, cierre y eficacia ─────
// Se envia solo a los Responsables de Cierre (columna S) del hallazgo, con copia a
// Coordinacion SGI. El correo lo arma el script con los datos de la planilla:
// la web solo indica que hallazgo y que tipo de aviso.
const TIPOS_NOTIFICACION = {
  NUEVO:    { titulo: 'Nuevo hallazgo asignado',  color: '#0284c7',
              intro: 'Se te asignó como responsable de cierre del siguiente hallazgo del Sistema de Gestión Integrado:' },
  CIERRE:   { titulo: 'Cierre del hallazgo',      color: '#059669',
              intro: 'Se registró el cierre del siguiente hallazgo del que sos responsable:' },
  EFICACIA: { titulo: 'Verificación de eficacia', color: '#7c3aed',
              intro: 'Se registró la verificación de eficacia del siguiente hallazgo del que sos responsable:' }
};
const MINUTOS_ENTRE_AVISOS = 10;   // evita envios repetidos del mismo aviso

function notificarHallazgo(body) {
  const tipo = String(body.tipo || '').toUpperCase();
  const cfg  = TIPOS_NOTIFICACION[tipo];
  if (!cfg) return { status: 'error', message: 'Tipo de aviso inválido' };

  const num  = String(body.numHallazgo || '').trim();
  const item = getAllData().find(it => it.numHallazgo === num);
  if (!item) return { status: 'error', message: 'No se encontró el hallazgo ' + num };

  const mapa = Object.assign({ 'marisa cercos': 'mcercos@esinel.com.ar' }, CORREOS);
  const destinatarios = [...new Set(notifSepararNombres(item.responsableCierre)
    .map(n => notifBuscarCorreo(n, mapa)).filter(Boolean))];
  if (!destinatarios.length) {
    return { status: 'error', message: item.responsableCierre && item.responsableCierre !== '-'
      ? 'El Responsable de Cierre (' + item.responsableCierre + ') no tiene correo registrado'
      : 'El hallazgo no tiene Responsable de Cierre cargado en la planilla (columna S)' };
  }

  const cache = CacheService.getScriptCache();
  const clave = 'notif_' + tipo + '_' + num;
  if (cache.get(clave)) {
    return { status: 'error', message: 'Este aviso ya se envió hace menos de ' + MINUTOS_ENTRE_AVISOS + ' minutos' };
  }

  const numero = num.indexOf(item.tipoHallazgo + '-') === 0 ? num.slice(item.tipoHallazgo.length + 1) : num;
  const fila = (k, v, extra) => '<tr><td style="padding:8px 12px;font-weight:bold;border-bottom:1px solid #e2e8f0;width:38%;color:#475569">' + k +
    '</td><td style="padding:8px 12px;border-bottom:1px solid #e2e8f0;' + (extra || '') + '">' + notifEsc(v || '-') + '</td></tr>';
  let filas = fila('Hallazgo', item.tipoHallazgo + ' ' + numero, 'color:' + cfg.color + ';font-weight:bold')
    + fila('Sector responsable', item.sectorResponsable)
    + fila('Fecha de detección', item.fechaDetection)
    + fila('Fecha límite de cierre', item.fechaLimite, 'color:#dc2626;font-weight:bold');
  if (tipo !== 'NUEVO') filas += fila('Fecha real de cierre', item.fechaRealCierre) + fila('Evidencia de cierre', item.evidenciaCierre);
  if (tipo === 'EFICACIA') filas += fila('Fecha de verificación', item.fechaVerificacion)
    + fila('Resultado de eficacia', item.resultadoEficacia, 'font-weight:bold;color:' + (String(item.resultadoEficacia).toUpperCase() === 'OK' ? '#059669' : '#dc2626'))
    + fila('Evidencia del resultado', item.evidenciaResultado);
  const plan = [item.accionCorrectiva, item.accionPreventiva, item.accionMejora]
    .filter(v => v && v !== '-').join('\n') || '-';

  const html = '<div style="font-family:Segoe UI,Arial,sans-serif;max-width:650px;margin:0 auto;border:1px solid #e2e8f0;border-radius:12px;overflow:hidden;color:#334155">' +
    '<div style="background:' + cfg.color + ';padding:20px;text-align:center;color:#fff"><h2 style="margin:0;font-size:17px">' + cfg.titulo.toUpperCase() + '</h2>' +
    '<p style="margin:4px 0 0;font-size:12px">RG-06-01 Rev 05 · Sistema de Gestión Integrado</p></div>' +
    '<div style="padding:22px"><p style="font-size:13px;margin-top:0">' + cfg.intro + '</p>' +
    '<table style="width:100%;border-collapse:collapse;margin:14px 0;font-size:12px;background:#f8fafc;border:1px solid #cbd5e1">' + filas + '</table>' +
    '<h4 style="font-size:11px;text-transform:uppercase;color:#64748b;margin:0 0 6px">Descripción</h4>' +
    '<div style="background:#f1f5f9;padding:12px;border-radius:8px;font-size:12px;white-space:pre-wrap">' + notifEsc(item.descripcion) + '</div>' +
    '<h4 style="font-size:11px;text-transform:uppercase;color:#64748b;margin:14px 0 6px">Plan de acción (' + notifEsc(item.tipoAccion) + ')</h4>' +
    '<div style="background:#f1f5f9;padding:12px;border-radius:8px;font-size:12px;white-space:pre-wrap">' + notifEsc(plan) + '</div>' +
    '<p style="text-align:center;margin:24px 0 8px"><a href="https://coordinacionsgi-prog.github.io/esinel-sgi/hallazgos.html" style="display:inline-block;background:#0284c7;color:#fff;text-decoration:none;font-size:12px;font-weight:bold;padding:10px 20px;border-radius:8px;margin:4px">Ver en el Dashboard de Hallazgos</a>' +
    '<a href="https://docs.google.com/spreadsheets/d/' + SHEET_ID_REV05 + '/edit#gid=0" style="display:inline-block;background:#166534;color:#fff;text-decoration:none;font-size:12px;font-weight:bold;padding:10px 20px;border-radius:8px;margin:4px">Abrir la planilla RG-06-01</a></p>' +
    '<p style="margin-top:20px;padding-top:14px;border-top:1px solid #e2e8f0;font-size:11px;color:#94a3b8;text-align:center">Coordinación SGI · ESINEL S.R.L. · Mensaje automático, no responder.</p></div></div>';

  MailApp.sendEmail({
    to:       destinatarios.join(','),
    cc:       'coordinacion.sgi@esinel.com.ar',
    subject:  '[SGI Esinel] ' + cfg.titulo + ': ' + item.tipoHallazgo + ' ' + numero,
    htmlBody: html,
    name:     REMITENTE_ALIAS
  });
  cache.put(clave, '1', MINUTOS_ENTRE_AVISOS * 60);
  Logger.log('notificar ' + tipo + ' ' + num + ' -> ' + destinatarios.join(', ') + ' (pedido por ' + (body.solicitante || '?') + ')');
  return { status: 'success', destinatarios: destinatarios };
}

// Agregado 07/12/2026: la descripción va completa en los mails (antes se cortaba a 80/90
// caracteres en el medio de la palabra). Se escapa el HTML y se respetan los saltos de línea.
function descripcionMail(s) {
  return notifEsc(String(s || '').trim()).replace(/\r?\n/g, '<br>');
}

function notifEsc(v) {
  return String(v == null ? '' : v).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
}

// Reconoce "Lisandro Fissolo", "M. PICCIONE", "PICCIONE C.", "FISSOLO"; si es ambiguo no adivina.
function notifNorm(s) {
  return String(s || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '')
    .toLowerCase().replace(/[@.]/g, ' ').replace(/\s+/g, ' ').trim();
}
function notifBuscarCorreo(nombre, mapa) {
  const n = notifNorm(nombre);
  if (!n || n === '-') return null;
  const norm = {};
  Object.keys(mapa).forEach(k => { norm[notifNorm(k)] = mapa[k]; });
  if (norm[n]) return norm[n];
  const ks = Object.keys(norm);
  if (n.length >= 5) {
    const porTexto = [...new Set(ks.filter(k => k.includes(n) || n.includes(k)).map(k => norm[k]))];
    if (porTexto.length === 1) return porTexto[0];
  }
  const toks = n.split(' ');
  const cands = ks.filter(k => {
    const kt = k.split(' ');
    const apellido = kt[kt.length - 1];
    if (!toks.includes(apellido)) return false;
    return toks.filter(t => t !== apellido).every(t => t.length === 1 ? kt[0].startsWith(t) : kt.includes(t));
  });
  const correos = [...new Set(cands.map(k => norm[k]))];
  return correos.length === 1 ? correos[0] : null;
}
function notifSepararNombres(str) {
  return String(str || '').split(/[,/|&;]|\s-\s|-(?=[A-ZÁÉÍÓÚÑ])/).map(s => s.trim()).filter(s => s && s !== '-');
}

function getSheetDataRaw() { return getAllData(); }
function getWebAppUrl()     { return ScriptApp.getService().getUrl(); }
function getSpreadsheetUrl(){ return SpreadsheetApp.openById(SHEET_ID_REV05).getUrl(); }

// destinoPrueba: si se pasa un mail (ver probarMailHallazgos), manda un solo ejemplo a esa dirección.
function enviarAvisosLunes(destinoPrueba) {
  const prueba = typeof destinoPrueba === 'string';
  const hoy    = new Date();
  const limite = new Date(hoy);
  limite.setDate(hoy.getDate() + DIAS_ALERTA_PREVIO);
  const data = getAllData();
  const porCorreo = {};
  data.forEach(item => {
    const frc = (item.fechaRealCierre || '').trim();
    if (!frc || frc === '-') {
      const fechaLimite = parseDateGAS(item.fechaLimite);
      if (!fechaLimite) return;
      const vencido = fechaLimite < hoy;
      const proximo = !vencido && fechaLimite <= limite;
      if (!vencido && !proximo) return;
      const responsables = splitEntidades(item.responsableAccion).concat(splitEntidades(item.responsableCierre));
      [...new Set(responsables)].forEach(nombre => {
        const email = resolverCorreo(nombre);
        if (!email) return;
        if (!porCorreo[email]) porCorreo[email] = { nombre, vencidos: [], proximos: [] };
        if (vencido) porCorreo[email].vencidos.push(item);
        else         porCorreo[email].proximos.push(item);
      });
    }
  });
  const fechaStr = hoy.toLocaleDateString('es-AR', { weekday:'long', day:'2-digit', month:'long', year:'numeric' });
  const emailEjemplo = Object.keys(porCorreo).sort((a, b) => (porCorreo[b].vencidos.length + porCorreo[b].proximos.length) - (porCorreo[a].vencidos.length + porCorreo[a].proximos.length))[0];
  Object.entries(porCorreo).forEach(([email, info]) => {
    if (info.vencidos.length + info.proximos.length === 0) return;
    if (prueba && email !== emailEjemplo) return;
    let cuerpo = '<div style="font-family:Arial,sans-serif;font-size:14px;color:#1e293b;max-width:680px"><table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" style="border-collapse:collapse"><tr><td bgcolor="#0f172a" style="background-color:#0f172a;color:#ffffff;padding:20px 24px;border-radius:8px 8px 0 0"><h2 style="margin:0;color:#ffffff;font-size:18px">SGI Esinel — Aviso de Hallazgos</h2><p style="margin:4px 0 0;color:#cbd5e1;font-size:12px;opacity:.7">'+fechaStr+'</p></td></tr></table><div style="border:1px solid #e2e8f0;border-top:none;padding:20px 24px;border-radius:0 0 8px 8px"><p>Hola <strong>'+info.nombre+'</strong>,</p><p>Recordatorio semanal de hallazgos que requieren atención:</p>';
    if (info.vencidos.length > 0) {
      cuerpo += '<h3 style="color:#dc2626">Vencidos ('+info.vencidos.length+')</h3><table style="width:100%;border-collapse:collapse;font-size:12px"><tr style="background:#fef2f2"><th style="padding:6px 10px;border:1px solid #fecaca">Código</th><th style="padding:6px 10px;border:1px solid #fecaca">Hallazgo</th><th style="padding:6px 10px;border:1px solid #fecaca">Vencía</th></tr>';
      info.vencidos.forEach(h => { cuerpo += '<tr><td style="padding:6px 10px;border:1px solid #fee2e2;font-weight:bold;color:#dc2626">'+h.numHallazgo+'</td><td style="padding:6px 10px;border:1px solid #fee2e2">'+descripcionMail(h.descripcion)+'</td><td style="padding:6px 10px;border:1px solid #fee2e2">'+h.fechaLimite+'</td></tr>'; });
      cuerpo += '</table>';
    }
    if (info.proximos.length > 0) {
      cuerpo += '<h3 style="color:#d97706">Por vencer en '+DIAS_ALERTA_PREVIO+' días ('+info.proximos.length+')</h3><table style="width:100%;border-collapse:collapse;font-size:12px"><tr style="background:#fffbeb"><th style="padding:6px 10px;border:1px solid #fde68a">Código</th><th style="padding:6px 10px;border:1px solid #fde68a">Hallazgo</th><th style="padding:6px 10px;border:1px solid #fde68a">Vence</th><th style="padding:6px 10px;border:1px solid #fde68a">Días</th></tr>';
      info.proximos.forEach(h => {
        const fl = parseDateGAS(h.fechaLimite);
        const dias = fl ? Math.ceil((fl - hoy)/(1000*60*60*24)) : '?';
        cuerpo += '<tr><td style="padding:6px 10px;border:1px solid #fef3c7;font-weight:bold;color:#d97706">'+h.numHallazgo+'</td><td style="padding:6px 10px;border:1px solid #fef3c7">'+descripcionMail(h.descripcion)+'</td><td style="padding:6px 10px;border:1px solid #fef3c7">'+h.fechaLimite+'</td><td style="padding:6px 10px;border:1px solid #fef3c7;font-weight:bold;color:#d97706">'+dias+'d</td></tr>';
      });
      cuerpo += '</table>';
    }
    cuerpo += '<p style="margin-top:20px"><a href="https://coordinacionsgi-prog.github.io/esinel-sgi/hallazgos.html" style="display:inline-block;background:#0284c7;color:#fff;padding:10px 20px;border-radius:6px;text-decoration:none;font-weight:bold">Ir al Dashboard</a> <a href="https://docs.google.com/spreadsheets/d/1uzI_at19LwjTtYUekEUJoXF2W_5vu32hrgSB4866Z1E/edit" style="display:inline-block;background:#334155;color:#fff;padding:10px 20px;border-radius:6px;text-decoration:none;font-weight:bold;margin-left:8px">Abrir Google Sheets</a></p><p style="font-size:11px;color:#64748b">Generado automáticamente por SGI Esinel.</p></div></div>';
    MailApp.sendEmail({ to: prueba ? destinoPrueba : email, cc: prueba ? destinoPrueba : 'coordinacion.sgi@esinel.com.ar', subject: (prueba ? '[PRUEBA] ' : '') + '[SGI Esinel] '+info.vencidos.length+' vencidos · '+info.proximos.length+' por vencer', htmlBody: cuerpo, name: REMITENTE_ALIAS });
  });
  Logger.log('enviarAvisosLunes: ' + Object.keys(porCorreo).length + ' destinatarios');
}

function enviarAvisosEficacia() {
  const hoy  = new Date();
  const data = getAllData();
  const sinEficacia = data.filter(item => {
    const frc = (item.fechaRealCierre || '').trim();
    if (!frc || frc === '-') return false;
    const ef = (item.resultadoEficacia || '').trim().toUpperCase();
    return ef !== 'OK' && ef !== 'NO';
  });
  if (sinEficacia.length === 0) { Logger.log('Sin pendientes de eficacia'); return; }
  const fechaStr = hoy.toLocaleDateString('es-AR', { weekday:'long', day:'2-digit', month:'long', year:'numeric' });
  let tablaG = '<table style="width:100%;border-collapse:collapse;font-size:12px"><tr style="background:#f0f9ff"><th style="padding:6px 10px;border:1px solid #bae6fd">Código</th><th style="padding:6px 10px;border:1px solid #bae6fd">Descripción</th><th style="padding:6px 10px;border:1px solid #bae6fd">Cierre</th><th style="padding:6px 10px;border:1px solid #bae6fd">Responsable</th></tr>';
  sinEficacia.forEach(h => { tablaG += '<tr><td style="padding:6px 10px;border:1px solid #e0f2fe;font-weight:bold;color:#0284c7">'+h.numHallazgo+'</td><td style="padding:6px 10px;border:1px solid #e0f2fe">'+descripcionMail(h.descripcion)+'</td><td style="padding:6px 10px;border:1px solid #e0f2fe">'+h.fechaRealCierre+'</td><td style="padding:6px 10px;border:1px solid #e0f2fe">'+(h.responsableAccion||h.responsableCierre||'—')+'</td></tr>'; });
  tablaG += '</table>';
  MailApp.sendEmail({ to: 'coordinacion.sgi@esinel.com.ar', subject: '[SGI Esinel] '+sinEficacia.length+' hallazgos cerrados sin eficacia verificada', htmlBody: '<div style="font-family:Arial,sans-serif;font-size:14px;color:#1e293b;max-width:720px"><table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" style="border-collapse:collapse"><tr><td bgcolor="#0f172a" style="background-color:#0f172a;color:#ffffff;padding:20px 24px;border-radius:8px 8px 0 0"><h2 style="margin:0;color:#ffffff;font-size:18px">SGI Esinel — Eficacia Pendiente</h2><p style="margin:4px 0 0;color:#cbd5e1;font-size:12px;opacity:.7">'+fechaStr+'</p></td></tr></table><div style="border:1px solid #e2e8f0;border-top:none;padding:20px 24px;border-radius:0 0 8px 8px"><p>Hallazgos <strong>cerrados sin verificación de eficacia</strong>: <strong style="color:#0284c7;font-size:18px">'+sinEficacia.length+'</strong></p>'+tablaG+'<p style="margin-top:20px"><a href="https://coordinacionsgi-prog.github.io/esinel-sgi/hallazgos.html" style="display:inline-block;background:#0284c7;color:#fff;padding:10px 20px;border-radius:6px;text-decoration:none;font-weight:bold">Ir al Dashboard</a> <a href="https://docs.google.com/spreadsheets/d/1uzI_at19LwjTtYUekEUJoXF2W_5vu32hrgSB4866Z1E/edit" style="display:inline-block;background:#334155;color:#fff;padding:10px 20px;border-radius:6px;text-decoration:none;font-weight:bold;margin-left:8px">Abrir Google Sheets</a></p></div></div>', name: REMITENTE_ALIAS });
  const porCorreo = {};
  sinEficacia.forEach(item => {
    [...new Set(splitEntidades(item.responsableAccion).concat(splitEntidades(item.responsableCierre)))].forEach(nombre => {
      const email = resolverCorreo(nombre);
      if (!email || email === 'coordinacion.sgi@esinel.com.ar') return;
      if (!porCorreo[email]) porCorreo[email] = { nombre, items: [] };
      porCorreo[email].items.push(item);
    });
  });
  Object.entries(porCorreo).forEach(([email, info]) => {
    let t = '<table style="width:100%;border-collapse:collapse;font-size:12px"><tr style="background:#f0f9ff"><th style="padding:6px 10px;border:1px solid #bae6fd">Código</th><th style="padding:6px 10px;border:1px solid #bae6fd">Descripción</th><th style="padding:6px 10px;border:1px solid #bae6fd">Fecha Cierre</th></tr>';
    info.items.forEach(h => { t += '<tr><td style="padding:6px 10px;border:1px solid #e0f2fe;font-weight:bold;color:#0284c7">'+h.numHallazgo+'</td><td style="padding:6px 10px;border:1px solid #e0f2fe">'+descripcionMail(h.descripcion)+'</td><td style="padding:6px 10px;border:1px solid #e0f2fe">'+h.fechaRealCierre+'</td></tr>'; });
    t += '</table>';
    MailApp.sendEmail({ to: email, cc: 'coordinacion.sgi@esinel.com.ar', subject: '[SGI Esinel] '+info.items.length+' hallazgo'+(info.items.length>1?'s':'')+' cerrado'+(info.items.length>1?'s':'')+' sin verificación de eficacia', htmlBody: '<div style="font-family:Arial,sans-serif;font-size:14px;color:#1e293b;max-width:680px"><table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" style="border-collapse:collapse"><tr><td bgcolor="#0f172a" style="background-color:#0f172a;color:#ffffff;padding:20px 24px;border-radius:8px 8px 0 0"><h2 style="margin:0;color:#ffffff;font-size:18px">SGI Esinel — Eficacia Pendiente</h2><p style="margin:4px 0 0;color:#cbd5e1;font-size:12px;opacity:.7">'+fechaStr+'</p></td></tr></table><div style="border:1px solid #e2e8f0;border-top:none;padding:20px 24px;border-radius:0 0 8px 8px"><p>Hola <strong>'+info.nombre+'</strong>,</p><p>Hallazgos cerrados sin eficacia verificada:</p>'+t+'<p style="margin-top:16px"><a href="https://coordinacionsgi-prog.github.io/esinel-sgi/hallazgos.html" style="display:inline-block;background:#0284c7;color:#fff;padding:10px 20px;border-radius:6px;text-decoration:none;font-weight:bold">Ir al Dashboard</a> <a href="https://docs.google.com/spreadsheets/d/1uzI_at19LwjTtYUekEUJoXF2W_5vu32hrgSB4866Z1E/edit" style="display:inline-block;background:#334155;color:#fff;padding:10px 20px;border-radius:6px;text-decoration:none;font-weight:bold;margin-left:8px">Abrir Google Sheets</a></p></div></div>', name: REMITENTE_ALIAS });
  });
  Logger.log('enviarAvisosEficacia: '+sinEficacia.length+' pendientes, '+Object.keys(porCorreo).length+' destinatarios');
}

function parseDateGAS(str) {
  if (!str || str === '-' || str === '') return null;
  if (str instanceof Date) return str;
  const s = String(str).trim();
  const p = s.split('/');
  if (p.length === 3 && p[2].length === 4) return new Date(parseInt(p[2]), parseInt(p[1])-1, parseInt(p[0]));
  const p2 = s.split('-');
  if (p2.length === 3 && p2[0].length === 4) return new Date(parseInt(p2[0]), parseInt(p2[1])-1, parseInt(p2[2]));
  const d = new Date(s);
  return isNaN(d.getTime()) ? null : d;
}

function splitEntidades(str) {
  if (!str) return [];
  return String(str)
    .split(/[-–—,\/|&;\n]+/)
    .map(s => s.trim())
    .filter(s => s && s !== '-');
}

function normalizarNombre(nombre) {
  return String(nombre || '')
    .normalize('NFD').replace(/[̀-ͯ]/g, '')
    .toLowerCase()
    .replace(/\s+/g, ' ')
    .trim();
}

function resolverCorreo(nombre) {
  const clave = normalizarNombre(nombre);
  if (!clave) return null;
  if (clave.indexOf('@') !== -1) return clave;
  for (const k in CORREOS) {
    if (normalizarNombre(k) === clave) return CORREOS[k];
  }
  // Agregado 03/12/2026: si no coincide exacto, prueba "M. PICCIONE", "GIACOBBE", etc.
  // (misma lógica que el botón Notificar; si es ambiguo no adivina)
  return notifBuscarCorreo(nombre, CORREOS);
}
// ── Resumen completo semanal a coordinacion.sgi ──────────────────────────────
function enviarResumenCompleto() {
  const hoy    = new Date();
  const limite = new Date(hoy);
  limite.setDate(hoy.getDate() + DIAS_ALERTA_PREVIO);
  const data = getAllData();

  const vencidos = data.filter(item => {
    const frc = (item.fechaRealCierre || '').trim();
    if (frc && frc !== '-') return false;
    const fl = parseDateGAS(item.fechaLimite);
    return fl && fl < hoy;
  });

  const porVencer = data.filter(item => {
    const frc = (item.fechaRealCierre || '').trim();
    if (frc && frc !== '-') return false;
    const fl = parseDateGAS(item.fechaLimite);
    return fl && fl >= hoy && fl <= limite;
  });

  const DIAS_EFICACIA = 90;
  const sinEficacia = data.filter(item => {
    const frc = (item.fechaRealCierre || '').trim();
    if (!frc || frc === '-') return false;
    const ef = (item.resultadoEficacia || '').trim().toUpperCase();
    if (ef === 'OK' || ef === 'NO') return false;
    const fechaCierre = parseDateGAS(item.fechaRealCierre);
    if (!fechaCierre) return false;
    return Math.floor((hoy - fechaCierre) / 86400000) >= DIAS_EFICACIA;
  });

  const fechaStr = hoy.toLocaleDateString('es-AR', { weekday:'long', day:'2-digit', month:'long', year:'numeric' });

  const th = (bg,bd,cols) => '<tr style="background:' + bg + '">' + cols.map(c => '<th style="padding:6px 10px;text-align:left;border:1px solid ' + bd + '">' + c + '</th>').join('') + '</tr>';
  const td = (bd,vals) => '<tr>' + vals.map(v => '<td style="padding:6px 10px;border:1px solid ' + bd + '">' + v + '</td>').join('') + '</tr>';

  const short = s => descripcionMail(s);   // 07/12/2026: antes cortaba a 90 caracteres

  let tablaV = '<table style="width:100%;border-collapse:collapse;font-size:12px">' + th('#fef2f2','#fecaca',['Código','Descripción','Vencía','Responsable']);
  vencidos.forEach(h => { tablaV += td('#fee2e2',['<b style="color:#dc2626">'+h.numHallazgo+'</b>', short(h.descripcion), h.fechaLimite, h.responsableAccion||h.responsableCierre||'—']); });
  tablaV += '</table>';

  let tablaP = '<table style="width:100%;border-collapse:collapse;font-size:12px">' + th('#fffbeb','#fde68a',['Código','Descripción','Vence','Responsable','Días']);
  porVencer.forEach(h => {
    const fl = parseDateGAS(h.fechaLimite);
    const dias = fl ? Math.ceil((fl-hoy)/86400000) : '?';
    tablaP += td('#fef3c7',['<b style="color:#d97706">'+h.numHallazgo+'</b>', short(h.descripcion), h.fechaLimite, h.responsableAccion||h.responsableCierre||'—', '<b style="color:#d97706">'+dias+'d</b>']);
  });
  tablaP += '</table>';

  let tablaE = '<table style="width:100%;border-collapse:collapse;font-size:12px">' + th('#f0f9ff','#bae6fd',['Código','Descripción','Fecha Cierre','Responsable','Antigüedad']);
  sinEficacia.forEach(h => {
    const fc = parseDateGAS(h.fechaRealCierre);
    const dias = fc ? Math.floor((hoy-fc)/86400000) : '?';
    tablaE += td('#e0f2fe',['<b style="color:#0284c7">'+h.numHallazgo+'</b>', short(h.descripcion), h.fechaRealCierre, h.responsableAccion||h.responsableCierre||'—', '<b style="color:#dc2626">'+dias+'d</b>']);
  });
  tablaE += '</table>';

  let cuerpo = '<div style="font-family:Arial,sans-serif;font-size:14px;color:#1e293b;max-width:760px">'
    + '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" style="border-collapse:collapse"><tr><td bgcolor="#0f172a" style="background-color:#0f172a;color:#ffffff;padding:20px 24px;border-radius:8px 8px 0 0">'
    + '<h2 style="margin:0;color:#ffffff;font-size:18px">📋 SGI Esinel — Resumen Semanal de Hallazgos</h2>'
    + '<p style="margin:4px 0 0;color:#cbd5e1;font-size:12px;opacity:.7">' + fechaStr + '</p></td></tr></table>'
    + '<div style="border:1px solid #e2e8f0;border-top:none;padding:20px 24px;border-radius:0 0 8px 8px">'
    + '<table style="border-collapse:collapse;margin-bottom:20px"><tr>'
    + '<td style="padding:8px 16px;background:#fef2f2;border-radius:6px;text-align:center"><div style="font-size:28px;font-weight:bold;color:#dc2626">' + vencidos.length + '</div><div style="font-size:11px;color:#dc2626;font-weight:bold">VENCIDOS</div></td>'
    + '<td style="width:12px"></td>'
    + '<td style="padding:8px 16px;background:#fffbeb;border-radius:6px;text-align:center"><div style="font-size:28px;font-weight:bold;color:#d97706">' + porVencer.length + '</div><div style="font-size:11px;color:#d97706;font-weight:bold">POR VENCER (' + DIAS_ALERTA_PREVIO + 'd)</div></td>'
    + '<td style="width:12px"></td>'
    + '<td style="padding:8px 16px;background:#f0f9ff;border-radius:6px;text-align:center"><div style="font-size:28px;font-weight:bold;color:#0284c7">' + sinEficacia.length + '</div><div style="font-size:11px;color:#0284c7;font-weight:bold">SIN EFICACIA (90+d)</div></td>'
    + '</tr></table>';

  if (vencidos.length > 0) cuerpo += '<h3 style="color:#dc2626;border-bottom:2px solid #fecaca;padding-bottom:6px">🔴 Vencidos (' + vencidos.length + ')</h3>' + tablaV;
  if (porVencer.length > 0) cuerpo += '<h3 style="color:#d97706;margin-top:20px;border-bottom:2px solid #fde68a;padding-bottom:6px">🟡 Por Vencer (' + porVencer.length + ')</h3>' + tablaP;
  if (sinEficacia.length > 0) cuerpo += '<h3 style="color:#0284c7;margin-top:20px;border-bottom:2px solid #bae6fd;padding-bottom:6px">🔵 Sin Eficacia 90+ días (' + sinEficacia.length + ')</h3>' + tablaE;
  if (!vencidos.length && !porVencer.length && !sinEficacia.length) cuerpo += '<p style="color:#16a34a;font-weight:bold">✅ Todo al día esta semana.</p>';

  cuerpo += '<p style="margin-top:24px"><a href="https://coordinacionsgi-prog.github.io/esinel-sgi/hallazgos.html" style="display:inline-block;background:#0284c7;color:#fff;padding:10px 20px;border-radius:6px;text-decoration:none;font-weight:bold">Ir al Dashboard →</a> <a href="https://docs.google.com/spreadsheets/d/1uzI_at19LwjTtYUekEUJoXF2W_5vu32hrgSB4866Z1E/edit" style="display:inline-block;background:#334155;color:#fff;padding:10px 20px;border-radius:6px;text-decoration:none;font-weight:bold;margin-left:8px">Abrir Google Sheets</a></p>'
    + '<p style="margin-top:16px;font-size:11px;color:#64748b">Generado automáticamente por SGI Esinel.</p></div></div>';

  MailApp.sendEmail({
    to:      'coordinacion.sgi@esinel.com.ar',
    subject: '[SGI Esinel] Resumen semanal — ' + vencidos.length + ' vencidos · ' + porVencer.length + ' por vencer · ' + sinEficacia.length + ' sin eficacia',
    htmlBody: cuerpo,
    name:    REMITENTE_ALIAS
  });

  Logger.log('enviarResumenCompleto: vencidos=' + vencidos.length + ', porVencer=' + porVencer.length + ', sinEficacia=' + sinEficacia.length);
}

// Prueba: arma el aviso semanal de la persona con más hallazgos y lo manda SOLO a coordinacion.sgi.
function probarMailHallazgos() {
  enviarAvisosLunes('coordinacion.sgi@esinel.com.ar');
}


// ════════════════════════════════════════════════════════════════════════════
// COMPLETAR HALLAZGOS QUE VIENEN DEL FORM (agregado 03/12/2026)
// ----------------------------------------------------------------------------
// Busca en la Planilla los hallazgos ABIERTOS que pasaron desde el RG-06-02 y
// completa SOLO las celdas vacías (nunca pisa lo que ya está escrito) con lo que
// dijo la persona en el Form:
//   F Acción inmediata · G Análisis de causa · H Sector · I Corresponde acción
//   J Tipo de acción · K N° de acción · L/M/N Acción (según el tipo) · O Evaluación
//   P Responsable (sector) · Q Fecha de cierre programada (+30 días)
//   S Responsable de cierre · Z Estado · AA Categoría
// Lo redactado automáticamente queda marcado con [Sugerido] y lo que escribió
// el declarante con [Propuesta del declarante], para revisarlo antes de cerrar.
// Si hay una clave de Gemini en Propiedades del script (GEMINI_API_KEY), la IA
// redacta la acción inmediata, el análisis de causa y la evaluación; si no hay
// clave o falla, se usan textos de base.
// Al terminar manda a Coordinación SGI un mail con todo lo que completó.
//
// Uso:
//   probarCompletarHallazgos()      → NO escribe nada; te manda el mail [PRUEBA]
//   completarHallazgosIncompletos() → completa y te manda el resumen
//   instalarActivadorCompletar()    → lo deja corriendo cada hora (no toca otros activadores)
//   ordenarMailsHallazgos()         → etiqueta "Hallazgos" y saca de la Bandeja los mails del circuito
// ════════════════════════════════════════════════════════════════════════════

const SHEET_ID_RG0602     = '1JLIBPFP0I2qFLWvvCzK1vhv8DnJuOKojkJn5okE2QNw';
const HOJA_RESPUESTAS     = 'Respuestas de formulario 1';
const HOJA_HISTORIAL      = 'Historial';
const DIAS_PLAZO_DEFECTO  = 30;
const PREFIJO_SUGERIDO    = '[Sugerido] ';
const PREFIJO_DECLARANTE  = '[Propuesta del declarante] ';
const MODELO_IA           = 'gemini-2.5-flash';   // cambiar si Google lo renombra

// Opción del desplegable del Form → sector como se escribe en la Planilla
const SECTOR_FORM_A_REV05 = {
  'ingenieria': 'Ingeniería', 'obras': 'Obras', 'compras': 'Compras', 'tableros': 'Producción',
  'rrhh': 'RRHH', 'panol mosconi': 'Pañol', 'panol remedios': 'Pañol', 'ventas': 'Comercial',
  'higiene y seguridad': 'SyS', 'administracion': 'Administración', 'sgi': 'SGI',
  'comite gerencial': 'Gerencia General', 'imagen': 'Imagen'
};

// Si el declarante puso "No sé": se deduce el sector por palabras de la descripción
const PALABRAS_SECTOR = [
  ['Ingeniería',     ['proyect', 'ingenier', 'plano', 'unifilar', 'diagrama', 'relevamiento']],
  ['Comercial',      ['cotiz', 'oferta', 'pliego', 'cliente', 'venta', 'presupuesto']],
  ['Compras',        ['compra', 'proveedor', 'nota de pedido', 'orden de compra']],
  ['Obras',          ['obra', 'montaje', 'capataz', 'jefe de obra']],
  ['Producción',     ['tablero', 'taller', 'produccion', 'armado']],
  ['SyS',            ['seguridad', 'epp', 'accidente', 'incidente', 'riesgo electrico']],
  ['Ambiental',      ['ambiental', 'residuo', 'derrame', 'consumo']],
  ['RRHH',           ['capacit', 'personal', 'induccion', 'rrhh', 'perfil de puesto']],
  ['Pañol',          ['panol', 'deposito', 'herramienta', 'stock']],
  ['Administración', ['factura', 'administracion', 'pago', 'cobro']]
];

// Si nadie aceptó ni fue nombrado: responsable de cierre por defecto según el sector (editable)
const RESPONSABLE_POR_SECTOR = {
  'Ingeniería': 'Martin Diamanti', 'Comercial': 'Lisandro Fissolo', 'Gerencia Comercial': 'Lisandro Fissolo',
  'Obras': 'Hernan Giacobbe', 'Compras': 'Daniel Lertora', 'Producción': 'Oscar Schmuth',
  'RRHH': 'Clarisa Piccione', 'Administración': 'Clarisa Piccione', 'SyS': 'Salud y Seguridad',
  'Ambiental': 'Salud y Seguridad', 'SGI': 'Thiago Baira', 'Gerencia General': 'Marcelo Piccione',
  'Dirección': 'Marcelo Piccione', 'Pañol': 'Deposito Esinel'
};

// Columnas de la Planilla (1 = A)
const COL = { F: 6, G: 7, H: 8, I: 9, J: 10, K: 11, L: 12, M: 13, N: 14, O: 15, P: 16, Q: 17, R: 18, S: 19, Z: 26, AA: 27 };

function probarCompletarHallazgos() { completarHallazgosIncompletos(true); }

function instalarActivadorCompletar() {
  const existe = ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'completarHallazgosIncompletos');
  if (existe) { Logger.log('Ya existe el activador de completarHallazgosIncompletos'); return; }
  ScriptApp.newTrigger('completarHallazgosIncompletos').timeBased().everyHours(1).create();
  Logger.log('Activador creado: completarHallazgosIncompletos cada 1 hora');
}

function completarHallazgosIncompletos(soloPrueba) {
  const prueba = soloPrueba === true;
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) { Logger.log('completar: otra ejecución en curso'); return; }
  try {
    const hoja  = getHoja();
    const vals  = hoja.getDataRange().getValues();
    const form  = leerRespuestasForm_();
    const pases = leerPasesHistorial_();
    const proxNum = proximosNumerosAccion_(vals);
    const informe = [];

    for (let i = 1; i < vals.length; i++) {
      const row  = vals[i];
      const tipo = String(row[0] || '').trim();
      const num  = String(row[1] || '').trim();
      if (!tipo || tipo === '-' || !num) continue;
      if (row[COL.R - 1] && String(row[COL.R - 1]).trim() !== '-') continue;      // ya cerrado
      if (notifNorm(row[COL.I - 1]) === 'no') continue;                           // no corresponde acción
      const codigo = tipo + '-' + num;
      const resp = buscarRespuesta_(form, codigo, row[3]);
      if (!resp) continue;                                                          // solo lo que vino del Form

      const vacio = c => { const v = row[c - 1]; return v === '' || v === null || (typeof v === 'string' && !v.trim()); };
      if (![COL.F, COL.G, COL.H, COL.I, COL.J, COL.K, COL.O, COL.P, COL.Q, COL.S, COL.Z].some(vacio)) continue;

      // Datos de base
      const sector = vacio(COL.H) ? sectorDesdeForm_(resp) : String(row[COL.H - 1]).trim();
      const tipoAccion = vacio(COL.J) ? tipoAccionPorHallazgo_(tipo) : String(row[COL.J - 1]).trim().toUpperCase();
      const colAccion = tipoAccion === 'AM' ? COL.N : (tipoAccion === 'AP' ? COL.M : COL.L);
      const responsable = vacio(COL.S) ? responsableDeCierre_(codigo, resp, pases, sector) : String(row[COL.S - 1]).trim();
      const base = resp.fechaPase || new Date();
      const fechaLimite = new Date(base.getFullYear(), base.getMonth(), base.getDate() + DIAS_PLAZO_DEFECTO);

      const necesitaTexto = [COL.F, COL.G, COL.O].some(vacio) || vacio(colAccion);
      const ia = necesitaTexto ? sugerenciaIA_(tipo, resp, sector) : null;
      const txt = textosSugeridos_(tipo, resp, sector, ia);

      const cambios = [];
      const poner = (c, v, etiqueta) => {
        if (!vacio(c) || v === '' || v == null) return;
        cambios.push({ col: c, valor: v, etiqueta: etiqueta });
      };
      poner(COL.F, txt.accionInmediata, 'Acción inmediata');
      poner(COL.G, txt.analisisCausa, 'Análisis de causa');
      poner(COL.H, sector, 'Sector');
      poner(COL.I, 'SI', 'Corresponde acción');
      poner(COL.J, tipoAccion, 'Tipo de acción');
      if (vacio(COL.K)) poner(COL.K, proxNum[tipoAccion] = (proxNum[tipoAccion] || 0) + 1, 'N° de acción');
      poner(colAccion, txt.plan, 'Acción (' + tipoAccion + ')');
      poner(COL.O, txt.evaluacion, 'Cómo se evalúa');
      poner(COL.P, sector, 'Responsable (sector)');
      poner(COL.Q, fechaLimite, 'Fecha de cierre programada');
      poner(COL.S, responsable, 'Responsable de cierre');
      poner(COL.Z, tipoAccion + ' en proceso', 'Estado');
      poner(COL.AA, 'General', 'Categoría');
      if (!cambios.length) continue;

      if (!prueba) cambios.forEach(ch => hoja.getRange(i + 1, ch.col).setValue(ch.valor));
      informe.push({ fila: i + 1, codigo: codigo, cambios: cambios, conIA: !!ia });
    }

    if (!prueba) SpreadsheetApp.flush();
    if (informe.length) mailInformeCompletado_(informe, prueba);
    if (!prueba) { try { ordenarMailsHallazgos(); } catch (e) { Logger.log('ordenarMailsHallazgos: ' + e.message); } }
    Logger.log('completarHallazgosIncompletos' + (prueba ? ' (PRUEBA)' : '') + ': ' + informe.length + ' hallazgos completados');
    return informe;
  } finally {
    lock.releaseLock();
  }
}

// ── Lectura del RG-06-02 ────────────────────────────────────────────────────

function leerRespuestasForm_() {
  const hoja = SpreadsheetApp.openById(SHEET_ID_RG0602).getSheetByName(HOJA_RESPUESTAS);
  const vals = hoja.getDataRange().getValues();
  const enc  = vals[0].map(h => notifNorm(h));
  const col  = (txt, desde) => enc.findIndex((h, j) => j >= (desde || 0) && h.indexOf(txt) !== -1);
  const iInv = col('personas involucradas');
  const idx = {
    marca: 0, email: 1, nombre: 2, desc: 3, tipo: 4, propuesta: 5, sector: 6,
    involucrados: iInv, aceptaron: col('aceptaron'), noCorresponde: col('no corresponde'), pase: col('pase a matriz')
  };
  return vals.slice(1).filter(r => r[0]).map(r => {
    const pase = idx.pase >= 0 ? String(r[idx.pase] || '') : '';
    const m = pase.match(/^\s*([A-Z]+-\d+)\s*·\s*(\d{1,2})\/(\d{1,2})\/(\d{4})/);
    return {
      marca: r[idx.marca] instanceof Date ? r[idx.marca] : null,
      declarante: String(r[idx.nombre] || '').trim(),
      descripcion: String(r[idx.desc] || '').trim(),
      tipo: String(r[idx.tipo] || '').trim(),
      propuesta: String(r[idx.propuesta] || '').trim(),
      sectorForm: String(r[idx.sector] || '').trim(),
      involucrados: idx.involucrados >= 0 ? String(r[idx.involucrados] || '').trim() : '',
      aceptaron: idx.aceptaron >= 0 ? String(r[idx.aceptaron] || '').trim() : '',
      codigoPase: m ? m[1] : '',
      fechaPase: m ? new Date(+m[4], +m[3] - 1, +m[2]) : null
    };
  });
}

// "Pasado a matriz" del Historial: "OBS-84 · Responsable de cierre: Facundo Guerrero"
function leerPasesHistorial_() {
  const out = {};
  try {
    const hoja = SpreadsheetApp.openById(SHEET_ID_RG0602).getSheetByName(HOJA_HISTORIAL);
    if (!hoja) return out;
    hoja.getDataRange().getValues().slice(1).forEach(r => {
      if (notifNorm(r[1]) !== 'pasado a matriz') return;
      const m = String(r[4] || '').match(/([A-Z]+-\d+)\s*·\s*Responsable de cierre:\s*(.+)$/);
      if (m) out[m[1]] = m[2].trim();
    });
  } catch (e) { Logger.log('Historial no disponible: ' + e.message); }
  return out;
}

// Une la fila de la Planilla con su respuesta: por código del pase o por la marca temporal
function buscarRespuesta_(form, codigo, fechaRev05) {
  const porCodigo = form.find(f => f.codigoPase === codigo);
  if (porCodigo) return porCodigo;
  if (fechaRev05 instanceof Date) {
    const t = fechaRev05.getTime();
    return form.find(f => f.marca && Math.abs(f.marca.getTime() - t) < 1000) || null;
  }
  return null;
}

// ── Reglas ──────────────────────────────────────────────────────────────────

function tipoAccionPorHallazgo_(tipo) {
  return tipo === 'OM' ? 'AM' : 'AC';   // criterio usado hasta ahora en la Planilla (RI también va como AC)
}

function sectorDesdeForm_(resp) {
  const sectores = [...new Set(String(resp.sectorForm).split(',')
    .map(s => SECTOR_FORM_A_REV05[notifNorm(s)]).filter(Boolean))];
  if (sectores.length) return sectores.join(', ');
  const texto = notifNorm(resp.descripcion + ' ' + resp.propuesta);
  const hit = PALABRAS_SECTOR.find(([, palabras]) => palabras.some(p => texto.indexOf(p) !== -1));
  return hit ? hit[0] : 'SGI';
}

function responsableDeCierre_(codigo, resp, pases, sector) {
  if (pases[codigo]) return pases[codigo];
  const aceptaron = notifSepararNombres(resp.aceptaron.replace(/\n/g, ','));
  if (aceptaron.length) return [...new Set(aceptaron)].join(' - ');
  const involucrados = notifSepararNombres(resp.involucrados.replace(/\n/g, ','));
  if (involucrados.length) return [...new Set(involucrados)].join(' - ');
  return RESPONSABLE_POR_SECTOR[String(sector).split(',')[0].trim()] || 'Thiago Baira';
}

function textosSugeridos_(tipo, resp, sector, ia) {
  const esMejora = tipo === 'OM';
  const propuesta = resp.propuesta ? PREFIJO_DECLARANTE + resp.propuesta : '';
  const planIA = ia && ia.plan ? PREFIJO_SUGERIDO + ia.plan : '';
  return {
    accionInmediata: esMejora ? 'No aplica (oportunidad de mejora)'
      : PREFIJO_SUGERIDO + (ia && ia.accionInmediata ? ia.accionInmediata
        : 'Contener el desvío en el proyecto u obra afectado y comunicarlo a ' + sector + ' hasta implementar la acción definitiva.'),
    analisisCausa: PREFIJO_SUGERIDO + (ia && ia.analisisCausa ? ia.analisisCausa
      : 'A confirmar por el responsable de cierre junto con Coordinación SGI, a partir de lo declarado: "' + String(resp.descripcion || '').trim() + '"'),
    plan: [propuesta, planIA].filter(Boolean).join(' ') || (PREFIJO_SUGERIDO + 'Definir la acción con el responsable de cierre.'),
    evaluacion: PREFIJO_SUGERIDO + (ia && ia.evaluacion ? ia.evaluacion
      : 'Sin nuevos hallazgos por la misma causa en los 90 días posteriores al cierre.')
  };
}

function corto_(s, n) { s = String(s || '').replace(/\s+/g, ' ').trim(); return s.length > n ? s.substring(0, n) + '…' : s; }

// Próximo N° de acción por tipo (AC, AM, AP) según lo que ya hay en la columna K
function proximosNumerosAccion_(vals) {
  const max = {};
  vals.slice(1).forEach(r => {
    const j = String(r[COL.J - 1] || '').trim().toUpperCase();
    const k = parseInt(r[COL.K - 1], 10);
    if (j && !isNaN(k)) max[j] = Math.max(max[j] || 0, k);
  });
  return max;
}

// ── IA opcional (Gemini) ────────────────────────────────────────────────────

function sugerenciaIA_(tipo, resp, sector) {
  const key = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  if (!key) return null;
  const prompt =
    'Sos el Coordinador del SGI (ISO 9001/14001/45001) de Esinel SRL, empresa de ingeniería eléctrica. ' +
    'Un empleado declaró este hallazgo. Proponé textos breves (máximo 2 oraciones cada uno), en español rioplatense, ' +
    'concretos y basados solo en lo declarado; si algo no se puede saber, decí que se confirma con el responsable.\n' +
    'Tipo: ' + resp.tipo + ' (' + tipo + ')\nSector: ' + sector + '\nDescripción: ' + resp.descripcion +
    '\nPropuesta del declarante: ' + (resp.propuesta || '(ninguna)') + '\n' +
    'Respondé SOLO un JSON con las claves: accionInmediata (contención; si es oportunidad de mejora, "No aplica"), ' +
    'analisisCausa (causa probable), plan (acción definitiva que complemente la propuesta), ' +
    'evaluacion (cómo verificar la eficacia, con un plazo).';
  try {
    const res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + MODELO_IA + ':generateContent?key=' + key, {
      method: 'post', contentType: 'application/json', muteHttpExceptions: true,
      payload: JSON.stringify({ contents: [{ parts: [{ text: prompt }] }],
        generationConfig: { responseMimeType: 'application/json', temperature: 0.2 } })
    });
    if (res.getResponseCode() !== 200) { Logger.log('IA ' + res.getResponseCode() + ': ' + res.getContentText().slice(0, 300)); return null; }
    const out = JSON.parse(JSON.parse(res.getContentText()).candidates[0].content.parts[0].text);
    ['accionInmediata', 'analisisCausa', 'plan', 'evaluacion'].forEach(k => { if (out[k]) out[k] = corto_(out[k], 400); });
    return out;
  } catch (e) {
    Logger.log('IA no disponible: ' + e.message);
    return null;
  }
}

// ── Mail a Coordinación con lo completado ───────────────────────────────────

function mailInformeCompletado_(informe, prueba) {
  const valor = v => v instanceof Date ? formatDateCell(v) : notifEsc(v);
  let html = '<div style="font-family:Arial,sans-serif;font-size:13px;color:#1e293b;max-width:760px">'
    + '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" style="border-collapse:collapse"><tr><td bgcolor="#0f172a" style="background-color:#0f172a;color:#ffffff;padding:20px 24px;border-radius:8px 8px 0 0">'
    + '<h2 style="margin:0;color:#ffffff;font-size:18px">' + (prueba ? 'PRUEBA · ' : '') + 'Hallazgos completados automáticamente</h2>'
    + '<p style="margin:4px 0 0;color:#cbd5e1;font-size:12px">RG-06-01 Rev 05 · ' + formatDateCell(new Date()) + '</p></td></tr></table>'
    + '<div style="border:1px solid #e2e8f0;border-top:none;padding:20px 24px;border-radius:0 0 8px 8px">'
    + '<p>' + (prueba ? '<b>Esto es una prueba: no se escribió nada en la planilla.</b> Así quedarían ' : 'Se completaron ')
    + informe.length + ' hallazgo(s) que venían del Form RG-06-02 con campos vacíos. Solo se llenaron celdas vacías. '
    + 'Revisá los textos marcados [Sugerido] antes de dar por bueno el plan.</p>';
  informe.forEach(h => {
    html += '<h3 style="color:#0284c7;margin:18px 0 6px">' + notifEsc(h.codigo) + ' <span style="font-size:11px;color:#64748b;font-weight:normal">(fila ' + h.fila
      + (h.conIA ? ' · redactado con IA' : '') + ')</span></h3>'
      + '<table style="width:100%;border-collapse:collapse;font-size:12px">'
      + h.cambios.map(c => '<tr><td style="padding:5px 10px;border:1px solid #e2e8f0;background:#f8fafc;width:30%;font-weight:bold;color:#475569">' + c.etiqueta
        + '</td><td style="padding:5px 10px;border:1px solid #e2e8f0;white-space:pre-wrap">' + valor(c.valor) + '</td></tr>').join('')
      + '</table>';
  });
  html += '<p style="margin-top:20px"><a href="https://docs.google.com/spreadsheets/d/' + SHEET_ID_REV05 + '/edit#gid=0" style="display:inline-block;background:#334155;color:#fff;padding:10px 20px;border-radius:6px;text-decoration:none;font-weight:bold">Abrir la planilla RG-06-01</a></p>'
    + '<p style="font-size:11px;color:#64748b">Generado automáticamente por SGI Esinel.</p></div></div>';
  MailApp.sendEmail({
    to: 'coordinacion.sgi@esinel.com.ar',
    subject: (prueba ? '[PRUEBA] ' : '') + '[SGI Esinel] ' + informe.length + ' hallazgo(s) completados automáticamente: ' + informe.map(h => h.codigo).join(', '),
    htmlBody: html,
    name: REMITENTE_ALIAS
  });
}


// ════════════════════════════════════════════════════════════════════════════
// ORDENAR LOS MAILS DE HALLAZGOS EN GMAIL (agregado 04/12/2026)
// ----------------------------------------------------------------------------
// Pone la etiqueta "Hallazgos" a los mails automáticos del circuito (avisos de
// los lunes, eficacia, resumen, notificaciones, "aceptó", "no le corresponde",
// "Fuiste nombrado", recopilación, pruebas, y los formatos viejos "Recordatorio de
// Hallazgo", "Hallazgo: El Indicador…" y "Notificación de Hallazgo") y los saca de la Bandeja de entrada.
// No borra nada: quedan en la etiqueta, sin leer si no los leíste.
// No toca hilos donde respondió otra persona (esos quedan en la Bandeja).
// Corre sola al final de completarHallazgosIncompletos (cada hora).
// La primera vez ejecutala a mano para limpiar lo acumulado.
// ════════════════════════════════════════════════════════════════════════════

const ETIQUETA_HALLAZGOS = 'Hallazgos';
const CONSULTA_MAILS_HALLAZGOS = 'in:inbox from:coordinacion.sgi@esinel.com.ar '
  + '(subject:"SGI Esinel" OR subject:hallazgo OR subject:hallazgos OR subject:"Fuiste nombrado" OR subject:"no le corresponde" OR subject:aceptó)';
const ASUNTO_MAIL_HALLAZGOS = /^\s*(\[PRUEBA\]\s*)*(\[SGI( Esinel)?\]|Notificaci[oó]n de Hallazgo|Recordatorio de Hallazgo|Hallazgo:|¡?Nuevo Hallazgo|¡?Hallazgo Cerrado)/i;
const REMITENTE_SGI = /coordinacion\.?sgi@esinel\.com\.ar/i;

function ordenarMailsHallazgos() {
  const etiqueta = GmailApp.getUserLabelByName(ETIQUETA_HALLAZGOS) || GmailApp.createLabel(ETIQUETA_HALLAZGOS);
  const inicio = Date.now();
  let salteados = 0, movidos = 0;
  while (Date.now() - inicio < 4 * 60 * 1000) {          // margen para el límite de 6 min de Apps Script
    const hilos = GmailApp.search(CONSULTA_MAILS_HALLAZGOS, salteados, 100);
    if (!hilos.length) break;
    const aMover = hilos.filter(h => ASUNTO_MAIL_HALLAZGOS.test(h.getFirstMessageSubject())
      && h.getMessages().every(m => REMITENTE_SGI.test(m.getFrom())));
    if (aMover.length) {
      etiqueta.addToThreads(aMover);
      GmailApp.moveThreadsToArchive(aMover);
      movidos += aMover.length;
    }
    salteados += hilos.length - aMover.length;          // los que no son del circuito quedan en la Bandeja
    if (hilos.length < 100) break;
  }
  Logger.log('ordenarMailsHallazgos: ' + movidos + ' hilos a "' + ETIQUETA_HALLAZGOS + '", ' + salteados + ' dejados en la Bandeja');
  return movidos;
}
