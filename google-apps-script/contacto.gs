/**
 * Formulario de contacto de la landing de Cornerstone Energy Capital.
 * Recibe los mensajes del formulario y los envía por correo desde la cuenta
 * de Google Workspace que publica este script. Opcionalmente los guarda en una hoja.
 *
 * 1. Cambia DESTINO por el correo que debe recibir las consultas.
 * 2. (Opcional) Pega en HOJA_ID el ID de una Google Sheet para llevar un registro.
 * 3. Implementar → Nueva implementación → Aplicación web
 *    Ejecutar como: Yo · Quién tiene acceso: Cualquier usuario.
 * 4. Copia la URL que termina en /exec y pégala en data-endpoint del formulario.
 */
const DESTINO = 'consulting@cnecholding.com';
const HOJA_ID = '';

function doPost(e) {
  const p = (e && e.parameter) || {};
  if (p.website) return salida_('ok'); // campo trampa: lo llenan solo los bots
  if (!p.name || !/^\S+@\S+\.\S+$/.test(p.mail || '')) return salida_('error');

  const campos = [
    ['Nombre', p.name], ['Institución', p.org], ['Correo', p.mail],
    ['Tipo de inversionista', p.kind], ['Interés', p.type],
    ['Idioma de la página', p.lang], ['Mensaje', p.msg]
  ];
  const cuerpo = campos.map(([k, v]) => k + ': ' + (v || '-')).join('\n');

  MailApp.sendEmail({
    to: DESTINO,
    replyTo: p.mail,
    name: 'Web Cornerstone Energy Capital',
    subject: 'Nueva consulta web: ' + p.name + (p.org ? ' (' + p.org + ')' : ''),
    body: cuerpo
  });

  if (HOJA_ID) {
    SpreadsheetApp.openById(HOJA_ID).getSheets()[0]
      .appendRow([new Date()].concat(campos.map(c => c[1] || '')));
  }
  return salida_('ok');
}

function salida_(t) {
  return ContentService.createTextOutput(t).setMimeType(ContentService.MimeType.TEXT);
}
