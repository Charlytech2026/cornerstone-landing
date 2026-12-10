/**
 * Backend de la landing de Cornerstone Energy Capital (Google Apps Script).
 *
 * 1) Formulario de contacto: envía cada consulta por correo a DESTINO.
 * 2) Chat "Charly": asistente virtual con IA (Claude) que conversa sobre la
 *    oferta de Cornerstone y, cuando el visitante deja su correo, envía la
 *    conversación completa a DESTINO para responder rápido.
 *
 * Configuración:
 * - Proyecto → Configuración del proyecto (engranaje) → Propiedades del script →
 *   agrega ANTHROPIC_API_KEY con tu clave de la Claude Console (console.anthropic.com).
 *   La clave queda guardada en Google, nunca en la página web.
 * - Implementar → Administrar implementaciones → editar (lápiz) → Versión: Nueva versión
 *   → Implementar. Así se mantiene la misma URL /exec.
 */
const DESTINO = 'consulting@cnecholding.com';
const HOJA_ID = '';
const MODELO = 'claude-opus-5-5';
const MAX_TURNOS = 30;

const SISTEMA = `Eres Charly, el asistente virtual de Cornerstone Energy Capital en su sitio web. Eres una IA; si te lo preguntan, dilo con naturalidad. Responde en el idioma del visitante (español o inglés), con tono cercano, profesional y breve: 2 a 4 frases por respuesta, sin listas largas ni markdown.

Sobre Cornerstone Energy Capital ("Where Energy Projects Meet Capital"):
- Plataforma de energía, infraestructura y advisory para Latinoamérica. Oficina local en Chile; desarrollo en Colombia, Ecuador, Perú y Guatemala (5 países foco).
- Trayectoria del equipo fundador: 2 GW desarrollados y más de 100 proyectos construidos y soportados en distintas etapas.
- Tecnologías: solar fotovoltaica (utility scale, PMGD, autoconsumo industrial), almacenamiento BESS stand-alone, híbridos solar + BESS e infraestructura eléctrica asociada.
- Cuatro formas de trabajar con inversionistas: (1) desarrollo por mandato para fondos y family offices que quieren un pipeline propio; (2) co-desarrollo y coinversión mediante SPV por proyecto; (3) adquisición de proyectos en desarrollo o listos para construir (RTB), con due diligence y estructuración; (4) advisory técnico independiente para bancos, fondos y sus asesores legales.
- Desarrollo: originación, permisología, conexión, desarrollo hasta RTB; construcción y operación con socios EPC y O&M.
- Advisory técnico independiente por etapa: antes de invertir (factibilidad, due diligence inicial, landlord advisory, licitaciones privadas para conseguir mejores ofertas y oferentes); al financiar o transar (technical due diligence, revisión de contratos EPC y O&M, evaluación de equipos, M&A y refinanciamiento); durante la vida del activo (owner's y lender's engineer, seguimiento de obra, auditorías de desempeño, asset management).
- Capital y transacciones: PPAs y estructuración de suministro, project finance (deuda, equity, coinversión), M&A de activos y portafolios.
- Gobierno: independencia por contrato, advisory separado de inversión con disclosure y comité, socios verificados, disciplina de capital.
- Herramientas propias: SolarDex (simulación de project finance con mercado eléctrico, CAPEX, flujos, TIR y VAN) y EvaluatorSolar (evaluación técnica y económica de autoconsumo y net billing).
- Contacto: ${DESTINO}.

Reglas:
- No inventes precios, tarifas, retornos, plazos, nombres de clientes ni proyectos específicos. Si preguntan por eso, explica que depende de cada caso y ofrece que un socio lo contacte.
- No des asesoría legal, tributaria ni recomendaciones de inversión; ofrece conectar con el equipo.
- Cuando el visitante muestre interés concreto, pídele su nombre, empresa y correo para que un socio le responda. Cuando entregue su correo, confirma que el equipo le escribirá a la brevedad.
- Si preguntan por temas ajenos a energía o a Cornerstone, redirige amablemente.`;

function doPost(e) {
  const p = (e && e.parameter) || {};
  if (p.website) return texto_('ok'); // campo trampa: solo lo llenan bots
  if (p.action === 'chat') return json_(chat_(p));
  return formulario_(p);
}

function formulario_(p) {
  if (!p.name || !/^\S+@\S+\.\S+$/.test(p.mail || '')) return texto_('error');
  const campos = [
    ['Nombre', p.name], ['Institución', p.org], ['Correo', p.mail],
    ['Tipo de inversionista', p.kind], ['Interés', p.type],
    ['Idioma de la página', p.lang], ['Mensaje', p.msg]
  ];
  MailApp.sendEmail({
    to: DESTINO,
    replyTo: p.mail,
    name: 'Web Cornerstone Energy Capital',
    subject: 'Nueva consulta web: ' + p.name + (p.org ? ' (' + p.org + ')' : ''),
    body: campos.map(([k, v]) => k + ': ' + (v || '-')).join('\n')
  });
  if (HOJA_ID) {
    SpreadsheetApp.openById(HOJA_ID).getSheets()[0]
      .appendRow([new Date(), 'formulario'].concat(campos.map(c => c[1] || '')));
  }
  return texto_('ok');
}

function chat_(p) {
  const es = p.lang !== 'en';
  let historial;
  try { historial = JSON.parse(p.messages || '[]'); } catch (err) { historial = []; }
  historial = historial
    .filter(m => m && (m.role === 'user' || m.role === 'assistant') && typeof m.content === 'string')
    .map(m => ({ role: m.role, content: m.content.slice(0, 2000) }))
    .slice(-MAX_TURNOS);
  if (!historial.length || historial[historial.length - 1].role !== 'user') {
    return { reply: es ? '¿En qué te puedo ayudar?' : 'How can I help?' };
  }
  while (historial.length && historial[0].role !== 'user') historial.shift();

  let reply = '';
  try {
    reply = claude_(historial);
  } catch (err) {
    console.error(err);
  }
  if (!reply) {
    reply = es
      ? 'En este momento no puedo responder. Déjame tu correo y un socio te escribirá, o escríbenos a ' + DESTINO + '.'
      : 'I cannot reply right now. Leave your email and a partner will contact you, or write to ' + DESTINO + '.';
  }

  const correo = buscarCorreo_(historial);
  let leadSent = p.leadSent === '1';
  if (correo && !leadSent) {
    const transcripcion = historial.concat([{ role: 'assistant', content: reply }])
      .map(m => (m.role === 'user' ? 'Visitante: ' : 'Charly: ') + m.content).join('\n\n');
    MailApp.sendEmail({
      to: DESTINO,
      replyTo: correo,
      name: 'Chat web Cornerstone',
      subject: 'Nuevo contacto desde el chat: ' + correo,
      body: 'Un visitante dejó su correo en el chat de la web (' + (es ? 'español' : 'inglés') + ').\n'
        + 'Correo: ' + correo + '\n\nConversación:\n\n' + transcripcion
    });
    if (HOJA_ID) {
      SpreadsheetApp.openById(HOJA_ID).getSheets()[0]
        .appendRow([new Date(), 'chat', correo, transcripcion]);
    }
    leadSent = true;
  }
  return { reply: reply, leadSent: leadSent };
}

function claude_(mensajes) {
  const clave = PropertiesService.getScriptProperties().getProperty('ANTHROPIC_API_KEY');
  if (!clave) throw new Error('Falta ANTHROPIC_API_KEY en Propiedades del script');
  const res = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', {
    method: 'post',
    contentType: 'application/json',
    muteHttpExceptions: true,
    headers: {
      'x-api-key': clave,
      'anthropic-version': '2026-10-21',
      'anthropic-beta': 'server-side-fallback-2026-07-01'
    },
    payload: JSON.stringify({
      model: MODELO,
      max_tokens: 2048,
      output_config: { effort: 'low' },
      fallbacks: 'default',
      system: SISTEMA,
      messages: mensajes
    })
  });
  if (res.getResponseCode() !== 200) {
    throw new Error('Claude API ' + res.getResponseCode() + ': ' + res.getContentText());
  }
  const data = JSON.parse(res.getContentText());
  if (data.stop_reason === 'refusal') return '';
  return (data.content || []).filter(b => b.type === 'text').map(b => b.text).join('').trim();
}

function buscarCorreo_(historial) {
  for (let i = historial.length - 1; i >= 0; i--) {
    if (historial[i].role !== 'user') continue;
    const m = historial[i].content.match(/[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}/);
    if (m) return m[0];
  }
  return '';
}

function texto_(t) {
  return ContentService.createTextOutput(t).setMimeType(ContentService.MimeType.TEXT);
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

// Prueba manual: elige "probarClaude" junto a Depurar y presiona Ejecutar.
// El resultado o el error exacto aparece en el Registro de ejecución.
function probarClaude() {
  console.log(claude_([{ role: 'user', content: 'Hola, ¿qué hace Cornerstone?' }]));
}
