// ════════════════════════════════════════════════════════════════════
//  GOOGLE APPS SCRIPT — Receptor de leads para Federico Magallanes
//
//  INSTRUCCIONES DE SETUP (5 minutos):
//
//  1. Abrí tu Google Sheet (ID: 1DroDt5T4Y5whQ-v8qavk0kFU6JzAwKmKkjKbHuynLwY)
//  2. Click en "Extensiones" → "Apps Script"
//  3. Borrá el código que hay y pegá TODO este archivo
//  4. Click en "Guardar" (ícono de disquete o Ctrl+S)
//  5. Click en "Implementar" → "Nueva implementación"
//  6. En "Tipo": elegí "Aplicación web"
//  7. En "Ejecutar como": elegí "Yo" (tu cuenta de Google)
//  8. En "Quién tiene acceso": elegí "Cualquier persona"
//  9. Click en "Implementar" → Copiá la URL que aparece
//  10. Pegá esa URL en index.html en CONFIG.APPS_SCRIPT_URL
//  11. ¡Listo! Los leads se guardan solos en tu Sheet
// ════════════════════════════════════════════════════════════════════

const SHEET_ID = '1DroDt5T4Y5whQ-v8qavk0kFU6JzAwKmKkjKbHuynLwY';
const SHEET_NAME = 'Leads';
const NOTIFICATION_EMAIL = 'isabellamagallanespesce@gmail.com';

// Columnas del Sheet (en orden)
const COLUMNS = [
  'Fecha y Hora',
  'Nombre',
  'Email',
  'Teléfono',
  'Negocio',
  'Tipo de Negocio',
  'Servicio Buscado',
  'Presupuesto',
  'Mensaje',
  'Score LLM (1-10)',
  'Nivel Lead',
  'Acción Recomendada',
  'Notas del LLM',
  'User Agent',
  'Timestamp ISO',
];

// ─────────────────────────────────────────────────────────
//  doPost: recibe los datos del formulario
// ─────────────────────────────────────────────────────────
function doPost(e) {
  try {
    // Parsear el JSON recibido
    var data = JSON.parse(e.postData.contents);

    // Abrir el Sheet
    var ss = SpreadsheetApp.openById(SHEET_ID);
    var sheet = ss.getSheetByName(SHEET_NAME);

    // Si la hoja no existe, crearla
    if (!sheet) {
      sheet = ss.insertSheet(SHEET_NAME);
    }

    // Si está vacía, agregar encabezados
    if (sheet.getLastRow() === 0) {
      var headerRow = sheet.getRange(1, 1, 1, COLUMNS.length);
      headerRow.setValues([COLUMNS]);
      headerRow.setFontWeight('bold');
      headerRow.setBackground('#0D1117');
      headerRow.setFontColor('#FFFFFF');
      sheet.setFrozenRows(1);
    }

    // Armar la fila de datos
    var now = new Date();
    var fechaFormateada = Utilities.formatDate(now, 'America/Argentina/Salta', 'dd/MM/yyyy HH:mm');

    var row = [
      fechaFormateada,
      data.nombre      || '',
      data.email       || '',
      data.telefono    || '',
      data.negocio     || '',
      data.tipoNegocio || '',
      data.servicio    || '',
      data.presupuesto || '',
      data.mensaje     || '',
      data.score       || '',
      data.nivel       || '',
      data.accion      || '',
      data.notas       || '',
      data.userAgent   || '',
      data.timestamp   || now.toISOString(),
    ];

    // Insertar fila
    sheet.appendRow(row);

    // Colorear según nivel del lead
    var lastRow = sheet.getLastRow();
    var nivelCell = sheet.getRange(lastRow, 11); // columna "Nivel Lead"
    var nivel = (data.nivel || '').toLowerCase();

    if (nivel === 'hot') {
      sheet.getRange(lastRow, 1, 1, COLUMNS.length).setBackground('#FFE5E5');
      nivelCell.setFontColor('#CC0000').setFontWeight('bold');
    } else if (nivel === 'warm') {
      sheet.getRange(lastRow, 1, 1, COLUMNS.length).setBackground('#FFF9E5');
      nivelCell.setFontColor('#CC7700').setFontWeight('bold');
    } else if (nivel === 'cold') {
      sheet.getRange(lastRow, 1, 1, COLUMNS.length).setBackground('#E8F4FF');
      nivelCell.setFontColor('#0066CC');
    }

    // Ajustar ancho de columnas automáticamente
    sheet.autoResizeColumns(1, COLUMNS.length);

    // Enviar email de notificación
    try {
      var scoreText = data.score ? `${data.score}/10` : 'Sin score';
      var nivelEmoji = nivel === 'hot' ? '🔥' : nivel === 'warm' ? '🌡️' : nivel === 'cold' ? '🧊' : '📋';
      var nivelUpper = (data.nivel || 'NUEVO').toUpperCase();

      var emailSubject = `${nivelEmoji} Lead ${nivelUpper} [${scoreText}] — ${data.negocio || 'Negocio nuevo'}`;

      var emailBody = `
━━━━━━━━━━━━━━━━━━━━━━━━━━━
NUEVO LEAD — FedePubli Landing
━━━━━━━━━━━━━━━━━━━━━━━━━━━

📅 Fecha:      ${fechaFormateada}
${nivelEmoji} Nivel:      ${nivelUpper} (Score: ${scoreText})

👤 DATOS DEL LEAD
────────────────
Nombre:       ${data.nombre || '-'}
Email:        ${data.email || '-'}
WhatsApp:     ${data.telefono || '-'}
Negocio:      ${data.negocio || '-'}
Tipo:         ${data.tipoNegocio || '-'}

💼 CONSULTA
────────────────
Servicio:     ${data.servicio || '-'}
Presupuesto:  ${data.presupuesto || 'No especificó'}
Mensaje:      ${data.mensaje || 'No dejó mensaje'}

🤖 ANÁLISIS LLM (${CONFIG_MODEL()})
────────────────
Acción:       ${data.accion || '-'}
Notas:        ${data.notas || '-'}

━━━━━━━━━━━━━━━━━━━━━━━━━━━
→ Ver todos los leads: https://docs.google.com/spreadsheets/d/${SHEET_ID}
→ Responder por WhatsApp: https://wa.me/${(data.telefono || '').replace(/\D/g, '')}
━━━━━━━━━━━━━━━━━━━━━━━━━━━
      `.trim();

      GmailApp.sendEmail(NOTIFICATION_EMAIL, emailSubject, emailBody);
    } catch (emailErr) {
      Logger.log('Error enviando email: ' + emailErr.toString());
      // El email falló pero el lead igual se guardó ✓
    }

    return ContentService
      .createTextOutput(JSON.stringify({ status: 'success', message: 'Lead guardado correctamente' }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    Logger.log('Error en doPost: ' + err.toString());
    return ContentService
      .createTextOutput(JSON.stringify({ status: 'error', message: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// ─────────────────────────────────────────────────────────
//  doGet: health check (para verificar que el deploy funciona)
// ─────────────────────────────────────────────────────────
function doGet(e) {
  return ContentService
    .createTextOutput(JSON.stringify({
      status: 'ok',
      message: 'FedePubli Apps Script activo ✓',
      sheet: SHEET_ID,
      timestamp: new Date().toISOString(),
    }))
    .setMimeType(ContentService.MimeType.JSON);
}

// Helper para logging del modelo
function CONFIG_MODEL() {
  return 'google/gemini-flash-1.5';
}

// ─────────────────────────────────────────────────────────
//  TEST: Ejecutá esta función manualmente para probar
// ─────────────────────────────────────────────────────────
function testInsert() {
  var mockData = {
    nombre:      'Juan García (TEST)',
    email:       'juan@test.com',
    telefono:    '+54 9 387 000-0000',
    negocio:     'Panadería El Trigo',
    tipoNegocio: 'Comercio',
    servicio:    'Chatbot WhatsApp IA',
    presupuesto: '$300.000 - $400.000',
    mensaje:     'Quiero automatizar las consultas de mi panadería',
    score:       8,
    nivel:       'hot',
    accion:      'Llamar hoy mismo y cerrar',
    notas:       'Lead de alta calidad, presupuesto adecuado y necesidad clara',
    userAgent:   'Test Manual',
    timestamp:   new Date().toISOString(),
  };

  var fakeEvent = { postData: { contents: JSON.stringify(mockData) } };
  var result = doPost(fakeEvent);
  Logger.log(result.getContent());
}
