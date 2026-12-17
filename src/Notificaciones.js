// =================================================================
// SISTEMA DE NOTIFICACIONES Y ALERTAS
// =================================================================

const NOMBRE_HOJA_LOGS = 'LOGS_SISTEMA';

/**
 * Registra eventos en hoja de logs
 */
function registrarEvento_(tipo, detalles) {
  try {
    let hojaLogs = SpreadsheetApp.openById(ID_HOJA_DE_CALCULO).getSheetByName(NOMBRE_HOJA_LOGS);
    
    if (!hojaLogs) {
      const libro = SpreadsheetApp.openById(ID_HOJA_DE_CALCULO);
      hojaLogs = libro.insertSheet(NOMBRE_HOJA_LOGS);
      hojaLogs.getRange(1, 1, 1, 6).setValues([[
        'FECHA_HORA', 'TIPO_EVENTO', 'USUARIO', 'ACCION', 'DETALLES', 'RESULTADO'
      ]]);
      hojaLogs.getRange(1, 1, 1, 6).setFontWeight('bold');
    }
    
    const timestamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
    
    hojaLogs.appendRow([
      timestamp,
      tipo,
      detalles.usuario || 'Sistema',
      detalles.accion,
      JSON.stringify(detalles.info || {}),
      detalles.resultado || 'OK'
    ]);
    
  } catch (error) {
    Logger.log(`Error registrando evento: ${error.message}`);
  }
}

/**
 * Notifica eventos críticos al administrador
 */
function notificarEventoCritico_(tipo, detalles) {
  const asunto = `[${tipo}] Alerta - Sistema Actas EPP`;
  let mensaje = '';
  
  switch(tipo) {
    case 'ERROR_CRITICO':
      mensaje = `Error crítico detectado:\n\n${detalles.error}\n\nFila: ${detalles.fila}\nHora: ${new Date()}`;
      break;
    case 'MULTIPLES_ERRORES':
      mensaje = `Se detectaron ${detalles.cantidad} errores en los últimos ${detalles.periodo}.\n\nRevisa el sistema.`;
      break;
    case 'PENDIENTES_CRITICOS':
      mensaje = `${detalles.cantidad} actas llevan más de 72 horas sin firma.\n\nColaboradores: ${detalles.nombres.join(', ')}`;
      break;
  }
  
  GmailApp.sendEmail(EMAIL_ADMIN, asunto, mensaje);
  Logger.log(`✅ Notificación enviada: ${tipo}`);
}

/**
 * Verifica alertas diariamente (configurar trigger)
 */
function verificarAlertas() {
  exigirAcceso_(); // función de mantenimiento: no expuesta a usuarios sin permiso
  const metricas = obtenerMetricasGenerales_();
  
  if (metricas.pendientesMas48h > 5) {
    notificarEventoCritico_('PENDIENTES_CRITICOS', {
      cantidad: metricas.pendientesMas48h,
      nombres: ['Ver sistema para detalle']
    });
  }
  
  if (metricas.errores > 3) {
    notificarEventoCritico_('MULTIPLES_ERRORES', {
      cantidad: metricas.errores,
      periodo: '24 horas'
    });
  }
}

/**
 * Crea trigger para verificación diaria
 */
function configurarTriggerVerificacion() {
  exigirAcceso_(); // función de mantenimiento: no expuesta a usuarios sin permiso
  // Eliminar triggers existentes
  const triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(trigger => {
    if (trigger.getHandlerFunction() === 'verificarAlertas') {
      ScriptApp.deleteTrigger(trigger);
    }
  });
  
  // Crear nuevo trigger
  ScriptApp.newTrigger('verificarAlertas')
    .timeBased()
    .everyDays(1)
    .atHour(9)
    .create();
  
  Logger.log('✅ Trigger de verificación diaria creado');
}
