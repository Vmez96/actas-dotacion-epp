// =================================================================
// ARCHIVO: Admin.gs
// FUNCIONES ADMINISTRATIVAS PARA GESTIÓN DEL SISTEMA
// =================================================================

/**
 * FUNCIÓN AUTOMÁTICA: Crea el menú personalizado al abrir el documento
 * Se ejecuta automáticamente cada vez que se abre la hoja
 */
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  
  ui.createMenu('🔧 Gestión Actas EPP')
    // --- INFORMACIÓN Y MONITOREO ---
    .addItem('📊 Ver estadísticas del sistema', 'mostrarEstadisticas')
    .addItem('📋 Ver estado de triggers', 'mostrarEstadoTriggers')
    .addItem('🔍 Verificar integridad de datos', 'verificarIntegridad')
    .addSeparator()
    
    // --- ACCIONES SOBRE REGISTROS ---
    .addItem('📧 Reenviar correo de firma (fila seleccionada)', 'reenviarFirmaSeleccionada')
    .addItem('🔄 Reiniciar documento con error', 'reiniciarDocumentoError')
    .addItem('🪪 Reintentar registro con error de cédula', 'reintentarRegistroCedulaNoEncontrada')
    .addItem('📝 Marcar como firmado manualmente', 'marcarFirmadoManual')
    .addSeparator()
    
    // --- BÚSQUEDA Y FILTROS ---
    .addItem('🔎 Buscar por cédula', 'buscarPorCedula')
    .addItem('⚠️ Ver pendientes antiguos (+48h)', 'verPendientesAntiguos')
    .addItem('❌ Ver documentos con error', 'verDocumentosConError')
    .addSeparator()
    
    // --- REPORTES ---
    .addItem('📄 Generar reporte de firmas', 'generarReporteManual')
    .addItem('📤 Enviar reporte al admin', 'enviarReporteAlAdmin')
    .addSeparator()
    
    // --- MANTENIMIENTO ---
    .addItem('🧹 Limpiar logs antiguos (opcional)', 'limpiarLogsAntiguos')
    .addItem('🔄 Actualizar caché de BD', 'invalidarCacheBD')
    .addToUi();
  
  Logger.log('✅ Menú administrativo cargado');
}

// =================================================================
// --- ESTADÍSTICAS Y MONITOREO ---
// =================================================================

/**
 * Obtiene métricas generales del sistema
 */
function obtenerMetricasGenerales_() {
  const hoja = SpreadsheetApp.openById(ID_HOJA_DE_CALCULO).getSheetByName(NOMBRE_HOJA_RESPUESTAS);
  const data = hoja.getDataRange().getValues();
  const headers = data[0];
  
  const colEstado = headers.indexOf('ESTADO_APROBACION');
  const colFechaEnvio = headers.indexOf('Marca temporal');
  const colEmpresa = headers.indexOf('EMPRESA_COLABORADOR');
  
  let pendientes = 0;
  let firmados = 0;
  let errores = 0;
  let pendientesMas24h = 0;
  let pendientesMas48h = 0;
  let pendientesMas72h = 0;
  
  const empresas = new Set();
  const ahora = new Date().getTime();
  
  for (let i = 1; i < data.length; i++) {
    const estado = data[i][colEstado];
    const empresa = data[i][colEmpresa];
    
    if (empresa) empresas.add(empresa);
    
    if (estado && estado.startsWith('Firmado')) {
      firmados++;
    } else if (estado === 'Pendiente de Firma') {
      pendientes++;
      
      const fechaEnvio = new Date(data[i][colFechaEnvio]).getTime();
      const horasTranscurridas = (ahora - fechaEnvio) / (1000 * 60 * 60);
      
      if (horasTranscurridas > 72) pendientesMas72h++;
      else if (horasTranscurridas > 48) pendientesMas48h++;
      else if (horasTranscurridas > 24) pendientesMas24h++;
      
    } else if (estado && estado.startsWith('ERROR')) {
      errores++;
    }
  }
  
  return {
    total: data.length - 1,
    pendientes: pendientes,
    firmados: firmados,
    errores: errores,
    pendientesMas24h: pendientesMas24h,
    pendientesMas48h: pendientesMas48h,
    pendientesMas72h: pendientesMas72h,
    tasaFirma: ((firmados / (data.length - 1)) * 100).toFixed(1),
    empresas: empresas.size
  };
}

/**
 * Muestra estadísticas en un diálogo
 */
function mostrarEstadisticas() {
  exigirAcceso_(); // función de mantenimiento: no expuesta a usuarios sin permiso
  const metricas = obtenerMetricasGenerales_();
  
  const mensaje = `
╔══════════════════════════════════╗
║  ESTADÍSTICAS DEL SISTEMA        ║
╚══════════════════════════════════╝

📊 RESUMEN GENERAL
━━━━━━━━━━━━━━━━━━━━━━━━━━━━
Total de actas: ${metricas.total}
Empresas activas: ${metricas.empresas}

✅ FIRMADAS: ${metricas.firmados} (${metricas.tasaFirma}%)
⏳ PENDIENTES: ${metricas.pendientes}

⚠️ ALERTAS DE PENDIENTES
━━━━━━━━━━━━━━━━━━━━━━━━━━━━
  • +24h: ${metricas.pendientesMas24h}
  • +48h: ${metricas.pendientesMas48h} ⚠️
  • +72h: ${metricas.pendientesMas72h} 🔴

❌ CON ERRORES: ${metricas.errores}

━━━━━━━━━━━━━━━━━━━━━━━━━━━━
Última actualización: 
${new Date().toLocaleString('es-CO', {
  dateStyle: 'full',
  timeStyle: 'short'
})}
  `;
  
  SpreadsheetApp.getUi().alert('Estadísticas del Sistema', mensaje, SpreadsheetApp.getUi().ButtonSet.OK);
  
  Logger.log('📊 Estadísticas mostradas al administrador');
}

/**
 * Muestra el estado de los triggers activos
 */
function mostrarEstadoTriggers() {
  exigirAcceso_(); // función de mantenimiento: no expuesta a usuarios sin permiso
  const triggers = ScriptApp.getProjectTriggers();
  
  if (triggers.length === 0) {
    SpreadsheetApp.getUi().alert('⚠️ No hay triggers activos', 
      'No se encontraron activadores configurados.\n\nDebería haber al menos:\n• Trigger de formulario\n• Trigger de recordatorios', 
      SpreadsheetApp.getUi().ButtonSet.OK);
    return;
  }
  
  let mensaje = `TRIGGERS ACTIVOS (${triggers.length}):\n\n`;
  
  triggers.forEach((trigger, index) => {
    const funcion = trigger.getHandlerFunction();
    const tipo = trigger.getEventType().toString();
    
    mensaje += `${index + 1}. ${funcion}\n`;
    mensaje += `   Tipo: ${tipo}\n`;
    
    if (tipo.includes('CLOCK')) {
      mensaje += `   ⏰ Programado\n`;
    } else if (tipo.includes('FORM')) {
      mensaje += `   📝 Al enviar formulario\n`;
    }
    mensaje += '\n';
  });
  
  SpreadsheetApp.getUi().alert('Estado de Triggers', mensaje, SpreadsheetApp.getUi().ButtonSet.OK);
}

// =================================================================
// --- ACCIONES SOBRE REGISTROS ---
// =================================================================

/**
 * Reenvía el correo de firma para la fila seleccionada
 */
function reenviarFirmaSeleccionada() {
  exigirAcceso_(); // función de mantenimiento: no expuesta a usuarios sin permiso
  const ui = SpreadsheetApp.getUi();
  const hoja = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const filaActiva = hoja.getActiveRange().getRow();
  
  if (filaActiva < 2) {
    ui.alert('❌ Error', 'Selecciona una fila válida con datos (no el encabezado).', ui.ButtonSet.OK);
    return;
  }
  
  const data = hoja.getRange(filaActiva, 1, 1, hoja.getLastColumn()).getValues()[0];
  const headers = hoja.getRange(1, 1, 1, hoja.getLastColumn()).getValues()[0];
  
  const colMap = {
    id: headers.indexOf('ID_APROBACION'),
    nombre: headers.indexOf('NOMBRE_COLABORADOR'),
    email: headers.indexOf('E_MAIL_COLABORADOR'),
    estado: headers.indexOf('ESTADO_APROBACION')
  };
  
  const id = data[colMap.id];
  const nombre = data[colMap.nombre];
  const email = data[colMap.email];
  const estado = data[colMap.estado];
  
  // Validaciones
  if (!email) {
    ui.alert('❌ Error', 'No se encontró email del colaborador en esta fila.', ui.ButtonSet.OK);
    return;
  }
  
  if (estado && estado.startsWith('Firmado')) {
    const respuesta = ui.alert('⚠️ Advertencia', 
      'Este documento ya está marcado como firmado.\n\n¿Deseas reenviar el correo de todas formas?', 
      ui.ButtonSet.YES_NO);
    
    if (respuesta !== ui.Button.YES) {
      return;
    }
  }
  
  if (!id) {
    ui.alert('❌ Error', 'No se encontró ID_APROBACION en esta fila.\n\nEs posible que el documento no se haya generado correctamente.', ui.ButtonSet.OK);
    return;
  }
  
  try {
    enviarCorreoFirma_(email, nombre, id);
    ui.alert('✅ Correo reenviado', `Correo enviado exitosamente a:\n\n📧 ${email}\n👤 ${nombre}\n🆔 ${id}`, ui.ButtonSet.OK);
    
    Logger.log(`✅ Correo reenviado manualmente a ${email} (Fila ${filaActiva})`);
  } catch (error) {
    ui.alert('❌ Error al enviar', `No se pudo enviar el correo:\n\n${error.message}`, ui.ButtonSet.OK);
    Logger.log(`❌ Error reenviando correo: ${error.message}`);
  }
}

/**
 * Marca un documento como firmado manualmente (con confirmación)
 */
function marcarFirmadoManual() {
  exigirAcceso_(); // función de mantenimiento: no expuesta a usuarios sin permiso
  const ui = SpreadsheetApp.getUi();
  const hoja = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const filaActiva = hoja.getActiveRange().getRow();
  
  if (filaActiva < 2) {
    ui.alert('❌ Error', 'Selecciona una fila válida con datos.', ui.ButtonSet.OK);
    return;
  }
  
  const respuesta = ui.alert('⚠️ Confirmación requerida', 
    '¿Estás seguro de marcar este documento como FIRMADO MANUALMENTE?\n\nEsta acción NO puede deshacerse automáticamente.', 
    ui.ButtonSet.YES_NO);
  
  if (respuesta !== ui.Button.YES) {
    return;
  }
  
  const headers = hoja.getRange(1, 1, 1, hoja.getLastColumn()).getValues()[0];
  const colEstado = headers.indexOf('ESTADO_APROBACION');
  const colFechaFirma = headers.indexOf('FECHA_FIRMA');
  
  const fechaActual = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
  
  hoja.getRange(filaActiva, colEstado + 1).setValue(`Firmado Manualmente el ${fechaActual}`);
  
  if (colFechaFirma !== -1) {
    hoja.getRange(filaActiva, colFechaFirma + 1).setValue(fechaActual);
  }
  
  ui.alert('✅ Documento marcado', 'El documento ha sido marcado como firmado manualmente.', ui.ButtonSet.OK);
  
  Logger.log(`✅ Documento marcado manualmente como firmado (Fila ${filaActiva})`);
}

/**
 * ✅ Reinicia un documento con error desde la fila seleccionada
 * Detecta automáticamente si hay una o varias filas seleccionadas
 */
function reiniciarDocumentoError() {
  exigirAcceso_(); // función de mantenimiento: no expuesta a usuarios sin permiso
  const ui = SpreadsheetApp.getUi();
  const hoja = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const rangoSeleccionado = hoja.getActiveRange();
  
  const filaInicio = rangoSeleccionado.getRow();
  const numFilas = rangoSeleccionado.getNumRows();
  
  // Validación: no incluir encabezado
  if (filaInicio === 1) {
    ui.alert('❌ Error', 'No puedes incluir la fila de encabezados.\n\nSelecciona solo filas con datos (desde la fila 2 en adelante).', ui.ButtonSet.OK);
    return;
  }
  
  // Si solo hay una fila seleccionada
  if (numFilas === 1) {
    regenerarDocumentoIndividual_(filaInicio);
    return;
  }
  
  // Si hay múltiples filas seleccionadas
  const respuesta = ui.alert('🔄 Regeneración en lote', 
    `Has seleccionado ${numFilas} filas (${filaInicio} a ${filaInicio + numFilas - 1}).\n\n¿Deseas regenerar TODOS estos documentos?\n\n⚠️ Esto puede tomar varios minutos.`, 
    ui.ButtonSet.YES_NO);
  
  if (respuesta !== ui.Button.YES) {
    return;
  }
  
  regenerarDocumentosEnLote_(filaInicio, numFilas);
}


/**
 * ✅ Regenera un documento individual
 */
function regenerarDocumentoIndividual_(filaActiva) {
  const ui = SpreadsheetApp.getUi();
  const hoja = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  
  const headers = hoja.getRange(1, 1, 1, hoja.getLastColumn()).getValues()[0];
  const data = hoja.getRange(filaActiva, 1, 1, hoja.getLastColumn()).getValues()[0];
  
  const colMap = {
    estado: headers.indexOf('ESTADO_APROBACION'),
    nombre: headers.indexOf('NOMBRE_COLABORADOR'),
    cedula: headers.indexOf('CEDULA_COLABORADOR'),
    email: headers.indexOf('E_MAIL_COLABORADOR'),
    empresa: headers.indexOf('EMPRESA_COLABORADOR'),
    sede: headers.indexOf('SEDE_COLABORADOR')
  };
  
  const estadoActual = data[colMap.estado];
  const nombreColaborador = data[colMap.nombre];
  
  // Verificar que sea un error
  if (!estadoActual || !estadoActual.toString().startsWith('ERROR')) {
    const respuesta = ui.alert('⚠️ Advertencia', 
      `Esta fila no tiene un estado de ERROR.\n\nEstado actual: "${estadoActual || 'Sin estado'}"\n\n¿Deseas regenerar el documento de todas formas?`, 
      ui.ButtonSet.YES_NO);
    
    if (respuesta !== ui.Button.YES) {
      return;
    }
  }
  
  // Validar datos mínimos requeridos
  const erroresValidacion = validarDatosRequeridos_(data, colMap, headers);
  
  if (erroresValidacion.length > 0) {
    ui.alert('❌ Datos incompletos', 
      `No se puede regenerar el documento porque faltan datos requeridos:\n\n${erroresValidacion.join('\n')}\n\nCompleta estos datos antes de reintentar.`, 
      ui.ButtonSet.OK);
    return;
  }
  
  // Confirmación final
  const respuesta = ui.alert('🔄 Reiniciar generación de documento', 
    `¿Deseas reintentar la generación del documento para:\n\n👤 ${nombreColaborador}\n📋 Fila ${filaActiva}\n\nEsto intentará crear el documento desde cero y enviará el correo de firma.`, 
    ui.ButtonSet.YES_NO);
  
  if (respuesta !== ui.Button.YES) {
    return;
  }
  
  // Mostrar mensaje de procesamiento
  ui.alert('⏳ Procesando...', 'Esto puede tomar unos segundos. Por favor espera.', ui.ButtonSet.OK);
  
  const resultado = procesarRegeneracion_(filaActiva, headers, data, hoja, colMap);
  
  if (resultado.exito) {
    ui.alert('✅ Documento regenerado', 
      `El documento ha sido regenerado exitosamente.\n\n👤 ${nombreColaborador}\n📄 Revisa la columna URL_DOCUMENTO_CREADO\n📧 El correo de firma fue enviado a ${data[colMap.email]}`, 
      ui.ButtonSet.OK);
  } else {
    ui.alert('❌ Error al regenerar', 
      `No se pudo regenerar el documento:\n\n${resultado.error}\n\nRevisa los logs para más detalles o contacta al administrador.`, 
      ui.ButtonSet.OK);
  }
}


/**
 * ✅ Regenera múltiples documentos en lote
 */
function regenerarDocumentosEnLote_(filaInicio, numFilas) {
  const ui = SpreadsheetApp.getUi();
  const hoja = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  
  const headers = hoja.getRange(1, 1, 1, hoja.getLastColumn()).getValues()[0];
  const dataRango = hoja.getRange(filaInicio, 1, numFilas, hoja.getLastColumn()).getValues();
  
  const colMap = {
    estado: headers.indexOf('ESTADO_APROBACION'),
    nombre: headers.indexOf('NOMBRE_COLABORADOR'),
    cedula: headers.indexOf('CEDULA_COLABORADOR'),
    email: headers.indexOf('E_MAIL_COLABORADOR'),
    empresa: headers.indexOf('EMPRESA_COLABORADOR'),
    sede: headers.indexOf('SEDE_COLABORADOR')
  };
  
  // Procesar cada fila
  const resultados = {
    exitosos: [],
    omitidos: [],
    fallidos: []
  };
  
  // Mostrar mensaje inicial
  ui.alert('⏳ Procesando en lote...', 
    `Iniciando regeneración de ${numFilas} documentos.\n\nEsto puede tomar varios minutos.\n\n⚠️ NO cierres esta ventana hasta que termine.`, 
    ui.ButtonSet.OK);
  
  for (let i = 0; i < dataRango.length; i++) {
    const filaActual = filaInicio + i;
    const data = dataRango[i];
    const nombreColaborador = data[colMap.nombre];
    const estadoActual = data[colMap.estado];
    
    Logger.log(`\n━━━ Procesando fila ${filaActual} ━━━`);
    
    // Validar si tiene error o necesita regeneración
    if (estadoActual && estadoActual.toString().startsWith('Firmado')) {
      Logger.log(`⏭️ Fila ${filaActual} omitida: Ya está firmada`);
      resultados.omitidos.push({ fila: filaActual, nombre: nombreColaborador, razon: 'Ya firmado' });
      continue;
    }
    
    // Validar datos requeridos
    const erroresValidacion = validarDatosRequeridos_(data, colMap, headers);
    
    if (erroresValidacion.length > 0) {
      Logger.log(`❌ Fila ${filaActual} omitida: Datos incompletos`);
      resultados.omitidos.push({ 
        fila: filaActual, 
        nombre: nombreColaborador || '[Sin nombre]', 
        razon: 'Datos incompletos' 
      });
      
      // Marcar visualmente
      hoja.getRange(filaActual, colMap.estado + 1)
        .setValue('⚠️ DATOS INCOMPLETOS - Revisar manualmente')
        .setBackground('#fff3cd')
        .setFontColor('#856404');
      
      continue;
    }
    
    // Marcar como procesando
    hoja.getRange(filaActual, colMap.estado + 1)
      .setValue(`🔄 Procesando (${i + 1}/${numFilas})...`)
      .setBackground('#d1ecf1')
      .setFontColor('#0c5460');
    
    SpreadsheetApp.flush();
    
    // Intentar regenerar
    const resultado = procesarRegeneracion_(filaActual, headers, data, hoja, colMap);
    
    if (resultado.exito) {
      Logger.log(`✅ Fila ${filaActual} regenerada exitosamente`);
      resultados.exitosos.push({ fila: filaActual, nombre: nombreColaborador });
    } else {
      Logger.log(`❌ Fila ${filaActual} falló: ${resultado.error}`);
      resultados.fallidos.push({ fila: filaActual, nombre: nombreColaborador, error: resultado.error });
    }
    
    // Pausa breve entre documentos para evitar límites de API
    if (i < dataRango.length - 1) {
      Utilities.sleep(2000);
    }
  }
  
  // Mostrar resumen final
  mostrarResumenLote_(resultados, numFilas);
  
  // Enviar reporte al admin
  enviarReporteLoteAlAdmin_(resultados, filaInicio, numFilas);
}


/**
 * Valida que una fila tenga los datos mínimos requeridos
 */
function validarDatosRequeridos_(data, colMap, headers) {
  const errores = [];
  
  if (!data[colMap.nombre] || data[colMap.nombre].toString().includes('[CÉDULA')) {
    errores.push('• NOMBRE_COLABORADOR inválido o vacío');
  }
  if (!data[colMap.cedula]) {
    errores.push('• CEDULA_COLABORADOR vacía');
  }
  if (!data[colMap.email] || !esEmailValido_(data[colMap.email])) {
    errores.push('• E_MAIL_COLABORADOR inválido o vacío');
  }
  if (!data[colMap.empresa]) {
    errores.push('• EMPRESA_COLABORADOR vacía');
  }
  if (!data[colMap.sede]) {
    errores.push('• SEDE_COLABORADOR vacía');
  }
  
  return errores;
}


/**
 * Procesa la regeneración de un documento (función interna reutilizable)
 */
function procesarRegeneracion_(fila, headers, data, hoja, colMap) {
  try {
    // Limpiar campos previos de error
    limpiarDatosError_(fila, headers, hoja);
    
    // Reconstruir el evento simulado con los datos de la fila
    const eventoSimulado = reconstruirEventoDesdeHoja_(fila, headers, data, hoja);
    
    // Obtener datos completados desde la fila
    const datosCompletados = {
      nombre: data[colMap.nombre],
      cargo: data[headers.indexOf('CARGO_COLABORADOR')],
      sede: data[colMap.sede],
      empresa: data[colMap.empresa],
      ciudad: data[headers.indexOf('CIUDAD_TRABAJO')]
    };
    
    // Ejecutar el proceso de generación
    generarPdfYEnviarParaAprobacion_(eventoSimulado, datosCompletados);
    
    Logger.log(`✅ Documento regenerado exitosamente (Fila ${fila}) - ${datosCompletados.nombre}`);
    
    return { exito: true };
    
  } catch (error) {
    Logger.log(`❌ Error regenerando documento (Fila ${fila}): ${error.stack}`);
    
    // Marcar el nuevo error
    hoja.getRange(fila, colMap.estado + 1)
      .setValue(`ERROR EN REGENERACIÓN: ${error.message}`)
      .setBackground('#f8d7da')
      .setFontColor('#721c24');
    
    SpreadsheetApp.flush();
    
    // Notificar al admin del error
    notificarErrorRegeneracion_(fila, data[colMap.nombre], error);
    
    return { exito: false, error: error.message };
  }
}


/**
 * Muestra resumen de regeneración en lote
 */
function mostrarResumenLote_(resultados, totalProcesados) {
  const ui = SpreadsheetApp.getUi();
  
  let mensaje = `╔═══════════════════════════════════╗
║  RESUMEN DE REGENERACIÓN EN LOTE  ║
╚═══════════════════════════════════╝

📊 Total procesado: ${totalProcesados}

✅ EXITOSOS: ${resultados.exitosos.length}
`;

  if (resultados.exitosos.length > 0) {
    resultados.exitosos.forEach(r => {
      mensaje += `   • Fila ${r.fila}: ${r.nombre}\n`;
    });
  }

  mensaje += `\n⏭️ OMITIDOS: ${resultados.omitidos.length}
`;

  if (resultados.omitidos.length > 0) {
    resultados.omitidos.slice(0, 5).forEach(r => {
      mensaje += `   • Fila ${r.fila}: ${r.nombre} (${r.razon})\n`;
    });
    if (resultados.omitidos.length > 5) {
      mensaje += `   ... y ${resultados.omitidos.length - 5} más\n`;
    }
  }

  mensaje += `\n❌ FALLIDOS: ${resultados.fallidos.length}
`;

  if (resultados.fallidos.length > 0) {
    resultados.fallidos.slice(0, 3).forEach(r => {
      mensaje += `   • Fila ${r.fila}: ${r.nombre}\n`;
      mensaje += `     ${r.error.substring(0, 50)}...\n`;
    });
    if (resultados.fallidos.length > 3) {
      mensaje += `   ... y ${resultados.fallidos.length - 3} más\n`;
    }
  }

  mensaje += `
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
${new Date().toLocaleString('es-CO')}
`;

  ui.alert('📊 Regeneración completada', mensaje, ui.ButtonSet.OK);
}


/**
 * Envía reporte de lote al administrador
 */
function enviarReporteLoteAlAdmin_(resultados, filaInicio, numFilas) {
  try {
    const asunto = `📊 Reporte: Regeneración en lote de documentos EPP`;
    
    let mensaje = `
REGENERACIÓN EN LOTE COMPLETADA
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

RESUMEN:
• Total procesado: ${numFilas}
• Rango de filas: ${filaInicio} a ${filaInicio + numFilas - 1}
• Exitosos: ${resultados.exitosos.length}
• Omitidos: ${resultados.omitidos.length}
• Fallidos: ${resultados.fallidos.length}
• Fecha: ${new Date().toLocaleString('es-CO')}


✅ DOCUMENTOS REGENERADOS (${resultados.exitosos.length}):
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
`;

    resultados.exitosos.forEach(r => {
      mensaje += `• Fila ${r.fila}: ${r.nombre}\n`;
    });

    if (resultados.omitidos.length > 0) {
      mensaje += `\n\n⏭️ DOCUMENTOS OMITIDOS (${resultados.omitidos.length}):
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
`;
      resultados.omitidos.forEach(r => {
        mensaje += `• Fila ${r.fila}: ${r.nombre} - ${r.razon}\n`;
      });
    }

    if (resultados.fallidos.length > 0) {
      mensaje += `\n\n❌ DOCUMENTOS FALLIDOS (${resultados.fallidos.length}):
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
`;
      resultados.fallidos.forEach(r => {
        mensaje += `• Fila ${r.fila}: ${r.nombre}\n  Error: ${r.error}\n\n`;
      });
    }

    mensaje += `
───────────────────────────────────
Sistema Automatizado de Actas EPP
`;

    GmailApp.sendEmail(EMAIL_ADMIN, asunto, mensaje);
    Logger.log(`✅ Reporte de lote enviado al admin`);
    
  } catch (error) {
    Logger.log(`⚠️ Error enviando reporte de lote: ${error.message}`);
  }
}


/**
 * Limpia los datos de errores previos de la fila
 */
function limpiarDatosError_(fila, headers, hoja) {
  try {
    const colMap = {
      estado: headers.indexOf('ESTADO_APROBACION'),
      id: headers.indexOf('ID_APROBACION'),
      url: headers.indexOf('URL_DOCUMENTO_CREADO'),
      docId: headers.indexOf('ID_DOCUMENTO_GDOCS'),
      fechaFirma: headers.indexOf('FECHA_FIRMA')
    };
    
    // Limpiar columnas que se regenerarán
    if (colMap.id !== -1) {
      hoja.getRange(fila, colMap.id + 1).clearContent();
    }
    if (colMap.url !== -1) {
      hoja.getRange(fila, colMap.url + 1).clearContent();
    }
    if (colMap.docId !== -1) {
      hoja.getRange(fila, colMap.docId + 1).clearContent();
    }
    if (colMap.fechaFirma !== -1) {
      hoja.getRange(fila, colMap.fechaFirma + 1).clearContent();
    }
    
    // Limpiar formato de error
    if (colMap.estado !== -1) {
      hoja.getRange(fila, colMap.estado + 1)
        .clearContent()
        .setBackground(null)
        .setFontColor(null);
    }
    
    SpreadsheetApp.flush();
    Logger.log(`✅ Datos de error limpiados (Fila ${fila})`);
  } catch (error) {
    Logger.log(`⚠️ Error limpiando datos: ${error.message}`);
  }
}


/**
 * Reconstruye un objeto de evento simulado desde los datos de la hoja
 */
function reconstruirEventoDesdeHoja_(fila, headers, data, hoja) {
  try {
    // Crear un objeto namedValues similar al evento del formulario
    const namedValues = {};
    
    headers.forEach((header, index) => {
      if (header && data[index] !== null && data[index] !== undefined) {
        namedValues[header] = [data[index]];
      }
    });
    
    // Crear un objeto range simulado
    const rangeSimulado = {
      getRow: function() { return fila; }
    };
    
    // Construir el evento simulado
    const eventoSimulado = {
      range: rangeSimulado,
      namedValues: namedValues,
      values: [data]
    };
    
    Logger.log(`✅ Evento simulado creado para fila ${fila}`);
    return eventoSimulado;
    
  } catch (error) {
    Logger.log(`❌ Error reconstruyendo evento: ${error.message}`);
    throw new Error(`No se pudo reconstruir el evento: ${error.message}`);
  }
}


/**
 * Notifica al administrador sobre errores en la regeneración
 */
function notificarErrorRegeneracion_(fila, nombreColaborador, error) {
  try {
    const asunto = `❌ Error regenerando documento - Fila ${fila}`;
    
    const mensaje = `
Se produjo un error al intentar regenerar un documento:

DATOS DEL REGISTRO:
━━━━━━━━━━━━━━━━━━━━━━━━━━━
• Fila: ${fila}
• Colaborador: ${nombreColaborador}
• Fecha: ${new Date().toLocaleString('es-CO')}

ERROR:
━━━━━━━━━━━━━━━━━━━━━━━━━━━
${error.message}

STACK TRACE:
━━━━━━━━━━━━━━━━━━━━━━━━━━━
${error.stack}

───────────────────────────────
Sistema Automatizado de Actas EPP
    `;
    
    GmailApp.sendEmail(EMAIL_ADMIN, asunto, mensaje);
    Logger.log(`✅ Notificación de error enviada al admin`);
  } catch (errorNotif) {
    Logger.log(`❌ Error enviando notificación: ${errorNotif.message}`);
  }
}


// =================================================================
// --- BÚSQUEDA Y FILTROS ---
// =================================================================

/**
 * Busca registros por cédula
 */
function buscarPorCedula() {
  exigirAcceso_(); // función de mantenimiento: no expuesta a usuarios sin permiso
  const ui = SpreadsheetApp.getUi();
  const respuesta = ui.prompt('🔎 Buscar por cédula', 
    'Ingresa el número de cédula a buscar:', 
    ui.ButtonSet.OK_CANCEL);
  
  if (respuesta.getSelectedButton() !== ui.Button.OK) {
    return;
  }
  
  const cedula = respuesta.getResponseText().trim();
  
  if (!cedula) {
    ui.alert('❌ Error', 'Debes ingresar un número de cédula.', ui.ButtonSet.OK);
    return;
  }
  
  const hoja = SpreadsheetApp.openById(ID_HOJA_DE_CALCULO).getSheetByName(NOMBRE_HOJA_RESPUESTAS);
  const data = hoja.getDataRange().getValues();
  const headers = data[0];
  const colCedula = headers.indexOf('CEDULA_COLABORADOR');
  const colNombre = headers.indexOf('NOMBRE_COLABORADOR');
  const colEstado = headers.indexOf('ESTADO_APROBACION');
  const colFecha = headers.indexOf('Marca temporal');
  
  const resultados = [];
  
  for (let i = 1; i < data.length; i++) {
    if (data[i][colCedula] == cedula) {
      resultados.push({
        fila: i + 1,
        nombre: data[i][colNombre],
        estado: data[i][colEstado],
        fecha: data[i][colFecha]
      });
    }
  }
  
  if (resultados.length === 0) {
    ui.alert('🔍 Sin resultados', `No se encontraron registros para la cédula: ${cedula}`, ui.ButtonSet.OK);
    return;
  }
  
  let mensaje = `Se encontraron ${resultados.length} registro(s) para la cédula ${cedula}:\n\n`;
  
  resultados.forEach((r, index) => {
    mensaje += `${index + 1}. Fila ${r.fila}\n`;
    mensaje += `   Nombre: ${r.nombre}\n`;
    mensaje += `   Estado: ${r.estado || 'Sin estado'}\n`;
    mensaje += `   Fecha: ${r.fecha ? new Date(r.fecha).toLocaleDateString('es-CO') : 'N/A'}\n\n`;
  });
  
  ui.alert('🔍 Resultados de búsqueda', mensaje, ui.ButtonSet.OK);
}

/**
 * Muestra pendientes antiguos (más de 48 horas)
 */
function verPendientesAntiguos() {
  exigirAcceso_(); // función de mantenimiento: no expuesta a usuarios sin permiso
  const hoja = SpreadsheetApp.openById(ID_HOJA_DE_CALCULO).getSheetByName(NOMBRE_HOJA_RESPUESTAS);
  const data = hoja.getDataRange().getValues();
  const headers = data[0];
  
  const colEstado = headers.indexOf('ESTADO_APROBACION');
  const colNombre = headers.indexOf('NOMBRE_COLABORADOR');
  const colFecha = headers.indexOf('Marca temporal');
  const colEmpresa = headers.indexOf('EMPRESA_COLABORADOR');
  
  const ahora = new Date().getTime();
  const pendientesAntiguos = [];
  
  for (let i = 1; i < data.length; i++) {
    const estado = data[i][colEstado];
    
    if (estado === 'Pendiente de Firma') {
      const fechaEnvio = new Date(data[i][colFecha]).getTime();
      const horasTranscurridas = (ahora - fechaEnvio) / (1000 * 60 * 60);
      
      if (horasTranscurridas > 48) {
        pendientesAntiguos.push({
          fila: i + 1,
          nombre: data[i][colNombre],
          empresa: data[i][colEmpresa],
          horas: Math.floor(horasTranscurridas)
        });
      }
    }
  }
  
  if (pendientesAntiguos.length === 0) {
    SpreadsheetApp.getUi().alert('✅ Sin pendientes antiguos', 
      'No hay actas pendientes de más de 48 horas.', 
      SpreadsheetApp.getUi().ButtonSet.OK);
    return;
  }
  
  let mensaje = `⚠️ Se encontraron ${pendientesAntiguos.length} pendientes de más de 48 horas:\n\n`;
  
  pendientesAntiguos.slice(0, 15).forEach((p, index) => {
    const indicador = p.horas > 72 ? '🔴' : '🟡';
    mensaje += `${indicador} Fila ${p.fila}: ${p.nombre}\n`;
    mensaje += `   ${p.empresa} - ${p.horas}h\n\n`;
  });
  
  if (pendientesAntiguos.length > 15) {
    mensaje += `... y ${pendientesAntiguos.length - 15} más.\n`;
  }
  
  SpreadsheetApp.getUi().alert('⚠️ Pendientes antiguos', mensaje, SpreadsheetApp.getUi().ButtonSet.OK);
}

/**
 * Muestra documentos con error
 */
function verDocumentosConError() {
  exigirAcceso_(); // función de mantenimiento: no expuesta a usuarios sin permiso
  const hoja = SpreadsheetApp.openById(ID_HOJA_DE_CALCULO).getSheetByName(NOMBRE_HOJA_RESPUESTAS);
  const data = hoja.getDataRange().getValues();
  const headers = data[0];
  
  const colEstado = headers.indexOf('ESTADO_APROBACION');
  const colNombre = headers.indexOf('NOMBRE_COLABORADOR');
  
  const errores = [];
  
  for (let i = 1; i < data.length; i++) {
    const estado = data[i][colEstado];
    
    if (estado && estado.startsWith('ERROR')) {
      errores.push({
        fila: i + 1,
        nombre: data[i][colNombre],
        error: estado
      });
    }
  }
  
  if (errores.length === 0) {
    SpreadsheetApp.getUi().alert('✅ Sin errores', 
      'No hay documentos con errores.', 
      SpreadsheetApp.getUi().ButtonSet.OK);
    return;
  }
  
  let mensaje = `❌ Se encontraron ${errores.length} documento(s) con error:\n\n`;
  
  errores.forEach((e, index) => {
    mensaje += `${index + 1}. Fila ${e.fila}: ${e.nombre}\n`;
    mensaje += `   ${e.error.substring(0, 60)}...\n\n`;
  });
  
  SpreadsheetApp.getUi().alert('❌ Documentos con error', mensaje, SpreadsheetApp.getUi().ButtonSet.OK);
}

// =================================================================
// --- VERIFICACIÓN DE INTEGRIDAD ---
// =================================================================

/**
 * Verifica la integridad de los datos
 */
function verificarIntegridad() {
  exigirAcceso_(); // función de mantenimiento: no expuesta a usuarios sin permiso
  const ui = SpreadsheetApp.getUi();
  ui.alert('🔍 Verificando integridad...', 'Esto puede tomar unos segundos...', ui.ButtonSet.OK);
  
  const problemas = [];
  const hoja = SpreadsheetApp.openById(ID_HOJA_DE_CALCULO).getSheetByName(NOMBRE_HOJA_RESPUESTAS);
  const data = hoja.getDataRange().getValues();
  const headers = data[0];
  
  const colMap = {
    id: headers.indexOf('ID_APROBACION'),
    url: headers.indexOf('URL_DOCUMENTO_CREADO'),
    estado: headers.indexOf('ESTADO_APROBACION'),
    email: headers.indexOf('E_MAIL_COLABORADOR'),
    fechaFirma: headers.indexOf('FECHA_FIRMA'),
    nombre: headers.indexOf('NOMBRE_COLABORADOR')
  };
  
  for (let i = 1; i < data.length; i++) {
    const fila = i + 1;
    
    // Verificar ID faltante
    if (!data[i][colMap.id]) {
      problemas.push(`Fila ${fila}: Falta ID_APROBACION`);
    }
    
    // Verificar URL faltante
    if (!data[i][colMap.url]) {
      problemas.push(`Fila ${fila}: Falta URL del documento`);
    }
    
    // Verificar inconsistencia: firmado pero sin fecha
    if (data[i][colMap.estado] && data[i][colMap.estado].startsWith('Firmado') && !data[i][colMap.fechaFirma]) {
      problemas.push(`Fila ${fila} (${data[i][colMap.nombre]}): Firmado sin FECHA_FIRMA`);
    }
    
    // Verificar email inválido
    if (data[i][colMap.email] && !esEmailValido_(data[i][colMap.email])) {
      problemas.push(`Fila ${fila}: Email inválido - ${data[i][colMap.email]}`);
    }
  }
  
  if (problemas.length === 0) {
    ui.alert('✅ Verificación completada', 'No se encontraron problemas de integridad.', ui.ButtonSet.OK);
    Logger.log('✅ Verificación de integridad: OK');
  } else {
    const mensaje = `⚠️ Se encontraron ${problemas.length} problema(s):\n\n${problemas.slice(0, 10).join('\n')}${problemas.length > 10 ? `\n\n... y ${problemas.length - 10} más.` : ''}`;
    ui.alert('⚠️ Problemas detectados', mensaje, ui.ButtonSet.OK);
    
    // Enviar reporte completo al admin
    GmailApp.sendEmail(EMAIL_ADMIN, 
      '⚠️ Problemas de integridad detectados - Sistema Actas EPP', 
      `Se detectaron ${problemas.length} problemas:\n\n${problemas.join('\n')}`);
    
    Logger.log(`⚠️ Verificación de integridad: ${problemas.length} problemas encontrados`);
  }
}

// =================================================================
// --- REPORTES ---
// =================================================================

/**
 * Genera un reporte manual y lo muestra
 */
function generarReporteManual() {
  exigirAcceso_(); // función de mantenimiento: no expuesta a usuarios sin permiso
  const metricas = obtenerMetricasGenerales_();
  
  const mensaje = `
📄 REPORTE DE FIRMAS
━━━━━━━━━━━━━━━━━━━━━━━━

Total registros: ${metricas.total}
Firmados: ${metricas.firmados} (${metricas.tasaFirma}%)
Pendientes: ${metricas.pendientes}
Con errores: ${metricas.errores}

Alertas:
• Pendientes +24h: ${metricas.pendientesMas24h}
• Pendientes +48h: ${metricas.pendientesMas48h}
• Pendientes +72h: ${metricas.pendientesMas72h}

━━━━━━━━━━━━━━━━━━━━━━━━
Generado: ${new Date().toLocaleString('es-CO')}
  `;
  
  SpreadsheetApp.getUi().alert('📄 Reporte generado', mensaje, SpreadsheetApp.getUi().ButtonSet.OK);
}

/**
 * Envía un reporte por correo al administrador
 */
function enviarReporteAlAdmin() {
  exigirAcceso_(); // función de mantenimiento: no expuesta a usuarios sin permiso
  const metricas = obtenerMetricasGenerales_();
  
  const asunto = `📊 Reporte Sistema Actas EPP - ${new Date().toLocaleDateString('es-CO')}`;
  
  const cuerpoHtml = `
    <html>
    <body style="font-family: Arial, sans-serif;">
      <h2>📊 Reporte del Sistema de Actas EPP</h2>
      <table style="border-collapse: collapse; width: 100%; max-width: 500px;">
        <tr style="background-color: #f2f2f2;">
          <td style="padding: 10px; border: 1px solid #ddd;"><strong>Métrica</strong></td>
          <td style="padding: 10px; border: 1px solid #ddd;"><strong>Valor</strong></td>
        </tr>
        <tr>
          <td style="padding: 10px; border: 1px solid #ddd;">Total de actas</td>
          <td style="padding: 10px; border: 1px solid #ddd;">${metricas.total}</td>
        </tr>
        <tr>
          <td style="padding: 10px; border: 1px solid #ddd;">Firmadas</td>
          <td style="padding: 10px; border: 1px solid #ddd;">${metricas.firmados} (${metricas.tasaFirma}%)</td>
        </tr>
        <tr>
          <td style="padding: 10px; border: 1px solid #ddd;">Pendientes</td>
          <td style="padding: 10px; border: 1px solid #ddd;">${metricas.pendientes}</td>
        </tr>
        <tr style="background-color: #fff3cd;">
          <td style="padding: 10px; border: 1px solid #ddd;">Pendientes +48h</td>
          <td style="padding: 10px; border: 1px solid #ddd;">${metricas.pendientesMas48h}</td>
        </tr>
        <tr style="background-color: #f8d7da;">
          <td style="padding: 10px; border: 1px solid #ddd;">Pendientes +72h</td>
          <td style="padding: 10px; border: 1px solid #ddd;">${metricas.pendientesMas72h}</td>
        </tr>
        <tr>
          <td style="padding: 10px; border: 1px solid #ddd;">Con errores</td>
          <td style="padding: 10px; border: 1px solid #ddd;">${metricas.errores}</td>
        </tr>
      </table>
      <p style="color: #666; font-size: 12px; margin-top: 20px;">
        Reporte generado el ${new Date().toLocaleString('es-CO')}
      </p>
    </body>
    </html>
  `;
  
  GmailApp.sendEmail(EMAIL_ADMIN, asunto, '', { htmlBody: cuerpoHtml });
  
  SpreadsheetApp.getUi().alert('✅ Reporte enviado', 
    `El reporte ha sido enviado a:\n${EMAIL_ADMIN}`, 
    SpreadsheetApp.getUi().ButtonSet.OK);
  
  Logger.log(`✅ Reporte enviado a ${EMAIL_ADMIN}`);
}

// =================================================================
// --- MANTENIMIENTO ---
// =================================================================

/**
 * Limpia logs antiguos (si existe hoja de logs)
 */
function limpiarLogsAntiguos() {
  exigirAcceso_(); // función de mantenimiento: no expuesta a usuarios sin permiso
  const ui = SpreadsheetApp.getUi();
  const respuesta = ui.alert('🧹 Limpiar logs antiguos', 
    '¿Deseas eliminar los logs de más de 30 días?\n\nEsta acción no puede deshacerse.', 
    ui.ButtonSet.YES_NO);
  
  if (respuesta !== ui.Button.YES) {
    return;
  }
  
  ui.alert('🚧 En desarrollo', 'Esta funcionalidad estará disponible próximamente.', ui.ButtonSet.OK);
}

/**
 * ✅ Reintentar procesamiento de registro con error de cédula
 */
function reintentarRegistroCedulaNoEncontrada() {
  exigirAcceso_(); // función de mantenimiento: no expuesta a usuarios sin permiso
  const ui = SpreadsheetApp.getUi();
  const hoja = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const filaActiva = hoja.getActiveRange().getRow();
  
  if (filaActiva < 2) {
    ui.alert('❌ Error', 'Selecciona una fila válida con datos.', ui.ButtonSet.OK);
    return;
  }
  
  const headers = hoja.getRange(1, 1, 1, hoja.getLastColumn()).getValues()[0];
  const data = hoja.getRange(filaActiva, 1, 1, hoja.getLastColumn()).getValues()[0];
  
  const colEstado = headers.indexOf('ESTADO_APROBACION');
  const colCedula = headers.indexOf('CEDULA_COLABORADOR');
  const estado = data[colEstado];
  const cedula = data[colCedula];
  
  if (!estado || !estado.includes('CÉDULA NO ENCONTRADA')) {
    ui.alert('⚠️ Advertencia', 
      'Esta fila no tiene un error de cédula no encontrada.\n\nEsta función solo funciona para registros con ese error específico.', 
      ui.ButtonSet.OK);
    return;
  }
  
  const respuesta = ui.alert('🔄 Reintentar procesamiento', 
    `¿Deseas reintentar el procesamiento de la cédula ${cedula}?\n\nAsegúrate de que la cédula ya esté registrada en la hoja BD.`, 
    ui.ButtonSet.YES_NO);
  
  if (respuesta !== ui.Button.YES) {
    return;
  }
  
  // Buscar en BD
  const hojaDB = SpreadsheetApp.openById(ID_HOJA_DE_CALCULO).getSheetByName(NOMBRE_HOJA_DB);
  const datosDB = hojaDB.getRange(2, 1, hojaDB.getLastRow() - 1, 6).getValues();
  
  let datosEncontrados = null;
  for (const fila of datosDB) {
    if (fila[1] == cedula) {
      datosEncontrados = {
        nombre: fila[0],
        cargo: fila[2],
        sede: fila[5],
        empresa: fila[4],
        ciudad: fila[3]
      };
      break;
    }
  }
  
  if (!datosEncontrados) {
    ui.alert('❌ Error', 
      `La cédula ${cedula} aún no está en la base de datos.\n\nAgrega el colaborador a la hoja BD antes de reintentar.`, 
      ui.ButtonSet.OK);
    return;
  }
  
  // Completar datos
  const colNombre = headers.indexOf('NOMBRE_COLABORADOR');
  const colCargo = headers.indexOf('CARGO_COLABORADOR');
  const colSede = headers.indexOf('SEDE_COLABORADOR');
  const colEmpresa = headers.indexOf('EMPRESA_COLABORADOR');
  const colCiudad = headers.indexOf('CIUDAD_TRABAJO');
  
  hoja.getRange(filaActiva, colNombre + 1).setValue(datosEncontrados.nombre)
    .setBackground(null).setFontColor(null);
  hoja.getRange(filaActiva, colCargo + 1).setValue(datosEncontrados.cargo);
  hoja.getRange(filaActiva, colSede + 1).setValue(datosEncontrados.sede);
  hoja.getRange(filaActiva, colEmpresa + 1).setValue(datosEncontrados.empresa);
  hoja.getRange(filaActiva, colCiudad + 1).setValue(datosEncontrados.ciudad);
  
  // Limpiar estado de error
  hoja.getRange(filaActiva, colEstado + 1).setValue('✅ Datos completados - Requiere generación manual')
    .setBackground('#d4edda').setFontColor('#155724');
  
  SpreadsheetApp.flush();
  
  ui.alert('✅ Datos completados', 
    `Los datos del colaborador han sido completados correctamente.\n\n⚠️ IMPORTANTE:\nAún necesitas generar el documento manualmente para esta fila.\n\n(Usa el menú administrativo o contacta al área técnica)`, 
    ui.ButtonSet.OK);
  
  Logger.log(`✅ Registro reintenado - Cédula ${cedula} (Fila ${filaActiva})`);
}

