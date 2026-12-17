// =================================================================
// --- CONFIGURACIÓN GLOBAL ---
// =================================================================
// IDs y correos en Propiedades del script (ver Seguridad.js).
const ID_HOJA_DE_CALCULO = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
const NOMBRE_HOJA_RESPUESTAS = 'FORM';
const NOMBRE_HOJA_CONFIGURACION = 'EMPRESAS_SEDES';
const NOMBRE_HOJA_DB = "BD";
const EMAIL_ADMIN = PropertiesService.getScriptProperties().getProperty('ADMIN_EMAIL');

// =================================================================
// --- CONFIGURACIÓN DE PROPERTIES SERVICE ---
// =================================================================

/** Muestra en el registro qué propiedades faltan. No imprime valores. */
function verificarConfiguracion() {
  exigirAcceso_(); // función de mantenimiento: no expuesta a usuarios sin permiso
  ['SPREADSHEET_ID', 'TEMPLATE_DOC_ID', 'ADMIN_EMAIL', 'WEBAPP_URL', 'ALLOWED_USERS'].forEach(clave => {
    const ok = !!PropertiesService.getScriptProperties().getProperty(clave);
    Logger.log(`${ok ? '✅' : '❌'} ${clave}`);
  });
}

// =================================================================
// --- GESTIÓN DE TRIGGERS ---
// =================================================================

function crearTriggerFormulario() {
  exigirAcceso_(); // función de mantenimiento: no expuesta a usuarios sin permiso
  const triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(trigger => {
    if (trigger.getHandlerFunction() === 'gestionarEnvioDeFormulario') {
      ScriptApp.deleteTrigger(trigger);
      Logger.log('🗑️ Trigger anterior eliminado');
    }
  });
  
  ScriptApp.newTrigger('gestionarEnvioDeFormulario')
    .forSpreadsheet(ID_HOJA_DE_CALCULO)
    .onFormSubmit()
    .create();
  
  Logger.log('✅ Trigger creado correctamente');
}

function verificarTriggers() {
  exigirAcceso_(); // función de mantenimiento: no expuesta a usuarios sin permiso
  const triggers = ScriptApp.getProjectTriggers();
  Logger.log(`📋 Total de triggers: ${triggers.length}`);
  
  triggers.forEach((trigger, index) => {
    Logger.log(`\n--- Trigger ${index + 1} ---`);
    Logger.log(`Función: ${trigger.getHandlerFunction()}`);
    Logger.log(`Tipo: ${trigger.getEventType()}`);
    Logger.log(`ID: ${trigger.getUniqueId()}`);
  });
}

// =================================================================
// --- FUNCIÓN PRINCIPAL DEL ACTIVADOR ---
// =================================================================

/**
 * ✅ VERSIÓN MEJORADA: Con manejo de errores visible
 */
function gestionarEnvioDeFormulario(e) {
  exigirAcceso_(); // función de mantenimiento: no expuesta a usuarios sin permiso
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const filaActual = e.range.getRow();
    
    Logger.log(`📋 Procesando formulario en fila ${filaActual}`);
    
    const datosCompletados = autoCompletarDatosConFormulario_(e);
    
    // ✅ NUEVO: Manejo explícito cuando no se encuentra la cédula
    if (!datosCompletados) {
      const cedula = e.namedValues['CEDULA_COLABORADOR'][0];
      const emailCreador = e.namedValues['Dirección de correo electrónico'] ? 
        e.namedValues['Dirección de correo electrónico'][0] : null;
      
      Logger.log(`⚠️ PROCESO DETENIDO: Cédula ${cedula} no encontrada en BD`);
      
      // 1. Marcar visualmente en la hoja
      marcarCedulaNoEncontrada_(filaActual, cedula);
      
      // 2. Notificar al creador del registro
      if (emailCreador && esEmailValido_(emailCreador)) {
        notificarCedulaNoEncontrada_(emailCreador, cedula);
      }
      
      // 3. Notificar al administrador
      notificarAdminCedulaNoEncontrada_(filaActual, cedula, emailCreador, e.namedValues);
      
      return; // Detener el proceso
    }
    
    SpreadsheetApp.flush();
    generarPdfYEnviarParaAprobacion_(e, datosCompletados);

  } catch (error) {
    Logger.log(`❌ ERROR FATAL: ${error.stack}`);
    notificarErrorAdmin_(error, e.range.getRow());
  } finally {
    lock.releaseLock();
  }
}

// =================================================================
// --- WEB APP PARA FIRMA DIGITAL ---
// =================================================================

function doGet(e) {
  // 1. Si trae parámetro ?id=..., cargar pantalla de firma del colaborador
  if (e && e.parameter && e.parameter.id) {
    const idAprobacion = String(e.parameter.id);
    const datos = idAprobacionValido_(idAprobacion) ? buscarDatosPorId_(idAprobacion) : null;

    if (!datos) {
      return HtmlService.createHtmlOutput(
        '<div style="font-family:sans-serif; text-align:center; padding:50px;">' +
        '<h2>⚠️ Solicitud no disponible</h2>' +
        '<p>El enlace no es válido o este documento ya fue firmado previamente.</p>' +
        '</div>'
      );
    }

    const plantillaHtml = HtmlService.createTemplateFromFile('Aprobacion');
    plantillaHtml.datos = datos;
    return plantillaHtml.evaluate()
      .setTitle('Firma Digital - Acta de Entrega de Dotación y/o EPP')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.DEFAULT)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }

  // 2. Sin parámetros: panel administrativo, solo para correos de ALLOWED_USERS
  if (!usuarioAutorizado_()) {
    return HtmlService.createHtmlOutput('<h1>Acceso no autorizado</h1>').setTitle('Acceso no autorizado');
  }
  const templateDashboard = HtmlService.createTemplateFromFile('Dashboard');
  return templateDashboard.evaluate()
    .setTitle('Panel de Control - Actas EPP y Dotación')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.DEFAULT)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// =================================================================
// --- FUNCIONES DEL DASHBOARD ADMINISTRATIVO ---
// =================================================================

/**
 * Lee la hoja FORM y compila métricas y registros clasificados en tiempo real
 */
function obtenerDatosDashboard() {
  exigirAcceso_();
  try {
    const hoja = SpreadsheetApp.openById(ID_HOJA_DE_CALCULO).getSheetByName(NOMBRE_HOJA_RESPUESTAS);
    const data = hoja.getDataRange().getValues();
    if (data.length <= 1) {
      return { kpis: { total: 0, firmados: 0, pendientes: 0, errores: 0 }, errores: [], pendientes: [], firmadosRecientes: [] };
    }

    const headers = data[0];
    const colMap = {
      id: headers.indexOf('ID_APROBACION'),
      nombre: headers.indexOf('NOMBRE_COLABORADOR'),
      cedula: headers.indexOf('CEDULA_COLABORADOR'),
      estado: headers.indexOf('ESTADO_APROBACION'),
      emailColaborador: headers.indexOf('E_MAIL_COLABORADOR'),
      creador: headers.indexOf('Dirección de correo electrónico'),
      fechaCreacion: headers.indexOf('Marca temporal'),
      fechaFirma: headers.indexOf('FECHA_FIRMA'),
      urlDoc: headers.indexOf('URL_DOCUMENTO_CREADO'),
      empresa: headers.indexOf('EMPRESA_COLABORADOR'),
      sede: headers.indexOf('SEDE_COLABORADOR')
    };

    let total = 0;
    let firmados = 0;
    let pendientes = 0;
    let errores = 0;

    const listaErrores = [];
    const listaPendientes = [];
    const listaFirmados = [];
    const hoy = new Date();

    for (let i = 1; i < data.length; i++) {
      const fila = data[i];
      const filaNum = i + 1;
      const estado = String(fila[colMap.estado] || '').trim();
      const cedula = String(fila[colMap.cedula] || '');
      const nombre = String(fila[colMap.nombre] || '');
      const creador = String(fila[colMap.creador] || '');
      const emailColab = String(fila[colMap.emailColaborador] || '');
      const fechaCrea = fila[colMap.fechaCreacion] ? new Date(fila[colMap.fechaCreacion]) : null;
      const urlDoc = String(fila[colMap.urlDoc] || '');
      const sede = String(fila[colMap.sede] || 'N/A');

      // Saltar filas totalmente vacías
      if (!cedula && !estado && !nombre) continue;
      total++;

      // 1. Identificar Casos de Error
      if (estado.includes('ERROR') || estado.includes('NO ENCONTRADA') || nombre.includes('NO REGISTRADA')) {
        errores++;
        listaErrores.push({
          fila: filaNum,
          cedula: cedula,
          nombre: nombre,
          creador: creador,
          motivo: estado || 'Cédula no encontrada en BD',
          fecha: fechaCrea ? Utilities.formatDate(fechaCrea, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm') : 'N/A'
        });
      }
      // 2. Identificar Firmados
      else if (estado.toLowerCase().startsWith('firmado')) {
        firmados++;
        listaFirmados.push({
          fila: filaNum,
          nombre: nombre,
          cedula: cedula,
          urlDoc: urlDoc,
          fechaFirma: fila[colMap.fechaFirma] ? String(fila[colMap.fechaFirma]) : (fechaCrea ? Utilities.formatDate(fechaCrea, Session.getScriptTimeZone(), 'yyyy-MM-dd') : 'N/A'),
          sede: sede
        });
      }
      // 3. Identificar Pendientes
      else {
        pendientes++;
        let diasEspera = 0;
        if (fechaCrea && !isNaN(fechaCrea.getTime())) {
          diasEspera = Math.floor((hoy.getTime() - fechaCrea.getTime()) / (1000 * 60 * 60 * 24));
        }

        const idAprob = String(fila[colMap.id] || '');
        const urlWebApp = PropertiesService.getScriptProperties().getProperty('WEBAPP_URL') || '';
        const linkFirma = idAprob && urlWebApp ? `${urlWebApp}?id=${idAprob}` : '';

        listaPendientes.push({
          fila: filaNum,
          nombre: nombre,
          cedula: cedula,
          emailColaborador: emailColab,
          creador: creador,
          diasEspera: diasEspera,
          linkFirma: linkFirma,
          sede: sede,
          fechaEnvio: fechaCrea ? Utilities.formatDate(fechaCrea, Session.getScriptTimeZone(), 'yyyy-MM-dd') : 'N/A'
        });
      }
    }

    // Ordenar pendientes: los que llevan más días esperando primero
    listaPendientes.sort((a, b) => b.diasEspera - a.diasEspera);
    // Ordenar firmados: los más recientes arriba
    listaFirmados.reverse();

    return {
      kpis: {
        total: total,
        firmados: firmados,
        pendientes: pendientes,
        errores: errores,
        tasaCumplimiento: total > 0 ? Math.round((firmados / total) * 100) : 0
      },
      errores: listaErrores,
      pendientes: listaPendientes,
      firmadosRecientes: listaFirmados.slice(0, 10), // últimos 10 firmados
      timestamp: Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm:ss')
    };
  } catch (error) {
    Logger.log(`❌ Error en obtenerDatosDashboard: ${error.stack}`);
    throw new Error('No se pudieron compilar las métricas: ' + error.message);
  }
}

/**
 * Disparar el envío de recordatorios bajo demanda desde el botón del dashboard
 */
function ejecutarRecordatoriosManuales() {
  exigirAcceso_();
  try {
    enviarRecordatoriosPendientes();
    return "✅ Recordatorios enviados exitosamente a los responsables.";
  } catch (error) {
    throw new Error("Fallo al enviar recordatorios: " + error.message);
  }
}

function buscarDatosPorId_(id) {
  try {
    const hoja = SpreadsheetApp.openById(ID_HOJA_DE_CALCULO).getSheetByName(NOMBRE_HOJA_RESPUESTAS);
    const data = hoja.getDataRange().getValues();
    const headers = data[0];

    const colMap = {
      id: headers.indexOf('ID_APROBACION'),
      nombre: headers.indexOf('NOMBRE_COLABORADOR'),
      cedula: headers.indexOf('CEDULA_COLABORADOR'),
      url: headers.indexOf('URL_DOCUMENTO_CREADO'),
      estado: headers.indexOf('ESTADO_APROBACION'),
      docId: headers.indexOf('ID_DOCUMENTO_GDOCS')
    };

    for (const [key, index] of Object.entries(colMap)) {
      if (index === -1 && key !== 'docId') {
        Logger.log(`❌ ERROR: No se encontró la columna para ${key}`);
        return null;
      }
    }

    Logger.log(`🔍 Buscando ID: ${id}`);

    for (let i = 1; i < data.length; i++) {
      const estadoActual = data[i][colMap.estado];
      const idActual = data[i][colMap.id];
      
      if (idActual == id && (estadoActual === '' || estadoActual === 'Pendiente de Firma')) {
        let urlOriginal = data[i][colMap.url];
        let docId = data[i][colMap.docId];
        
        if (!docId && urlOriginal) {
          const match = urlOriginal.match(/\/d\/([a-zA-Z0-9-_]+)/);
          docId = match ? match[1] : null;
        }
        
        Logger.log(`✅ Datos encontrados para ID ${id} en fila ${i+1}`);
        
        return {
          id: data[i][colMap.id],
          nombre: data[i][colMap.nombre],
          cedula: data[i][colMap.cedula],
          urlDoc: urlOriginal,
          docId: docId
        };
      }
    }
    
    Logger.log(`❌ No se encontró ID válido: ${id}`);
    return null;
  } catch (error) {
    Logger.log(`❌ Error en buscarDatosPorId_: ${error.stack}`);
    return null;
  }
}

// =================================================================
// --- PROCESAMIENTO DE FIRMAS ---
// =================================================================

/**
 * ✅ VERSIÓN COMPLETA: Procesar firma, generar PDF y ELIMINAR GDOCS
 */
function procesarFirmaYGenerarPdf(id, firmaBase64, datosDispositivo = {}) {
  // Entrada pública: validar antes de tocar la hoja.
  if (!idAprobacionValido_(id)) return 'Error: enlace de firma no válido.';
  try {
    validarFirmaBase64_(firmaBase64);
  } catch (errorFirma) {
    return 'Error: ' + errorFirma.message;
  }
  datosDispositivo = limpiarDispositivo_(datosDispositivo);
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    
    const hoja = SpreadsheetApp.openById(ID_HOJA_DE_CALCULO).getSheetByName(NOMBRE_HOJA_RESPUESTAS);
    const data = hoja.getDataRange().getValues();
    const headers = data[0];
    
    const colMap = {
      id: headers.indexOf('ID_APROBACION'),
      estado: headers.indexOf('ESTADO_APROBACION'),
      fechaFirma: headers.indexOf('FECHA_FIRMA'),
      docId: headers.indexOf('ID_DOCUMENTO_GDOCS'),
      urlDoc: headers.indexOf('URL_DOCUMENTO_CREADO'),
      dispositivo: headers.indexOf('DISPOSITIVO_FIRMA'),
      nombre: headers.indexOf('NOMBRE_COLABORADOR'),
      email: headers.indexOf('E_MAIL_COLABORADOR'),
      marcaTemporal: headers.indexOf('Marca temporal')
    };

    for (let i = 1; i < data.length; i++) {
      if (String(data[i][colMap.id]) === id) {
        const estadoActual = data[i][colMap.estado];
        if (estadoActual !== '' && estadoActual !== 'Pendiente de Firma') {
          return "Este documento ya fue firmado previamente.";
        }
        
        const docId = data[i][colMap.docId];
        if (!docId) {
          throw new Error('No se encontró el ID del documento');
        }
        
        Logger.log(`📝 Procesando firma para documento: ${docId}`);
        
        // 1. Guardar la imagen de firma en Drive
        const archivoFirma = guardarFirmaEnDrive_(firmaBase64, `Firma_${id}`);
        Logger.log(`✅ Firma guardada en Drive`);
        
        // 2. Abrir el documento y agregar la firma
        const doc = DocumentApp.openById(docId);
        const body = doc.getBody();
        
        // Buscar el marcador de firma
        const marcadorFirma = body.findText('{{FIRMA_COLABORADOR}}');
        if (marcadorFirma) {
          const elemento = marcadorFirma.getElement();
          const parrafo = elemento.getParent().asParagraph();
          parrafo.clear();
          
          // Insertar la imagen de firma
          const imagenFirma = parrafo.appendInlineImage(archivoFirma.getBlob());
          imagenFirma.setWidth(200);
          imagenFirma.setHeight(80);
          Logger.log('✅ Firma insertada en el documento');
        } else {
          Logger.log('⚠️ Marcador {{FIRMA_COLABORADOR}} no encontrado');
        }
        
        // 3. Agregar página de auditoría
        const fechaFirma = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy/MM/dd HH:mm:ss z');
        const docFile = DriveApp.getFileById(docId);

        const datosAuditoria = {
          nombreArchivo: docFile.getName(),
          fechaFirma: fechaFirma,
          nombreColaborador: data[i][colMap.nombre] || 'Desconocido',
          emailColaborador: data[i][colMap.email] || 'desconocido@email.com',
          enviadoPor: `Sistema Automatizado de Actas de entrega de dotación y/o EPP (${EMAIL_ADMIN})`,
          fechaEnvio: data[i][colMap.marcaTemporal] ? 
            Utilities.formatDate(new Date(data[i][colMap.marcaTemporal]), Session.getScriptTimeZone(), 'yyyy/MM/dd HH:mm:ss z') : 
            fechaFirma,
          dispositivo: datosDispositivo.userAgent || 'Desconocido',
          plataforma: datosDispositivo.platform || 'Desconocido',
          idioma: datosDispositivo.language || 'es',
          idDocumento: docId,
          idAprobacion: id
        };

        agregarPaginaAuditoria_(doc, datosAuditoria);
        
        doc.saveAndClose();
        Logger.log('✅ Documento guardado con página de auditoría');
        
        // 4. Convertir a PDF
        const pdfBlob = docFile.getAs('application/pdf');
        pdfBlob.setName(docFile.getName() + ' - FIRMADO.pdf');
        
        // Guardar en la misma carpeta
        const carpetaDestino = docFile.getParents().next();
        // El PDF firmado contiene datos personales: hereda los permisos privados de la carpeta.
        const pdfFile = carpetaDestino.createFile(pdfBlob);
        
        Logger.log(`✅ PDF generado: ${pdfFile.getUrl()}`);
        
        // ✅ 5. ELIMINAR EL GOOGLE DOCS ORIGINAL
        try {
          docFile.setTrashed(true);
          Logger.log(`🗑️ Google Docs eliminado: ${docId}`);
        } catch (errorEliminar) {
          Logger.log(`⚠️ No se pudo eliminar el GDocs: ${errorEliminar.message}`);
        }
        
        // 6. Actualizar la hoja con FECHA_FIRMA
        const fechaFirmaFormato = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
        
        hoja.getRange(i + 1, colMap.estado + 1).setValue(`Firmado Digitalmente el ${fechaFirmaFormato}`);
        
        // ✅ GUARDAR FECHA EN COLUMNA FECHA_FIRMA
        if (colMap.fechaFirma !== -1) {
          hoja.getRange(i + 1, colMap.fechaFirma + 1).setValue(fechaFirmaFormato);
          Logger.log(`✅ FECHA_FIRMA guardada: ${fechaFirmaFormato}`);
        }
        
        // Actualizar URL con el PDF
        hoja.getRange(i + 1, colMap.urlDoc + 1).setValue(pdfFile.getUrl());
        
        // Guardar info del dispositivo
        if (colMap.dispositivo !== -1) {
          const infoDispositivo = `${datosDispositivo.platform || 'Desconocido'} - ${datosDispositivo.userAgent || 'Desconocido'}`;
          hoja.getRange(i + 1, colMap.dispositivo + 1).setValue(infoDispositivo);
        }
        
        SpreadsheetApp.flush();
        
        Logger.log('✅ Proceso completado: Firma + PDF + Eliminación GDocs');
        
        return "¡Documento firmado exitosamente! El PDF final ha sido generado y el documento temporal eliminado.";
      }
    }
    
    throw new Error("ID de aprobación no encontrado.");
  } catch (error) {
    Logger.log(`❌ Error: ${error.stack}`);
    return 'Error: no se pudo registrar la firma. Intenta de nuevo o contacta al administrador.';
  } finally {
    lock.releaseLock();
  }
}

/**
 * Guarda la firma en base64 como imagen en Drive
 */
function guardarFirmaEnDrive_(firmaBase64, nombreArchivo) {
  try {
    const base64Data = validarFirmaBase64_(firmaBase64);
    const blob = Utilities.newBlob(Utilities.base64Decode(base64Data), 'image/png', nombreArchivo + '.png');
    
    // Guardar en carpeta temporal o carpeta específica
    const carpetaFirmas = obtenerOCrearCarpeta_('Firmas Digitales', null);
    const archivo = carpetaFirmas.createFile(blob);
    
    Logger.log(`✅ Firma guardada: ${archivo.getId()}`);
    return archivo;
  } catch (error) {
    Logger.log(`❌ Error guardando firma: ${error.message}`);
    throw error;
  }
}

/**
 * Agrega página de auditoría al final del documento
 */
function agregarPaginaAuditoria_(doc, datos) {
  try {
    const body = doc.getBody();
    
    // Agregar salto de página
    body.appendPageBreak();
    
    // Título
    const titulo = body.appendParagraph('REGISTRO DE AUDITORÍA DE FIRMA DIGITAL');
    titulo.setHeading(DocumentApp.ParagraphHeading.HEADING1);
    titulo.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
    
    body.appendParagraph(''); // Espacio
    
    // Información
    body.appendParagraph(`Nombre del documento: ${datos.nombreArchivo}`).setBold(true);
    body.appendParagraph(`Fecha y hora de firma: ${datos.fechaFirma}`);
    body.appendParagraph(`Firmado por: ${datos.nombreColaborador}`);
    body.appendParagraph(`Correo electrónico: ${datos.emailColaborador}`);
    body.appendParagraph(`Enviado por: ${datos.enviadoPor}`);
    body.appendParagraph(`Fecha de envío: ${datos.fechaEnvio}`);
    
    body.appendParagraph(''); // Espacio
    
    // Información técnica
    const tecnico = body.appendParagraph('INFORMACIÓN TÉCNICA');
    tecnico.setHeading(DocumentApp.ParagraphHeading.HEADING2);
    
    body.appendParagraph(`Dispositivo: ${datos.dispositivo}`);
    body.appendParagraph(`Plataforma: ${datos.plataforma}`);
    body.appendParagraph(`Idioma: ${datos.idioma}`);
    body.appendParagraph(`ID del documento: ${datos.idDocumento}`);
    body.appendParagraph(`ID de aprobación: ${datos.idAprobacion}`);
    
    body.appendParagraph(''); // Espacio
    
    // Declaración legal
    const legal = body.appendParagraph('VALIDEZ LEGAL');
    legal.setHeading(DocumentApp.ParagraphHeading.HEADING2);
    
    const declaracion = body.appendParagraph(
      'Este documento ha sido firmado digitalmente y cuenta con validez legal según ' +
      'la normativa aplicable. La firma digital tiene la misma validez que la firma manuscrita.'
    );
    declaracion.setItalic(true);
    
    Logger.log('✅ Página de auditoría agregada');
  } catch (error) {
    Logger.log(`❌ Error agregando página de auditoría: ${error.message}`);
  }
}

// =================================================================
// --- MANEJO DE ERRORES DE CÉDULA NO ENCONTRADA ---
// =================================================================

/**
 * ✅ NUEVO: Marca en la hoja cuando una cédula no se encuentra en BD
 */
function marcarCedulaNoEncontrada_(fila, cedula) {
  try {
    const hoja = SpreadsheetApp.openById(ID_HOJA_DE_CALCULO).getSheetByName(NOMBRE_HOJA_RESPUESTAS);
    const headers = hoja.getRange(1, 1, 1, hoja.getLastColumn()).getValues()[0];
    
    const colEstado = headers.indexOf('ESTADO_APROBACION');
    const colNombre = headers.indexOf('NOMBRE_COLABORADOR');
    
    if (colEstado !== -1) {
      hoja.getRange(fila, colEstado + 1)
        .setValue(`❌ CÉDULA NO ENCONTRADA EN BD`)
        .setBackground('#fee')
        .setFontColor('#c00');
    }
    
    if (colNombre !== -1) {
      hoja.getRange(fila, colNombre + 1)
        .setValue(`[CÉDULA ${cedula} NO REGISTRADA]`)
        .setBackground('#fee')
        .setFontColor('#c00');
    }
    
    Logger.log(`❌ Fila ${fila} marcada: Cédula ${cedula} no encontrada`);
  } catch (error) {
    Logger.log(`❌ Error marcando cédula no encontrada: ${error.message}`);
  }
}

/**
 * ✅ NUEVO: Notifica al creador del formulario sobre el error
 */
function notificarCedulaNoEncontrada_(emailCreador, cedula) {
  try {
    const asunto = '⚠️ Error en registro de Acta EPP - Cédula no encontrada';
    
    const cuerpoHtml = `
      <html>
      <body style="font-family: Arial, sans-serif; font-size: 16px;">
        <div style="max-width: 600px; margin: 0 auto; padding: 20px;">
          <h2 style="color: #d9534f;">⚠️ Error al procesar registro</h2>
          
          <p>El formulario de <strong>Acta de Entrega EPP</strong> que acabas de enviar no pudo procesarse.</p>
          
          <div style="background-color: #fee; border-left: 4px solid #c00; padding: 15px; margin: 20px 0;">
            <strong>Motivo:</strong> La cédula <strong>${escaparHtml_(cedula)}</strong> no está registrada en la base de datos de colaboradores.
          </div>
          
          <h3>¿Qué debes hacer?</h3>
          <ol>
            <li>Verifica que el número de cédula ingresado sea correcto</li>
            <li>Si la cédula es correcta, contacta a ${escaparHtml_(EMAIL_ADMIN)} para que agreguen al colaborador a la base de datos</li>
            <li>Una vez solucionado, vuelve a llenar el formulario</li>
          </ol>
          
          <p style="color: #666; font-size: 14px; margin-top: 30px;">
            <strong>Datos del registro:</strong><br>
            Cédula ingresada: ${escaparHtml_(cedula)}<br>
            Fecha: ${new Date().toLocaleString('es-CO')}
          </p>
          
          <hr style="margin: 30px 0; border: none; border-top: 1px solid #eee;">
          <p style="color: #666; font-size: 12px;">
            Este es un correo automático del Sistema de Actas EPP.<br>
            Para soporte: ${escaparHtml_(EMAIL_ADMIN)}
          </p>
        </div>
      </body>
      </html>
    `;
    
    GmailApp.sendEmail(emailCreador, asunto, '', { htmlBody: cuerpoHtml });
    Logger.log(`✅ Notificación enviada a ${emailCreador}`);
  } catch (error) {
    Logger.log(`❌ Error enviando notificación: ${error.message}`);
  }
}

/**
 * ✅ NUEVO: Notifica al admin sobre cédulas no encontradas
 */
function notificarAdminCedulaNoEncontrada_(fila, cedula, emailCreador, datosFormulario) {
  try {
    const asunto = `⚠️ Cédula no encontrada en BD - Fila ${fila}`;
    
    const mensaje = `
Se intentó procesar un registro pero la cédula no existe en la BD:

DATOS DEL REGISTRO:
━━━━━━━━━━━━━━━━━━━━━━━━━━━
• Fila: ${fila}
• Cédula buscada: ${cedula}
• Registrado por: ${emailCreador}
• Fecha: ${new Date().toLocaleString('es-CO')}

ACCIÓN REQUERIDA:
━━━━━━━━━━━━━━━━━━━━━━━━━━━
1. Verificar si la cédula ${cedula} debe estar registrada
2. Si es correcta, agregarla a la hoja "BD"
3. El usuario ${emailCreador} fue notificado

───────────────────────────────
Sistema Automatizado de Actas EPP
    `;
    
    GmailApp.sendEmail(EMAIL_ADMIN, asunto, mensaje);
    Logger.log(`✅ Admin notificado sobre cédula ${cedula}`);
  } catch (error) {
    Logger.log(`❌ Error notificando al admin: ${error.message}`);
  }
}

// =================================================================
// --- GENERACIÓN DE PDF (función original mantenida) ---
// =================================================================

function generarPdfYEnviarParaAprobacion_(e, datosCompletados) {
  try {
    const hojaCalculo = SpreadsheetApp.openById(ID_HOJA_DE_CALCULO);
    const hojaDatos = hojaCalculo.getSheetByName(NOMBRE_HOJA_RESPUESTAS);
    const hojaConfig = hojaCalculo.getSheetByName(NOMBRE_HOJA_CONFIGURACION);
    const numeroFila = e.range.getRow();

    const headers = hojaDatos.getRange(1, 1, 1, hojaDatos.getLastColumn()).getValues()[0];

    const filaDatos = hojaDatos.getRange(numeroFila, 1, 1, hojaDatos.getLastColumn()).getValues()[0];
    
    const datosFilaObj = {};
    headers.forEach((header, index) => {
      if (header) {
        datosFilaObj[header] = filaDatos[index];
      }
    });
    
    datosFilaObj.NOMBRE_COLABORADOR = datosCompletados.nombre;
    datosFilaObj.CARGO_COLABORADOR = datosCompletados.cargo;
    datosFilaObj.SEDE_COLABORADOR = datosCompletados.sede;
    datosFilaObj.EMPRESA_COLABORADOR = datosCompletados.empresa;
    datosFilaObj.CIUDAD_TRABAJO = datosCompletados.ciudad;

    Logger.log(`📊 Período de entrega: ${datosFilaObj.PERIODO_DE_ENTREGA || 'NO ENCONTRADO'}`);

    const emailColaborador = datosFilaObj.E_MAIL_COLABORADOR;
    if (!emailColaborador || !esEmailValido_(emailColaborador.trim())) {
      throw new Error(`Email inválido: ${emailColaborador}`);
    }

    const rangoConfig = hojaConfig.getRange(2, 1, hojaConfig.getLastRow() - 1, 6).getValues();
    const mapaConfig = rangoConfig.reduce((mapa, fila) => {
      const sede = fila[0] ? String(fila[0]).trim() : '';
      const empresa = fila[1] ? String(fila[1]).trim() : '';
      
      if (sede && empresa) {
        const clave = `${empresa}-${sede}`;
        mapa[clave] = { 
          urlLogo: fila[2] || '', 
          anchoPx: fila[3] || 100, 
          altoPx: fila[4] || 50, 
          idCarpeta: fila[5] || '' 
        };
      }
      return mapa;
    }, {});
    
    const claveConfig = `${String(datosFilaObj.EMPRESA_COLABORADOR).trim()}-${String(datosFilaObj.SEDE_COLABORADOR).trim()}`;
    Logger.log(`Buscando configuración para: ${claveConfig}`);
    
    const configActual = mapaConfig[claveConfig];
    if (!configActual || !configActual.idCarpeta) {
      Logger.log(`Configuraciones disponibles: ${Object.keys(mapaConfig).join(', ')}`);
      throw new Error(`No se encontró config para: ${claveConfig}`);
    }

    let fechaEntrega;
    const fechaStr = datosFilaObj.FECHA_ENTREGA;

    Logger.log(`📅 Fecha recibida: "${fechaStr}" (tipo: ${typeof fechaStr})`);

    if (fechaStr instanceof Date) {
      fechaEntrega = fechaStr;
    } else if (typeof fechaStr === 'string' && fechaStr.trim() !== '') {
      if (fechaStr.includes('/')) {
        const partes = fechaStr.split('/');
        if (partes.length === 3) {
          const dia = parseInt(partes[0]);
          const mes = parseInt(partes[1]) - 1;
          const año = parseInt(partes[2]);
          fechaEntrega = new Date(año, mes, dia);
          Logger.log(`📅 Parseado desde DD/MM/YYYY: ${fechaEntrega}`);
        }
      } else {
        fechaEntrega = new Date(fechaStr);
      }
    } else {
      fechaEntrega = new Date();
      Logger.log(`⚠️ Usando fecha actual`);
    }

    if (isNaN(fechaEntrega.getTime())) {
      Logger.log(`⚠️ Fecha inválida, usando fecha actual`);
      fechaEntrega = new Date();
    }

    Logger.log(`✅ Fecha final: ${Utilities.formatDate(fechaEntrega, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss')}`);

    const plantillaDoc = DriveApp.getFileById(getConfig_('TEMPLATE_DOC_ID'));
    const carpetaDestino = obtenerCarpetaOrganizada_(
      datosFilaObj.EMPRESA_COLABORADOR,
      datosFilaObj.SEDE_COLABORADOR,
      fechaEntrega
    );

    const fechaFormateada = Utilities.formatDate(fechaEntrega, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    const nombreArchivo = `${fechaFormateada} - ${datosFilaObj.NOMBRE_COLABORADOR} - ${datosFilaObj.SEDE_COLABORADOR}`;
    
    const docCopia = plantillaDoc.makeCopy(nombreArchivo, carpetaDestino);
    const nuevoDoc = DocumentApp.openById(docCopia.getId());
    const cuerpoDoc = nuevoDoc.getBody();

    Logger.log('📝 Reemplazando marcadores...');
    for (const marcador in datosFilaObj) {
      let valor = datosFilaObj[marcador];
      if (valor instanceof Date) {
        valor = Utilities.formatDate(valor, Session.getScriptTimeZone(), 'dd/MM/yyyy');
      }
      const valorStr = String(valor || '');
      cuerpoDoc.replaceText(`{{${marcador}}}`, valorStr);
      
      if (['PERIODO_DE_ENTREGA', 'FECHA_ENTREGA', 'NOMBRE_COLABORADOR'].includes(marcador)) {
        Logger.log(`   ${marcador}: ${valorStr}`);
      }
    }
    
    if (configActual.urlLogo) {
      reemplazarMarcadorConImagen_(cuerpoDoc, '{{URL_LOGO}}', configActual.urlLogo, configActual.anchoPx, configActual.altoPx);
    }
    
    nuevoDoc.saveAndClose();

    // Necesario para que el colaborador, sin cuenta de Google, vea la vista previa antes de firmar.
    // Es temporal: el documento se envía a la papelera al firmar y queda solo el PDF privado.
    docCopia.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    const urlDoc = docCopia.getUrl();
    const idDoc = docCopia.getId();

    const colUrlIndex = headers.indexOf('URL_DOCUMENTO_CREADO');
    if (colUrlIndex === -1) throw new Error('Columna URL_DOCUMENTO_CREADO no encontrada');
    hojaDatos.getRange(numeroFila, colUrlIndex + 1).setValue(urlDoc);
    
    const colDocIdIndex = headers.indexOf('ID_DOCUMENTO_GDOCS');
    if (colDocIdIndex !== -1) {
      hojaDatos.getRange(numeroFila, colDocIdIndex + 1).setValue(idDoc);
    }

    const idAprobacion = Utilities.getUuid();
    const colIdIndex = headers.indexOf('ID_APROBACION');
    const colEstadoIndex = headers.indexOf('ESTADO_APROBACION');
    
    if (colIdIndex === -1) throw new Error('Columna ID_APROBACION no encontrada');
    if (colEstadoIndex === -1) throw new Error('Columna ESTADO_APROBACION no encontrada');
    
    hojaDatos.getRange(numeroFila, colIdIndex + 1).setValue(idAprobacion);
    hojaDatos.getRange(numeroFila, colEstadoIndex + 1).setValue('Pendiente de Firma');
    
    SpreadsheetApp.flush();
    
    Logger.log(`📝 ID generado: ${idAprobacion}`);
    Logger.log(`📄 Documento creado: ${urlDoc}`);

    enviarCorreoFirma_(emailColaborador, datosFilaObj.NOMBRE_COLABORADOR, idAprobacion);
    
    Logger.log(`✅ Proceso completado para fila ${numeroFila}`);

  } catch (error) {
    Logger.log(`❌ ERROR: ${error.stack}`);
    notificarErrorAdmin_(error, e.range.getRow());
    marcarError_(e.range.getRow(), error.message);
  }
}

// =================================================================
// --- FUNCIONES DE APOYO (resto del código igual) ---
// =================================================================

function autoCompletarDatosConFormulario_(e) {
  const libro = SpreadsheetApp.getActiveSpreadsheet();
  const hojaRespuestas = libro.getSheetByName(NOMBRE_HOJA_RESPUESTAS);
  const hojaDB = libro.getSheetByName(NOMBRE_HOJA_DB);

  if (!hojaRespuestas || !hojaDB) {
    Logger.log("❌ Error: Hojas no encontradas");
    return null;
  }

  const cedulaBuscada = e.namedValues['CEDULA_COLABORADOR'][0];
  const filaNueva = e.range.getRow();
  let datosEncontrados = null;

  if (cedulaBuscada && cedulaBuscada.toString().trim() !== "") {
    const datosDB = hojaDB.getRange(2, 1, hojaDB.getLastRow() - 1, 6).getValues();
    
    for (const fila of datosDB) {
      if (fila[1] == cedulaBuscada) {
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

    if (datosEncontrados) {
      const headers = hojaRespuestas.getRange(1, 1, 1, hojaRespuestas.getLastColumn()).getValues()[0];
      
      const colNombre = headers.indexOf('NOMBRE_COLABORADOR');
      const colCargo = headers.indexOf('CARGO_COLABORADOR');
      const colSede = headers.indexOf('SEDE_COLABORADOR');
      const colEmpresa = headers.indexOf('EMPRESA_COLABORADOR');
      const colCiudad = headers.indexOf('CIUDAD_TRABAJO');

      if (colNombre !== -1) hojaRespuestas.getRange(filaNueva, colNombre + 1).setValue(datosEncontrados.nombre);
      if (colCargo !== -1) hojaRespuestas.getRange(filaNueva, colCargo + 1).setValue(datosEncontrados.cargo);
      if (colSede !== -1) hojaRespuestas.getRange(filaNueva, colSede + 1).setValue(datosEncontrados.sede);
      if (colEmpresa !== -1) hojaRespuestas.getRange(filaNueva, colEmpresa + 1).setValue(datosEncontrados.empresa);
      if (colCiudad !== -1) hojaRespuestas.getRange(filaNueva, colCiudad + 1).setValue(datosEncontrados.ciudad);

      Logger.log(`✅ Datos autocompletados para cédula ${cedulaBuscada}`);
    } else {
      Logger.log(`⚠️ Cédula ${cedulaBuscada} no encontrada en BD`);
    }
  }

  calcularPeriodo_(e, hojaRespuestas, filaNueva);
  return datosEncontrados;
}

function calcularPeriodo_(e, hoja, fila) {
  const fechaDesdeFormulario = e.namedValues['FECHA_ENTREGA'][0];
  if (!fechaDesdeFormulario) {
    Logger.log('⚠️ No se encontró FECHA_ENTREGA en el formulario');
    return;
  }

  try {
    let fechaEntrega;
    const fechaStr = fechaDesdeFormulario;
    
    Logger.log(`📅 Calculando período para fecha: "${fechaStr}"`);
    
    if (typeof fechaStr === 'string' && fechaStr.includes('/')) {
      const partes = fechaStr.split('/');
      if (partes.length === 3) {
        const dia = parseInt(partes[0]);
        const mes = parseInt(partes[1]) - 1;
        const año = parseInt(partes[2]);
        fechaEntrega = new Date(año, mes, dia);
      } else {
        fechaEntrega = new Date(fechaStr);
      }
    } else {
      fechaEntrega = new Date(fechaStr);
    }
    
    if (isNaN(fechaEntrega.getTime())) {
      Logger.log(`⚠️ Fecha inválida: ${fechaStr}`);
      return;
    }

    const mes = fechaEntrega.getMonth();
    let textoPeriodo = "";
    
    if (mes <= 3) {
      textoPeriodo = "Primer periodo o primer cuatrimestre del año";
    } else if (mes <= 7) {
      textoPeriodo = "Segundo periodo o segundo cuatrimestre del año";
    } else {
      textoPeriodo = "Tercer periodo o tercer cuatrimestre del año";
    }

    Logger.log(`✅ Período calculado: "${textoPeriodo}"`);

    const headers = hoja.getRange(1, 1, 1, hoja.getLastColumn()).getValues()[0];
    const colPeriodo = headers.indexOf('PERIODO_DE_ENTREGA');
    
    if (colPeriodo !== -1) {
      hoja.getRange(fila, colPeriodo + 1).setValue(textoPeriodo);
      Logger.log(`✅ Período guardado`);
    }
  } catch (error) {
    Logger.log(`❌ Error calculando período: ${error.message}`);
  }
}

function enviarCorreoFirma_(email, nombre, idAprobacion) {
  const urlWebApp = PropertiesService.getScriptProperties().getProperty('WEBAPP_URL');
  
  if (!urlWebApp) {
    Logger.log('❌ ERROR: No hay URL configurada');
    throw new Error('URL de Web App no configurada');
  }
  
  const urlFirma = `${urlWebApp}?id=${idAprobacion}`;
  
  Logger.log(`📧 Enviando correo a: ${email}`);

  const asunto = `Firma Digital Requerida - Acta de Entrega Dotación y/o EPP`;
  const cuerpoHtml = `
    <html>
      <body style="font-family: Arial, sans-serif; font-size: 16px; line-height: 1.6;">
        <div style="max-width: 600px; margin: 0 auto; padding: 20px;">
          <h2 style="color: #2c5282;">Firma Digital de Acta de Entrega</h2>
          <p>Hola <strong>${escaparHtml_(nombre)}</strong>,</p>
          <p>Tu acta de entrega de dotación y/o EPP está lista para ser firmada digitalmente.</p>
          
          <div style="text-align: center; margin: 30px 0;">
            <a href="${urlFirma}" 
               style="background-color:#4CAF50; color:white; padding:15px 30px; 
                      text-decoration:none; border-radius:8px; display:inline-block;
                      font-size:18px; font-weight:bold;">
               FIRMAR DOCUMENTO
            </a>
          </div>
          
          <p><strong>Instrucciones:</strong></p>
          <ol>
            <li>Haz clic en el botón "FIRMAR DOCUMENTO"</li>
            <li>Revisa cuidadosamente el contenido del acta</li>
            <li>Si todo es correcto, confirma tu firma digital</li>
          </ol>
          
          <p style="color: #666; font-size: 14px;">
            Si el botón no funciona, copia este enlace en tu navegador:<br>
            <a href="${urlFirma}">${urlFirma}</a>
          </p>
          
          <hr style="margin: 30px 0; border: none; border-top: 1px solid #eee;">
          <p style="color: #666; font-size: 12px;">
            Este es un correo automático. La firma digital tiene validez legal.
          </p>
        </div>
      </body>
    </html>`;

  GmailApp.sendEmail(email, asunto, "", { htmlBody: cuerpoHtml });
  Logger.log(`✅ Correo enviado`);
}

function reemplazarMarcadorConImagen_(cuerpoDoc, marcador, urlImagen, ancho, alto) {
  try {
    if (!urlImagen) {
      Logger.log('⚠️ URL de imagen vacía');
      return;
    }
    
    let idImagen = null;
    let match = urlImagen.match(/\/d\/([a-zA-Z0-9-_]+)/);
    if (match) {
      idImagen = match[1];
    } else {
      match = urlImagen.match(/id=([a-zA-Z0-9-_]+)/);
      if (match) {
        idImagen = match[1];
      }
    }
    
    if (!idImagen) {
      Logger.log(`❌ No se pudo extraer ID de la URL: ${urlImagen}`);
      return;
    }

    const resultadoBusqueda = cuerpoDoc.findText(marcador);
    if (resultadoBusqueda) {
      const elemento = resultadoBusqueda.getElement();
      const blobImagen = DriveApp.getFileById(idImagen).getBlob();
      const parrafo = elemento.getParent().asParagraph();
      parrafo.clear();
      const imagenInsertada = parrafo.appendInlineImage(blobImagen);
      
      const anchoNum = Number(ancho) || 100;
      const altoNum = Number(alto) || 50;
      
      imagenInsertada.setWidth(anchoNum).setHeight(altoNum);
      Logger.log(`✅ Logo insertado`);
    }
  } catch (error) {
    Logger.log(`❌ Error insertando imagen: ${error.message}`);
  }
}

function esEmailValido_(email) {
  const regex = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
  return regex.test(email);
}

function notificarErrorAdmin_(error, fila) {
  GmailApp.sendEmail(
    EMAIL_ADMIN,
    "❌ Error en Automatización de Actas EPP",
    `Error en fila ${fila}:\n\n${error.message}\n\nStack:\n${error.stack}`
  );
}

function marcarError_(fila, mensaje) {
  try {
    const hoja = SpreadsheetApp.openById(ID_HOJA_DE_CALCULO).getSheetByName(NOMBRE_HOJA_RESPUESTAS);
    const headers = hoja.getRange(1, 1, 1, hoja.getLastColumn()).getValues()[0];
    const colEstado = headers.indexOf('ESTADO_APROBACION');
    if (colEstado !== -1) {
      hoja.getRange(fila, colEstado + 1).setValue(`ERROR: ${mensaje}`);
    }
  } catch (e) {
    Logger.log(`❌ Error marcando error: ${e.message}`);
  }
}

function obtenerCarpetaOrganizada_(empresa, sede, fecha) {
  try {
    const año = Utilities.formatDate(fecha, Session.getScriptTimeZone(), 'yyyy');
    const mes = Utilities.formatDate(fecha, Session.getScriptTimeZone(), 'MM - MMMM');
    
    let carpetaRaiz = obtenerOCrearCarpeta_('Actas EPP Firmadas', null);
    let carpetaEmpresa = obtenerOCrearCarpeta_(empresa, carpetaRaiz);
    let carpetaSede = obtenerOCrearCarpeta_(sede, carpetaEmpresa);
    let carpetaAño = obtenerOCrearCarpeta_(año, carpetaSede);
    let carpetaMes = obtenerOCrearCarpeta_(mes, carpetaAño);
    
    Logger.log(`📁 Carpeta: ${empresa}/${sede}/${año}/${mes}`);
    
    return carpetaMes;
  } catch (error) {
    Logger.log(`❌ Error creando carpetas: ${error.message}`);
    throw error;
  }
}

function obtenerOCrearCarpeta_(nombreCarpeta, carpetaPadre) {
  try {
    let carpetas;
    
    if (carpetaPadre) {
      carpetas = carpetaPadre.getFoldersByName(nombreCarpeta);
    } else {
      carpetas = DriveApp.getFoldersByName(nombreCarpeta);
    }
    
    if (carpetas.hasNext()) {
      return carpetas.next();
    } else {
      if (carpetaPadre) {
        return carpetaPadre.createFolder(nombreCarpeta);
      } else {
        return DriveApp.createFolder(nombreCarpeta);
      }
    }
  } catch (error) {
    Logger.log(`❌ Error en obtenerOCrearCarpeta_: ${error.message}`);
    throw error;
  }
}

// (Continúa con funciones de verificación, testing y recordatorios igual que tu código)

function verificarEstructura() {
  exigirAcceso_(); // función de mantenimiento: no expuesta a usuarios sin permiso
  const hoja = SpreadsheetApp.openById(ID_HOJA_DE_CALCULO).getSheetByName(NOMBRE_HOJA_RESPUESTAS);
  const headers = hoja.getRange(1, 1, 1, hoja.getLastColumn()).getValues()[0];
  
  Logger.log('=== ESTRUCTURA ACTUAL ===');
  headers.forEach((header, index) => {
    Logger.log(`${String.fromCharCode(65 + index)} (${index + 1}): "${header}"`);
  });
  
  const required = [
    'CEDULA_COLABORADOR', 'E_MAIL_COLABORADOR', 'NOMBRE_COLABORADOR',
    'URL_DOCUMENTO_CREADO', 'ID_APROBACION', 'ESTADO_APROBACION', 'FECHA_FIRMA'
  ];
  
  Logger.log('\n=== VERIFICACIÓN ===');
  required.forEach(col => {
    const index = headers.indexOf(col);
    Logger.log(`${index !== -1 ? '✅' : '❌'} ${col}`);
  });
}

// Sistema de recordatorios (igual que tu código)
function enviarRecordatoriosPendientes() {
  exigirAcceso_(); // función de mantenimiento: no expuesta a usuarios sin permiso
  Logger.log('🚀 Iniciando recordatorios...');
  
  try {
    const hoja = SpreadsheetApp.openById(ID_HOJA_DE_CALCULO).getSheetByName(NOMBRE_HOJA_RESPUESTAS);
    const data = hoja.getDataRange().getValues();
    const headers = data.shift();
    
    const colMap = {
      creador: headers.indexOf('Dirección de correo electrónico'),
      nombre: headers.indexOf('NOMBRE_COLABORADOR'),
      cedula: headers.indexOf('CEDULA_COLABORADOR'),
      email: headers.indexOf('E_MAIL_COLABORADOR'),
      estado: headers.indexOf('ESTADO_APROBACION')
    };

    const pendientesPorCreador = data.reduce((acc, row) => {
      const estado = row[colMap.estado];
      const creadorEmail = row[colMap.creador];

      if (estado === 'Pendiente de Firma' && creadorEmail) {
        if (!acc[creadorEmail]) {
          acc[creadorEmail] = [];
        }
        
        acc[creadorEmail].push({
          nombre: row[colMap.nombre],
          cedula: row[colMap.cedula],
          email: row[colMap.email],
          estado: estado
        });
      }
      return acc;
    }, {});

    const creadoresNotificados = Object.keys(pendientesPorCreador);
    if (creadoresNotificados.length === 0) {
      Logger.log('✅ No hay firmas pendientes');
      return;
    }

    Logger.log(`📧 Notificando a ${creadoresNotificados.length} creadores`);

    for (const emailCreador in pendientesPorCreador) {
      const registrosPendientes = pendientesPorCreador[emailCreador];
      enviarCorreoDeRecordatorio_(emailCreador, registrosPendientes);
    }

  } catch (error) {
    Logger.log(`❌ ERROR: ${error.stack}`);
    notificarErrorAdmin_(error, 'Proceso de Recordatorios');
  }
}

function enviarCorreoDeRecordatorio_(emailDestino, registros) {
  const asunto = "⚠️ Actas EPP Pendientes de firma";
  const tablaHtml = crearTablaHtmlPendientes_(registros);

  const cuerpoHtml = `
    <html>
    <body style="font-family: Arial, sans-serif; font-size: 16px;">
      <div style="max-width: 700px; margin: 0 auto; padding: 20px;">
        <p>Cordial saludo,</p>
        <p>Realizando seguimiento, se evidencia la falta de firma de los siguientes colaboradores:</p>
        
        ${tablaHtml}
        
        <p>Por favor, contacta a los colaboradores para que completen el proceso de firma.</p>
      </div>
    </body>
    </html>`;
  
  try {
    GmailApp.sendEmail(emailDestino, asunto, "", { htmlBody: cuerpoHtml });
    Logger.log(`✅ Recordatorio enviado a ${emailDestino}`);
  } catch (error) {
    Logger.log(`❌ Error: ${error.message}`);
  }
}

function crearTablaHtmlPendientes_(registros) {
  let filas = '';
  registros.forEach(reg => {
    filas += `
      <tr style="border-bottom: 1px solid #ddd;">
        <td style="padding: 12px;">${escaparHtml_(reg.nombre)}</td>
        <td style="padding: 12px;">${escaparHtml_(reg.cedula)}</td>
        <td style="padding: 12px;">${escaparHtml_(reg.email)}</td>
        <td style="padding: 12px; color: #d9534f; font-weight: bold;">${escaparHtml_(reg.estado)}</td>
      </tr>`;
  });

  return `
    <table style="width: 100%; border-collapse: collapse; margin: 25px 0;">
      <thead>
        <tr style="background-color: #f2f2f2;">
          <th style="padding: 12px;">NOMBRE</th>
          <th style="padding: 12px;">CÉDULA</th>
          <th style="padding: 12px;">E-MAIL</th>
          <th style="padding: 12px;">ESTADO</th>
        </tr>
      </thead>
      <tbody>
        ${filas}
      </tbody>
    </table>`;
}

function crearTriggerRecordatorio() {
  exigirAcceso_(); // función de mantenimiento: no expuesta a usuarios sin permiso
  const nombreFuncion = 'enviarRecordatoriosPendientes';
  
  const triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(trigger => {
    if (trigger.getHandlerFunction() === nombreFuncion) {
      ScriptApp.deleteTrigger(trigger);
    }
  });
  
  ScriptApp.newTrigger(nombreFuncion)
    .timeBased()
    .everyDays(1)
    .atHour(8)
    .create();
  
  Logger.log('✅ Trigger de recordatorios creado');
}
