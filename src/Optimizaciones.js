// =================================================================
// OPTIMIZACIONES DE RENDIMIENTO
// =================================================================

/**
 * Sistema de caché para datos de BD
 */
const CACHE_KEY_DB = 'datos_bd_cache';
const CACHE_DURATION = 1800; // 30 minutos

/**
 * Obtiene datos de BD con sistema de caché
 */
function obtenerDatosDBConCache_() {
  const cache = CacheService.getScriptCache();
  let datosJSON = cache.get(CACHE_KEY_DB);
  
  if (datosJSON) {
    Logger.log('✅ Datos obtenidos desde caché');
    return JSON.parse(datosJSON);
  }
  
  const hojaDB = SpreadsheetApp.openById(ID_HOJA_DE_CALCULO).getSheetByName(NOMBRE_HOJA_DB);
  const datos = hojaDB.getRange(2, 1, hojaDB.getLastRow() - 1, 6).getValues();
  
  cache.put(CACHE_KEY_DB, JSON.stringify(datos), CACHE_DURATION);
  Logger.log('✅ Datos guardados en caché');
  
  return datos;
}

/**
 * Invalida el caché de BD (ejecutar cuando se actualice la BD)
 */
function invalidarCacheBD() {
  exigirAcceso_(); // función de mantenimiento: no expuesta a usuarios sin permiso
  CacheService.getScriptCache().remove(CACHE_KEY_DB);
  Logger.log('✅ Caché de BD invalidado');
}

/**
 * Crea índice de búsqueda rápida por ID
 */
function crearIndiceAprobaciones() {
  exigirAcceso_(); // función de mantenimiento: no expuesta a usuarios sin permiso
  const hoja = SpreadsheetApp.openById(ID_HOJA_DE_CALCULO).getSheetByName(NOMBRE_HOJA_RESPUESTAS);
  const data = hoja.getDataRange().getValues();
  const headers = data[0];
  const colId = headers.indexOf('ID_APROBACION');
  
  const indice = {};
  for (let i = 1; i < data.length; i++) {
    const id = data[i][colId];
    if (id) {
      indice[id] = i;
    }
  }
  
  return indice;
}

/**
 * Versión optimizada de autocompletarDatosConFormulario
 * Usar en lugar de la función original para mejor rendimiento
 */
function autoCompletarDatosConFormularioOptimizado_(e) {
  const libro = SpreadsheetApp.getActiveSpreadsheet();
  const hojaRespuestas = libro.getSheetByName(NOMBRE_HOJA_RESPUESTAS);
  
  if (!hojaRespuestas) {
    Logger.log('Error: Hoja no encontrada');
    return null;
  }
  
  const cedulaBuscada = e.namedValues['CEDULA_COLABORADOR'][0];
  const filaNueva = e.range.getRow();
  let datosEncontrados = null;
  
  if (cedulaBuscada && cedulaBuscada.toString().trim() !== '') {
    // ✅ Usar caché en lugar de leer siempre
    const datosDB = obtenerDatosDBConCache_();
    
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
      
      // ✅ BATCH UPDATE - Una sola operación
      const valores = [
        datosEncontrados.nombre,
        datosEncontrados.cargo,
        datosEncontrados.sede,
        datosEncontrados.empresa,
        datosEncontrados.ciudad
      ];
      
      hojaRespuestas.getRange(filaNueva, colNombre + 1, 1, 5).setValues([valores]);
      Logger.log(`✅ Datos autocompletados para cédula ${cedulaBuscada}`);
    } else {
      Logger.log(`⚠️ Cédula ${cedulaBuscada} no encontrada en BD`);
    }
    
    calcularPeriodo_(e, hojaRespuestas, filaNueva);
  }
  
  return datosEncontrados;
}
