// =================================================================
// --- CONFIGURACIÓN Y CONTROL DE ACCESO ---
// =================================================================
// Todos los IDs y correos se leen de Propiedades del script; no van en el código.
//   SPREADSHEET_ID         ID de la hoja con FORM, BD y EMPRESAS_SEDES
//   TEMPLATE_DOC_ID        ID del Google Doc plantilla del acta
//   ADMIN_EMAIL            Correo que recibe alertas y reportes
//   WEBAPP_URL             URL /exec del despliegue (enlace de firma)
//   ALLOWED_USERS          Correos autorizados para el panel, separados por coma

function getConfig_(clave) {
  const valor = PropertiesService.getScriptProperties().getProperty(clave);
  if (!valor) throw new Error('Falta la propiedad del script ' + clave);
  return valor;
}

function obtenerUsuariosPermitidos_() {
  const raw = PropertiesService.getScriptProperties().getProperty('ALLOWED_USERS') || '';
  return raw.split(',').map(s => s.trim().toLowerCase()).filter(Boolean);
}

function usuarioAutorizado_() {
  const email = String(Session.getActiveUser().getEmail() || '').toLowerCase();
  if (email === '') return false; // visitante anónimo de la web app
  // El propietario del script (menús y triggers instalables) siempre está autorizado.
  const propietario = String(Session.getEffectiveUser().getEmail() || '').toLowerCase();
  return email === propietario || obtenerUsuariosPermitidos_().includes(email);
}

/** Se usa en toda función administrativa expuesta a google.script.run. */
function exigirAcceso_() {
  if (!usuarioAutorizado_()) throw new Error('Acceso no autorizado');
}

/** Escapa texto antes de insertarlo en HTML de correos. */
function escaparHtml_(valor) {
  return String(valor == null ? '' : valor)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;').replace(/'/g, '&#39;');
}

const PATRON_UUID_ = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
const MAX_FIRMA_BYTES_ = 500 * 1024;

function idAprobacionValido_(id) {
  return PATRON_UUID_.test(String(id || ''));
}

/** Acepta solo data:image/png;base64 con tamaño acotado. */
function validarFirmaBase64_(firmaBase64) {
  const texto = String(firmaBase64 || '');
  const prefijo = 'data:image/png;base64,';
  if (texto.indexOf(prefijo) !== 0) throw new Error('Formato de firma no válido');
  const datos = texto.slice(prefijo.length);
  if (!/^[A-Za-z0-9+/=]+$/.test(datos)) throw new Error('Formato de firma no válido');
  if (datos.length * 0.75 > MAX_FIRMA_BYTES_) throw new Error('La firma excede el tamaño permitido');
  return datos;
}

function limpiarDispositivo_(d) {
  const corto = v => String(v == null ? '' : v).slice(0, 300);
  d = d && typeof d === 'object' ? d : {};
  return { userAgent: corto(d.userAgent), platform: corto(d.platform), language: corto(d.language) };
}
