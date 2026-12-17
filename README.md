# Actas de entrega de dotación y EPP con firma digital

Sistema en **Google Apps Script** para entregar dotación y elementos de protección personal (EPP) con acta firmada desde el celular. Un formulario registra la entrega, el script genera el acta desde una plantilla, el colaborador la firma en una página web y queda un PDF con página de auditoría.

## Problema

Las actas de entrega de dotación y EPP se imprimían, se firmaban a mano y se archivaban en papel. Era difícil saber quién tenía actas pendientes, se perdían soportes y armar la evidencia para auditorías de SST tomaba tiempo.

## Qué hice

- **Flujo completo desde el formulario:** al registrar una entrega, un trigger busca al colaborador por cédula en la base de datos, completa los datos, genera el acta desde una plantilla de Google Docs con `{{marcadores}}` y envía el enlace de firma por correo.
- **Firma en el celular:** página web (`Aprobacion.html`) con vista previa del acta y firma dibujada en pantalla. Al firmar se genera el PDF con una **página de auditoría** (fecha, hora y dispositivo) y el documento editable se envía a la papelera.
- **Recordatorio diario** (8 a. m.) a quien registró la entrega, con la lista de actas sin firmar. El menú muestra aparte las pendientes de más de 48 horas.
- **Panel web** con indicadores: total, firmadas, pendientes, errores y porcentaje de cumplimiento.
- **Menú de administración en la hoja:** reenviar firma, reiniciar documentos con error, reintentar cédulas no encontradas, buscar por cédula, ver pendientes antiguos y verificar integridad.
- **Auditoría de seguridad y corrección de esta versión pública:**
  - panel y funciones de administración restringidos a una lista de correos (`ALLOWED_USERS`), con cierre por defecto si no hay sesión;
  - las funciones internas quedaron privadas (sufijo `_`) para que `google.script.run` no pueda llamarlas desde el navegador;
  - enlace de firma con UUID validado antes de consultar la hoja;
  - firma validada como PNG en base64 y con tamaño máximo;
  - escape de HTML en correos y en el panel;
  - IDs, correos y URL fuera del código, en Propiedades del script.

## Resultado

- Cada entrega queda con acta firmada y PDF con trazabilidad, sin papel.
- Los pendientes se ven en el panel y se recuerdan solos.
- Los errores de datos (por ejemplo, cédula no encontrada) se avisan y se corrigen desde el menú.

## Estructura

| Archivo | Rol |
|---|---|
| `src/Código.js` | Trigger del formulario, generación del acta, firma, PDF, recordatorios y backend del panel |
| `src/Admin.js` | Menú de administración y herramientas de recuperación |
| `src/Notificaciones.js` | Registro de eventos y alertas al administrador |
| `src/Optimizaciones.js` | Caché e índice de búsqueda para hojas grandes |
| `src/Seguridad.js` | Configuración desde Propiedades del script y control de acceso |
| `src/Aprobacion.html` | Página de firma para el colaborador |
| `src/Dashboard.html` | Panel de indicadores |
| `tests/seguridad.test.js` | Pruebas locales de control de acceso y validación |

## Configuración

1. Crea una hoja con un formulario vinculado y las hojas `FORM`, `BD` (colaboradores), `EMPRESAS_SEDES` y `LOGS_SISTEMA`.
2. Crea la plantilla del acta en Google Docs con los `{{marcadores}}` de las columnas.
3. Sube el código con [clasp](https://github.com/google/clasp) (`clasp push`). Necesitas tu propio `.clasp.json`, que no se incluye.
4. En **Propiedades del script**, define:
   - `SPREADSHEET_ID`, `TEMPLATE_DOC_ID`;
   - `ADMIN_EMAIL`: recibe alertas de errores;
   - `WEBAPP_URL`: URL `/exec` de la implementación;
   - `ALLOWED_USERS`: correos que pueden ver el panel, separados por coma.
5. Despliega la aplicación web y ejecuta la creación de triggers desde el menú.

### Nota sobre el acceso

La página de firma debe abrirla el colaborador sin cuenta de Google, por eso el manifiesto usa acceso `ANYONE_ANONYMOUS`. La protección está en el código:

- la firma solo se acepta con un UUID válido y pendiente;
- el panel y las funciones de administración exigen un correo de `ALLOWED_USERS`. Si Apps Script no entrega el correo del usuario, se niega el acceso;
- para la vista previa, el documento se comparte con enlace de solo lectura de forma temporal y va a la papelera al firmar.

Si el panel no reconoce tu correo, despliega una segunda implementación con acceso `DOMAIN` y úsala solo para el panel.

```bash
npm test   # node --test tests/seguridad.test.js
```

El repositorio no incluye datos, plantillas ni IDs reales.

## Tecnologías

Google Apps Script · Google Sheets, Forms, Docs y Drive · HTML Service · Tailwind CSS · Canvas para firma · clasp · Node (pruebas)

Autor: [Victor Manuel Meza León](https://www.vm3z.com). Software propietario; ver [LICENSE](LICENSE).
