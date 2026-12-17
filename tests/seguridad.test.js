const test = require('node:test');
const assert = require('node:assert/strict');
const path = require('path');
const { cargarProyecto } = require('./gas-mock');

const SRC = path.join(__dirname, '..', 'src');
const PROPS = { ALLOWED_USERS: 'sst@empresa.test, Jefe@Empresa.test', ADMIN_EMAIL: 'sst@empresa.test' };
const cargar = activeUser => cargarProyecto(SRC, { activeUser, props: PROPS });

test('visitante anónimo no ve el panel', () => {
  const out = cargar('').doGet({ parameter: {} });
  assert.match(out.html, /Acceso no autorizado/);
});

test('correo fuera de ALLOWED_USERS no ve el panel', () => {
  const out = cargar('otro@empresa.test').doGet({ parameter: {} });
  assert.match(out.html, /Acceso no autorizado/);
});

test('usuario permitido (sin importar mayúsculas) ve el panel', () => {
  const out = cargar('jefe@empresa.test').doGet({ parameter: {} });
  assert.equal(out.file, 'Dashboard');
});

test('endpoints administrativos rechazan anónimos', () => {
  const ctx = cargar('');
  assert.throws(() => ctx.obtenerDatosDashboard(), /no autorizado/);
  assert.throws(() => ctx.ejecutarRecordatoriosManuales(), /no autorizado/);
  assert.throws(() => ctx.enviarRecordatoriosPendientes(), /no autorizado/);
  assert.throws(() => ctx.gestionarEnvioDeFormulario({}), /no autorizado/);
});

test('helpers internos no quedan expuestos a google.script.run', () => {
  const ctx = cargar('');
  for (const n of ['buscarDatosPorId', 'enviarCorreoFirma', 'marcarError', 'guardarFirmaEnDrive', 'procesarRegeneracion']) {
    assert.equal(typeof ctx[n], 'undefined', n + ' sigue siendo pública');
    assert.equal(typeof ctx[n + '_'], 'function', n + '_ no existe');
  }
});

test('firma: rechaza id no UUID antes de tocar la hoja', () => {
  const ctx = cargar('');
  assert.match(ctx.procesarFirmaYGenerarPdf('1', 'data:image/png;base64,AAAA'), /enlace de firma no válido/);
});

test('firma: rechaza formato distinto a PNG base64 y tamaño excesivo', () => {
  const ctx = cargar('');
  const id = '123e4567-e89b-42d3-a456-426614174000';
  assert.match(ctx.procesarFirmaYGenerarPdf(id, 'data:text/html;base64,AAAA'), /Formato de firma/);
  assert.match(ctx.procesarFirmaYGenerarPdf(id, 'data:image/png;base64,<script>'), /Formato de firma/);
  const grande = 'data:image/png;base64,' + 'A'.repeat(800 * 1024);
  assert.match(ctx.procesarFirmaYGenerarPdf(id, grande), /tamaño/);
});

test('escape HTML en correos', () => {
  const ctx = cargar('');
  assert.equal(ctx.escaparHtml_('<img src=x onerror="a">&\''), '&lt;img src=x onerror=&quot;a&quot;&gt;&amp;&#39;');
});

test('doGet con id inválido no consulta la hoja', () => {
  const out = cargar('').doGet({ parameter: { id: "x' OR 1=1" } });
  assert.notEqual(out.file, 'Dashboard');
});
