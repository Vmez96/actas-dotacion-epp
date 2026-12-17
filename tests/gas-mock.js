// Carga los .js de un proyecto Apps Script en un contexto aislado con servicios simulados.
const fs = require('fs');
const path = require('path');
const vm = require('vm');

function crearContexto({ activeUser = '', effectiveUser = 'owner@empresa.test', props = {}, extra = {} } = {}) {
  const store = Object.assign({}, props);
  const enviados = [];
  const sandbox = {
    console,
    Logger: { log: () => {} },
    Session: {
      getActiveUser: () => ({ getEmail: () => sandbox.__activeUser }),
      getEffectiveUser: () => ({ getEmail: () => effectiveUser }),
      getScriptTimeZone: () => 'America/Bogota',
    },
    PropertiesService: {
      getScriptProperties: () => ({
        getProperty: k => (k in store ? store[k] : null),
        setProperty: (k, v) => { store[k] = v; },
      }),
    },
    HtmlService: {
      createHtmlOutput: html => ({ html, setTitle() { return this; } }),
      createHtmlOutputFromFile: f => ({ file: f, setTitle() { return this; }, setXFrameOptionsMode() { return this; }, addMetaTag() { return this; } }),
      createTemplateFromFile: f => ({ evaluate: () => ({ file: f, setTitle() { return this; }, setXFrameOptionsMode() { return this; }, addMetaTag() { return this; }, setSandboxMode() { return this; } }) }),
      XFrameOptionsMode: { DEFAULT: 'DEFAULT', ALLOWALL: 'ALLOWALL' },
      SandboxMode: { IFRAME: 'IFRAME' },
    },
    LockService: { getScriptLock: () => ({ waitLock() {}, tryLock: () => true, releaseLock() {} }) },
    GmailApp: { sendEmail: (...a) => enviados.push(a) },
    MailApp: { sendEmail: (...a) => enviados.push(a) },
    __activeUser: activeUser,
    __props: store,
    __enviados: enviados,
  };
  Object.assign(sandbox, extra);
  return vm.createContext(sandbox);
}

function cargarProyecto(srcDir, opciones) {
  const ctx = crearContexto(opciones);
  const archivos = fs.readdirSync(srcDir).filter(f => f.endsWith('.js')).sort();
  // Concatenado en un solo script: igual que Apps Script, todas las funciones comparten el ámbito global.
  const codigo = archivos.map(f => fs.readFileSync(path.join(srcDir, f), 'utf8')).join('\n;\n');
  vm.runInContext(codigo, ctx, { filename: srcDir });
  return ctx;
}

module.exports = { cargarProyecto };
