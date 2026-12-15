/** Aplicación de autenticación real sobre servicios Apps Script simulados. */
const crypto = require("node:crypto");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");
const { createHarness } = require("./harness.cjs");

const AUTH_FILES = ["auth/bcryptjs.js", "auth/HomeCredentials.js", "auth/HomeSessions.js", "auth/HomeAccounts.js",
  "Code.js", "PersonasUsuarios.js", "GastosFijos.js", "GastosVariables.js", "GastosNetos.js",
  "Prestamos.js", "LegacyEndpoints.js"];
const DEMO_PASSWORD = "HOME-ficticia-para-pruebas";

function createAuthHarness(harness = createHarness()) {
  const c = harness.context;
  const cache = new Map();
  let now = Date.now();
  c.Date = class extends Date {
    constructor(...args) { super(...(args.length ? args : [now])); }
    static now() { return now; }
  };
  Object.assign(c.Utilities, {
    getUuid: crypto.randomUUID,
    formatDate: ((fallback) => (date, timezone, pattern) => {
      if (pattern !== "yyyy-MM-dd'T'HH:mm:ss") return fallback(date, timezone, pattern);
      return new Intl.DateTimeFormat("sv-SE", { timeZone: timezone, year: "numeric", month: "2-digit",
        day: "2-digit", hour: "2-digit", minute: "2-digit", second: "2-digit" })
        .format(date).replace(" ", "T");
    })(c.Utilities.formatDate),
    DigestAlgorithm: { SHA_256: "SHA_256" },
    Charset: { UTF_8: "UTF_8" },
    computeDigest: (_, text) => Array.from(crypto.createHash("sha256").update(text).digest()),
  });
  c.Session = { getScriptTimeZone: () => "America/Tegucigalpa" };
  c.CacheService = { getScriptCache: () => ({
    get: key => cache.get(key) ?? null,
    put: (key, value) => cache.set(key, value),
    remove: key => cache.delete(key),
  }) };
  c.env_ = () => ({ SH_REGISTRO_USUARIOS: "USUARIOS" });
  c.obtenerSheet_ = name => harness.db.getSheetByName(name);
  for (const file of AUTH_FILES) {
    vm.runInContext(fs.readFileSync(path.join(__dirname, "../dist/Backend", file), "utf8"), c);
  }
  const sh = harness.db.insertSheet("USUARIOS");
  sh.appendRow(["id", "nombre_persona", "nombre_usuario", "contrasenia", "rol", "estado"]);
  for (const u of harness.users) {
    sh.appendRow([u.id, u.nombreCompleto, u.nombre_usuario,
      c.homeHashPassword_(DEMO_PASSWORD, false), u.rol, u.estado]);
  }
  return { ...harness, cache, userRows: sh.rows, advance: ms => { now += ms; } };
}

module.exports = { createAuthHarness, DEMO_PASSWORD };
