/* Servicios de Apps Script en memoria: no llama a Google ni contiene datos reales. */
const vm = require("node:vm");
const { createHash } = require("node:crypto");
const fs = require("node:fs");
const path = require("node:path");
function createHarness() {
  let sequence = 0,
    locked = false;
  const sheets = new Map();
  const cache = new Map();
  const properties = new Map([["SPREADSHEET_ID", "fixture-spreadsheet"]]);
  const users = [
    {
      id: "admin",
      nombreCompleto: "Administración",
      nombre_usuario: "admin",
      rol: "Administrador",
      estado: "Activo",
    },
    {
      id: "ana",
      nombreCompleto: "Ana",
      nombre_usuario: "ana",
      rol: "Integrante",
      estado: "Activo",
    },
    {
      id: "luis",
      nombreCompleto: "Luis",
      nombre_usuario: "luis",
      rol: "Integrante",
      estado: "Activo",
    },
    {
      id: "maria",
      nombreCompleto: "María",
      nombre_usuario: "maria",
      rol: "Integrante",
      estado: "Activo",
    },
  ];
  function sheet(name) {
    const rows = [];
    let maxColumns = 26;
    function write(row, column, values) {
      values.forEach((cells, offset) => {
        const target = rows[row - 1 + offset] ||= [];
        cells.forEach((value, index) => { target[column - 1 + index] = value; });
      });
    }
    const range = (r, c, n, m) => Array.from({ length: n }, (_, i) =>
      Array.from({ length: m }, (_, j) => rows[r - 1 + i]?.[c - 1 + j] ?? ""));
    return {
      name,
      rows,
      getName: () => name,
      getLastRow: () => rows.length,
      getLastColumn: () => rows[0]?.length || 0,
      getMaxColumns: () => maxColumns,
      insertColumnsAfter: (_, count) => { maxColumns += count; },
      getDataRange: () => ({
        getValues: () => structuredClone(rows),
        getDisplayValues: () => rows.map(row => row.map(String)),
      }),
      getRange: (r, c, n = 1, m = 1) => ({
        getDisplayValues: () => range(r, c, n, m).map(row => row.map(String)),
        getValues: () => structuredClone(range(r, c, n, m)),
        getFormulas: () => Array.from({ length: n }, () => Array(m).fill("")),
        setValues: values => write(r, c, values),
        setValue: value => write(r, c, [[value]]),
      }),
      appendRow: (row) => rows.push(structuredClone(row)),
      deleteRow: row => rows.splice(row - 1, 1),
      setFrozenRows: () => {},
    };
  }
  const db = {
    getSheetByName: (name) => sheets.get(name),
    getSheets: () => [...sheets.values()],
    insertSheet: (name) => {
      if (sheets.has(name)) throw Error("Hoja duplicada");
      const sh = sheet(name);
      sheets.set(name, sh);
      return sh;
    },
  };
  const context = vm.createContext({
    console,
    Set,
    Date,
    JSON,
    Math,
    Number,
    String,
    Object,
    Array,
    homeDigest_: value => createHash("sha256").update(value).digest("hex"),
    validateToken: (token) => {
      const user = users.find((u) => "token-" + u.id === token);
      if (user && String(user.estado).toLowerCase() !== "activo")
        throw new Error("La cuenta no está activa.");
      return user ? { ok: true, user: { ...user } } : { ok: false };
    },
    _readUsers_: () => users,
    conexion_: () => db,
    Utilities: {
      getUuid: () => `generated-${++sequence}`,
      formatDate: () => "2026-11-16",
    },
    LockService: {
      getScriptLock: () => ({
        waitLock: () => {
          if (locked) throw Error("Bloqueo concurrente");
          locked = true;
        },
        releaseLock: () => {
          locked = false;
        },
      }),
    },
    SpreadsheetApp: { flush: () => {} },
    CacheService: { getScriptCache: () => ({
      get: key => cache.get(key) ?? null,
      put: (key, value) => cache.set(key, value),
    }) },
    PropertiesService: { getScriptProperties: () => ({
      getProperty: key => properties.get(key) ?? null,
      getProperties: () => Object.fromEntries(properties),
      setProperty: (key, value) => properties.set(key, value),
      deleteProperty: key => properties.delete(key),
    }) },
  });
  for (const name of ["domain/AgreementRules.js", "domain/DashboardModel.js", "domain/InboxModel.js", "HomeDecisionAudit.js", "HomeSuggestions.js", "HomeModuleViews.js", "AgreementEvents.js", "ExpenseEvents.js", "ReimbursementEvents.js", "LoanEvents.js", "CorrectionEvents.js", "CreditEvents.js", "HomeActivity.js", "domain/Currency.js", "HomeCurrency.js", "HomeLedger.js", "HomeAccess.js"])
    vm.runInContext(
      fs.readFileSync(path.join(__dirname, "../dist/Backend", name), "utf8"),
      context,
      { filename: name },
    );
  function execute(type, payload = {}, user = "admin", id) {
    return context.homeExecute("token-" + user, {
      id: id || "request-" + String(++sequence).padStart(12, "0"),
      type,
      payload,
    });
  }
  function administrativeReviewRef(key, personId, representedId) {
    const { revision } = context.homeGetState("token-admin", { view: "review", key, personId, representedId });
    return { key, revision };
  }

  function seed() {
    execute("INIT", { name: "Casa compartida" });
    ["ana", "luis", "maria"].forEach((id, i) =>
      execute("PERSON", { name: ["Ana", "Luis", "María"][i], userId: id }),
    );
    return context.homeGetState("token-admin").people;
  }
  return {
    context,
    execute,
    administrativeReviewRef,
    seed,
    users,
    db,
    sheets,
    get locked() {
      return locked;
    },
  };
}
module.exports = { createHarness };
