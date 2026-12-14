/**
 * Web App - Control de acceso (Login) usando Google Sheets (pestaña: USUARIOS)
 * Tecnologías: Google Apps Script + HTML Service (Frontend con React + Bootstrap 5 + Babel)
 *
 * IMPORTANTE:
 *  - SPREADSHEET_ID es obligatorio en Script Properties del proyecto.
 *  - La hoja debe llamarse exactamente: USUARIOS
 *  - Encabezados esperados (fila 1): id, nombreCompleto, nombre_usuario, contrasenia, rol, estado
 *    (si cambias nombres, se ajusta automáticamente por encabezado).
 */

/** ==== CONFIG ==== */
const CONFIG = {
  SHEET_NAME: "USUARIOS",
  HEADER_ROW: 1
};

/** Web entry */
function doGet() {
  // Soporta proyectos con carpetas (clasp) y proyectos "planos" (editor).
  const tpl = _createTemplateFromAny_([
    "Frontend/Index",
    "Index",
    "Frontend/Index.html",
    "Index.html"
  ]);

  return tpl.evaluate()
    .addMetaTag("viewport", "width=device-width, initial-scale=1")
    .setTitle("Home · Cuentas del hogar");
}

/** ==== HTML HELPERS (soporta carpetas Frontend/) ==== */
function _buildHtmlCandidates_(name) {
  const clean = name.replace(/\s+/g, "");
  const base = clean.endsWith(".html") ? clean.slice(0, -5) : clean;

  // Orden de preferencia:
  // 1) tal cual (por si ya viene "Frontend/Index")
  // 2) versión sin .html
  // 3) con carpeta Frontend/
  // 4) con .html (para entornos que sí usan el nombre con extensión)
  const candidates = [];
  const pushUnique = (v) => { if (v && candidates.indexOf(v) === -1) candidates.push(v); };

  pushUnique(clean);
  pushUnique(base);

  if (!base.startsWith("Frontend/")) {
    pushUnique("Frontend/" + base);
    pushUnique("Frontend/" + clean);
  }

  pushUnique(base + ".html");
  pushUnique("Frontend/" + base + ".html");

  return candidates;
}

function _createTemplateFromAny_(candidates) {
  let lastErr = null;
  for (const name of candidates) {
    try {
      return HtmlService.createTemplateFromFile(name);
    } catch (e) {
      lastErr = e;
    }
  }
  throw new Error("No se encontró el archivo HTML principal. Probé: " + candidates.join(", ") + ". Error: " + lastErr);
}

function _createHtmlFromAny_(candidates) {
  let lastErr = null;
  for (const name of candidates) {
    try {
      return HtmlService.createHtmlOutputFromFile(name);
    } catch (e) {
      lastErr = e;
    }
  }
  throw new Error("No se encontró el parcial HTML. Probé: " + candidates.join(", ") + ". Error: " + lastErr);
}


/** Helper para incluir archivos HTML parciales */
function include_(filename) {
  const name = String(filename || "").trim();
  const candidates = _buildHtmlCandidates_(name);
  return _createHtmlFromAny_(candidates).getContent();
}

function _getSpreadsheet_() {
  // Una sola ruta: los errores de configuración o acceso detienen la operación.
  return conexion_();
}



function _readUsers_() {
  const ss = _getSpreadsheet_();

  // Preferimos el nombre desde env_() si existe
  let sheetName = CONFIG.SHEET_NAME;
  try {
    if (typeof env_ === "function") {
      const env = env_();
      if (env && env.SH_REGISTRO_USUARIOS) sheetName = String(env.SH_REGISTRO_USUARIOS);
    }
  } catch (e) {}

  const sh = ss.getSheetByName(sheetName) || _getSheetByNameInsensitive_(ss, sheetName);
  if (!sh) throw new Error(`No existe la hoja "${sheetName}".`);

  const values = sh.getDataRange().getDisplayValues();
  if (values.length <= CONFIG.HEADER_ROW) return [];

  const headers = values[CONFIG.HEADER_ROW - 1].map(h => String(h || "").trim());
  const rows = values.slice(CONFIG.HEADER_ROW);

  const idx = {};
  headers.forEach((h, i) => { if (h) idx[h] = i; });

  // Función para obtener valor por encabezado (si no existe, retorna "")
  const get = (row, name) => {
    const i = idx[name];
    return (i === undefined) ? "" : row[i];
  };

  return rows
    .filter(r => r.some(c => String(c || "").trim() !== ""))
    .map(r => ({
      id: get(r, "id"),
      nombreCompleto: get(r, "nombreCompleto") || get(r, "nombre_persona"),
      nombre_usuario: get(r, "nombre_usuario"),
      contrasenia: get(r, "contrasenia"),
      rol: get(r, "rol"),
      estado: get(r, "estado"),
    }));
}

/**
 * Busca una hoja por nombre sin distinguir mayúsculas/minúsculas.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @param {string} name
 * @return {GoogleAppsScript.Spreadsheet.Sheet|null}
 */
function _getSheetByNameInsensitive_(ss, name) {
  try {
    const target = String(name || "").trim().toLowerCase();
    if (!target) return null;

    const sheets = ss.getSheets();
    return sheets.find(s => String(s.getName() || "").trim().toLowerCase() === target) || null;
  } catch (e) {
    return null;
  }
}



/**
 * Diagnóstico rápido de permisos / cuenta Google.
 * Útil para casos donde en móvil se abre con otra cuenta.
 */
function diagnosticoAccesoLegacy_() {
  let eff = "";
  let act = "";
  try { eff = Session.getEffectiveUser().getEmail() || ""; } catch (_) {}
  try { act = Session.getActiveUser().getEmail() || ""; } catch (_) {}
  let id = "";
  try {
    if (typeof env_ === "function") {
      const env = env_();
      id = String(env?.ID_DATABASE || "");
    }
  } catch (_) {}
  return {
    spreadsheetId: id,
    effectiveUser: eff,
    activeUser: act,
    scriptTimeZone: Session.getScriptTimeZone(),
    now: new Date().toISOString(),
  };
}
