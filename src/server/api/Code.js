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
    .addMetaTag("viewport", "width=device-width, initial-scale=1, viewport-fit=cover")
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



function homeUsersSheet_() {
  const ss = _getSpreadsheet_();
  const name = env_().SH_REGISTRO_USUARIOS || CONFIG.SHEET_NAME;
  const sh = ss.getSheetByName(name) || _getSheetByNameInsensitive_(ss, name);
  if (!sh) throw new Error("No existe la hoja de usuarios.");
  return sh;
}

function homeUsersSnapshot_(sh = homeUsersSheet_()) {
  const values = sh.getDataRange().getDisplayValues();
  const [header] = values;
  const idx = _buildHeaderIndex_(header);
  const cols = {
    id: _pickIdx_(idx, ["id"]),
    nombreCompleto: _pickIdx_(idx, ["nombreCompleto", "nombre_persona", "nombre_completo", "persona"]),
    nombre_usuario: _pickIdx_(idx, ["nombre_usuario", "usuario"]),
    contrasenia: _pickIdx_(idx, ["contrasenia", "contraseña", "password"]),
    rol: _pickIdx_(idx, ["rol", "role"]),
    estado: _pickIdx_(idx, ["estado"]),
  };
  if (Object.values(cols).some(col => col < 0)) throw new Error("Faltan encabezados en la hoja de usuarios.");
  return { sh, cols, values, width: header.length };
}

function homeUserRow_(row, index, cols) {
  const user = { row: index + 2 };
  for (const [key, col] of Object.entries(cols)) user[key] = String(row[col] ?? "").trim();
  return user;
}

function homeUsersTable_() {
  const { sh, cols, values, width } = homeUsersSnapshot_();
  const users = values.slice(1).map((row, index) => homeUserRow_(row, index, cols))
    .filter(user => user.id || user.nombre_usuario);
  return { sh, cols, users, width };
}

// Keep a single Sheets snapshot for each lookup. Only the matching row is hydrated.
function homeLookupUser_(field, key, sh) {
  if (!key) return null;
  const { values, cols } = homeUsersSnapshot_(sh);
  const col = cols[field];
  let match = -1;
  for (let i = 1; i < values.length; i++) {
    const value = String(values[i][col] ?? "").trim();
    if ((field === "nombre_usuario" ? value.toLowerCase() : value) !== key) continue;
    if (match !== -1) return null;
    match = i;
  }
  if (match < 0) return null;
  if (field === "nombre_usuario") {
    const id = String(values[match][cols.id] ?? "").trim();
    if (!id || values.some((row, i) => i > 0 && i !== match &&
        String(row[cols.id] ?? "").trim() === id)) return null;
  }
  return homeUserRow_(values[match], match - 1, cols);
}

function _readUsers_() {
  return homeUsersTable_().users;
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
