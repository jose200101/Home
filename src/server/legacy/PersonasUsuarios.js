/**
 * CRUD Personas y Usuarios
 * - PERSONAS: id_persona, nombre_persona, fecha_nacimiento, genero, telefono, estado
 * - USUARIOS: id, nombre_persona, nombre_usuario, contrasenia, rol, estado
 */

function _normHeader_(s) {
  return String(s || "")
    .trim()
    .toLowerCase()
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .replace(/\s+/g, "_");
}

function _buildHeaderIndex_(headers) {
  const map = {};
  (headers || []).forEach((h, i) => {
    const k = _normHeader_(h);
    if (k) map[k] = i;
  });
  return map;
}

function _pickIdx_(idx, aliases) {
  for (const a of aliases) {
    const k = _normHeader_(a);
    if (idx.hasOwnProperty(k)) return idx[k];
  }
  return -1;
}

function _readSheetObjects_(sheetName) {
  const sh = obtenerSheet_(sheetName);
  const lastRow = sh.getLastRow();
  const lastCol = sh.getLastColumn();
  if (lastRow < 2 || lastCol < 1) {
    return { sh, headers: [], idx: {}, values: [], rowStart: 2 };
  }
  const headers = sh.getRange(1, 1, 1, lastCol).getDisplayValues()[0].map(h => String(h || "").trim());
  const idx = _buildHeaderIndex_(headers);
  const values = sh.getRange(2, 1, lastRow - 1, lastCol).getValues();
  return { sh, headers, idx, values, rowStart: 2 };
}

function _isRowEmpty_(row) {
  return !Array.isArray(row) || row.every(v => String(v ?? "").trim() === "");
}

function _toISODate_(v) {
  if (!v) return "";
  if (Object.prototype.toString.call(v) === "[object Date]") {
    if (isNaN(v.getTime())) return "";
    const y = v.getFullYear();
    const m = ("0" + (v.getMonth() + 1)).slice(-2);
    const d = ("0" + v.getDate()).slice(-2);
    return `${y}-${m}-${d}`;
  }
  const s = String(v).trim();
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;
  // dd-mm-yyyy o dd/mm/yyyy
  const m = s.match(/^(\d{1,2})[\/-](\d{1,2})[\/-](\d{4})$/);
  if (m) {
    const dd = ("0" + m[1]).slice(-2);
    const mm = ("0" + m[2]).slice(-2);
    const yy = m[3];
    return `${yy}-${mm}-${dd}`;
  }
  // Intento parse
  const dt = new Date(s);
  if (dt.toString() !== "Invalid Date") return _toISODate_(dt);
  return s;
}

function _findRowById_(values, idIdx, idValue) {
  const target = String(idValue || "").trim();
  if (!target || idIdx < 0) return -1;
  for (let r = 0; r < values.length; r++) {
    const cell = values[r][idIdx];
    if (String(cell ?? "").trim() === target) return r;
  }
  return -1;
}

function _nextNumericId_(values, idIdx) {
  let maxId = 0;
  if (idIdx < 0) return 1;
  values.forEach(row => {
    const n = parseInt(String(row[idIdx] ?? "").trim(), 10);
    if (!isNaN(n)) maxId = Math.max(maxId, n);
  });
  return maxId + 1;
}

// =====================
// PERSONAS
// =====================

function listarPersonasLegacy_(params) {
  params = params || {};
  const env = (typeof env_ === "function") ? env_() : {};
  const sheetName = env.SH_PERSONAS || "PERSONAS";
  const { headers, idx, values } = _readSheetObjects_(sheetName);

  const iId = _pickIdx_(idx, ["id_persona", "id", "persona_id"]);
  const iNombre = _pickIdx_(idx, ["nombre_persona", "nombre", "persona"]);
  const iFecha = _pickIdx_(idx, ["fecha_nacimiento", "fecha_nacimient", "fecha_nac", "fecha"]);
  const iGenero = _pickIdx_(idx, ["genero", "género"]);
  const iTel = _pickIdx_(idx, ["telefono", "teléfono", "celular"]);
  const iEstado = _pickIdx_(idx, ["estado"]);

  const q = String(params.q || "").trim().toLowerCase();
  const estado = String(params.estado || "").trim().toLowerCase();

  const out = [];
  for (const row of values) {
    if (_isRowEmpty_(row)) continue;
    const item = {
      id_persona: iId >= 0 ? String(row[iId] ?? "").trim() : "",
      nombre_persona: iNombre >= 0 ? String(row[iNombre] ?? "").trim() : "",
      fecha_nacimiento: iFecha >= 0 ? _toISODate_(row[iFecha]) : "",
      genero: iGenero >= 0 ? String(row[iGenero] ?? "").trim() : "",
      telefono: iTel >= 0 ? String(row[iTel] ?? "").trim() : "",
      estado: iEstado >= 0 ? String(row[iEstado] ?? "").trim() : ""
    };

    if (estado && String(item.estado || "").toLowerCase() !== estado) continue;
    if (q) {
      const hay = `${item.id_persona} ${item.nombre_persona} ${item.telefono} ${item.genero}`.toLowerCase();
      if (!hay.includes(q)) continue;
    }
    out.push(item);
  }

  // Orden por id asc (numérico si aplica)
  out.sort((a, b) => {
    const na = parseInt(a.id_persona, 10);
    const nb = parseInt(b.id_persona, 10);
    if (!isNaN(na) && !isNaN(nb)) return na - nb;
    return String(a.id_persona).localeCompare(String(b.id_persona));
  });
  return out;
}

function listarPersonasActivasLegacy_() {
  const all = listarPersonasLegacy_({ estado: "Activo" });
  return (all || []).map(p => ({ id_persona: p.id_persona, nombre_persona: p.nombre_persona }));
}

function guardarPersonaLegacy_(data) {
  data = data || {};
  // Nota: este proyecto es un WebApp (script independiente). En scripts NO vinculados
  // a un Spreadsheet/Doc, getDocumentLock() retorna null y provoca el error:
  // "Cannot read properties of null (reading 'waitLock')".
  // Por eso usamos ScriptLock, que funciona en cualquier contexto.
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const env = (typeof env_ === "function") ? env_() : {};
    const sheetName = env.SH_PERSONAS || "PERSONAS";
    const { sh, idx, values } = _readSheetObjects_(sheetName);

    const iId = _pickIdx_(idx, ["id_persona", "id", "persona_id"]);
    const iNombre = _pickIdx_(idx, ["nombre_persona", "nombre", "persona"]);
    const iFecha = _pickIdx_(idx, ["fecha_nacimiento", "fecha_nacimient", "fecha_nac", "fecha"]);
    const iGenero = _pickIdx_(idx, ["genero", "género"]);
    const iTel = _pickIdx_(idx, ["telefono", "teléfono", "celular"]);
    const iEstado = _pickIdx_(idx, ["estado"]);

    const nombre = String(data.nombre_persona || "").trim();
    if (!nombre) throw new Error("El nombre de la persona es requerido.");

    let id = String(data.id_persona || "").trim();
    const isNew = !id;
    if (isNew) {
      // Genera consecutivo
      const next = _nextNumericId_(values, iId);
      id = String(next);
    }

    const rowIdx = _findRowById_(values, iId, id);

    const payload = {
      id_persona: id,
      nombre_persona: nombre,
      fecha_nacimiento: _toISODate_(data.fecha_nacimiento),
      genero: String(data.genero || "").trim(),
      telefono: String(data.telefono || "").trim(),
      estado: String(data.estado || "Activo").trim() || "Activo"
    };

    const lastCol = sh.getLastColumn();
    const headers = sh.getRange(1, 1, 1, lastCol).getDisplayValues()[0];
    const hIdx = _buildHeaderIndex_(headers);

    const colId = _pickIdx_(hIdx, ["id_persona", "id", "persona_id"]);
    const colNombre = _pickIdx_(hIdx, ["nombre_persona", "nombre", "persona"]);
    const colFecha = _pickIdx_(hIdx, ["fecha_nacimiento", "fecha_nacimient", "fecha_nac", "fecha"]);
    const colGenero = _pickIdx_(hIdx, ["genero", "género"]);
    const colTel = _pickIdx_(hIdx, ["telefono", "teléfono", "celular"]);
    const colEstado = _pickIdx_(hIdx, ["estado"]);

    const setCell = (arr, col, val) => { if (col >= 0) arr[col] = val; };

    if (rowIdx >= 0) {
      // Update
      const existing = sh.getRange(rowIdx + 2, 1, 1, lastCol).getValues()[0];
      const row = existing.slice();
      setCell(row, colId, payload.id_persona);
      setCell(row, colNombre, payload.nombre_persona);
      setCell(row, colFecha, payload.fecha_nacimiento);
      setCell(row, colGenero, payload.genero);
      setCell(row, colTel, payload.telefono);
      setCell(row, colEstado, payload.estado);
      sh.getRange(rowIdx + 2, 1, 1, lastCol).setValues([row]);
    } else {
      // Create
      const row = new Array(lastCol).fill("");
      setCell(row, colId, payload.id_persona);
      setCell(row, colNombre, payload.nombre_persona);
      setCell(row, colFecha, payload.fecha_nacimiento);
      setCell(row, colGenero, payload.genero);
      setCell(row, colTel, payload.telefono);
      setCell(row, colEstado, payload.estado);
      sh.appendRow(row);
    }

    return { ok: true, id_persona: payload.id_persona };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

function eliminarPersonaLegacy_(id_persona) {
  const env = (typeof env_ === "function") ? env_() : {};
  const sheetName = env.SH_PERSONAS || "PERSONAS";
  const { sh, idx, values } = _readSheetObjects_(sheetName);

  const iId = _pickIdx_(idx, ["id_persona", "id", "persona_id"]);
  const rowIdx = _findRowById_(values, iId, id_persona);
  if (rowIdx < 0) return { ok: true };

  sh.deleteRow(rowIdx + 2);
  return { ok: true };
}

// =====================
// USUARIOS
// =====================

function listarUsuariosLegacy_(params = {}) {
  const q = String(params.q || "").trim().toLowerCase();
  const estado = String(params.estado || "").trim().toLowerCase();
  return _readUsers_()
    .filter(u => (!estado || u.estado.toLowerCase() === estado) &&
      (!q || [u.id, u.nombreCompleto, u.nombre_usuario, u.rol].join(" ").toLowerCase().includes(q)))
    .map(u => {
      const credential = homeCredential_(u.contrasenia);
      return {
        id: u.id, nombre_persona: u.nombreCompleto, nombre_usuario: u.nombre_usuario,
        rol: u.rol, estado: u.estado, requiereRestablecer: !credential ||
          Boolean(credential.temporaryUntil && credential.temporaryUntil <= Date.now()),
      };
    })
    .sort((a, b) => a.nombre_usuario.localeCompare(b.nombre_usuario));
}

function guardarUsuarioLegacy_(data, envelope) {
  data = data || {};
  const id = String(data.id || "").trim();
  const temporary = id ? null : homeNewTemporary_();
  return homeWithAuthLock_(() => {
    const session = homeLegacyAuthorize_([envelope]);
    const table = homeUsersTable_();
    const existing = id ? homeFindAccount_(table, id) : null;
    const username = String(data.nombre_usuario || "").trim();
    const person = String(data.nombre_persona || "").trim();
    const role = String(data.rol || "").trim();
    const currentState = String(data.estado || "Activo").trim();
    if ((!/^[A-Za-z0-9][A-Za-z0-9_.@-]{0,99}$/.test(username) && username !== existing?.nombre_usuario) ||
        !username || username.length > 100 || username.startsWith("="))
      throw new Error("Usa un nombre de usuario válido de hasta 100 caracteres.");
    if (!person || person.length > 160 || person.startsWith("="))
      throw new Error("Selecciona una persona válida.");
    if (!/^(admin|administrador|propietario|usuario|integrante)$/i.test(role) && role !== existing?.rol)
      throw new Error("Selecciona un rol válido.");
    if (!/^(activo|inactivo)$/i.test(currentState)) throw new Error("Selecciona un estado válido.");
    if (id === session.id && (!homeUserActive_({ id, estado: currentState }) || !homeIsAdminRole_(role)))
      throw new Error("No puedes desactivar ni quitar el rol administrativo de tu propia cuenta.");
    if (table.users.some(u => u.id !== id && u.nombre_usuario.toLowerCase() === username.toLowerCase()))
      throw new Error("Ya existe un usuario con ese nombre.");

    const userId = id || Utilities.getUuid();
    const values = { id: userId, nombreCompleto: person, nombre_usuario: username, rol: role, estado: currentState };
    if (existing) {
      const credential = homeCredential_(existing.contrasenia);
      if (!credential) throw new Error("Restablece la contraseña de esta cuenta antes de editarla.");
      if ((existing.estado !== currentState || existing.rol !== role ||
          existing.nombre_usuario !== username))
        values.contrasenia = homeEncodeCredential_(credential);
      const range = table.sh.getRange(existing.row, 1, 1, table.width);
      const [row] = range.getValues();
      // Mantener fórmulas ajenas a las columnas de la cuenta.
      const [formulas] = range.getFormulas();
      const next = row.map((value, index) => formulas[index] || value);
      for (const [field, value] of Object.entries(values)) next[table.cols[field]] = value;
      range.setValues([next]);
    } else {
      const row = Array(table.width).fill("");
      values.contrasenia = temporary.encoded;
      for (const [field, value] of Object.entries(values)) row[table.cols[field]] = value;
      table.sh.appendRow(row);
    }
    SpreadsheetApp.flush();
    return { ok: true, id: userId, ...(temporary ? { temporaryPassword: temporary.password } : {}) };
  });
}

function eliminarUsuarioLegacy_(id, envelope) {
  return homeWithAuthLock_(() => {
    const session = homeLegacyAuthorize_([envelope]);
    if (String(id) === session.id) throw new Error("No puedes eliminar tu propia cuenta.");
    const table = homeUsersTable_();
    const target = homeFindAccount_(table, id);
    table.sh.deleteRow(target.row);
    SpreadsheetApp.flush();
    return { ok: true };
  });
}
