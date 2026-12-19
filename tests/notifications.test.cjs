const { test } = require("node:test");
const assert = require("node:assert/strict");
const { readFileSync, readdirSync } = require("node:fs");
const { webcrypto } = require("node:crypto");
const { join } = require("node:path");
const vm = require("node:vm");

function fixture(globals = {}) {
  const timers = new Map();
  const events = [];
  const calls = [];
  let next = 0;
  const google = { script: { get run() {
    const call = {};
    const runner = {
      withSuccessHandler(fn) { call.success = fn; return this; },
      withFailureHandler(fn) { call.failure = fn; return this; },
    };
    return new Proxy(runner, { get(target, key) {
      return target[key] || ((...args) => calls.push({ ...call, key, args }));
    } });
  } } };
  const context = vm.createContext({
    google, window: { dispatchEvent: e => events.push(e.type) }, Event,
    setTimeout: (fn, ms) => (timers.set(++next, { fn, ms }), next),
    clearTimeout: id => timers.delete(id),
    homeLabels: { EXPENSE_PURCHASE: "Propuesta de compra registrada" },
    ...globals,
  });
  for (const file of ["_HomeNotifications", "_HomeRpc"]) {
    const source = readFileSync(join(__dirname, "../dist/Frontend", file + ".html"), "utf8");
    vm.runInContext(source.match(/<script>([\s\S]*?)<\/script>/)[1], context);
  }
  const notes = vm.runInContext("homeNotifications", context);
  return { notes, calls, timers, events, rpc: context.homeRpc, invalid: context.homeNotifyInvalid,
    failure: context.homeRpcFailure, recover: context.homeRpcRecovery, publicMessage: context.homeRpcPublicMessage };
}

test("los avisos respetan su duración, deduplican y conservan las consultas activas", () => {
  const { notes, timers } = fixture();
  const success = notes.show("success", "Guardado");
  assert.equal(notes.show("success", "Guardado"), success);
  notes.show("info", "Información");
  notes.show("warning", "Advertencia");
  const error = notes.show("error", "Error");
  const loading = notes.show("loading", "Cargando");
  assert.equal(notes.show("loading", "Cargando"), loading);
  assert.deepEqual([...timers.values()].map(({ ms }) => ms), [4000, 5000, 7000]);
  for (const timer of [...timers.values()]) timer.fn();
  assert.equal(notes.getSnapshot().length, 2);
  notes.finish(loading);
  assert.equal(notes.getSnapshot().length, 2);
  notes.finish(loading);
  assert.equal(notes.getSnapshot().length, 1);
  notes.dismiss(error);
  assert.equal(notes.getSnapshot().length, 0);
});

test("un fallo incierto permite reenviar exactamente el mismo comando y distingue el duplicado", async () => {
  const { notes, calls, timers, rpc } = fixture();
  const command = { id: "purchase-unique-id", type: "EXPENSE_PURCHASE", payload: { amount: "6300" } };
  const first = rpc("homeExecute", "fictitious-token", command);
  assert.equal(notes.getSnapshot()[0].type, "loading");
  const timedOut = assert.rejects(first, { outcome: "unknown" });
  [...timers.values()].find(timer => timer.ms === 45000).fn();
  await timedOut;
  calls[0].success({ ok: true, id: command.id, state: {} });
  assert.equal(notes.getSnapshot().some(item => item.type === "success"), false);
  const second = rpc("homeExecute", "fictitious-token", command);
  assert.deepEqual(calls[0].args, calls[1].args);
  calls[1].success({ ok: true, id: command.id, duplicate: true, state: {} });
  assert.equal((await second).duplicate, true);
  assert.equal(notes.getSnapshot().find(item => item.type === "success").description,
    "Esta operación ya estaba registrada.");
  assert.equal(notes.getSnapshot().some(item => item.type === "loading"), false);
});

test("una respuesta exitosa con ID ajeno no confirma la operación solicitada", async () => {
  const { notes, calls, rpc } = fixture();
  const sending = rpc("homeExecute", "fictitious-token", { id: "purchase-unique-id", type: "EXPENSE_PURCHASE" });
  calls[0].success({ ok: true, id: "another-operation", state: {} });
  await assert.rejects(sending, { outcome: "unknown" });
  assert.equal(notes.getSnapshot().some(item => item.type === "success"), false);
});

test("se puede recuperar el ID de una compra tras recargar sin guardar su contenido", async () => {
  const entries = new Map();
  const globals = { TextEncoder, crypto: webcrypto, sessionStorage: {
    getItem: key => entries.get(key),
    setItem: (key, value) => entries.set(key, value),
    removeItem: key => entries.delete(key),
  } };
  const request = id => ({ id, type: "EXPENSE_PURCHASE", payload: { resourceId: id, name: "Concepto privado", amount: "6300.00" } });
  const first = await fixture(globals).recover("fictitious-token", request("purchase-original"));
  assert.equal(first.recovered, false);
  const reloaded = fixture(globals);
  const retry = await reloaded.recover("fictitious-token", request("purchase-new-intent"));
  assert.equal(retry.recovered, true);
  assert.equal(JSON.stringify(retry.request), JSON.stringify(first.request));
  assert.doesNotMatch(JSON.stringify([...entries]), /Concepto privado|6300|fictitious-token/);
  retry.confirm();
  const next = await reloaded.recover("fictitious-token", request("purchase-new-intent"));
  assert.equal(next.request.id, "purchase-new-intent");
});

test("recuperar una decisión administrativa conserva su motivo y referencia de revisión", async () => {
  const entries = new Map();
  const sessionStorage = {
    getItem: key => entries.get(key),
    setItem: (key, value) => entries.set(key, value),
    removeItem: key => entries.delete(key),
  };
  const request = {
    id: "original-represented-operation",
    type: "LOAN_DECIDE",
    payload: { loanId: "loan-fake", decision: "accept", reason: "Motivo ficticio" },
    representation: { personId: "person-fake", confirmed: true, reason: "Motivo ficticio",
      review: { key: "loan:loan-fake", revision: "a".repeat(64) } },
  };
  const globals = { TextEncoder, crypto: webcrypto, sessionStorage };
  const first = await fixture(globals).recover("fictitious-token", request);
  const retry = await fixture(globals).recover("fictitious-token", { ...request, id: "new-represented-attempt" });
  assert.equal(retry.recovered, true);
  assert.equal(JSON.stringify(retry.request), JSON.stringify(first.request));
  assert.doesNotMatch(JSON.stringify([...entries]), /person-fake|loan-fake|Motivo ficticio/);
});

test("todo rechazo literal del servidor se clasifica o se mantiene como diagnóstico privado", () => {
  const { failure, publicMessage } = fixture();
  const root = join(__dirname, "../dist/Backend");
  const internal = new Set([
    "Contrato de evento inválido.", "Versión de evento inválida.", "Versión desconocida.",
    "No existe la hoja de usuarios.", "Faltan encabezados en la hoja de usuarios.",
    "No hay una fuente de aleatoriedad disponible.", "obtenerSheet_(NAME): NAME vacío.",
    "Configura SPREADSHEET_ID en Script Properties antes de conectar.",
    "Configura SPREADSHEET_ID en Script Properties con el ID explícito del Spreadsheet de este entorno.",
    "No se pudo abrir el Spreadsheet configurado. Verifica SPREADSHEET_ID y los permisos de la cuenta de ejecución. No se intentó otra conexión.",
  ]);
  for (const entry of readdirSync(root, { recursive: true })) {
    if (!entry.endsWith(".js") || entry.endsWith("bcryptjs.js")) continue;
    const source = readFileSync(join(root, entry), "utf8");
    const candidates = source.matchAll(/(?:\bthrow\s+new\s+Error\(\s*|\bok\s*:\s*false,\s*(?:error|message):\s*)(["'])([^"'\r\n]+)\1\s*(?=[),}])/g);
    for (const [, , raw] of candidates) {
      if (internal.has(raw) || raw.startsWith("Historial ")) assert.equal(publicMessage(raw), "", raw);
      else assert.equal(failure("homeExecute", "ScriptError: " + raw).outcome, "failed", entry + ": " + raw);
    }
    for (const [, label, limit] of source.matchAll(/homeText_\([^,]+,\s*"([^"]+)"(?:,\s*(\d+))?\s*\)/g)) {
      const message = label + " es requerido y debe tener como máximo " + (limit || 160) + " caracteres.";
      assert.ok(publicMessage(message), entry + ": " + message);
    }
  }
  for (const raw of ["La fecha debe estar entre la fecha del préstamo y hoy.",
    "La fecha debe estar entre el pago al proveedor y hoy.",
    "La factura no está pendiente de pago o no tienes autorización."]) {
    assert.equal(failure("homeExecute", raw).message, raw);
  }
  assert.equal(failure("homeExecute", "No existe la hoja XYZ token-prueba").outcome, "unknown");
});

test("una validación conocida y la expiración se distinguen de un fallo interno", async () => {
  const { notes, calls, events, rpc } = fixture();
  const rejection = rpc("guardarGastoFijo");
  calls[0].success({ ok: false, message: "Selecciona una fecha válida." });
  await assert.rejects(rejection, { outcome: "failed", message: "Selecciona una fecha válida." });
  const session = rpc("listarPrestamos");
  calls[1].failure({ message: "Exception: Sesión vencida. Vuelve a ingresar." });
  await assert.rejects(session, /Sesión vencida/);
  assert.deepEqual(events, ["home-session-expired"]);
  const read = rpc("homeGetState");
  calls[2].failure({ message: "Stack overflow in internalSheet: test-secret-123" });
  await assert.rejects(read, /No se pudo cargar las cuentas/);
  assert.equal(notes.getSnapshot().some(item => item.description.includes("test-secret-123")), false);
});

test("la validación nativa anuncia solamente el primer control inválido", () => {
  const { invalid, notes } = fixture();
  const field = { willValidate: true, validity: { valid: false, valueMissing: true },
    getAttribute: () => "Fecha de pago" };
  const second = { ...field, getAttribute: () => "Monto" };
  field.form = second.form = { elements: [field, second] };
  invalid({ target: second });
  invalid({ target: field });
  assert.equal(notes.getSnapshot().length, 1);
  assert.equal(notes.getSnapshot()[0].type, "warning");
  assert.match(notes.getSnapshot()[0].description, /Fecha de pago.*obligatorio/);
});
