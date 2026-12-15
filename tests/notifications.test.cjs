const { test } = require("node:test");
const assert = require("node:assert/strict");
const { readFileSync } = require("node:fs");
const { join } = require("node:path");
const vm = require("node:vm");

function fixture() {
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
  });
  for (const file of ["_HomeNotifications", "_HomeRpc"]) {
    const source = readFileSync(join(__dirname, "../dist/Frontend", file + ".html"), "utf8");
    vm.runInContext(source.match(/<script>([\s\S]*?)<\/script>/)[1], context);
  }
  const notes = vm.runInContext("homeNotifications", context);
  return { notes, calls, timers, events, rpc: context.homeRpc, invalid: context.homeNotifyInvalid };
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
  calls[0].success({ ok: true, state: {} });
  assert.equal(notes.getSnapshot().some(item => item.type === "success"), false);
  const second = rpc("homeExecute", "fictitious-token", command);
  assert.deepEqual(calls[0].args, calls[1].args);
  calls[1].success({ ok: true, duplicate: true, state: {} });
  assert.equal((await second).duplicate, true);
  assert.equal(notes.getSnapshot().find(item => item.type === "success").description,
    "Esta operación ya estaba registrada.");
  assert.equal(notes.getSnapshot().some(item => item.type === "loading"), false);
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
