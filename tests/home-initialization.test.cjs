const assert = require("node:assert/strict");
const test = require("node:test");
const { createHarness } = require("../tools/harness.cjs");

const headers = ["id", "fecha", "actor", "tipo", "datos"];
const setup = { name: "Casa de prueba" };

test("configura el hogar una vez sin importar movimientos anteriores", () => {
  const h = createHarness();
  const previous = h.db.insertSheet("PRESTAMOS");
  previous.appendRow(["id", "importe"]);
  previous.appendRow(["anterior-1", 600]);
  const original = structuredClone(previous.rows);
  const id = "setup-home-01";

  assert.equal(h.context.homeGetState("token-admin").initialized, false);
  assert.equal(h.context.homeGetState("token-ana").initialized, false);
  assert.throws(() => h.execute("INIT", setup, "ana", id), /requiere administrador/);
  assert.throws(() => h.execute("DEBT"), /Primero configura el hogar/);
  assert.equal(h.sheets.has("HOME_EVENTOS"), false);

  assert.equal(h.execute("INIT", setup, "admin", id).state.initialized, true);
  assert.equal(h.execute("INIT", setup, "admin", id).duplicate, true);
  assert.throws(() => h.execute("INIT", setup), /ya está configurado/);
  const events = h.sheets.get("HOME_EVENTOS").rows;
  assert.deepEqual(Array.from(events[0]), headers);
  assert.deepEqual(events.slice(1).map(row => row[3]), ["INIT"]);
  assert.deepEqual(previous.rows, original);
  assert.equal(h.context.homeGetState("token-ana").obligations.length, 0);

  const admin = h.execute("PERSON", { name: "Ana", userId: "ana" }).state;
  assert.equal(h.context.homeGetState("token-ana").me, admin.people[0].id);
  assert.equal(h.context.homeGetState("token-luis").me, "");
});

test("reanuda la configuración con una pestaña vacía o con solo encabezados", () => {
  for (const headerIsPresent of [false, true]) {
    const h = createHarness();
    const events = h.db.insertSheet("HOME_EVENTOS");
    if (headerIsPresent) events.appendRow(headers);
    assert.equal(h.context.homeGetState("token-admin").initialized, false);
    assert.equal(events.rows.length, headerIsPresent ? 1 : 0);
    h.execute("INIT", setup);
    assert.deepEqual(Array.from(events.rows[0]), headers);
    assert.equal(events.rows[1][3], "INIT");
    assert.equal(events.rows.length, 2);
  }
});

test("la configuración conserva intactas las pestañas con encabezados o eventos inválidos", () => {
  const badHeader = createHarness();
  const sheet = badHeader.db.insertSheet("HOME_EVENTOS");
  sheet.appendRow(["otro encabezado"]);
  assert.throws(() => badHeader.execute("INIT", setup), /Esquema HOME_EVENTOS no reconocido/);
  assert.deepEqual(sheet.rows, [["otro encabezado"]]);

  const orphan = createHarness();
  orphan.seed();
  const rows = orphan.sheets.get("HOME_EVENTOS").rows;
  rows.splice(1, 1);
  const original = structuredClone(rows);
  assert.throws(() => orphan.execute("INIT", setup), /movimientos sin configuración/);
  assert.deepEqual(rows, original);
});
