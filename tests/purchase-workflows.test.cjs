const { test } = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");
const { createHarness } = require("../tools/harness.cjs");

const html = fs.readFileSync(path.join(__dirname, "../dist/Frontend/views/HomePurchases.html"), "utf8");
const ui = vm.createContext({});
vm.runInContext(html.match(/<script>([\s\S]*?)<\/script>/)[1], ui);

function fixture() {
  const h = createHarness();
  const [ana, luis, maria] = h.seed();
  const state = (user) => h.context.homeGetState("token-" + user);
  const visible = (user, personId = "", period = "") => ui.homePurchaseRows(state(user), personId, period);
  const form = {
    name: "Compra ficticia", provider: "", amount: "100.01", date: "2026-11-16",
    mode: "equal", participants: [{ personId: ana.id }, { personId: luis.id }],
  };
  function propose(fields = {}, id = "purchase-ui-0001") {
    const payload = ui.homePurchasePayload({ ...form, ...fields }, maria.id, id, state("maria").today);
    return h.execute("EXPENSE_PURCHASE", payload, "maria", id);
  }
  const respond = (user, decision, id) =>
    h.execute("EXPENSE_RESPOND", { resourceId: "purchase-ui-0001", version: 1, decision }, user, id);
  return { h, form, luis, ana, maria, state, visible, propose, respond };
}

test("el integrante propone y solo los participantes pueden aprobar el reparto", () => {
  const f = fixture();
  f.propose();
  assert.equal(f.propose().duplicate, true);
  assert.equal(f.visible("maria")[0].canRespond, false);
  assert.equal(f.visible("admin")[0].canRespond, false);
  assert.equal(f.visible("ana")[0].canRespond, true);
  assert.equal(f.visible("ana", "", "2026-10").length, 0);
  assert.equal(f.visible("admin", f.maria.id).length, 1);
  assert.equal(f.state("admin").obligations.length, 0);
  assert.throws(() => f.respond("admin", "accept"), /integrante activo vinculado/);
  assert.throws(() => f.respond("maria", "accept"), /participante involucrado/);

  f.respond("ana", "accept");
  assert.equal(f.visible("ana")[0].canRespond, false);
  assert.equal(f.visible("luis")[0].canRespond, true);
  assert.equal(f.visible("admin")[0].version.status, "pending");
  assert.equal(f.state("admin").obligations.length, 0);
  f.respond("luis", "accept", "purchase-response-01");
  assert.equal(f.respond("luis", "accept", "purchase-response-01").duplicate, true);
  assert.equal(f.visible("maria")[0].version.status, "approved");
  const admin = f.state("admin");
  assert.equal(admin.charges[0].cents, 10001);
  assert.deepEqual(Array.from(admin.obligations, obligation => obligation.cents), [5001, 5000]);
});

test("un rechazo cierra la propuesta y no registra una obligación", () => {
  const f = fixture();
  f.propose({ participants: [{ personId: f.ana.id }] });
  assert.equal(f.visible("luis").length, 0);
  f.respond("ana", "reject");
  for (const user of ["ana", "maria", "admin"]) {
    assert.equal(f.visible(user)[0].version.status, "rejected");
    assert.equal(f.visible(user)[0].canRespond, false);
  }
  assert.equal(f.state("admin").charges.length, 0);
  assert.equal(f.state("admin").obligations.length, 0);
});

test("una compra de L 6,300.00 asignada a una sola persona conserva el pago y la aceptación", () => {
  for (const [mode, value] of [["equal"], ["percent", "100"], ["amount", "6,300.00"]]) {
    const f = fixture();
    f.h.context.Utilities.formatDate = () => "2026-12-15";
    const form = {
      name: "Compra individual ficticia", provider: "Comerciante ficticio", date: "2026-12-10",
      amount: "6,300.00", mode, participants: [{ personId: f.ana.id, value }],
    };
    f.propose(form);
    assert.equal(f.propose(form).duplicate, true);
    assert.equal(f.state("admin").obligations.length, 0);
    assert.equal(f.visible("luis").length, 0);
    assert.throws(() => f.respond("maria", "accept"), /participante involucrado/);
    f.respond("ana", "accept", "purchase-response-6300");
    assert.equal(f.respond("ana", "accept", "purchase-response-6300").duplicate, true);
    const state = f.state("admin");
    assert.equal(state.charges.length, 1);
    assert.equal(state.obligations.length, 1);
    const [debt] = state.obligations;
    assert.equal(debt.cents, 630000);
    assert.equal(debt.debtorId, f.ana.id);
    assert.equal(debt.creditorId, f.maria.id);
    assert.equal(state.loans.length, 0);
  }
});

test("la interfaz prepara los tres repartos y valida importes exactos y fechas", () => {
  const f = fixture();
  const split = (mode, a, b) => ({
    mode, participants: [{ personId: f.ana.id, value: a }, { personId: f.luis.id, value: b }],
  });
  f.propose(split("percent", "33.33", "66.67"), "purchase-percent-01");
  f.propose(split("amount", "80,01", "20"), "purchase-amount-01");
  assert.throws(() => f.propose(split("percent", "50", "49.99")), /sumar 100/);
  assert.throws(() => f.propose(split("amount", "80", "20")), /exactamente/);
  assert.throws(() => f.propose({ amount: "100.001" }), /dos decimales/);
  assert.throws(() => f.propose({ date: "2026-11-17" }), /posterior/);
  assert.throws(() => ui.homePurchasePayload(f.form, "", "purchase-unlinked", f.state("maria").today), /integrante activo/);
});

test("reutilizar un reparto exige decisiones nuevas y revisar un rechazo conserva la compra", () => {
  const f = fixture();
  f.propose();
  f.respond("ana", "reject");
  const form = { ...f.form, resourceId: "purchase-ui-0001", expectedVersion: 1,
    mode: "amount", participants: [{ personId: f.ana.id, value: "50" }, { personId: f.luis.id, value: "50.01" }] };
  const revised = ui.homePurchasePayload(form, f.maria.id, "purchase-revision-01", f.state("maria").today);
  f.h.execute("EXPENSE_PURCHASE", revised, "maria", "purchase-revision-01");
  assert.equal(f.visible("ana")[0].version.version, 2);
  for (const user of ["ana", "luis"])
    f.h.execute("EXPENSE_RESPOND", { resourceId: revised.resourceId, version: 2, decision: "accept" }, user);

  const reused = ui.homePurchasePayload({
    ...f.form, name: "Segunda compra", reuseResourceId: revised.resourceId,
  }, f.maria.id, "purchase-reused-01", f.state("maria").today);
  assert.equal(reused.mode, undefined);
  assert.equal(reused.participants, undefined);
  f.h.execute("EXPENSE_PURCHASE", reused, "maria", "purchase-reused-01");
  assert.equal(f.visible("ana")[0].canRespond, true);
  assert.equal(f.visible("ana")[0].version.mode, "amount");
  assert.equal(f.state("admin").charges.length, 1);
});
