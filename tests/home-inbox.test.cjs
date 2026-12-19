const { test } = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");
const { createHarness } = require("../tools/harness.cjs");

const projection = fs.readFileSync(path.join(__dirname, "../dist/Backend/domain/InboxModel.js"), "utf8");
const inbox = vm.runInNewContext(projection + "\nhomeInboxRows_");

test("la bandeja distingue decisión personal, espera y consulta administrativa por versión", () => {
  const h = createHarness();
  const [ana, luis, maria] = h.seed();
  h.execute("EXPENSE_PURCHASE", {
    resourceId: "b11-inbox", expectedVersion: 0, name: "Compra", amount: "100.01",
    date: "2026-10-10", mode: "equal", payerId: ana.id,
    participants: [{ personId: luis.id }, { personId: maria.id }],
  }, "ana");
  const state = role => h.context.homeGetState("token-" + role);
  const luisRow = inbox(state("luis"))[0];
  assert.equal(luisRow.scope, "personal");
  assert.equal(luisRow.command, "EXPENSE_RESPOND");
  assert.equal(luisRow.myCents, 5001);
  assert.match(luisRow.at, /T/);
  assert.equal(inbox(state("admin"))[0].scope, "general");
  assert.equal(inbox(state("ana"))[0].scope, "waiting");
  h.execute("EXPENSE_RESPOND", { resourceId: "b11-inbox", version: 1, decision: "accept" }, "luis");
  assert.equal(inbox(state("luis"))[0].scope, "waiting");
  assert.equal(inbox(state("maria"))[0].scope, "personal");
  h.execute("EXPENSE_RESPOND", { resourceId: "b11-inbox", version: 1, decision: "accept" }, "maria");
  assert.equal(inbox(state("luis")).length, 0);
  assert.equal(state("admin").obligations.reduce((sum, ob) => sum + ob.cents, 0), 10001);
});

test("ordena de la solicitud más antigua a la más reciente y conserva las fechas desconocidas al final", () => {
  const state = {
    admin: false, me: "me", people: [], agreements: [], templates: [], expenseResources: [], obligations: [],
    payments: [{ id: "historico", creditorId: "me", debtorId: "otro", cents: 500, status: "pending" }],
    loans: [
      { id: "new", creditorId: "otro", debtorId: "me", status: "pending", requestedAt: "2026-12-15T00:00:00Z", allowedDecisions: ["accept"] },
      { id: "old", creditorId: "otro", debtorId: "me", status: "pending", requestedAt: "2026-11-10T00:00:00Z", allowedDecisions: ["reject"] },
    ],
  };
  const rows = inbox(state);
  assert.equal(rows.map(r => r.key).join(","), "loan:old,loan:new,payment:historico");
  assert.equal(rows[0].primary, "reject");
  assert.equal(rows[2].at, undefined);
});

test("la revisión del pago anterior coincide en Pendientes y Abonos y rechazar solo libera la reserva", () => {
  const h = createHarness(), [ana, luis] = h.seed();
  const debt = h.execute("DEBT", { name: "Compra anterior", debtorId: ana.id, creditorId: luis.id,
    date: "2026-11-05", due: "2026-11-12", amount: "150.03" });
  const obligationId = debt.state.obligations[0].id;
  const payment = h.execute("PAYMENT", { obligationId, amount: "75.01", date: "2026-11-06" }, "ana");
  const view = (view, section) => h.context.homeGetState("token-luis", { view, section });
  const [row] = view("inbox", "personal").inboxRows;
  const [direct] = view("debts", "reimbursements").payments;
  assert.equal(row.kind, "legacyPayment");
  assert.equal(row.concept, "Compra anterior");
  assert.equal(direct.obligationName, row.concept);
  for (const item of [row.payment, direct]) {
    assert.equal(item.id, payment.id);
    assert.equal(item.cents, 7501);
    assert.equal(item.debtorId, ana.id);
    assert.equal(item.creditorId, luis.id);
  }
  assert.equal(view("debts", "balances").obligations[0].reserved, 7501);
  assert.throws(() => h.execute("REJECT", { paymentId: payment.id }, "luis"), /motivo/i);
  const payload = { paymentId: payment.id, reason: "No recibido" };
  assert.throws(() => h.execute("REJECT", payload, "maria"));
  h.execute("REJECT", payload, "luis", "rechazo-anterior-001");
  assert.equal(h.execute("REJECT", payload, "luis", "rechazo-anterior-001").duplicate, true);
  const [balance] = view("debts", "balances").obligations;
  assert.equal(balance.pending, 15003);
  assert.equal(balance.reserved, 0);
  assert.equal(view("inbox", "personal").inboxRows.length, 0);
});
