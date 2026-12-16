const { test } = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");
const { createHarness } = require("../tools/harness.cjs");

const scripts = ["HomePurchases", "HomeServices", "HomeInbox"].map(name => {
  const html = fs.readFileSync(path.join(__dirname, "../dist/Frontend/views", name + ".html"), "utf8");
  return html.match(/<script>([\s\S]*?)<\/script>/)[1];
}).join("\n");
const inbox = vm.runInNewContext(scripts + "\nhomeInboxRows");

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
