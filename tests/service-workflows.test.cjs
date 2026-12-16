const { test } = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");
const { createHarness } = require("../tools/harness.cjs");

const ui = vm.createContext({});
for (const name of ["HomePurchases", "HomeServices", "HomeDashboard"]) {
  const view = fs.readFileSync(path.join(__dirname, "../dist/Frontend/views", name + ".html"), "utf8");
  vm.runInContext(view.match(/<script>([\s\S]*?)<\/script>/)[1], ui);
}

test("un ocasional de esquema 2 sin recurso ofrece decisión al integrante correcto", () => {
  const h = createHarness();
  const [ana, luis] = h.seed();
  const resourceId = "historical-occasional";
  h.execute("AGREEMENT_PROPOSE", { expectedVersion: 0, proposal: { resourceId, kind: "occasional",
    mode: "equal", payerId: ana.id, amountCents: 20000,
    participants: [{ personId: ana.id }, { personId: luis.id }],
  } }, "ana");
  const rows = user => (ui.homeHistoricalAgreementRows || (() => []))(h.context.homeGetState("token-" + user), "");
  const [pending] = rows("luis");
  assert.equal(pending?.canRespond, true);
  const state = user => h.context.homeGetState("token-" + user);
  assert.equal(ui.homeDashboardModel_(state("luis"), "", "2026-01").counts.agreements, 1);
  assert.equal(rows("maria").length, 0);
  assert.equal(rows("admin")[0].canRespond, false);
  assert.equal(rows("admin")[0].canCancel, true);
  assert.equal(rows("ana")[0].canCancel, true);
  assert.equal(rows("luis")[0].canCancel, false);
  assert.throws(() => h.execute("AGREEMENT_RESPOND", { resourceId, version: 1, decision: "reject" }, "maria"));
  h.execute("AGREEMENT_RESPOND", ui.homeAgreementPayload("AGREEMENT_RESPOND",
    { resourceId, version: pending.current.version, decision: "reject" }), "luis");
  assert.equal(rows("luis")[0].canRespond, false);
  assert.equal(rows("luis")[0].current.status, "rejected");
  assert.equal(ui.homeDashboardModel_(state("luis"), "", "2026-01").counts.agreements, 0);
  h.execute("AGREEMENT_CANCEL", { resourceId, version: 1 }, "ana");
  assert.equal(rows("luis")[0].current.status, "cancelled");
  assert.equal(state("luis").obligations.length, 0);
});

test("la interfaz usa las versiones del acuerdo y el pago íntegro sin anticipar deudas", () => {
  const h = createHarness();
  const [ana, luis] = h.seed();
  const state = (user) => h.context.homeGetState("token-" + user);
  const view = (user) => ui.homeServiceRows(state(user), "")[0];
  const resourceId = "monthly-water";
  const form = {
    resourceId, name: "Agua", provider: "Proveedor ficticio", mode: "percent",
    participants: [{ personId: ana.id, value: "33.33" }, { personId: luis.id, value: "66.67" }],
  };
  const send = (type, fields, user = "admin", id) => h.execute(type,
    ui.homeAgreementPayload(type, fields, state(user).me, id, state(user).today), user, id);
  const respond = (user, version = 1, decision = "accept") =>
    send("AGREEMENT_RESPOND", { resourceId, version, decision }, user);
  send("EXPENSE_SERVICE", form);
  assert.equal(view("admin").canInvoice, false);
  assert.equal(view("admin").canRespond, false);
  assert.equal(view("maria"), undefined);
  assert.equal(view("ana").canRespond, true);
  respond("ana");
  assert.equal(view("ana").canRespond, false);
  assert.equal(view("admin").canInvoice, false);
  respond("luis");
  assert.equal(view("admin").canInvoice, true);

  send("EXPENSE_SERVICE", { ...form, expectedVersion: 1, name: "Agua revisada" });
  respond("ana", 2, "reject");
  assert.equal(view("admin").canInvoice, false);
  assert.equal(view("admin").canRevise, true);
  send("AGREEMENT_CANCEL", { resourceId, version: 2 });
  assert.equal(view("admin").current.version, 1);
  assert.equal(view("admin").canInvoice, true);
  const chargeId = send("EXPENSE_INVOICE", {
    resourceId, version: 1, amount: "100.01", date: "2026-11-15", period: "2026-11", due: "2026-11-20",
  }).id;
  assert.equal(state("admin").obligations.length, 0);
  const payment = { chargeId, date: "2026-11-16", minDate: "2026-11-15", amount: "100.01" };
  send("EXPENSE_PAY", payment, "ana", "service-pay-test-01");
  assert.equal(send("EXPENSE_PAY", payment, "ana", "service-pay-test-01").duplicate, true);
  const [obligation] = state("admin").obligations;
  assert.equal(state("admin").obligations.length, 1);
  assert.equal(obligation.creditorId, ana.id);
  assert.equal(obligation.cents, 6667);
});

test("una plantilla anterior conserva ruta de facturación y un nombre visible para quien acepta", () => {
  const h = createHarness();
  const [ana] = h.seed();
  const participants = [{ personId: ana.id }];
  const template = h.execute("TEMPLATE", { name: "Plantilla anterior", mode: "equal", participants }).state.templates[0];
  const payload = ui.homeAgreementPayload("AGREEMENT_PROPOSE", {
    resourceId: template.id, participants, mode: "equal",
  });
  h.execute("AGREEMENT_PROPOSE", payload);
  const member = h.context.homeGetState("token-ana");
  const [service] = ui.homeServiceRows(member, "");
  assert.equal(service.agreement.templateName, "Plantilla anterior");
  assert.equal(member.templates.length, 0);
  assert.equal(service.canRespond, true);
  h.execute("AGREEMENT_RESPOND", { resourceId: template.id, version: 1, decision: "accept" }, "ana");
  const [admin] = ui.homeServiceRows(h.context.homeGetState("token-admin"), "");
  assert.equal(admin.canInvoice, true);
  assert.equal(admin.resource, undefined);
});
