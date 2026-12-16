const { test } = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");
const { createHarness } = require("../tools/harness.cjs");

const raw = name => fs.readFileSync(path.join(__dirname, "../dist/Frontend/views", name + ".html"), "utf8")
  .match(/<script>([\s\S]*?)<\/script>/)[1];
const filter = vm.runInNewContext(raw("HomeDashboard") + raw("HomeHistory") + "\nhomeHistoryRows");
const filters = { type: "", status: "", person: "", from: "", to: "", criterion: "activity" };

test("las fechas de compra, registro y decisión se conservan y se filtran por separado en Honduras", () => {
  const h = createHarness();
  const [ana, luis] = h.seed();
  const purchase = h.execute("EXPENSE_PURCHASE", {
    resourceId: "history-cross-month", expectedVersion: 0, name: "Compra", amount: "6300",
    date: "2026-10-10", mode: "equal", payerId: ana.id, participants: [{ personId: luis.id }],
  }, "ana");
  const approval = h.execute("EXPENSE_RESPOND", { resourceId: "history-cross-month", version: 1, decision: "accept" }, "luis");
  const rows = h.db.getSheetByName("HOME_EVENTOS").rows;
  rows.find(row => row[0] === purchase.id)[1] = "2026-11-15T14:42:00.000Z";
  rows.find(row => row[0] === approval.id)[1] = "2026-12-01T03:15:00.000Z";
  const state = h.context.homeGetState("token-luis");
  const registered = state.activity.find(row => row.id === purchase.id);
  const decided = state.activity.find(row => row.id === approval.id);
  assert.equal(registered.effectiveDate, "2026-10-10");
  assert.equal(registered.registeredAt, "2026-11-15T14:42:00.000Z");
  assert.equal(decided.registeredAt, registered.registeredAt);
  assert.equal(decided.decidedAt, "2026-12-01T03:15:00.000Z");
  assert.equal(decided.cents, 630000);
  assert.equal(filter(state.activity, { ...filters, from: "2026-10-10", to: "2026-10-10", criterion: "effective" }).length, 2);
  assert.equal(filter(state.activity, { ...filters, from: "2026-11-30", to: "2026-11-30", status: "accepted" }).length, 1);
  assert.equal(filter(state.activity, { ...filters, from: "2026-12-01" }).length, 0);
  assert.equal(state.obligations[0].pending, 630000);
  assert.equal(h.context.homeGetState("token-maria").activity.length, 0);
});

test("el historial conserva registros incompletos y no amplía la privacidad por versión del acuerdo", () => {
  const h = createHarness();
  const [ana, luis, maria] = h.seed();
  const original = h.execute("EXPENSE_PURCHASE", {
    resourceId: "history-private-version", expectedVersion: 0, name: "Reparto", amount: "40",
    date: "2026-10-10", mode: "equal", payerId: ana.id, participants: [{ personId: luis.id }, { personId: maria.id }],
  }, "ana");
  const firstVote = h.execute("EXPENSE_RESPOND", { resourceId: "history-private-version", version: 1, decision: "accept" }, "luis");
  const lastVote = h.execute("EXPENSE_RESPOND", { resourceId: "history-private-version", version: 1, decision: "accept" }, "maria");
  const rows = h.db.getSheetByName("HOME_EVENTOS").rows;
  rows.find(row => row[0] === original.id)[1] = "";
  const mariaHistory = h.context.homeGetState("token-maria").activity;
  assert.equal(mariaHistory.some(row => row.id === firstVote.id), false);
  const final = h.context.homeGetState("token-luis").activity.find(row => row.id === lastVote.id);
  assert.equal(final.status, "approved");
  assert.equal(Object.hasOwn(final, "actorRef"), false);
  const initial = mariaHistory.find(row => row.id === original.id);
  assert.equal(initial.registeredAt, "");
  assert.equal(filter([initial], { ...filters, type: "purchase" }).length, 1);
  assert.equal(filter([initial], { ...filters, from: "2020-01-01" }).length, 0);
  assert.equal(filter([initial], { ...filters, criterion: "effective", from: "2020-01-01" }).length, 1);
});
