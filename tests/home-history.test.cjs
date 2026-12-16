const { test } = require("node:test");
const assert = require("node:assert/strict");
const { createHarness } = require("../tools/harness.cjs");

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
  assert.equal(h.context.homeHistoryRows_(state.activity, { ...filters, from: "2026-10-10", to: "2026-10-10", criterion: "effective" }).length, 2);
  assert.equal(h.context.homeHistoryRows_(state.activity, { ...filters, from: "2026-11-30", to: "2026-11-30", status: "accepted" }).length, 1);
  assert.equal(h.context.homeHistoryRows_(state.activity, { ...filters, from: "2026-12-01" }).length, 0);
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
  assert.equal(h.context.homeHistoryRows_([initial], { ...filters, type: "purchase" }).length, 1);
  assert.equal(h.context.homeHistoryRows_([initial], { ...filters, from: "2020-01-01" }).length, 0);
  assert.equal(h.context.homeHistoryRows_([initial], { ...filters, criterion: "effective", from: "2020-01-01" }).length, 1);
});

test("el historial pagina después de autorizar y filtrar todos los eventos visibles", () => {
  const h = createHarness();
  const [ana, luis, maria] = h.seed();
  for (let i = 0; i < 87; i++) h.execute("DEBT", {
    name: "Deuda de prueba " + i, debtorId: ana.id, creditorId: luis.id,
    amount: "100.01", date: "2026-10-20", due: "2026-10-31",
  });
  h.execute("DEBT", {
    name: "Deuda ajena", debtorId: ana.id, creditorId: maria.id,
    amount: "1", date: "2026-10-20", due: "2026-10-31",
  });
  const query = {type: "debt", criterion: "effective", from: "2026-10-20", to: "2026-10-20"};
  const page = number => h.context.homeGetHistory("token-luis", query, number);
  const rows = [page(1), page(2), page(3)];
  assert.deepEqual(rows.map(x => x.rows.length), [40, 40, 7]);
  assert.equal(rows[0].total, 87);
  assert.equal(rows[0].people.includes(maria.id), false);
  const visible = h.context.homeGetState("token-luis");
  assert.deepEqual(JSON.stringify(rows.flatMap(x => x.rows)), JSON.stringify(visible.activity));
  assert.equal(h.context.homeGetHistory("token-luis", { ...query, person: maria.id }).total, 0);
  assert.throws(() => h.context.homeGetHistory("token-inventado", query), /Sesión/);
  const compact = h.context.homeGetState("token-luis", "compact");
  assert.equal(Object.hasOwn(compact, "activity"), false);
  const { activity, ...prior } = visible;
  assert.equal(JSON.stringify(compact), JSON.stringify(prior));
});
