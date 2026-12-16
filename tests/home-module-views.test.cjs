const { test } = require("node:test");
const assert = require("node:assert/strict");
const { createHarness } = require("../tools/harness.cjs");

const own = (value, key) => Object.hasOwn(value, key);

test("las vistas paginan facturas y saldos históricos después de filtrar y conservan el orden y los centavos", () => {
  const h = createHarness(), [ana, luis, maria] = h.seed(), c = h.context;
  function debt(name, debtorId, amount, date) {
    h.execute("DEBT", { name, debtorId, creditorId: luis.id, amount, date, due: date });
  }
  for (let index = 0; index < 42; index++) debt("Saldo " + index, ana.id, "100.01", "2026-10-20");
  debt("Saldo de tercero", maria.id, "11.23", "2026-10-20");
  debt("Otro mes", ana.id, "40", "2026-11-01");
  const query = { view: "debts", selected: ana.id, period: "2026-10", page: 1 };
  const get = (token, page) => c.homeGetState(token, { ...query, page });
  const first = get("token-admin", 1), second = get("token-admin", 2);
  assert.equal(first.pagination.total, 42);
  assert.equal(first.obligations.length, 40);
  assert.equal(second.obligations.length, 2);
  const debts = [...first.obligations, ...second.obligations];
  const original = c.homeGetState("token-admin", "compact").obligations.filter(o =>
    o.debtorId === ana.id && o.date.startsWith("2026-10")
  );
  assert.deepEqual(debts.map(o => o.id), [...original.map(o => o.id)]);
  assert.equal(debts.reduce((sum, debt) => sum + debt.pending, 0), 420042);
  assert.equal(own(first, "charges"), false);
  assert.equal(own(first, "activity"), false);
  const mariaView = get("token-maria", 1);
  assert.equal(mariaView.obligations.length, 1);
  assert.equal(mariaView.obligations[0].name, "Saldo de tercero");
  assert.throws(() => get("unauthorized", 1), /Sesión/);

  const mock = {
    initialized: true, household: "Hogar", admin: true, me: "", today: "2026-12-15", people: [],
    obligations: [], payments: [], corrections: [], credits: [], templates: [], agreements: [], expenseResources: [],
    charges: Array.from({ length: 86 }, (_, index) => ({
      id: "factura-" + index, period: index < 5 ? "2026-11" : "2026-12",
      paidCents: 0, cents: 10001, payerId: "", shares: [{ personId: ana.id, cents: 10001 }],
    })),
  };
  const pages = [1, 2, 3].map(page => c.homeModuleState_(mock,
    { view: "charges", page, period: "2026-12", selected: ana.id }));
  assert.deepEqual(pages.map(view => view.charges.length), [40, 40, 1]);
  assert.deepEqual(pages.flatMap(view => view.charges.map(charge => charge.id)),
    mock.charges.slice(5).map(charge => charge.id));
});

test("abre Historial con una sola página y solo incluye revisión para quien puede decidir", () => {
  const h = createHarness(), [ana, luis] = h.seed(), c = h.context;
  const draft = h.execute("LOAN_REQUEST", {
    debtorId: luis.id, name: "Solicitud ficticia en historial", amount: "100.01", date: "2026-10-20",
  }, "ana");
  assert.equal(draft.ok, true);
  const shell = c.homeGetState("token-luis", { view: "history", page: 1 });
  for (const key of ["obligations", "charges", "payments", "loans", "activity"]) assert.equal(own(shell, key), false);
  const page = token => c.homeGetHistory("token-" + token, { type: "loan" }, 1);
  const personal = page("luis");
  assert.equal(personal.rows[0].review.scope, "personal");
  assert.equal(personal.rows[0].review.kind, "loan");
  assert.equal(personal.directory.length, 3);
  assert.equal(own(page("admin").rows[0], "review"), false);
  assert.equal(own(page("ana").rows[0], "review"), false);
  assert.equal(page("maria").total, 0);

  const loanId = personal.rows[0].review.loan.id;
  const command = { id: "stable-loan-decide-001", type: "LOAN_DECIDE", payload: { loanId, decision: "accept" } };
  const result = () => c.homeExecute("token-luis", command, { view: "history" });
  assert.equal(result().ok, true);
  assert.equal(result().duplicate, true);
  assert.equal(c.homeGetState("token-luis", "compact").obligations.filter(o => o.loanId === loanId).length, 1);
  assert.equal(page("luis").rows.some(row => own(row, "review")), false);
});

test("la bandeja conserva compras de otro período y no entrega listas completas", () => {
  const h = createHarness(), [ana, luis] = h.seed(), c = h.context;
  h.execute("EXPENSE_PURCHASE", {
    resourceId: "purchase-scope", expectedVersion: 0, name: "Compra ficticia",
    date: "2026-10-04", mode: "equal", amount: "100.01", payerId: ana.id,
    participants: [{ personId: luis.id }],
  }, "ana");
  const view = (role, scope) => c.homeGetState("token-" + role, { view: scope, period: "2026-12" });
  const inbox = view("luis", "inbox");
  assert.equal(inbox.inboxRows[0].scope, "personal");
  assert.equal(inbox.inboxRows[0].command, "EXPENSE_RESPOND");
  assert.equal(inbox.inboxRows[0].myCents, 10001);
  assert.equal(own(inbox, "expenseResources"), false);
  assert.equal(view("admin", "inbox").inboxRows[0].scope, "general");
  assert.equal(view("maria", "inbox").inboxRows.length, 0);
  assert.equal(view("luis", "summary").personalPendingCount, 1);
});
