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

test("las secciones separan compras, servicios, facturas y cuentas sin perder importes ni acciones", () => {
  const h = createHarness(), [ana, luis] = h.seed(), { homeGetState } = h.context;
  const person = h.execute("PERSON", { name: "Sin usuario" }).state.people.at(-1);
  h.execute("EXPENSE_PURCHASE", {
    resourceId: "mobile-purchase", expectedVersion: 0, name: "Compra", payerId: ana.id,
    amount: "100.01", date: "2026-11-04", mode: "equal", participants: [{ personId: person.id }, { personId: luis.id }],
  }, "ana");
  h.execute("EXPENSE_SERVICE", {
    resourceId: "mobile-service", expectedVersion: 0, name: "Servicio", mode: "equal",
    participants: [{ personId: person.id }, { personId: luis.id }],
  });
  const loan = h.execute("LOAN_REQUEST", { name: "Préstamo", debtorId: person.id, amount: "20.01", date: "2026-11-05" }, "ana");
  const mode = (view, section, period = "") => ({ view, section, period, representedId: person.id });
  const purchases = homeGetState("token-admin", mode("charges", "purchases"));
  const services = homeGetState("token-admin", mode("charges", "services"));
  const invoices = homeGetState("token-admin", mode("charges", "invoices"));
  const loans = homeGetState("token-admin", mode("debts", "loans"));
  assert.deepEqual(Array.from(purchases.agreements, row => row.resourceId), ["mobile-purchase"]);
  assert.deepEqual(Array.from(services.agreements, row => row.resourceId), ["mobile-service"]);
  assert.deepEqual(Array.from(loans.loans, row => row.id), [loan.id]);
  assert.equal(invoices.charges.length, 0);
  assert.equal(own(invoices, "administrativePending"), false);
  assert.equal(purchases.administrativePending[0].key, "agreement:mobile-purchase:1");
  assert.equal(services.administrativePending.every(row => row.requestKey === "agreement:mobile-service:1"), true);
  assert.equal(loans.administrativePending[0].key, "loan:" + loan.id);
  for (const result of [purchases, services, invoices, loans])
    assert.equal(own(result, "administrativeReviews"), false);
  assert.equal(homeGetState("token-admin", mode("charges", "purchases", "2026-10")).agreements.length, 0);
  assert.equal(homeGetState("token-admin", mode("debts", "balances")).obligations.length, 0);
  const summary = homeGetState("token-admin", mode("summary", ""));
  assert.equal(summary.summaryView.memberDue, 0);
  assert.throws(() => homeGetState("token-luis", mode("charges", "purchases")), /administrador/);
});

test("Pendientes cuenta toda la lista, limita cada página y separa los recibidos de los enviados", () => {
  const h = createHarness(), [ana, luis] = h.seed(), { homeGetState } = h.context;
  const subject = h.execute("PERSON", { name: "Representado" }).state.people.at(-1);
  function request(debtorId, creditor, name) {
    return h.execute("LOAN_REQUEST", { name, debtorId, date: "2026-11-05", amount: "30.01" }, creditor);
  }
  for (let index = 0; index < 42; index++) request(subject.id, "ana", "Solicitud " + index);
  const received = request(luis.id, "ana", "Recibido por Luis");
  const sent = request(ana.id, "luis", "Enviado por Luis");
  const inbox = (section, page) => ({ view: "inbox", section, page });
  const first = homeGetState("token-admin", inbox("administrative", 1));
  const second = homeGetState("token-admin", inbox("administrative", 2));
  assert.equal(first.counts.administrative, 42);
  assert.equal(second.counts.administrative, 42);
  assert.equal(first.administrativeGroups.length, 40);
  assert.equal(second.administrativeGroups.length, 2);
  assert.equal(new Set([...first.administrativeGroups, ...second.administrativeGroups].map(row => row.key)).size, 42);
  assert.equal(own(first, "administrativeReviews"), false);
  const incoming = homeGetState("token-luis", inbox("personal"));
  const outgoing = homeGetState("token-luis", inbox("waiting"));
  assert.equal(incoming.inboxRows[0].loan.id, received.id);
  assert.equal(outgoing.inboxRows[0].loan.id, sent.id);
  assert.equal(incoming.counts.personal, 1);
  assert.equal(outgoing.counts.waiting, 1);
  assert.equal(homeGetState("token-luis", inbox("administrative")).administrativeGroups.length, 0);
  assert.equal(homeGetState("token-luis", { ...inbox("personal"), focusKey: "loan:" + received.id }).personalPending, true);
});

test("el detalle administrativo se consulta bajo demanda y la escritura exige el contexto vigente", () => {
  const h = createHarness(), [ana, luis] = h.seed(), app = h.context;
  const subject = h.execute("PERSON", { name: "Representado" }).state.people.at(-1);
  h.execute("EXPENSE_PURCHASE", {
    resourceId: "review-with-cents", expectedVersion: 0, name: "Compra para revisar", payerId: ana.id,
    amount: "100.01", date: "2026-11-04", mode: "equal", participants: [{ personId: subject.id }, { personId: luis.id }],
  }, "ana");
  const key = "agreement:review-with-cents:1";
  const review = { view: "review", key, personId: subject.id };
  const found = app.homeGetState("token-admin", review);
  assert.equal(found.review.amountCents, 10001);
  assert.equal(found.review.shares.find(item => item.personId === subject.id).cents, 5001);
  assert.equal(app.homeGetState("token-admin", { ...review, personId: luis.id }), null);
  assert.throws(() => app.homeGetState("token-luis", review), /administrador/);
  const format = { view: "charges", section: "purchases", representedId: subject.id };
  const focused = app.homeGetState("token-admin", { ...review, representedId: subject.id });
  const request = {
    id: "informed-review-navigation", type: "EXPENSE_RESPOND",
    payload: { ...focused.row.payload, decision: "accept" },
    representation: { personId: subject.id, confirmed: true, reason: "Consentimiento ficticio",
      review: { key, revision: focused.revision } },
  };
  assert.throws(() => app.homeExecute("token-admin", { ...request, payload: { ...request.payload, version: 2 } }, format),
    /La solicitud cambió/);
  assert.throws(() => app.homeExecute("token-admin", {
    ...request, representation: { ...request.representation, review: { key, revision: "anterior" } },
  }, format), /La solicitud cambió/);
  assert.equal(app.homeExecute("token-admin", request, format).ok, true);
  assert.equal(app.homeExecute("token-admin", request, format).duplicate, true);
  assert.equal(app.homeGetState("token-admin", review), null);
  assert.equal(app.homeGetState("token-admin", { view: "debts", section: "balances" }).obligations.length, 0);
  h.execute("EXPENSE_RESPOND", { resourceId: "review-with-cents", version: 1, decision: "accept" }, "luis");
  const balances = app.homeGetState("token-admin", { view: "debts", section: "balances" }).obligations;
  assert.equal(balances.length, 2);
  assert.equal(balances.reduce((sum, ob) => sum + ob.pending, 0), 10001);
});

test("la navegación comparte cuatro destinos y conserva Más para vistas auxiliares", () => {
  const source = require("node:fs").readFileSync(require("node:path").join(__dirname, "../src/client/app/_App.html"), "utf8");
  const routes = source.slice(source.indexOf("  const homePages ="), source.indexOf("  const legacyPages ="));
  const config = require("node:vm").runInNewContext(routes + "\nJSON.stringify({ homePages, homePrimaryPages })");
  const { homePages, homePrimaryPages } = JSON.parse(config);
  assert.deepEqual(homePages.filter(page => homePrimaryPages.includes(page.id)).map(page => page.label),
    ["Inicio", "Gastos", "Cuentas", "Pendientes"]);
  assert.deepEqual(homePages.filter(page => page.group === "charges").map(page => page.section),
    ["purchases", "services", "invoices"]);
  assert.deepEqual(homePages.filter(page => page.group === "debts").map(page => page.section),
    ["loans", "balances", "reimbursements", "credits"]);
  assert.deepEqual(homePages.filter(page => page.more).map(page => page.id), ["people", "history", "settings"]);
  assert.equal(homePages.find(page => page.id === "settings").admin, true);
  assert.match(source, /aria-haspopup="dialog"[^>]+>[\s\S]*?<span>Más<\/span>/);
});

test("un abono concurrente invalida la revisión anterior sin consumir otra reserva", () => {
  const h = createHarness(), [, luis] = h.seed(), app = h.context;
  const receiver = h.execute("PERSON", { name: "Acreedor representado" }).state.people.at(-1);
  const representation = { personId: receiver.id, confirmed: true, reason: "Operación ficticia autorizada" };
  const token = "token-admin";
  const execute = (id, type, payload, approval = representation, format) =>
    app.homeExecute(token, { id, type, payload, representation: approval }, format);
  const loan = execute("mobile-create-loan-for-review", "LOAN_REQUEST", {
    name: "Anticipo de revisión", debtorId: luis.id, amount: "100.00", date: "2026-11-05",
  });
  h.execute("LOAN_DECIDE", { loanId: loan.id, decision: "accept" }, "luis");
  const obligationId = app.homeGetState(token, { view: "debts", section: "balances" }).obligations[0].id;
  const first = h.execute("REIMBURSEMENT_DECLARE", { obligationId, amount: "20.01", date: "2026-11-06" }, "luis");
  const second = h.execute("REIMBURSEMENT_DECLARE", { obligationId, amount: "30.02", date: "2026-11-06" }, "luis");
  const key = "payment:" + first.id;
  const review = () => app.homeGetState(token, { view: "review", key, personId: receiver.id, representedId: receiver.id });
  const format = { view: "debts", section: "reimbursements", representedId: receiver.id };
  const submitted = { paymentId: first.id, decision: "confirm" };
  const before = review();
  assert.equal(before.review.balanceCents, 10000);
  const secondReview = h.administrativeReviewRef("payment:" + second.id, receiver.id, receiver.id);
  execute("mobile-other-payment-confirmed", "REIMBURSEMENT_DECIDE", { paymentId: second.id, decision: "confirm" },
    { ...representation, review: secondReview }, format);
  assert.throws(() => execute("mobile-first-payment-confirmed", "REIMBURSEMENT_DECIDE", submitted,
    { ...representation, review: { key, revision: before.revision } }, format), /La solicitud cambió/);
  const updated = review();
  assert.equal(updated.review.balanceCents, 6998);
  assert.equal(updated.review.amountCents, 2001);
  const confirmation = { ...representation, review: { key, revision: updated.revision } };
  assert.equal(execute("mobile-first-payment-confirmed", "REIMBURSEMENT_DECIDE", submitted, confirmation, format).ok, true);
  assert.equal(execute("mobile-first-payment-confirmed", "REIMBURSEMENT_DECIDE", submitted, confirmation, format).duplicate, true);
  const balance = app.homeGetState(token, { view: "debts", section: "balances" }).obligations[0];
  assert.equal(balance.pending, 4997);
  assert.equal(balance.reserved, 0);
});
