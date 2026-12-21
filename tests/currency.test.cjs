const { test } = require("node:test");
const assert = require("node:assert/strict");
const { createHarness } = require("../tools/harness.cjs");
const plain = value => JSON.parse(JSON.stringify(value));
const date = "2026-11-10";
const fx = (currency, rate) => ({ currency, rate, date, source: "manual" });

test("conversión exacta con redondeo a centavo y validación de límites", () => {
  const c = createHarness().context;
  assert.equal(c.homeCurrencyConvert_(1, "1.50000000"), 2);
  assert.equal(c.homeCurrencyConvert_(1, "1.49999999"), 1);
  assert.equal(c.homeCurrencyRate_("025,40000000"), "25.4");
  assert.equal(c.homeCurrencyConvert_(10000000000, "1"), 10000000000);
  assert.equal(c.homeCurrencyConvert_(0, "25", true), 0);
  assert.throws(() => c.homeCurrencyConvert_(10000000000, "1.00000001"), /equivalente/);
  assert.throws(() => c.homeCurrencyConvert_(1, "0.01"), /equivalente/);
  assert.throws(() => c.homeCurrencyCents_("0.001"), /decimales/);
  assert.throws(() => c.homeCurrencyRate_("1e2"), /tasa/);
});

test("una compra conserva reparto por montos, moneda y vigencia al reenviar y aceptar", () => {
  const h = createHarness(), [ana, luis, maria] = h.seed();
  const proposal = { resourceId: "fx-purchase", expectedVersion: 0, date, name: "Compra en USD", payerId: maria.id,
    amount: "1.02", mode: "amount", participants: [
      { personId: ana.id, value: "0.51" }, { personId: luis.id, value: "0.51" },
    ], fx: fx("USD", "1.5") };
  const request = h.execute("EXPENSE_PURCHASE", proposal, "maria", "purchase-fx-original");
  assert.equal(request.state.obligations.length, 0);
  assert(h.execute("EXPENSE_PURCHASE", proposal, "maria", request.id).duplicate);
  h.execute("EXPENSE_RESPOND", { resourceId: proposal.resourceId, version: 1, decision: "reject" }, "ana");
  assert.throws(() => h.execute("EXPENSE_PURCHASE", {
    ...proposal, expectedVersion: 1, fx: fx("USD", "2"),
  }, "maria"), /solo permite revisar/);
  h.execute("EXPENSE_PURCHASE", { ...proposal, expectedVersion: 1 }, "maria");
  const decision = { resourceId: proposal.resourceId, version: 2, decision: "accept" };
  h.execute("EXPENSE_RESPOND", decision, "ana");
  const accepted = h.execute("EXPENSE_RESPOND", decision, "luis");
  const state = h.context.homeGetState("token-admin");
  const charge = state.charges.find(item => item.id === accepted.id);
  assert.deepEqual(plain(charge.shares.map(p => p.cents)), [77, 76]);
  assert.equal(charge.fx.originalCents, 102);
  assert.equal(charge.fx.hnlCents, 153);
  assert.equal(charge.fx.date, date);
  assert.equal(state.obligations.reduce((total, item) => total + item.pending, 0), 153);
  assert(!Object.hasOwn(h.context.homeGetState("token-ana").charges.at(-1).fx, "shares"));
});

test("el servicio fijo conserva el reparto original y fija otra tasa por factura", () => {
  const h = createHarness(), [ana, luis] = h.seed();
  const resourceId = "monthly-fx";
  h.execute("EXPENSE_SERVICE", { resourceId, expectedVersion: 0, name: "Servicio ficticio", mode: "amount",
    fixedAmount: "10.01", participants: [
      { personId: ana.id, value: "5.00" }, { personId: luis.id, value: "5.01" },
    ], fx: fx("EUR", "27.51") });
  for (const user of ["ana", "luis"])
    h.execute("AGREEMENT_RESPOND", { resourceId, version: 1, decision: "accept" }, user);
  const invoice = { resourceId, version: 1, amount: "10.01", date, due: date };
  assert.throws(() => h.execute("EXPENSE_INVOICE", { ...invoice, period: "2026-10" }), /moneda original/);
  assert.throws(() => h.execute("EXPENSE_INVOICE", {
    ...invoice, amount: "10.02", period: "2026-10", fx: fx("EUR", "28"),
  }), /reparto aprobado/);
  const first = h.execute("EXPENSE_INVOICE", { ...invoice, period: "2026-10", fx: fx("EUR", "28") });
  const second = h.execute("EXPENSE_INVOICE", { ...invoice, period: "2026-11", fx: fx("EUR", "29") });
  assert.deepEqual(plain(second.state.charges.map(c => c.cents)), [28028, 29029]);
  assert.deepEqual(plain(second.state.charges[0].shares.map(p => p.cents)), [14000, 14028]);
  assert.equal(second.state.obligations.length, 0);
  h.execute("EXPENSE_PAY", { chargeId: first.id, payerId: ana.id, date, amount: "280.28" }, "ana");
  const paid = h.context.homeGetState("token-admin");
  assert.equal(paid.charges[0].paymentFx.rate, "28");
  assert.equal(paid.obligations.length, 1);
  assert.equal(paid.obligations[0].pending, 14028);
});

test("préstamo representado y abono parcial conservan el principal y autoría", () => {
  const h = createHarness(), [ana] = h.seed(), c = h.context;
  const member = h.execute("PERSON", { name: "Sin usuario" }).state.people.at(-1);
  const loan = h.execute("LOAN_REQUEST", { name: "Préstamo en EUR", debtorId: member.id,
    amount: "10.01", date, fx: fx("EUR", "30") }, "ana");
  const key = "loan:" + loan.id;
  const representation = { personId: member.id, confirmed: true, reason: "Consentimiento presencial",
    review: h.administrativeReviewRef(key, member.id) };
  const decide = { id: "fx-represent-loan", type: "LOAN_DECIDE", payload: { loanId: loan.id, decision: "accept" }, representation };
  assert.throws(() => c.homeExecute("token-luis", decide), /administrador/);
  assert(c.homeExecute("token-admin", decide).ok);
  assert(c.homeExecute("token-admin", decide).duplicate);
  c.homeExecute("token-admin", { id: "fx-represent-payment", type: "REIMBURSEMENT_DECLARE",
    payload: { obligationId: loan.id, amount: "2.05", date, fx: fx("USD", "25") },
    representation: { personId: member.id, confirmed: true, reason: "Recibo presencial" } });
  const state = c.homeGetState("token-admin");
  const payment = state.payments.at(-1);
  assert.equal(payment.fx.hnlCents, 5125);
  assert.equal(state.obligations[0].pending, 30030);
  assert.equal(state.obligations[0].reserved, 5125);
  h.execute("REIMBURSEMENT_DECIDE", { paymentId: payment.id, decision: "confirm" }, "ana");
  const after = c.homeGetState("token-admin");
  assert.equal(after.obligations[0].pending, 24905);
  assert.throws(() => c.homeExecute("token-admin", { id: "fx-payment-over-limit", type: "REIMBURSEMENT_DECLARE",
    payload: { obligationId: loan.id, amount: "10", date, fx: fx("USD", "25") },
    representation: { personId: member.id, confirmed: true, reason: "Prueba de saldo" } }), /saldo/);
  assert.equal(after.obligations[0].fx.currency, "EUR");
  assert.equal(c.homeGetHistory("token-luis", { requestKey: key }, 1).total, 0);
  assert(c.homeGetHistory("token-admin", { requestKey: key }, 1).rows.some(entry =>
    entry.fx?.rate === "30" && entry.decisionAudit?.mode === "administrative"));
});

test("BCH usa la serie documentada, caché y fuente verificada; sin acceso permite tasa manual", () => {
  const h = createHarness(), [ana, luis] = h.seed(), c = h.context;
  const cache = new Map();
  c.CacheService = { getScriptCache: () => ({
    get: key => cache.get(key) ?? null, put: (key, value) => cache.set(key, value),
  }) };
  assert.throws(() => c.homeGetExchangeRate("sin-sesion", "USD"), /sesión/i);
  assert.equal(c.homeGetExchangeRate("token-ana", "USD").quote, null);
  assert.equal(c.homeGetExchangeRate("token-ana", "EUR").quote, null);
  c.PropertiesService.getScriptProperties().setProperty("BCH_API_KEY", "clave-ficticia");
  let calls = 0;
  c.UrlFetchApp = { fetch(url, options) {
    calls++;
    assert.match(url, /^https:\/\/bchapi-am\.azure-api\.net\/api\/v1\/indicadores\/97\/cifras\?/);
    assert.equal(options.followRedirects, false);
    return { getResponseCode: () => 503 };
  } };
  assert.equal(c.homeGetExchangeRate("token-ana", "USD").quote, null);
  assert.equal(c.homeGetExchangeRate("token-luis", "USD").quote, null);
  assert.equal(calls, 1);
  cache.clear();
  c.UrlFetchApp.fetch = () => ({
    getResponseCode: () => 200,
    getContentText: () => JSON.stringify([
      { IndicadorId: 97, Nombre: "EC-TCR-01", Fecha: "2026-11-09T00:00:00Z", Valor: 26.2 },
      { IndicadorId: 97, Nombre: "EC-TCR-01", Fecha: "2026-11-08T00:00:00Z", Valor: 26 },
      { IndicadorId: 97, Nombre: "EC-TCR-01", Fecha: "2029-11-16T00:00:00Z", Valor: 30 },
    ]),
  });
  const quote = c.homeGetExchangeRate("token-ana", "USD").quote;
  assert.deepEqual(plain(quote), { currency: "USD", rate: "26.2", date: "2026-11-09", source: "BCH" });
  const payload = { debtorId: luis.id, creditorId: ana.id, name: "Deuda ficticia", amount: "1.25", date, due: date };
  assert.throws(() => h.execute("DEBT", { ...payload, fx: { ...quote, rate: "26.1" } }), /tasa BCH/);
  const debt = h.execute("DEBT", { ...payload, fx: quote }, "admin", "fx-cache-retry-1");
  assert.equal(debt.state.obligations.at(-1).cents, 3275);
  cache.clear();
  assert.throws(() => h.execute("DEBT", { ...payload, fx: quote }), /tasa BCH/);
  assert(h.execute("DEBT", { ...payload, fx: quote }, "admin", debt.id).duplicate);
  assert.equal(h.execute("DEBT", { ...payload, fx: fx("EUR", "28.24") }).state.obligations.at(-1).cents, 3530);
});
