/** El catálogo público del BCH documenta EC-TCR-01, indicador 97 (HNL por USD). */
const HOME_BCH_SERIES_ = { USD: { id: 97, name: "EC-TCR-01" } };
const HOME_BCH_ROOT_ = "https://bchapi-am.azure-api.net/api/v1/indicadores";
const HOME_CURRENCY_FIELDS_ = {
  EXPENSE_PURCHASE: "amount", EXPENSE_SERVICE: "fixedAmount", EXPENSE_INVOICE: "amount",
  CHARGE: "amount", DEBT: "amount", LOAN_REQUEST: "amount",
  PAYMENT: "amount", REIMBURSEMENT_DECLARE: "amount", CORRECTION_PROPOSE: "amount",
  CREDIT_REFUND_DECLARE: "amount",
};

function homeBchCacheKey_(currency) {
  return "home:bch:rate:v1:" + currency;
}

function homeBchCached_(currency) {
  const text = CacheService.getScriptCache().get(homeBchCacheKey_(currency));
  return text === null ? undefined : JSON.parse(text);
}

function homeBchRate_(currency) {
  const series = HOME_BCH_SERIES_[currency];
  if (!series) return null;
  const cached = homeBchCached_(currency);
  if (cached !== undefined) return cached;
  const key = PropertiesService.getScriptProperties().getProperty("BCH_API_KEY");
  if (!key) return null;
  let quote = null;
  try {
    const response = UrlFetchApp.fetch(HOME_BCH_ROOT_ + "/" + series.id +
      "/cifras?formato=Json&clave=" + encodeURIComponent(key), {
        muteHttpExceptions: true, followRedirects: false,
        headers: { Accept: "application/json" },
      });
    if (response.getResponseCode() === 200) {
      const rows = JSON.parse(response.getContentText());
      const today = homeToday_();
      for (const row of Array.isArray(rows) ? rows : []) {
        if (row?.IndicadorId !== series.id || row.Nombre !== series.name) continue;
        const date = typeof row.Fecha === "string" ? row.Fecha.slice(0, 10) : "";
        if (!homeCurrencyDay_(date) || date > today || (quote && date <= quote.date)) continue;
        let rate;
        try { rate = homeCurrencyRate_(row.Valor); } catch (_) { continue; }
        quote = { currency, rate, date, source: "BCH" };
      }
    }
  } catch (_) {
    // No exponer URL, respuesta del proveedor ni clave de suscripción.
  }
  CacheService.getScriptCache().put(homeBchCacheKey_(currency), JSON.stringify(quote), quote ? 3600 : 300);
  return quote;
}

function homeGetExchangeRate(token, currency) {
  homeSession_(token);
  if (!["USD", "EUR"].includes(currency)) return { quote: null };
  return { quote: homeBchRate_(currency) };
}

function homeFxSnapshot_(fx, value, effectiveDate, allowZero) {
  if (!fx || !["USD", "EUR"].includes(fx.currency) || !["manual", "BCH"].includes(fx.source))
    throw new Error("Selecciona una moneda y una fuente de tasa válidas.");
  const originalCents = homeCurrencyCents_(value, allowZero);
  const rate = homeCurrencyRate_(fx.rate);
  const date = homeDate_(fx.date);
  if (date > homeToday_() || (effectiveDate && date > effectiveDate))
    throw new Error("La vigencia de la tasa no puede ser posterior a la fecha de la operación.");
  if (fx.source === "BCH") {
    const cached = homeBchCached_(fx.currency);
    if (!cached || cached.rate !== rate || cached.date !== date)
      throw new Error("La tasa BCH ya no está disponible. Consulta la tasa otra vez o usa una tasa manual.");
  }
  return { currency: fx.currency, originalCents, rate, source: fx.source, date,
    hnlCents: homeCurrencyConvert_(originalCents, rate, allowZero) };
}

function homeFxSplit_(snapshot, participants) {
  const original = homeSplit_(snapshot.originalCents, participants, "amount");
  const cents = homeCurrencyAllocate_(snapshot, original.map(p => p.cents));
  snapshot.shares = original;
  return original.map((p, i) => ({ personId: p.personId, value: homeCurrencyDecimal_(cents[i]) }));
}

function homeFxDisplay_(fx) {
  if (!fx) return undefined;
  const { shares, ...total } = fx;
  return total;
}

function homeFxSameTerms_(snapshot, fx, value) {
  return snapshot.currency === fx.currency && snapshot.rate === homeCurrencyRate_(fx.rate) &&
    snapshot.date === fx.date && snapshot.source === fx.source &&
    snapshot.originalCents === homeCurrencyCents_(value, false);
}

function homeFxCommand_(request, state, session) {
  const p = request.payload || {};
  const field = Object.hasOwn(HOME_CURRENCY_FIELDS_, request.type) ? HOME_CURRENCY_FIELDS_[request.type] : null;
  if (!field) {
    if (p.fx !== undefined) throw new Error("Esta operación no admite una tasa de cambio.");
    return { request };
  }
  const purchase = request.type === "EXPENSE_PURCHASE";
  const invoice = request.type === "EXPENSE_INVOICE";
  if (invoice && !session.admin) throw new Error("Esta operación requiere administrador.");
  if (invoice && session.representedPerson) {
    const terms = homeApprovedAgreement_(state, p.resourceId, "recurring");
    homeAdjustmentParty_(state, session, terms.participants.map(p => p.personId));
  }
  const resource = (purchase || invoice) && homeExpenseResource_(state, p.resourceId);
  const fixed = invoice && resource?.versions.find(v => v.version === p.version)?.fx;
  if (purchase && (p.fx !== undefined || resource?.payment?.fx)) {
    const member = homeAgreementMember_(state, session, true);
    if (!member || p.payerId !== member.id || (resource && resource.payment?.payerId !== member.id))
      throw new Error("Solo puedes registrar una compra que pagaste tú.");
  }
  const priorPayment = purchase && resource?.payment?.fx;
  if (p.fx === undefined && (fixed || (purchase && priorPayment)))
    throw new Error("Conserva la moneda original de la operación.");
  if (p.fx === undefined) return { request };
  if (purchase && resource?.payment && !priorPayment)
    throw new Error("El reenvío solo permite revisar el reparto.");
  if ((purchase && p.reuseResourceId &&
      homeExpenseResource_(state, p.reuseResourceId) &&
      state.agreements.find(item => item.resourceId === p.reuseResourceId)?.active?.mode === "amount") || (request.type === "CHARGE" && !Array.isArray(p.participants) && p.mode === "amount"))
    throw new Error("Define los aportes en la moneda original antes de convertir el reparto.");
  let snapshot;
  if (priorPayment) {
    if (!p.fx || !homeFxSameTerms_(priorPayment, p.fx, p[field]))
      throw new Error("El reenvío solo permite revisar el reparto.");
    snapshot = homeFxDisplay_(priorPayment);
  } else {
    snapshot = homeFxSnapshot_(p.fx, p[field], p.date, request.type === "CORRECTION_PROPOSE");
  }
  if (fixed && (fixed.currency !== snapshot.currency || fixed.originalCents !== snapshot.originalCents))
    throw new Error("La factura debe conservar el importe y la moneda del reparto aprobado.");
  const payload = { ...p, [field]: homeCurrencyDecimal_(snapshot.hnlCents) };
  delete payload.fx;
  if (p.mode === "amount") payload.participants = homeFxSplit_(snapshot, p.participants);
  const fixedParticipants = fixed && homeFxSplit_(snapshot, fixed.shares.map(p => ({
    personId: p.personId, value: homeCurrencyDecimal_(p.cents),
  })));
  return { request: { ...request, payload }, snapshot, fixedParticipants };
}
