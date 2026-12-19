/** Response shapes for the modern screens. Project only after applying actor visibility. */
const HOME_MODULES_ = ["summary", "charges", "debts", "credits", "history", "inbox", "people", "settings", "review"];
const HOME_MODULE_PAGE_SIZE_ = 40;
const HOME_MODULE_SECTIONS_ = {
  charges: ["purchases", "services", "invoices"],
  debts: ["loans", "balances", "reimbursements"],
  credits: ["credits"],
  inbox: ["personal", "waiting", "general", "administrative"],
};

function homeModuleRequest_(format) {
  if (!format || typeof format !== "object" || !HOME_MODULES_.includes(format.view)) return null;
  return {
    view: format.view,
    selected: typeof format.selected === "string" && format.selected.length <= 100 ? format.selected : "",
    period: typeof format.period === "string" && /^\d{4}-\d{2}$/.test(format.period) ? format.period : "",
    page: Number.isSafeInteger(format.page) && format.page > 0 ? format.page : 1,
    ...(HOME_MODULE_SECTIONS_[format.view]?.includes(format.section) && { section: format.section }),
    ...(format.representedId && { representedId: format.representedId }),
    ...(format.view === "review" && { key: format.key, personId: format.personId }),
    ...(format.view === "inbox" && typeof format.focusKey === "string" && format.focusKey.length <= 250 &&
      { focusKey: format.focusKey }),
  };
}

function homeModuleShell_(data) {
  return { initialized: data.initialized, household: data.household, admin: data.admin,
    me: data.me, today: data.today, people: data.people };
}

function homeModulePage_(rows, requested) {
  const pages = Math.max(1, Math.ceil(rows.length / HOME_MODULE_PAGE_SIZE_));
  const page = Math.min(requested, pages);
  return { rows: rows.slice((page - 1) * HOME_MODULE_PAGE_SIZE_, page * HOME_MODULE_PAGE_SIZE_),
    pagination: { page, pages, total: rows.length } };
}

function homeModuleState_(data, request) {
  const shell = { ...homeModuleShell_(data), moduleRequest: request };
  const { view, period, selected, page } = request;
  if (view === "summary") return { ...homeSummaryProjection_(data, request), moduleRequest: request };
  if (!data.initialized) return shell;
  if (view === "people" || view === "settings" || view === "history") return shell;
  if (view === "inbox")
    return { ...shell, inboxRows: homeInboxRows_(data), ...homeAdministrativeInbox_(data) };

  const person = data.admin ? selected : data.me;
  const belongs = (a, b) => !person || [a, b].includes(person);
  const dated = date => !period || (date || "").slice(0, 7) === period;
  const matchesObligation = o => belongs(o.debtorId, o.creditorId) && dated(o.period || o.date);
  const matchesPayment = p => belongs(p.debtorId, p.creditorId) && dated(p.date);
  const byId = new Map(data.obligations.map(ob => [ob.id, ob]));
  // A credit form needs labels for its existing, authorized targets.
  if (view === "credits") {
    const credits = data.credits.filter(c => belongs(c.holderId, c.beneficiaryId));
    const creditOperations = data.creditOperations.filter(c => belongs(c.holderId, c.beneficiaryId));
    const referenced = new Set();
    for (const credit of credits) {
      referenced.add(credit.obligationId);
      for (const target of credit.targets) referenced.add(target.obligationId);
    }
    for (const operation of creditOperations) referenced.add(operation.obligationId);
    const obligations = [...referenced].map(id => byId.get(id)).filter(Boolean)
      .map(({ id, name, debtorId, creditorId, period, date, due }) => ({ id, name, debtorId, creditorId, period, date, due }));
    return { ...shell, credits, creditOperations, obligations };
  }

  const expenses = view === "charges";
  const inModule = item => expenses ? !!item.expenseKind : !!item.loanId;
  const obligations = data.obligations.filter(ob => ob.reimbursement && (!expenses || inModule(ob)) && matchesObligation(ob));
  const corrections = data.corrections.filter(c => {
    const ob = byId.get(c.obligationId);
    return ob && inModule(ob) && matchesObligation(ob);
  });
  const creditIds = new Set(corrections.map(c => c.creditId).filter(Boolean));
  const credits = data.credits.filter(c => creditIds.has(c.id));
  const payments = data.payments.filter(p => p.status === "pending" &&
    Object.hasOwn(p, "canDecideReimbursement") && matchesPayment(p) && (!expenses || inModule(p)));
  const reimbursementRows = payments.map(p => ({ ...p, obligationName: byId.get(p.obligationId)?.name }));
  // Closed history remains in Historial. This bounds the main legacy lists without paging actions off the screen.
  if (expenses) {
    const eligible = data.charges.filter(c => (!period || c.period === period) &&
      (!person || c.paymentOnly || c.payerId === person || c.shares.some(share => share.personId === person)));
    const paged = homeModulePage_(eligible, page);
    return { ...shell, templates: data.templates, agreements: data.agreements, expenseResources: data.expenseResources,
      charges: paged.rows, pagination: paged.pagination, obligations, payments: reimbursementRows, corrections, credits };
  }

  const legacy = data.obligations.filter(o => !o.reimbursement && matchesObligation(o));
  const paged = homeModulePage_(legacy, page);
  const legacyPayments = data.payments.filter(p => p.status === "pending" && !p.expenseKind &&
    !p.loanId && belongs(p.debtorId, p.creditorId));
  return { ...shell, loans: data.loans.filter(loan => !data.admin || belongs(loan.debtorId, loan.creditorId)),
    obligations: [...obligations, ...paged.rows], payments: [...reimbursementRows, ...legacyPayments],
    corrections, credits, plan: data.plan, pagination: paged.pagination };
}

function homeInboxPage_(visible, request, represented) {
  const rows = represented ? [] : homeInboxRows_(visible);
  const byRequest = new Map();
  for (const row of homeAdministrativeInbox_(visible, represented, { summary: true }).administrativePending) {
    const key = row.requestKey + ":" + row.personId;
    const group = byRequest.get(key);
    if (group) group.actions.push(row);
    else byRequest.set(key, { key, actions: [row] });
  }
  const administrative = [...byRequest.values()];
  const counts = { personal: 0, waiting: 0, general: rows.length, administrative: administrative.length };
  for (const row of rows) if (row.scope !== "general") counts[row.scope]++;
  const scope = represented ? "administrative" : request.section;
  const selected = scope === "administrative" ? administrative
    : scope === "general" && visible.admin ? rows : rows.filter(row => row.scope === scope && scope !== "general");
  const paged = homeModulePage_(selected, request.page);
  return {
    ...homeModuleShell_(visible), moduleRequest: request, counts, pagination: paged.pagination,
    inboxRows: scope === "administrative" ? [] : paged.rows,
    administrativeGroups: scope === "administrative" ? paged.rows : [],
    ...(request.focusKey && { personalPending: rows.some(row => row.scope === "personal" && row.key === request.focusKey) }),
  };
}

function homeSectionState_(data, request, represented) {
  const { section, page, period } = request;
  const shell = { ...homeModuleShell_(data), moduleRequest: request };
  const person = data.admin ? request.selected : data.me;
  const includesPerson = (...ids) => !person || ids.includes(person);
  const inPeriod = date => !period || (date || "").slice(0, 7) === period;
  const filteredObligations = () => data.obligations.filter(ob =>
    includesPerson(ob.debtorId, ob.creditorId) && inPeriod(ob.period || ob.date));
  const decisionKeys = new Set();
  let result;

  if (section === "purchases" || section === "services") {
    const type = section === "purchases" ? "occasional" : "recurring";
    const resources = new Map(data.expenseResources.filter(r => r.kind === type).map(r => [r.resourceId, r]));
    const agreements = data.agreements.filter(a => {
      if (a.kind !== type) return false;
      const terms = a.pending || a.active || a.history.at(-1);
      if (!terms || !includesPerson(terms.payerId, ...terms.participants.map(p => p.personId))) return false;
      return type !== "occasional" || !resources.has(a.resourceId) ||
        inPeriod(resources.get(a.resourceId).versions.find(r => r.version === terms.version)?.date);
    });
    const paged = homeModulePage_(agreements, page);
    const ids = new Set(paged.rows.map(a => a.resourceId));
    for (const a of paged.rows) if (a.pending) decisionKeys.add("agreement:" + a.resourceId + ":" + a.pending.version);
    result = { agreements: paged.rows, templates: data.templates.filter(t => ids.has(t.id)),
      expenseResources: [...ids].map(id => resources.get(id)).filter(Boolean), pagination: paged.pagination };
  } else if (section === "invoices") {
    const charges = data.charges.filter(c => c.expenseKind !== "occasional" && inPeriod(c.period) &&
      (!person || c.paymentOnly || c.payerId === person || c.shares.some(share => share.personId === person)));
    const paged = homeModulePage_(charges, page);
    const ids = new Set(paged.rows.map(c => c.id));
    result = { charges: paged.rows, obligations: filteredObligations().filter(ob => ids.has(ob.sourceId)),
      templates: data.admin ? data.templates : [],
      agreements: data.admin ? data.agreements.filter(a => a.kind === "recurring").map(a => ({ resourceId: a.resourceId })) : [],
      pagination: paged.pagination };
  } else if (section === "loans") {
    const paged = homeModulePage_(data.loans.filter(l => includesPerson(l.debtorId, l.creditorId) && inPeriod(l.date)).slice().reverse(), page);
    for (const loan of paged.rows) decisionKeys.add("loan:" + loan.id);
    result = { loans: paged.rows, pagination: paged.pagination };
  } else if (section === "balances") {
    const paged = homeModulePage_(filteredObligations(), page);
    const ids = new Set(paged.rows.map(ob => ob.id));
    const corrections = data.corrections.filter(c => ids.has(c.obligationId));
    for (const c of corrections) decisionKeys.add("correction:" + c.id);
    const creditIds = new Set(corrections.map(c => c.creditId));
    result = { obligations: paged.rows, corrections, credits: data.credits.filter(c => creditIds.has(c.id)),
      plan: data.plan, pagination: paged.pagination };
  } else if (section === "reimbursements") {
    const pending = data.payments.filter(p => p.status === "pending" && includesPerson(p.debtorId, p.creditorId) && inPeriod(p.date));
    const byId = new Map(data.obligations.map(ob => [ob.id, ob]));
    const entries = [...pending.map(p => ({ payment: p })), ...filteredObligations()
      .filter(ob => ob.pending > 0 || ob.reserved > 0).map(ob => ({ obligation: ob }))];
    const paged = homeModulePage_(entries, page);
    const payments = [], balances = [];
    for (const entry of paged.rows) {
      if (entry.payment) {
        const p = entry.payment;
        decisionKeys.add("payment:" + p.id);
        payments.push({ ...p, obligationName: byId.get(p.obligationId)?.name });
      } else balances.push(entry.obligation);
    }
    result = { obligations: balances, payments, pagination: paged.pagination };
  } else {
    const full = homeModuleState_(data, request);
    const entries = [...full.creditOperations.map(operation => ({ operation })), ...full.credits.map(credit => ({ credit }))];
    const paged = homeModulePage_(entries, page);
    const operations = paged.rows.flatMap(row => row.operation ? [row.operation] : []);
    const visibleCredits = paged.rows.flatMap(row => row.credit ? [row.credit.id] : []);
    const ids = new Set([...visibleCredits, ...operations.map(op => op.creditId)]);
    const credits = full.credits.filter(c => ids.has(c.id));
    const obligationIds = new Set([...operations.map(op => op.obligationId),
      ...credits.flatMap(c => [c.obligationId, ...c.targets.map(t => t.obligationId)])]);
    for (const op of operations) decisionKeys.add("credit:" + op.id);
    const pagination = paged.pagination;
    result = { credits, creditOperations: operations, visibleCreditIds: visibleCredits,
      creditTotals: homeCreditTotals_(full.credits), obligations: full.obligations.filter(ob => obligationIds.has(ob.id)),
      pagination };
  }
  if (represented && decisionKeys.size)
    result.administrativePending = homeAdministrativeInbox_(data, represented, {
      section, summary: true, visibleKeys: decisionKeys,
    }).administrativePending;
  return { ...shell, ...result };
}

function homeAdministrativeReviewFor_(visible, represented, key, personId) {
  if ((!visible.admin && !represented) || typeof key !== "string" || !key || key.length > 250 ||
      typeof personId !== "string" || !personId || personId.length > 100)
    return null;
  const { administrativePending, administrativeReviews } = homeAdministrativeInbox_(visible, represented, { key, personId });
  const row = administrativePending[0];
  if (!row) return null;
  const review = administrativeReviews[row.key];
  return { row, review, revision: homeDigest_(JSON.stringify({ row, review })) };
}

function homeResponseState_(state, session, format) {
  const request = homeModuleRequest_(format);
  if (request) {
    const viewer = homeRepresentationView_(state, session, request.representedId);
    const represented = viewer.representedPerson;
    const visible = homeVisible_(state, viewer, request.view === "summary" ? "summary" : "compact",
      !request.section || request.view === "inbox");
    if (request.view === "review") {
      if (!session.admin) throw new Error("Esta operación requiere administrador.");
      return homeAdministrativeReviewFor_(visible, represented, request.key, request.personId);
    }
    const context = represented ? { representation: { id: represented.id, name: represented.name } } : {};
    if (request.section && request.view === "inbox")
      return { ...homeInboxPage_(visible, request, represented), ...context };
    if (request.section && visible.initialized)
      return { ...homeSectionState_(visible, request, represented), ...context };
    const result = homeModuleState_(visible, request);
    if (!represented) return result;
    if (["charges", "debts", "credits", "inbox"].includes(request.view)) {
      const administrative = homeAdministrativeInbox_(visible, represented);
      return { ...result, ...administrative, ...context, inboxRows: [] };
    }
    return { ...result, ...context, personalPendingCount: 0 };
  }
  return homeVisible_(state, session, format);
}

function homeVerifyAdministrativeReview_(state, session, person, request, format) {
  const confirmed = request.representation.review;
  const reviewError = "La solicitud cambió. Revisa los datos y vuelve a confirmar.";
  if (typeof confirmed?.key !== "string" || !confirmed.key || confirmed.key.length > 250 ||
      typeof confirmed.revision !== "string" || !/^[a-f0-9]{64}$/.test(confirmed.revision))
    throw new Error(reviewError);
  const viewer = homeRepresentationView_(state, session, format?.representedId);
  const visible = homeVisible_(state, viewer, "compact");
  const current = homeAdministrativeReviewFor_(visible, viewer.representedPerson, confirmed.key, person.id);
  const row = current?.row;
  const decision = request.payload?.decision;
  const command = row?.command === "CONFIRM" && decision === "reject" ? "REJECT" : row?.command;
  if (!row || current.revision !== confirmed.revision || command !== request.type || !row.decisions.includes(decision) ||
      !Object.entries(row.payload).every(([key, value]) => request.payload[key] === value))
    throw new Error(reviewError);
}
