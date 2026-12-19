/** Response shapes for the modern screens. Project only after applying actor visibility. */
const HOME_MODULES_ = ["summary", "charges", "debts", "credits", "history", "inbox", "people", "settings"];
const HOME_MODULE_PAGE_SIZE_ = 40;

function homeModuleRequest_(format) {
  if (!format || typeof format !== "object" || !HOME_MODULES_.includes(format.view)) return null;
  return {
    view: format.view,
    selected: typeof format.selected === "string" && format.selected.length <= 100 ? format.selected : "",
    period: typeof format.period === "string" && /^\d{4}-\d{2}$/.test(format.period) ? format.period : "",
    page: Number.isSafeInteger(format.page) && format.page > 0 ? format.page : 1,
    ...(format.representedId && { representedId: format.representedId }),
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

function homeResponseState_(state, session, format) {
  const request = homeModuleRequest_(format);
  if (request) {
    const viewer = homeRepresentationView_(state, session, request.representedId);
    const represented = viewer.representedPerson;
    const visible = homeVisible_(state, viewer, request.view === "summary" ? "summary" : "compact");
    const result = homeModuleState_(visible, request);
    if (!represented) return result;
    const context = { id: represented.id, name: represented.name };
    if (["charges", "debts", "credits", "inbox"].includes(request.view)) {
      const administrative = homeAdministrativeInbox_(visible, represented);
      return { ...result, ...administrative, representation: context, inboxRows: [] };
    }
    return { ...result, representation: context, personalPendingCount: 0 };
  }
  return homeVisible_(state, session, format);
}
