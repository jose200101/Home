function homeInboxRows_(data) {
  if (!data) return [];
  const rows = [];
  const me = data.inbox?.personId || data.me;
  const obligations = new Map(data.obligations.map(ob => [ob.id, ob]));
  const credits = new Map((data.credits || []).map(credit => [credit.id, credit]));
  const other = (a, b) => a === me ? b : a;
  function add(entry, personal, waiting) {
    if (personal || waiting || data.admin) {
      rows.push({ ...entry, scope: personal ? "personal" : waiting ? "waiting" : "general" });
    }
  }
  const resources = new Map(data.expenseResources.map(resource => [resource.resourceId, resource]));
  const templates = new Map(data.templates.map(template => [template.id, template]));
  for (const agreement of data.agreements) {
    const current = agreement.pending;
    if (current?.status !== "pending") continue;
    const { resourceId, kind } = agreement;
    const resource = resources.get(resourceId);
    const details = resource?.versions.find(version => version.version === current.version) ||
      (kind === "recurring" ? templates.get(resourceId) : null);
    if (kind === "occasional" && resource && !details) continue;
    const historicalPurchase = kind === "occasional" && !resource;
    const command = kind === "occasional" && !historicalPurchase ? "EXPENSE_RESPOND" : "AGREEMENT_RESPOND";
    const meta = data.inbox?.agreements?.[resourceId];
    const concept = details?.name || agreement.templateName || (kind === "recurring" ? "Acuerdo de servicio" : "Acuerdo de compra anterior");
    const mine = current.participants.find(person => person.personId === me);
    const others = current.participants.filter(person => person.personId !== me);
    const originId = meta?.originId || current.payerId;
    const canRespond = !!data.me && current.participants.some(person =>
      person.personId === data.me && person.decision === "pending");
    add({
      key: "agreement:" + resourceId + ":" + current.version, kind: "agreement",
      label: kind === "recurring" ? "Servicio recurrente" : "Compra ocasional", concept,
      originId, counterpartId: other(originId, others.length === 1 ? others[0].personId : ""),
      cents: current.amountCents, myCents: meta?.myCents, at: meta?.registeredAt,
      command, values: { resourceId, version: current.version, name: concept, historicalPurchase },
    }, canRespond, !!(meta?.startedByMe || current.createdByMe || mine?.decision === "accepted"));
  }
  for (const loan of data.loans || []) {
    if (loan.status !== "pending") continue;
    const decisions = loan.allowedDecisions || [];
    add({ key: "loan:" + loan.id, kind: "loan", label: "Solicitud de préstamo", concept: loan.name,
      originId: loan.creditorId, counterpartId: other(loan.debtorId, loan.creditorId),
      cents: loan.cents, myCents: loan.debtorId === me ? loan.cents : undefined, at: loan.requestedAt,
      loan, primary: decisions.includes("accept") ? "accept" : "reject" },
    decisions.includes("accept") || decisions.includes("reject"), !!me && loan.creditorId === me);
  }
  for (const payment of data.payments || []) {
    if (payment.status !== "pending" || !payment.creditorId) continue;
    const modern = Object.hasOwn(payment, "canDecideReimbursement");
    const obligation = obligations.get(payment.obligationId);
    const concept = obligation?.name || "Pago entre integrantes";
    add({ key: "payment:" + payment.id, kind: modern ? "payment" : "legacyPayment", label: "Abono por confirmar",
      concept, originId: payment.debtorId, counterpartId: other(payment.creditorId, payment.debtorId),
      cents: payment.cents, myCents: me === payment.creditorId ? payment.cents : undefined,
      at: payment.declaredAt || data.inbox?.registered?.[payment.id], payment, primary: "confirm" },
    modern ? payment.canDecideReimbursement
      : !payment.expenseKind && !payment.loanId && !!data.me && data.me === payment.creditorId,
    !!me && payment.debtorId === me);
  }
  for (const correction of data.corrections || []) {
    if (correction.status !== "pending") continue;
    const concept = obligations.get(correction.obligationId)?.name || "Corrección de cuenta";
    add({ key: "correction:" + correction.id, kind: "correction", label: "Corrección", concept,
      originLabel: "Administración", counterpartId: other(correction.debtorId, correction.creditorId),
      cents: correction.proposedCents,
      myCents: [correction.debtorId, correction.creditorId].includes(me) ? correction.proposedCents : undefined,
      at: correction.date, correction }, correction.canDecide,
    !!me && correction.decisions.some(item => item.personId === me));
  }
  for (const operation of data.creditOperations || []) {
    if (operation.status !== "pending") continue;
    const credit = credits.get(operation.creditId);
    const concept = obligations.get(operation.obligationId || credit?.obligationId)?.name || "Crédito por corrección";
    add({ key: "credit:" + operation.id, kind: "credit", label: operation.kind === "refund" ? "Devolución de crédito" : "Aplicación de crédito",
      concept, originName: obligations.get(credit?.obligationId)?.name, originId: operation.personId, counterpartId: other(operation.holderId, operation.beneficiaryId),
      cents: operation.cents, myCents: operation.deciderId === me ? operation.cents : undefined,
      at: operation.declaredAt, operation, credit }, operation.canDecide && !!credit,
    !!me && operation.personId === me);
  }
  return rows.sort((a, b) => {
    const first = Date.parse(a.at), second = Date.parse(b.at);
    return (Number.isFinite(first) ? first : Infinity) - (Number.isFinite(second) ? second : Infinity) ||
      a.key.localeCompare(b.key);
  });
}
