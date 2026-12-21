/** Datos de presentación derivados del registro. Las reglas y el replay no cambian. */
function homeInboxMetadata_(state, visible, session) {
  const matches = state.people.filter(person => person.userId === session.id);
  const personId = session.representedPerson?.id || (matches.length === 1 ? matches[0].id : "");
  const pending = new Map(visible.agreements.filter(item => item.pending)
    .map(item => [item.resourceId, item.pending]));
  const agreements = Object.create(null);
  const paymentIds = new Set(visible.payments.filter(payment => payment.status === "pending").map(payment => payment.id));
  const registered = Object.create(null);
  for (const event of state.sourceEvents || []) {
    if (event.type === "PAYMENT" && paymentIds.has(event.id)) registered[event.id] = event.at;
    const data = event.data;
    const proposal = event.type === "EXPENSE_PURCHASE" || event.type === "EXPENSE_SERVICE" ? data.agreement
      : event.type === "AGREEMENT_PROPOSE" ? data : null;
    const version = proposal && pending.get(proposal.resourceId);
    if (!version || version.version !== proposal.version) continue;
    const { amountCents, mode, participants } = version;
    let myCents;
    if (personId && Number.isSafeInteger(amountCents)) {
      try {
        const terms = homeAgreementSplitParticipants_(participants, mode);
        myCents = homeSplit_(amountCents, terms, mode)
          .find(share => share.personId === personId)?.cents;
      } catch (_) {
        // Los acuerdos anteriores pueden carecer de un reparto monetario verificable.
      }
    }
    agreements[proposal.resourceId] = {
      registeredAt: event.at,
      originId: proposal.actor?.personId || version.payerId || "",
      startedByMe: event.actor === session.id,
      ...(myCents !== undefined && { myCents }),
    };
  }
  return { personId, agreements, registered };
}

function homeActivityAgreement_(event) {
  if (["EXPENSE_PURCHASE", "EXPENSE_SERVICE", "EXPENSE_RESPOND"].includes(event.type))
    return event.data.agreement;
  return homeIsAgreementType_(event.type) ? event.data : null;
}

function homeActivityVersionKey_(agreement) {
  return agreement.resourceId + ":" + agreement.version;
}

/** La actividad usa exclusivamente referencias que ya pasaron la proyección de permisos. */
function homeFinancialActivity_(state, visible, session) {
  const index = values => new Map(values.map(value => [value.id, value]));
  const events = state.sourceEvents || [];
  const byEvent = index(events);
  const obligations = index(visible.obligations);
  const payments = index(visible.payments);
  const loans = index(visible.loans);
  const corrections = index(visible.corrections);
  const creditOperations = index(visible.creditOperations);
  const credits = index(visible.credits);
  const detailsByVersion = new Map(visible.expenseResources.flatMap(resource =>
    resource.versions.map(details => [resource.resourceId + ":" + details.version, details])));
  const charges = index(visible.charges.filter(charge => !charge.paymentOnly));
  const versions = new Map();
  for (const agreement of visible.agreements) {
    for (const version of [...agreement.history, agreement.active, agreement.pending].filter(Boolean)) {
      versions.set(agreement.resourceId + ":" + version.version, { agreement, version });
    }
  }
  const proposals = new Map();
  const finalDecisions = new Map();
  for (const event of events) {
    const data = homeActivityAgreement_(event);
    if (!data) continue;
    const key = homeActivityVersionKey_(data);
    if (data.command?.type === "PROPOSE") proposals.set(key, event);
    else finalDecisions.set(key, event.id);
  }
  const audit = index(state.audit);
  const linked = state.people.filter(person => person.userId === session.id);
  const participantId = session.representedPerson?.id || (linked.length === 1 ? linked[0].id : "");
  const names = new Map(state.people.filter(person => person.userId).map(person => [person.userId, person.name]));
  return events.flatMap(event => {
    const d = event.data;
    const agreementEvent = homeActivityAgreement_(event);
    const summary = audit.get(event.id);
    let entry;
    let decision = "";
    if (agreementEvent) {
      const key = homeActivityVersionKey_(agreementEvent);
      const scope = versions.get(key);
      if (!scope) return [];
      const { agreement, version } = scope;
      const details = detailsByVersion.get(key);
      const proposal = proposals.get(key);
      const command = agreementEvent.command;
      if (command?.type === "RESPOND") {
        const own = (!session.representedPerson && event.actor === session.id) ||
          (participantId && event.data.decisionAudit?.personId === participantId);
        if (!session.admin && !own) {
          // Al integrante se le muestra el resultado común, no los votos individuales ajenos.
          if (finalDecisions.get(key) !== event.id || !["approved", "rejected"].includes(version.status)) return [];
          decision = version.status === "approved" ? "approved" : "rejected";
        } else decision = command.decision === "accept" ? "accepted" : "rejected";
      } else if (command?.type === "CANCEL") decision = "cancelled";
      entry = {
        category: agreement.kind === "recurring" ? "service" : "purchase",
        concept: details?.name || agreement.templateName || (agreement.kind === "recurring" ? "Acuerdo de servicio" : "Acuerdo de compra"),
        parties: [version.payerId, ...version.participants.map(person => person.personId)],
        effectiveDate: details?.date, cents: version.amountCents, registeredAt: proposal?.at, fx: homeFxDisplay_(details?.fx),
        requestKey: "agreement:" + key, pending: version.status === "pending",
      };
    } else if (["CHARGE", "FUND", "EXPENSE_INVOICE", "EXPENSE_PAY"].includes(event.type)) {
      const charge = charges.get(d.chargeId || event.id);
      if (charge) {
        const paid = event.type === "FUND" || event.type === "EXPENSE_PAY";
        if (paid) decision = "confirmed";
        entry = { category: paid ? "providerPayment" : "invoice", concept: charge.name,
          parties: [charge.payerId, ...charge.shares.map(share => share.personId)],
          effectiveDate: d.date, cents: d.cents ?? charge.cents, registeredAt: event.at, fx: homeFxDisplay_(paid ? d.fx : charge.fx) };
      }
    } else if (event.type === "DEBT") {
      const ob = obligations.get(event.id);
      if (ob) entry = { category: "debt", concept: ob.name, parties: [ob.debtorId, ob.creditorId],
        effectiveDate: d.date, cents: d.cents, registeredAt: event.at, fx: ob.fx };
    } else if (["PAYMENT", "CONFIRM", "REJECT", "REIMBURSEMENT_DECLARE", "REIMBURSEMENT_DECIDE"].includes(event.type)) {
      const payment = payments.get(d.paymentId || event.id);
      if (payment) {
        if (event.type === "CONFIRM" || d.decision === "confirm") decision = "confirmed";
        if (event.type === "REJECT" || d.decision === "reject") decision = "rejected";
        entry = { category: "payment", concept: obligations.get(payment.obligationId)?.name || "Abono entre integrantes",
          parties: [payment.debtorId, payment.creditorId], effectiveDate: payment.date, cents: payment.cents, fx: payment.fx,
          registeredAt: byEvent.get(payment.id)?.at, requestKey: "payment:" + payment.id, pending: payment.status === "pending",
          canVoid: session.admin && event.type === "PAYMENT" && !payment.expenseKind && !payment.loanId };
      }
    } else if (homeIsLoanType_(event.type)) {
      const loan = loans.get(d.loanId || event.id);
      if (loan) {
        if (event.type === "LOAN_DECIDE") decision = { accept: "accepted", reject: "rejected", cancel: "cancelled" }[d.decision];
        entry = { category: "loan", concept: loan.name, parties: [loan.creditorId, loan.debtorId],
          effectiveDate: loan.date, cents: loan.cents, fx: loan.fx, registeredAt: byEvent.get(loan.id)?.at,
          requestKey: "loan:" + loan.id, pending: loan.status === "pending" };
      }
    } else if (homeIsCorrectionType_(event.type)) {
      const correction = corrections.get(d.correctionId || event.id);
      if (correction) {
        if (event.type === "CORRECTION_DECIDE") decision = d.decision === "accept" ? "accepted" : "rejected";
        entry = { category: "correction", concept: obligations.get(correction.obligationId)?.name || "Corrección",
          parties: [correction.debtorId, correction.creditorId], cents: correction.proposedCents, fx: correction.fx,
          registeredAt: byEvent.get(correction.id)?.at, requestKey: "correction:" + correction.id,
          pending: correction.status === "pending" };
      }
    } else if (homeIsCreditType_(event.type)) {
      const operation = creditOperations.get(d.operationId || event.id);
      if (operation) {
        if (event.type === "CREDIT_DECIDE") decision = d.decision === "accept" ? "confirmed" : "rejected";
        const source = credits.get(operation.creditId);
        entry = { category: operation.kind === "refund" ? "refund" : "credit",
          concept: obligations.get(operation.obligationId || source?.obligationId)?.name || "Crédito por corrección",
          parties: [operation.holderId, operation.beneficiaryId], cents: operation.cents, fx: operation.fx,
          registeredAt: byEvent.get(operation.id)?.at, requestKey: "credit:" + operation.id,
          pending: operation.status === "pending" };
      }
    }
    if (!entry && session.admin) {
      entry = { category: "audit", concept: d.name || "", registeredAt: event.at, parties: [] };
    }
    if (!entry) return [];
    return [{
      ...entry, id: event.id, type: event.type, at: event.at,
      parties: [...new Set(entry.parties.filter(Boolean))],
      status: summary?.voided || event.type === "VOID" ? "voided" : decision || (entry.pending ? "pending" : "registered"),
      decidedAt: decision ? event.at : "",
      ...((HOME_DECISIONS_.has(event.type) || d.decisionAudit) && (!d.decisionAudit || homeVisibleDecision_(event, session, participantId))
        && { decisionAudit: homeVisibleDecision_(event, session, participantId) }),
      ...((!agreementEvent || session.admin || event.actor === session.id) && { note: summary?.note || "" }),
      ...(session.admin && { actorName: names.get(event.actor) || "", actorRef: event.actor }),
    }];
  }).reverse();
}

function homeHistoryRows_(entries, filters) {
  const { type, status, person, from, to, criterion } = filters;
  const isoDay = /^\d{4}-\d{2}-\d{2}$/;
  if ((from && !isoDay.test(from)) || (to && !isoDay.test(to)) || (from && to && from > to)) return [];
  const timezone = "America/Tegucigalpa";
  const formatter = (from || to) && criterion !== "effective" && typeof Intl !== "undefined"
    ? new Intl.DateTimeFormat("sv-SE", {
      timeZone: timezone, year: "numeric", month: "2-digit", day: "2-digit",
    }) : null;
  function day(entry) {
    if (criterion === "effective") {
      const value = entry.effectiveDate;
      if (typeof value !== "string" || !isoDay.test(value)) return "";
      const date = new Date(value + "T12:00:00Z");
      return !isNaN(date.getTime()) && date.toISOString().slice(0, 10) === value ? value : "";
    }
    if (typeof entry.at !== "string" || !/^\d{4}-\d{2}-\d{2}T/.test(entry.at)) return "";
    const date = new Date(entry.at);
    if (isNaN(date.getTime())) return "";
    return formatter ? formatter.format(date) : Utilities.formatDate(date, timezone, "yyyy-MM-dd");
  }
  return entries.filter(entry => {
    if ((type && type !== entry.category) || (status && status !== entry.status) ||
        (person && !entry.parties.includes(person))) return false;
    if (!from && !to) return true;
    const date = day(entry);
    return !!date && (!from || date >= from) && (!to || date <= to);
  });
}

function homeGetHistory(token, input, requestedPage) {
  const session = homeSession_(token);
  const state = homeProject_(homeRead_());
  const viewer = homeRepresentationView_(state, session, input?.representedId);
  const visible = homeVisible_(state, viewer, "compact");
  const entries = homeFinancialActivity_(state, visible, viewer);
  const fields = ["type", "status", "person", "from", "to", "criterion"];
  const filters = Object.fromEntries(fields.map(field => [
    field, typeof input?.[field] === "string" ? input[field] : "",
  ]));
  const pageSize = 40;
  const requestedKey = typeof input?.requestKey === "string" && input.requestKey.length <= 220 ? input.requestKey : "";
  const matching = homeHistoryRows_(requestedKey ? entries.filter(entry => entry.requestKey === requestedKey) : entries, filters);
  const pages = Math.max(1, Math.ceil(matching.length / pageSize));
  const page = Number.isSafeInteger(requestedPage) ? Math.max(1, Math.min(requestedPage, pages)) : 1;
  const rows = matching.slice((page - 1) * pageSize, page * pageSize);
  const requestKeys = new Set(rows.filter(row => row.requestKey && row.pending && !row.decidedAt)
    .map(row => row.requestKey));
  const personal = new Map(requestKeys.size && !viewer.representedPerson ? homeInboxRows_(visible)
    .filter(row => row.scope === "personal" && requestKeys.has(row.key)).map(row => [row.key, row]) : []);
  return {
    rows: rows.map(row => personal.has(row.requestKey) && row.pending && !row.decidedAt
      ? { ...row, review: personal.get(row.requestKey) } : row),
    directory: visible.people.map(({ id, name, active }) => ({ id, name, active })),
    people: [...new Set(entries.flatMap(entry => entry.parties))],
    total: matching.length, page, pages,
  };
}
