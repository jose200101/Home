const HOME_DECISIONS_ = new Set([
  "AGREEMENT_RESPOND", "EXPENSE_RESPOND", "LOAN_DECIDE", "REIMBURSEMENT_DECIDE",
  "CORRECTION_DECIDE", "CREDIT_DECIDE", "CONFIRM", "REJECT",
]);

const HOME_REPRESENTED_CREATIONS_ = new Set([
  "EXPENSE_PURCHASE", "EXPENSE_SERVICE", "AGREEMENT_PROPOSE", "EXPENSE_INVOICE", "EXPENSE_PAY",
  "LOAN_REQUEST", "REIMBURSEMENT_DECLARE", "PAYMENT", "CORRECTION_PROPOSE", "CREDIT_APPLY_PROPOSE", "CREDIT_REFUND_DECLARE",
]);

function homeIsRepresentedDecision_(type) {
  return HOME_DECISIONS_.has(type) || type === "AGREEMENT_CANCEL";
}

function homeRepresentedMember_(state, session, personId) {
  if (!session.admin) throw new Error("Esta operación requiere administrador.");
  const person = homePerson_(state, personId, true);
  if (person.userId) throw new Error("El integrante vinculado debe responder con su propia cuenta.");
  return person;
}

function homeRepresentationView_(state, session, personId) {
  if (personId === undefined || personId === "") return session;
  return { ...session, admin: false, representedPerson: homeRepresentedMember_(state, session, personId) };
}

function homeRepresentation_(request, state, session) {
  const input = request.representation;
  if (input === undefined) return null;
  if (!(homeIsRepresentedDecision_(request.type) || HOME_REPRESENTED_CREATIONS_.has(request.type)) || !session.admin)
    throw new Error("Esta operación requiere administrador.");
  if (input?.confirmed !== true)
    throw new Error("Confirma que actúas en representación del integrante.");
  const reason = homeText_(input.reason, "Motivo", 500);
  const person = homeRepresentedMember_(state, session, input.personId);
  return { person, reason };
}

function homeDecisionAudit_(type, data, event, session, representation, state) {
  const agreement = type === "AGREEMENT_RESPOND" ? data : data.agreement;
  const personId = representation?.person.id || agreement?.actor?.personId || data.personId || data.creditorId || "";
  const personName = state.people.find(person => person.id === personId)?.name || "";
  const decision = agreement?.command?.decision || data.decision ||
    ({ CONFIRM: "confirm", REJECT: "reject", AGREEMENT_CANCEL: "cancel" })[type] || "create";
  return {
    actorId: event.actor, actorName: session.nombre || "", actorRole: session.role || "",
    personId, personName, mode: representation ? "administrative" : "personal",
    at: event.at, ...(representation && { operation: type }), decision, reason: representation?.reason || data.reason || "",
  };
}

function homeVisibleDecision_(event, session, personId) {
  const recorded = event.data.decisionAudit;
  if (!recorded) return null;
  if (session.representedPerson) return recorded.personId === session.representedPerson.id ? recorded : null;
  return session.admin || recorded.actorId === session.id || (personId && personId === recorded.personId)
    ? recorded : null;
}

function homeAdministrativeAgreementReview_(agreement, version, details, template, registeredAt, command) {
  const purchase = agreement.kind === "occasional";
  const type = purchase ? "Compra ocasional" : "Acuerdo de servicio recurrente";
  const concept = details?.name || template?.name || agreement.templateName || type;
  const { amountCents, mode, participants } = version;
  const terms = homeAgreementSplitParticipants_(participants, mode);
  const split = Number.isSafeInteger(amountCents) ? homeSplit_(amountCents, terms, mode) : [];
  return {
    type, concept, amountCents, mode, registeredAt, fx: homeFxDisplay_(details?.fx),
    provider: details?.provider || template?.provider, date: details?.date, payerId: version.payerId,
    shares: participants.map((p, index) => ({ personId: p.personId, basis: p.basis, cents: split[index]?.cents })),
    effects: purchase ? {
      accept: command === "EXPENSE_RESPOND"
        ? "Si se completan las aceptaciones, las cuotas de quienes no pagaron pasan a ser deudas con el pagador."
        : "Se registra la aceptación del reparto anterior. Esta decisión no genera una compra ni conlleva nuevos saldos.",
      reject: "Se rechaza la propuesta actual y no se crean nuevas deudas.",
    } : {
      accept: "Si se completan las aceptaciones, se habilita el reparto para futuras facturas. Esta decisión no emite una factura.",
      reject: "Se rechaza el reparto propuesto. El reparto aprobado anterior sigue vigente si existía.",
    },
  };
}

function homeAdministrativeInbox_(data, represented, scope = {}) {
  const administrativePending = [], administrativeReviews = Object.create(null);
  if (!data.admin && !represented) return { administrativePending, administrativeReviews };
  const eligiblePeople = represented ? [represented] : data.people.filter(p => p.active && !p.userId);
  const persons = new Map(eligiblePeople.map(p => [p.id, p]));
  if (!persons.size) return { administrativePending, administrativeReviews };
  const includes = (section) => !scope.section || scope.section === section;
  function append(personId, key, command, payload, decisions, concept, type, review, requestKey = key) {
    const person = persons.get(personId);
    if (!person || (scope.key && (scope.key !== key || scope.personId !== personId)) ||
        (scope.visibleKeys && !scope.visibleKeys.has(requestKey))) return;
    administrativePending.push({ key, requestKey, personId, name: person.name, label: concept, type, command, payload, decisions });
    if (!scope.summary) administrativeReviews[key] = review();
  }
  const agreements = includes("purchases") || includes("services");
  const balances = includes("reimbursements") || includes("balances") || includes("credits");
  const resources = new Map(agreements ? data.expenseResources.map(r => [r.resourceId, r]) : []);
  const templates = new Map(agreements ? data.templates.map(t => [t.id, t]) : []);
  const obligations = new Map(balances ? data.obligations.map(o => [o.id, o]) : []);
  const credits = new Map(includes("credits") ? data.credits.map(c => [c.id, c]) : []);
  const charges = new Map(balances && !scope.summary ? data.charges.map(c => [c.id, c]) : []);
  const paidBy = ob => charges.get(ob?.sourceId)?.payerId;
  for (const a of agreements ? data.agreements : []) {
    if (!includes(a.kind === "occasional" ? "purchases" : "services")) continue;
    const v = a.pending;
    if (!v) continue;
    const eligible = v.status === "pending"
      ? v.participants.filter(p => p.decision === "pending" && persons.has(p.personId)) : [];
    const cancellable = a.kind === "occasional" ? [v.payerId]
      : v.participants.map(p => p.personId);
    const cancellers = represented ? cancellable.filter(id => persons.has(id)) : [];
    if (!eligible.length && !cancellers.length) continue;
    const resource = resources.get(a.resourceId);
    const command = a.kind === "occasional" && resource ? "EXPENSE_RESPOND" : "AGREEMENT_RESPOND";
    const details = resource?.versions.find(r => r.version === v.version);
    const template = templates.get(a.resourceId);
    const type = a.kind === "occasional" ? "Compra ocasional" : "Acuerdo de servicio recurrente";
    const concept = details?.name || template?.name || a.templateName || type;
    const review = () => homeAdministrativeAgreementReview_(a, v, details, template,
      data.inbox?.agreements?.[a.resourceId]?.registeredAt, command);
    const key = "agreement:" + a.resourceId + ":" + v.version;
    const payload = { resourceId: a.resourceId, version: v.version };
    for (const p of eligible) append(p.personId, key, command, payload, ["accept", "reject"], concept, type, review);
    for (const id of cancellers) append(id, key + ":cancel", "AGREEMENT_CANCEL", payload, ["cancel"], concept, type, () => ({
      ...review(), effects: { cancel: "Se retira la propuesta sin crear nuevas deudas. Se conserva el acuerdo aprobado anterior, si existía." },
    }), key);
  }
  const active = new Set(includes("loans") || includes("reimbursements")
    ? data.people.filter(p => p.active).map(p => p.id) : []);
  for (const l of includes("loans") ? data.loans : []) if (l.status === "pending") {
    const type = "Solicitud de préstamo";
    const review = () => ({
      type, concept: l.name, amountCents: l.cents, date: l.date, fx: l.fx,
      due: l.due || null, debtorId: l.debtorId, creditorId: l.creditorId,
      effects: {
        accept: "Se crea una deuda por el importe del préstamo a favor del acreedor.",
        reject: "Se cierra la solicitud sin crear una deuda.",
        cancel: "Se retira la solicitud sin crear una deuda.",
      },
    });
    append(l.debtorId, "loan:" + l.id, "LOAN_DECIDE", { loanId: l.id },
      active.has(l.debtorId) && active.has(l.creditorId) ? ["accept", "reject"] : ["reject"], l.name, type, review);
    append(l.creditorId, "loan:" + l.id, "LOAN_DECIDE", { loanId: l.id }, ["cancel"], l.name, type, review);
  }
  for (const p of includes("reimbursements") ? data.payments : []) if (p.status === "pending" && p.creditorId) {
    const modern = Object.hasOwn(p, "canDecideReimbursement");
    if (!modern && !active.has(p.creditorId)) continue;
    const ob = obligations.get(p.obligationId);
    const concept = ob?.name || "Abono";
    const type = "Abono por confirmar";
    append(p.creditorId, "payment:" + p.id, modern ? "REIMBURSEMENT_DECIDE" : "CONFIRM",
      { paymentId: p.id }, ["confirm", "reject"], concept, type, () => ({
        type, concept, amountCents: p.cents, fx: p.fx,
        debtorId: p.debtorId, creditorId: p.creditorId, payerId: paidBy(ob), date: p.date, due: ob?.due,
        registeredAt: p.declaredAt || data.inbox?.registered?.[p.id], balanceCents: ob?.pending,
        effects: {
          confirm: "Se reconoce el abono y se reduce el saldo de la deuda por su importe.",
          reject: "Se libera la reserva del abono y el saldo de la deuda queda igual.",
        },
      }));
  }
  for (const c of includes("balances") ? data.corrections : []) if (c.status === "pending") {
    const voted = new Set(c.decisions.map(d => d.personId));
    const ob = obligations.get(c.obligationId);
    const type = "Corrección de saldo";
    const concept = ob?.name || "Corrección de cuenta";
    const review = () => ({
      type, concept,
      debtorId: c.debtorId, creditorId: c.creditorId, payerId: paidBy(ob), date: ob?.date, due: ob?.due, registeredAt: c.date,
      balanceCents: ob?.pending, currentCents: c.previousCents, proposedCents: c.proposedCents, fx: c.fx,
      effects: {
        accept: "Si se completan las aceptaciones, se aplica el importe propuesto. Un excedente pagado puede convertirse en crédito.",
        reject: "Se cierra la corrección y se mantiene el importe actual de la obligación.",
      },
    });
    for (const id of [c.debtorId, c.creditorId]) if (!voted.has(id))
      append(id, "correction:" + c.id, "CORRECTION_DECIDE", { correctionId: c.id, version: c.version },
        ["accept", "reject"], concept, type, review);
  }
  for (const c of includes("credits") ? data.creditOperations : []) if (c.status === "pending") {
    const refund = c.kind === "refund";
    const credit = credits.get(c.creditId);
    const target = obligations.get(c.obligationId);
    const origin = obligations.get(credit?.obligationId);
    const type = refund ? "Devolución de crédito" : "Aplicación de crédito";
    const concept = target?.name || origin?.name || type;
    append(c.deciderId, "credit:" + c.id, "CREDIT_DECIDE", { operationId: c.id }, ["accept", "reject"], concept, type, () => ({
      type, concept, amountCents: c.cents, registeredAt: c.declaredAt, fx: c.fx,
      holderId: c.holderId, beneficiaryId: c.beneficiaryId,
      debtorId: target?.debtorId, creditorId: target?.creditorId, payerId: paidBy(target || origin), due: target?.due,
      balanceCents: target?.pending, creditBalanceCents: credit?.pending,
      effects: {
        accept: refund ? "Se confirma la devolución y se reduce el saldo del crédito por su importe."
          : "Se aplica el importe y se reducen el saldo del crédito y el saldo de la obligación.",
        reject: refund ? "Se libera la reserva y se mantiene el saldo del crédito."
          : "Se liberan las reservas y se mantienen los saldos del crédito y de la obligación.",
      },
    }));
  }
  return { administrativePending, administrativeReviews };
}
