const HOME_DECISIONS_ = new Set([
  "AGREEMENT_RESPOND", "EXPENSE_RESPOND", "LOAN_DECIDE", "REIMBURSEMENT_DECIDE",
  "CORRECTION_DECIDE", "CREDIT_DECIDE", "CONFIRM", "REJECT",
]);

function homeRepresentation_(request, state, session) {
  const input = request.representation;
  if (input === undefined) return null;
  if (!HOME_DECISIONS_.has(request.type) || !session.admin)
    throw new Error("Esta operación requiere administrador.");
  if (input?.confirmed !== true)
    throw new Error("Confirma que actúas en representación del integrante.");
  const reason = homeText_(input.reason, "Motivo", 500);
  const person = homePerson_(state, input.personId, false);
  if (person.userId) throw new Error("El integrante vinculado debe responder con su propia cuenta.");
  return { person, reason };
}

function homeDecisionAudit_(type, data, event, session, representation, state) {
  const agreement = type === "AGREEMENT_RESPOND" ? data : data.agreement;
  const personId = agreement?.actor?.personId || data.personId || data.creditorId || "";
  const personName = state.people.find(person => person.id === personId)?.name || "";
  const decision = agreement?.command?.decision || data.decision || (type === "CONFIRM" ? "confirm" : "reject");
  return {
    actorId: event.actor, actorName: session.nombre || "", actorRole: session.role || "",
    personId, personName, mode: representation ? "administrative" : "personal",
    at: event.at, decision, reason: representation?.reason || data.reason || "",
  };
}

function homeVisibleDecision_(event, session, personId) {
  const recorded = event.data.decisionAudit;
  if (!recorded) return null;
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
    type, concept, amountCents, mode, registeredAt,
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

function homeAdministrativeInbox_(data) {
  const administrativePending = [], administrativeReviews = Object.create(null);
  if (!data.admin) return { administrativePending, administrativeReviews };
  const persons = new Map(data.people.filter(p => !p.userId).map(p => [p.id, p]));
  function append(personId, key, command, payload, decisions, review) {
    const person = persons.get(personId);
    if (!person) return;
    administrativePending.push({ key, personId, name: person.name, label: review.concept, command, payload, decisions });
    administrativeReviews[key] = review;
  }
  const resources = new Map(data.expenseResources.map(r => [r.resourceId, r]));
  const templates = new Map(data.templates.map(t => [t.id, t]));
  const obligations = new Map(data.obligations.map(o => [o.id, o]));
  const credits = new Map(data.credits.map(c => [c.id, c]));
  const charges = new Map(data.charges.map(c => [c.id, c]));
  const paidBy = ob => charges.get(ob?.sourceId)?.payerId;
  for (const a of data.agreements) {
    const v = a.pending;
    if (!v || v.status !== "pending") continue;
    const eligible = v.participants.filter(p => p.decision === "pending" && persons.get(p.personId)?.active);
    if (!eligible.length) continue;
    const resource = resources.get(a.resourceId);
    const command = a.kind === "occasional" && resource ? "EXPENSE_RESPOND" : "AGREEMENT_RESPOND";
    const details = resource?.versions.find(r => r.version === v.version);
    const review = homeAdministrativeAgreementReview_(a, v, details, templates.get(a.resourceId),
      data.inbox?.agreements?.[a.resourceId]?.registeredAt, command);
    for (const p of eligible) append(p.personId, "agreement:" + a.resourceId + ":" + v.version,
      command, { resourceId: a.resourceId, version: v.version }, ["accept", "reject"], review);
  }
  const active = new Set(data.people.filter(p => p.active).map(p => p.id));
  for (const l of data.loans) if (l.status === "pending") {
    const review = {
      type: "Solicitud de préstamo", concept: l.name, amountCents: l.cents, date: l.date,
      due: l.due || null, debtorId: l.debtorId, creditorId: l.creditorId,
      effects: {
        accept: "Se crea una deuda por el importe del préstamo a favor del acreedor.",
        reject: "Se cierra la solicitud sin crear una deuda.",
        cancel: "Se retira la solicitud sin crear una deuda.",
      },
    };
    append(l.debtorId, "loan:" + l.id, "LOAN_DECIDE", { loanId: l.id },
      active.has(l.debtorId) && active.has(l.creditorId) ? ["accept", "reject"] : ["reject"], review);
    append(l.creditorId, "loan:" + l.id, "LOAN_DECIDE", { loanId: l.id }, ["cancel"], review);
  }
  for (const p of data.payments) if (p.status === "pending" && p.creditorId) {
    const modern = Object.hasOwn(p, "canDecideReimbursement");
    if (!modern && !active.has(p.creditorId)) continue;
    const ob = obligations.get(p.obligationId);
    append(p.creditorId, "payment:" + p.id, modern ? "REIMBURSEMENT_DECIDE" : "CONFIRM",
      { paymentId: p.id }, ["confirm", "reject"], {
        type: "Abono por confirmar", concept: ob?.name || "Abono", amountCents: p.cents,
        debtorId: p.debtorId, creditorId: p.creditorId, payerId: paidBy(ob), date: p.date, due: ob?.due,
        registeredAt: p.declaredAt || data.inbox?.registered?.[p.id], balanceCents: ob?.pending,
        effects: {
          confirm: "Se reconoce el abono y se reduce el saldo de la deuda por su importe.",
          reject: "Se libera la reserva del abono y el saldo de la deuda queda igual.",
        },
      });
  }
  for (const c of data.corrections) if (c.status === "pending") {
    const voted = new Set(c.decisions.map(d => d.personId));
    const ob = obligations.get(c.obligationId);
    const review = {
      type: "Corrección de saldo", concept: ob?.name || "Corrección de cuenta",
      debtorId: c.debtorId, creditorId: c.creditorId, payerId: paidBy(ob), date: ob?.date, due: ob?.due, registeredAt: c.date,
      balanceCents: ob?.pending, currentCents: c.previousCents, proposedCents: c.proposedCents,
      effects: {
        accept: "Si se completan las aceptaciones, se aplica el importe propuesto. Un excedente pagado puede convertirse en crédito.",
        reject: "Se cierra la corrección y se mantiene el importe actual de la obligación.",
      },
    };
    for (const id of [c.debtorId, c.creditorId]) if (!voted.has(id))
      append(id, "correction:" + c.id, "CORRECTION_DECIDE", { correctionId: c.id, version: c.version },
        ["accept", "reject"], review);
  }
  for (const c of data.creditOperations) if (c.status === "pending") {
    const refund = c.kind === "refund";
    const credit = credits.get(c.creditId);
    const target = obligations.get(c.obligationId);
    const origin = obligations.get(credit?.obligationId);
    const type = refund ? "Devolución de crédito" : "Aplicación de crédito";
    append(c.deciderId, "credit:" + c.id, "CREDIT_DECIDE", { operationId: c.id }, ["accept", "reject"], {
      type, concept: target?.name || origin?.name || type, amountCents: c.cents, registeredAt: c.declaredAt,
      holderId: c.holderId, beneficiaryId: c.beneficiaryId,
      debtorId: target?.debtorId, creditorId: target?.creditorId, payerId: paidBy(target || origin), due: target?.due,
      balanceCents: target?.pending, creditBalanceCents: credit?.pending,
      effects: {
        accept: refund ? "Se confirma la devolución y se reduce el saldo del crédito por su importe."
          : "Se aplica el importe y se reducen el saldo del crédito y el saldo de la obligación.",
        reject: refund ? "Se libera la reserva y se mantiene el saldo del crédito."
          : "Se liberan las reservas y se mantienen los saldos del crédito y de la obligación.",
      },
    });
  }
  return { administrativePending, administrativeReviews };
}
