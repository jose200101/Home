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

function homeAdministrativePending_(data) {
  if (!data.admin) return [];
  const persons = new Map(data.people.filter(p => !p.userId).map(p => [p.id, p]));
  const rows = [];
  function append(personId, key, label, command, payload, decisions, activate = true) {
    const person = persons.get(personId);
    if (!person || !activate || !decisions.length) return;
    rows.push({ key, personId, name: person.name, label, command, payload, decisions });
  }
  const resources = new Map(data.expenseResources.map(r => [r.resourceId, r]));
  const templates = new Map(data.templates.map(t => [t.id, t]));
  const obligations = new Map(data.obligations.map(o => [o.id, o]));
  for (const a of data.agreements) {
    const v = a.pending;
    if (!v || v.status !== "pending") continue;
    const resource = resources.get(a.resourceId);
    const purchase = a.kind === "occasional";
    const command = purchase && resource ? "EXPENSE_RESPOND" : "AGREEMENT_RESPOND";
    const label = resource?.versions.find(r => r.version === v.version)?.name ||
      templates.get(a.resourceId)?.name || a.templateName || (purchase ? "Compra ocasional" : "Servicio recurrente");
    for (const p of v.participants) if (p.decision === "pending") append(p.personId,
      "agreement:" + a.resourceId + ":" + v.version, label, command,
      { resourceId: a.resourceId, version: v.version }, ["accept", "reject"], persons.get(p.personId)?.active);
  }
  const active = new Set(data.people.filter(p => p.active).map(p => p.id));
  for (const l of data.loans) if (l.status === "pending") {
    append(l.debtorId,"loan:"+l.id,l.name,"LOAN_DECIDE",{loanId:l.id},
      active.has(l.debtorId) && active.has(l.creditorId) ? ["accept","reject"] : ["reject"]);
    append(l.creditorId,"loan:"+l.id,l.name,"LOAN_DECIDE",{loanId:l.id},["cancel"]);
  }
  for (const p of data.payments) if (p.status === "pending" && p.creditorId) {
    const modern = Object.hasOwn(p, "canDecideReimbursement");
    append(p.creditorId,"payment:"+p.id,obligations.get(p.obligationId)?.name || "Abono",
      modern ? "REIMBURSEMENT_DECIDE" : "CONFIRM",{paymentId:p.id},["confirm","reject"],modern || active.has(p.creditorId));
  }
  for (const c of data.corrections) if (c.status === "pending") {
    const voted = new Set(c.decisions.map(d => d.personId));
    for (const id of [c.debtorId,c.creditorId]) if (!voted.has(id))
      append(id,"correction:"+c.id,"Corrección · "+(obligations.get(c.obligationId)?.name || "Cuenta"),
        "CORRECTION_DECIDE",{correctionId:c.id,version:c.version},["accept","reject"]);
  }
  for (const c of data.creditOperations) if (c.status === "pending")
    append(c.deciderId,"credit:"+c.id,c.kind === "refund" ? "Devolución de crédito" : "Aplicación de crédito",
      "CREDIT_DECIDE",{operationId:c.id},["accept","reject"]);
  return rows;
}
