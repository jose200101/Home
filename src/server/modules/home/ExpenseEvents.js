/** Operaciones de gastos guardadas en HOME_EVENTOS. */
const HOME_EXPENSE_SCHEMA_ = 3;
const HOME_EXPENSE_TRANSITIONS_ = {
  EXPENSE_SERVICE: "AGREEMENT_PROPOSE",
  EXPENSE_PURCHASE: "AGREEMENT_PROPOSE",
  EXPENSE_RESPOND: "AGREEMENT_RESPOND",
};

function homeIsExpenseType_(type) {
  return [
    "EXPENSE_SERVICE",
    "EXPENSE_PURCHASE",
    "EXPENSE_RESPOND",
    "EXPENSE_INVOICE",
    "EXPENSE_PAY",
  ].includes(type);
}

function homeExpenseResource_(state, id) {
  return state.expenseResources.find((resource) => resource.resourceId === id);
}

function homeProviderInvoiceOpen_(charge) {
  return charge?.expenseKind === "recurring" && !charge.payerId;
}

function homeProviderGrantPrefix_(spreadsheetId) {
  return "HOME_PROVIDER_PAYER_" + homeAgreementId_(spreadsheetId) + ":";
}

function homeProviderGrant_(raw) {
  if (!raw) return null;
  try { return JSON.parse(raw); } catch (_) { return null; }
}

function homeProviderGrantMatches_(grant, member) {
  return !!member && grant?.personId === member.id && grant.userId === member.userId;
}

function homeProviderPaymentAllowed_(charge, member, grant) {
  return !!member && (charge.shares.some(share => share.personId === member.id) ||
    homeProviderGrantMatches_(grant, member));
}

/** Vista de consulta estrictamente limitada a una factura abierta. */
function homeProviderPaymentsVisible_(state, result, session, member) {
  const open = state.charges.filter(homeProviderInvoiceOpen_);
  if (!open.length || (!session.admin && !member)) return;
  const all = PropertiesService.getScriptProperties().getProperties();
  const prefix = homeProviderGrantPrefix_(all.SPREADSHEET_ID);
  const grants = new Map(open.map(charge => [charge.id, homeProviderGrant_(all[prefix + charge.id])]));
  const visibleIds = new Set(result.charges.map(charge => charge.id));
  result.charges = result.charges.map(charge => {
    if (!grants.has(charge.id)) return charge;
    const grant = grants.get(charge.id);
    return { ...charge, canPayProvider: homeProviderPaymentAllowed_(charge, member, grant),
      ...(session.admin && { providerPayerId: grant?.personId || "" }) };
  });
  if (session.admin) return;
  for (const charge of open) {
    if (visibleIds.has(charge.id) || !homeProviderGrantMatches_(grants.get(charge.id), member)) continue;
    const { id, name, provider, period, date, due, cents, fx } = charge;
    const publicFx = homeFxDisplay_(fx);
    result.charges.push({ id, name, provider, period, date, due, cents, ...(publicFx && { fx: publicFx }),
      expenseKind: "recurring", providerStatus: "unpaid", shares: [], canPayProvider: true, paymentOnly: true });
  }
}

/** Una autorización administrativa por factura; se puede retirar antes del pago. */
function homeSetProviderPayer(token, chargeId, personId, expectedPersonId, format) {
  if (!homeSession_(token).admin) throw new Error("Esta operación requiere administrador.");
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const session = homeSession_(token);
    if (!session.admin) throw new Error("Esta operación requiere administrador.");
    const state = homeProject_(homeRead_());
    const charge = state.charges.find(invoice => invoice.id === chargeId);
    if (!homeProviderInvoiceOpen_(charge)) throw new Error("La factura no está pendiente de pago.");
    if (typeof personId !== "string" || typeof expectedPersonId !== "string")
      throw new Error("Selecciona una autorización válida.");
    const props = PropertiesService.getScriptProperties();
    const key = homeProviderGrantPrefix_(props.getProperty("SPREADSHEET_ID")) + charge.id;
    const current = homeProviderGrant_(props.getProperty(key));
    let next = null;
    if (personId) {
      const person = homePerson_(state, personId, true);
      const users = _readUsers_().filter(user => String(user.id) === person.userId);
      if (users.length !== 1 || String(users[0].estado).trim().toLowerCase() !== "activo")
        throw new Error("El integrante requiere una cuenta activa vinculada.");
      if (charge.shares.some(share => share.personId === personId))
        throw new Error("Este integrante ya participa en la factura.");
      next = { personId, userId: person.userId };
    }
    if (current?.personId !== next?.personId || current?.userId !== next?.userId) {
      if ((current?.personId || "") !== expectedPersonId)
        throw new Error("La autorización cambió. Actualiza la factura.");
      if (next) props.setProperty(key, JSON.stringify(next));
      else props.deleteProperty(key);
    }
    return { ok: true, state: homeResponseState_(state, session, format) };
  } finally {
    lock.releaseLock();
  }
}

function homeExpenseProposal_(state, p, session, kind, fx) {
  const resourceId = homeAgreementId_(p.resourceId);
  const previous = homeExpenseResource_(state, resourceId);
  if (
    previous
      ? previous.kind !== kind
      : state.templates.some((item) => item.id === resourceId) ||
        state.agreements.some((item) => item.resourceId === resourceId)
  )
    throw new Error("El identificador pertenece a otro gasto.");

  const details =
    previous && kind === "occasional"
      ? previous.details
      : {
          name: homeText_(p.name, "Descripción"),
          provider: p.provider ? homeText_(p.provider, "Proveedor") : "",
        };
  if (
    previous &&
    kind === "occasional" &&
    ((p.name !== undefined && String(p.name).trim() !== details.name) ||
      (p.provider !== undefined &&
        String(p.provider).trim() !== details.provider))
  )
    throw new Error("El reenvío solo permite revisar el reparto.");
  let payment = {};
  if (kind === "occasional") {
    const member = homeAgreementMember_(state, session, true);
    if (!member || p.payerId !== member.id)
      throw new Error("Solo puedes registrar una compra que pagaste tú.");
    const date = homeDate_(p.date);
    if (date > homeToday_())
      throw new Error("No se puede registrar una compra futura.");
    payment = { date, payerId: member.id, cents: homeCents_(p.amount) };
    if (
      previous &&
      (payment.cents !== previous.payment.cents || payment.date !== previous.payment.date ||
        payment.payerId !== previous.payment.payerId)
    )
      throw new Error("El reenvío solo permite revisar el reparto.");
  }

  let mode = p.mode;
  let participants = p.participants;
  if (p.reuseResourceId !== undefined) {
    if (
      kind !== "occasional" ||
      previous ||
      mode !== undefined ||
      participants !== undefined
    )
      throw new Error(
        "La reutilización requiere una compra nueva sin reparto explícito.",
      );
    const viewer = session.representedPerson ? { ...session, admin: false } : session;
    const source = homeAgreementsVisible_(state, viewer).find(
      (item) => item.resourceId === p.reuseResourceId && item.active,
    );
    if (
      !source ||
      !homeExpenseResource_(state, source.resourceId) ||
      source.kind !== "occasional"
    )
      throw new Error("El reparto seleccionado no está disponible.");
    const terms = homeApprovedAgreement_(
      state,
      source.resourceId,
      "occasional",
    );
    mode = terms.mode;
    const version = homeExpenseResource_(state, source.resourceId).versions
      .find(item => item.version === terms.version);
    const originalFx = mode === "amount" ? version?.fx : undefined;
    const reusedTerms = homeFxApprovedTerms_(terms, originalFx, fx?.snapshot);
    participants = reusedTerms.participants;
  }

  const proposal = { resourceId, kind, mode, participants };
  if (kind === "occasional") {
    proposal.payerId = payment.payerId;
    proposal.amountCents = payment.cents;
  } else if (p.fixedAmount !== undefined && (mode === "amount" || !fx?.snapshot)) {
    // Los importes fijos extranjeros con reparto proporcional viven en la
    // versión del servicio. El evento de acuerdo conserva su contrato anterior.
    proposal.amountCents = homeCents_(p.fixedAmount);
  }
  const agreement = homeAgreementCommand_(
    {
      type: "AGREEMENT_PROPOSE",
      payload: { expectedVersion: p.expectedVersion, proposal },
    },
    state,
    session,
  );
  return { resourceId, kind, details, payment, agreement };
}

function homeExpenseSnapshot_(terms, cents) {
  if (terms.amountCents !== undefined && terms.amountCents !== cents)
    throw new Error("El importe no coincide con el acuerdo aprobado.");
  return {
    cents,
    mode: terms.mode,
    agreementVersion: terms.version,
    shares: homeSplit_(cents, terms.participants, terms.mode),
    currency: "HNL",
    agreementStatus: "approved",
  };
}

function homeExpenseCommand_(request, state, events, session, fx) {
  if (!state.initialized) throw new Error("Primero configura el hogar.");
  const type = request.type;
  const p = request.payload || {};
  if (type === "EXPENSE_SERVICE") {
    if (!session.admin)
      throw new Error("Esta operación requiere administrador.");
    return homeExpenseProposal_(state, p, session, "recurring", fx);
  }
  if (type === "EXPENSE_PURCHASE")
    return homeExpenseProposal_(state, p, session, "occasional", fx);

  if (type === "EXPENSE_PAY") {
    const member = homeAgreementMember_(state, session, true);
    if (!member || member.id !== p.payerId)
      throw new Error("Solo puedes registrar un pago que realizaste tú.");
    const charge = state.charges.find(
      (item) => item.id === p.chargeId,
    );
    const unavailable = "La factura no está pendiente de pago o no tienes autorización.";
    if (!homeProviderInvoiceOpen_(charge)) throw new Error(unavailable);
    if (!homeProviderPaymentAllowed_(charge, member, null)) {
      const props = PropertiesService.getScriptProperties();
      const key = homeProviderGrantPrefix_(props.getProperty("SPREADSHEET_ID")) + charge.id;
      if (!homeProviderPaymentAllowed_(charge, member, homeProviderGrant_(props.getProperty(key))))
        throw new Error(unavailable);
      if (p.confirmedOwnPayment !== true)
        throw new Error("Confirma que tú realizaste el pago al proveedor.");
    }
    const date = homeDate_(p.date);
    if (date < charge.date || date > homeToday_())
      throw new Error("Revisa la fecha del pago.");
    if (homeCents_(p.amount) !== charge.cents)
      throw new Error("El pago al proveedor debe cubrir el importe completo.");
    return {
      chargeId: charge.id,
      payerId: member.id,
      date,
      cents: charge.cents,
      ...(charge.fx && { fx: homeFxDisplay_(charge.fx) }),
    };
  }

  const resource = homeExpenseResource_(state, homeAgreementId_(p.resourceId));
  if (type === "EXPENSE_RESPOND") {
    if (!resource || resource.kind !== "occasional")
      throw new Error("La compra no está disponible.");
    const agreement = homeAgreementCommand_(
      { type: "AGREEMENT_RESPOND", payload: p },
      state,
      session,
    );
    const prior = state.agreements.find(
      (item) => item.resourceId === resource.resourceId,
    );
    const next = homeAgreementApply_(prior, agreement.command, agreement.actor);
    const data = { resourceId: resource.resourceId, agreement };
    if (next.active) {
      const terms = homeApprovedAgreement_(
        { ...state, agreements: [next] },
        resource.resourceId,
        "occasional",
      );
      data.charge = {
        ...resource.details,
        ...resource.payment,
        ...homeExpenseSnapshot_(terms, resource.payment.cents),
        resourceId: resource.resourceId,
        expenseKind: "occasional",
        period: resource.payment.date.slice(0, 7),
        due: resource.payment.date,
        paidDate: resource.payment.date,
      };
    }
    return data;
  }

  if (!session.admin) throw new Error("Esta operación requiere administrador.");
  if (!resource || resource.kind !== "recurring")
    throw new Error("El servicio no está disponible.");
  if (
    p.payerId !== undefined ||
    p.participants !== undefined ||
    p.mode !== undefined
  )
    throw new Error("Usa el reparto aprobado y registra el pago por separado.");
  const period = String(p.period || "");
  if (!/^\d{4}-(0[1-9]|1[0-2])$/.test(period))
    throw new Error("Selecciona un período válido.");
  if (
    state.charges.some(
      (item) =>
        item.resourceId === resource.resourceId && item.period === period,
    )
  )
    throw new Error("Ya existe una factura de este gasto en ese período.");
  const date = homeDate_(p.date);
  const due = homeDate_(p.due);
  if (date > homeToday_() || due < date)
    throw new Error("Revisa las fechas de la factura.");
  const terms = homeApprovedAgreement_(state, resource.resourceId, "recurring");
  if (session.representedPerson)
    homeAdjustmentParty_(state, session, terms.participants.map(p => p.personId));
  if (p.version !== terms.version)
    throw new Error("La versión aprobada del reparto cambió.");
  const details = resource.versions.find(
    (version) => version.version === terms.version,
  );
  const invoiceFx = p.fx === undefined ? undefined : homeFxSnapshot_(p.fx, p.amount, date);
  const invoiceTerms = homeFxApprovedTerms_(terms, details.fx, invoiceFx);
  const cents = invoiceFx ? invoiceFx.hnlCents : homeCents_(p.amount);
  return {
    name: details.name,
    provider: details.provider,
    ...homeExpenseSnapshot_(invoiceTerms, cents),
    ...(invoiceFx && { fx: invoiceFx }),
    resourceId: resource.resourceId,
    expenseKind: "recurring",
    period,
    date,
    due,
    payerId: "",
    paidDate: "",
  };
}

function homeReplayCharge_(charges, index, charge) {
  charges.push(charge);
  if (!index.has(charge.id)) index.set(charge.id, charge);
}

function homeExpenseReplay_(state, obligations, event, data, replay) {
  const agreementType = HOME_EXPENSE_TRANSITIONS_[event.type];
  if (agreementType) {
    if (!data.agreement || data.agreement.resourceId !== data.resourceId)
      throw new Error("Historial de gastos inválido.");
    homeAgreementReplay_(replay.agreements, {
      actor: event.actor,
      type: agreementType,
      data: { ...data.agreement, schema: HOME_AGREEMENT_SCHEMA_ },
    });
  }
  if (event.type === "EXPENSE_SERVICE" || event.type === "EXPENSE_PURCHASE") {
    const { resourceId, kind, details } = data;
    const payment = data.fx && kind === "occasional" ? { ...data.payment, fx: data.fx } : data.payment;
    if (kind === "recurring" && data.fx) {
      const pending = replay.agreements.get(resourceId)?.pending;
      if (!pending || pending.version !== data.agreement.version)
        throw new Error("Historial de gastos inválido.");
      if (pending.mode !== "amount")
        pending.amountCents = data.fx.hnlCents;
    }
    let resource = replay.resources.get(resourceId);
    if (!resource) {
      resource = { resourceId, kind, versions: [] };
      state.expenseResources.push(resource);
      replay.resources.set(resourceId, resource);
    }
    resource.details = details;
    resource.payment = payment;
    resource.versions.push({
      version: data.agreement.version,
      ...details,
      ...payment,
      ...(data.fx && { fx: data.fx }),
    });
  }
  if (event.type === "EXPENSE_INVOICE") {
    homeReplayCharge_(state.charges, replay.charges, { id: event.id, ...data, providerStatus: "unpaid" });
  }
  if (event.type === "EXPENSE_PAY") {
    const charge = replay.charges.get(data.chargeId);
    if (
      !charge || charge.expenseKind !== "recurring" ||
      !data.payerId ||
      charge.payerId ||
      charge.cents !== data.cents
    )
      throw new Error("Historial de pagos al proveedor inválido.");
    Object.assign(charge, {
      payerId: data.payerId,
      paidDate: data.date,
      providerStatus: "paid",
      ...(data.fx && { paymentFx: data.fx }),
    });
    homeAddChargeObligations_(obligations, charge);
  }
  if (event.type === "EXPENSE_RESPOND" && data.charge) {
    const charge = { id: event.id, ...data.charge, providerStatus: "paid" };
    homeReplayCharge_(state.charges, replay.charges, charge);
    homeAddChargeObligations_(obligations, charge);
  }
}

function homeExpenseResourcesVisible_(state, agreements) {
  const byResource = new Map(agreements.map(agreement => [agreement.resourceId, agreement]));
  return state.expenseResources.flatMap(({ resourceId, kind, versions }) => {
    const agreement = byResource.get(resourceId);
    if (!agreement) return [];
    const visible = new Set(
      [agreement.active, agreement.pending, ...agreement.history]
        .filter(Boolean)
        .map((version) => version.version),
    );
    return [
      {
        resourceId,
        kind,
        versions: versions.filter((version) => visible.has(version.version)),
      },
    ];
  });
}
