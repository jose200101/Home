const homeDashboardDay = new Intl.DateTimeFormat("sv-SE", {
  timeZone: "America/Tegucigalpa", year: "numeric", month: "2-digit", day: "2-digit",
});

function homeDashboardDate_(value) {
  if (!value || !value.includes("T")) return value || "";
  const instant = new Date(value);
  return Number.isNaN(instant.getTime()) ? "" : homeDashboardDay.format(instant);
}

// For a fixed limit, retain only the visible rows as the source is scanned.
function homeDashboardInsert_(list, item, compare, limit, newestFirstOnTie = false) {
  const index = list.findIndex(current => {
    const order = compare(item, current);
    return order < 0 || (newestFirstOnTie && order === 0);
  });
  if (index < 0 && list.length >= limit) return;
  list.splice(index < 0 ? list.length : index, 0, item);
  if (list.length > limit) list.pop();
}

function homeDashboardModel_(data, selected, period) {
  const personId = (data.admin ? selected : data.me) || "";
  const household = data.admin && !personId;
  const scoped = household || !!personId;
  const withinPeriod = (value) => !period || homeDashboardDate_(value).slice(0, 7) === period;
  const matchesPerson = (...parties) => !!personId && parties.includes(personId);
  const counts = { payments: 0, loans: 0, agreements: 0, corrections: 0, credits: 0 };
  const credits = { pending: 0, reserved: 0, available: 0 };
  let memberDue = 0;
  let providerDue = 0;
  let receivable = 0;
  const upcoming = [];
  const activity = [];
  const compareDue = (a, b) => (a.due || "9999").localeCompare(b.due || "9999") || a.id.localeCompare(b.id);
  const compareActivity = (a, b) => b.at.localeCompare(a.at);
  const addUpcoming = item => homeDashboardInsert_(upcoming, item, compareDue, 5);
  const keepActivity = item => homeDashboardInsert_(activity, item, compareActivity, 6, true);
  if (!scoped) return { household, personId, scoped, memberDue, providerDue, receivable, credits, upcoming, counts, attention: 0, activity };

  // El saldo de la proyección ya incluye los efectos de los pagos confirmados.
  for (const obligation of data.obligations) {
    const { debtorId, creditorId, pending } = obligation;
    if (pending <= 0 || !withinPeriod(obligation.period || obligation.date)) continue;
    if (!(household || matchesPerson(debtorId, creditorId))) continue;
    if (household || debtorId === personId) {
      if (creditorId) memberDue += pending;
      else providerDue += pending;
    } else if (creditorId === personId) {
      receivable += pending;
    }
    addUpcoming({ ...obligation, overdue: Boolean(obligation.due && obligation.due < data.today) });
  }
  // Las facturas recurrentes del libro de gastos sólo generan obligaciones después del pago.
  for (const invoice of data.charges || []) {
    if (invoice.expenseKind !== "recurring" || invoice.providerStatus !== "unpaid" ||
        invoice.paymentOnly || !withinPeriod(invoice.period || invoice.date)) continue;
    const pending = household ? invoice.cents : invoice.shares.find(share => share.personId === personId)?.cents;
    if (!(pending > 0)) continue;
    providerDue += pending;
    addUpcoming({ id: "invoice:" + invoice.id, name: invoice.name, due: invoice.due, pending,
      providerInvoice: true, overdue: Boolean(invoice.due && invoice.due < data.today) });
  }

  if (personId) {
    for (const credit of data.credits || []) {
      if (credit.beneficiaryId !== personId) continue;
      credits.pending += credit.pending;
      credits.reserved += credit.reserved;
      credits.available += credit.available;
    }
  }

  const eligible = new Set(data.people
    .filter((person) => person.active && (data.admin ? Boolean(person.userId) : person.id === data.me))
    .map((person) => person.id));
  const canRespond = (id) => eligible.has(id) && (household || id === personId);
  const pendingAudit = new Map();

  function pendingLabelFor(kind, deciders) {
    if (kind === "payment") {
      return personId && deciders.some((id) => id && id !== personId)
        ? "Pago enviado, pendiente de confirmación"
        : "Pago por confirmar";
    }
    if (personId && deciders.includes(personId) && canRespond(personId)) {
      return personId === data.me
        ? "Pendiente de tu respuesta"
        : "Pendiente de respuesta del integrante seleccionado";
    }
    if (personId && !deciders.includes(personId) && deciders.some(Boolean)) {
      return "Esperando respuesta del otro integrante";
    }
    return "Respuesta pendiente";
  }

  function addActivity(kind, item, at, label, amount, deciders, otherParty) {
    const pendingLabel = item.status === "pending" ? pendingLabelFor(kind, deciders) : undefined;
    if (household) {
      if (pendingLabel) pendingAudit.set(item.id, pendingLabel);
      return;
    }
    const day = homeDashboardDate_(at);
    if (!day || (period && day.slice(0, 7) !== period)) return;
    keepActivity({ key: kind + ":" + item.id, at, label, amount, status: item.status, pendingLabel, detail: item.name, otherParty });
  }

  for (const payment of data.payments || []) {
    if (payment.status === "pending" && canRespond(payment.creditorId)) counts.payments++;
    if (household || matchesPerson(payment.debtorId, payment.creditorId))
      addActivity("payment", payment, payment.decidedAt || payment.declaredAt || payment.date,
        "Pago", payment.cents, [payment.creditorId], payment.creditorId === personId ? payment.debtorId : payment.creditorId);
  }
  for (const loan of data.loans || []) {
    if (loan.status === "pending" && canRespond(loan.debtorId)) counts.loans++;
    if (household || matchesPerson(loan.debtorId, loan.creditorId))
      addActivity("loan", loan, loan.decidedAt || loan.requestedAt || loan.date,
        "Préstamo", loan.cents, [loan.debtorId], loan.creditorId === personId ? loan.debtorId : loan.creditorId);
  }
  for (const { pending } of data.agreements || []) {
    if (pending?.status === "pending" && pending.participants.some(
      (participant) => participant.decision === "pending" && canRespond(participant.personId),
    )) counts.agreements++;
  }
  for (const correction of data.corrections || []) {
    const deciders = correction.status === "pending" ? [correction.debtorId, correction.creditorId].filter(
      (id) => !correction.decisions.some((decision) => decision.personId === id),
    ) : [];
    if (deciders.some(canRespond)) counts.corrections++;
    if (household || matchesPerson(correction.debtorId, correction.creditorId))
      addActivity("correction", correction, correction.decidedAt || correction.date, "Corrección", correction.proposedCents, deciders);
  }
  for (const operation of data.creditOperations || []) {
    if (operation.status === "pending" && canRespond(operation.deciderId)) counts.credits++;
    if (household || matchesPerson(operation.holderId, operation.beneficiaryId))
      addActivity("credit", operation, operation.decidedAt || operation.declaredAt,
        operation.kind === "refund" ? "Devolución de crédito" : "Aplicación de crédito", operation.cents, [operation.deciderId]);
  }
  if (household) {
    for (const event of data.audit || []) {
      const day = homeDashboardDate_(event.at);
      if (day && (!period || day.slice(0, 7) === period)) keepActivity({
        key: "audit:" + event.id, at: event.at, type: event.type, detail: event.note,
        status: event.voided ? "voided" : pendingAudit.has(event.id) ? "pending" : "",
        pendingLabel: pendingAudit.get(event.id),
      });
    }
  }
  const attention = Object.values(counts).reduce((sum, count) => sum + count, 0);
  return { household, personId, scoped, memberDue, providerDue, receivable, credits, upcoming, counts, attention, activity };
}

function homeDashboardAttention_(counts) {
  return [
    ["payments", "Pagos por confirmar", "debts"],
    ["loans", "Solicitudes de préstamo", "debts"],
    ["agreements", "Acuerdos por responder", "charges"],
    ["corrections", "Correcciones por responder", "history"],
    ["credits", "Decisiones sobre créditos", "credits"],
  ].filter(([key]) => counts[key] > 0);
}
