/** Datos de presentación derivados del registro. Las reglas y el replay no cambian. */
function homeInboxMetadata_(state, visible, session) {
  const matches = state.people.filter(person => person.userId === session.id);
  const personId = matches.length === 1 ? matches[0].id : "";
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
        const terms = participants.map(person => ({
          personId: person.personId,
          value: mode === "percent" ? (person.basis / 100).toFixed(2)
            : mode === "amount" ? (person.cents / 100).toFixed(2) : "",
        }));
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
