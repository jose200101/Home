const { test } = require("node:test");
const assert = require("node:assert/strict");
const { createHarness } = require("../tools/harness.cjs");
const js = value => JSON.parse(JSON.stringify(value));

test("conserva autorías individuales y permite consultar la respuesta representada tras vincular", () => {
  const h = createHarness(), [ana, luis] = h.seed(), c = h.context;
  const subject = h.execute("PERSON", { name: "Sin cuenta" }).state.people.at(-1);
  h.execute("EXPENSE_PURCHASE", { resourceId:"audit-purchase", expectedVersion:0, name:"Compra ficticia",
    date:"2026-11-10", mode:"equal", amount:"100.01", payerId:ana.id,
    participants:[{ personId:luis.id },{ personId:subject.id }] }, "ana");
  const payload={resourceId:"audit-purchase",version:1,decision:"accept",reason:"De acuerdo"};
  h.execute("EXPENSE_RESPOND", payload, "luis");
  h.users[0].rol = "super_admin";
  const key = "agreement:audit-purchase:1";
  const command = {id:"audit-purchase-0001",type:"EXPENSE_RESPOND",payload,
    representation:{personId:subject.id,reason:"Autorizó presencialmente",confirmed:true,
      review:h.administrativeReviewRef(key,subject.id)}};
  const inbox = c.homeGetState("token-admin",{view:"inbox"});
  assert.equal(inbox.administrativePending.some(r=>r.personId===subject.id),true);
  assert.equal(Object.hasOwn(c.homeGetState("token-luis",{view:"inbox"}).administrativePending || {}, "0"),false);
  assert.throws(()=>c.homeExecute("token-ana",command), /administrador/);
  assert.throws(()=>c.homeExecute("token-admin",{ ...command, representation:{ ...command.representation,personId:luis.id } }), /vinculado/);
  assert.equal(c.homeExecute("token-admin",command).ok,true);
  assert.equal(c.homeExecute("token-admin",command).duplicate,true);
  assert.throws(()=>c.homeExecute("token-admin",{ ...command, representation:{ ...command.representation,reason:"Otro motivo" }}), /original/);
  const admin = c.homeGetHistory("token-admin",{requestKey:key},1).rows.map(x=>x.decisionAudit).filter(Boolean);
  assert.deepEqual(js(admin.map(x=>[x.actorId,x.personId,x.mode,x.actorRole,x.reason])),[
    ["admin",subject.id,"administrative","super_admin","Autorizó presencialmente"],
    ["luis",luis.id,"personal","Integrante","De acuerdo"],
  ]);
  assert.equal(c.homeGetState("token-admin","compact").obligations.filter(x=>x.expenseKind==="occasional").length,2);
  assert.equal(c.homeGetHistory("token-maria",{requestKey:key},1).total,0);
  assert.equal(c.homeGetHistory("token-luis",{requestKey:key},1).rows.filter(x=>x.decisionAudit?.mode==="administrative").length,0);
  h.users.push({id:"nuevo", nombre_usuario:"nuevo", rol:"Integrante", estado:"Activo"});
  h.execute("PERSON",{ id:subject.id,name:"Nombre nuevo", userId:"nuevo",active:true });
  h.users[0].rol = "admin";
  const linked = c.homeGetHistory("token-nuevo",{requestKey:key},1).rows.find(x=>x.decisionAudit?.mode==="administrative");
  assert.equal(linked.decisionAudit.personName,"Sin cuenta");
  assert.equal(linked.decisionAudit.actorRole,"super_admin");
  assert.throws(()=>c.homeExecute("token-admin",command), /vinculado/);
});

test("un servicio y un préstamo mantienen la autorización nominal de la contraparte", () => {
  const h=createHarness(),[ana]=h.seed(),c=h.context;
  const subject=h.execute("PERSON",{name:"Sin cuenta"}).state.people.at(-1);
  h.execute("EXPENSE_SERVICE",{resourceId:"new-service",name:"Luz",mode:"equal",expectedVersion:0,
    participants:[{personId:subject.id}]});
  const loan=h.execute("LOAN_REQUEST",{name:"Anticipo",debtorId:subject.id,date:"2026-11-08",amount:"30.01"},"ana");
  function decide(type,payload,id,key) {
    const representation = {personId:subject.id,confirmed:true,reason:"Asentimiento presencial"};
    const review = h.administrativeReviewRef(key,subject.id);
    assert.throws(()=>c.homeExecute("token-admin",{id,type,payload,representation}), /La solicitud cambió/);
    const request={id,type,payload,representation:{...representation,review}};
    assert.equal(c.homeExecute("token-admin",request).ok,true);
    assert.equal(c.homeExecute("token-admin",request).duplicate,true);
  }
  decide("AGREEMENT_RESPOND",{resourceId:"new-service",version:1,decision:"accept"},"represent-service-1","agreement:new-service:1");
  decide("LOAN_DECIDE",{loanId:loan.id,decision:"accept"},"represent-loan-001","loan:"+loan.id);
  assert.equal(c.homeGetState("token-admin","compact").obligations.find(o=>o.loanId===loan.id).pending,3001);
  for (const type of ["service","loan"])
    assert.equal(c.homeGetHistory("token-admin",{type},1).rows.some(r=>r.decisionAudit?.actorId==="admin"),true);
});

test("una vinculación registrada antes de adquirir el bloqueo invalida la representación pendiente", () => {
  const h=createHarness(),[ana]=h.seed(),c=h.context;
  const person=h.execute("PERSON",{name:"Vínculo pendiente"}).state.people.at(-1);
  h.execute("LOAN_REQUEST",{name:"Anticipo",debtorId:person.id,date:"2026-11-08",amount:"10"},"ana");
  const loan=c.homeGetState("token-admin","compact").loans[0];
  h.users.push({id:"nuevo",nombre_usuario:"nuevo",rol:"Integrante",estado:"Activo"});
  const rows=h.db.getSheetByName("HOME_EVENTOS").rows;
  const review=h.administrativeReviewRef("loan:"+loan.id,person.id);
  const original=c.LockService.getScriptLock;
  c.LockService.getScriptLock=()=>{
    const lock=original();
    return { waitLock(timeout) {
      rows.push(["race-person-0001","2026-11-16T12:00:00Z","admin","PERSON",
        JSON.stringify({schema:1,id:person.id,name:person.name,userId:"nuevo",active:true})]);
      lock.waitLock(timeout);
    },releaseLock:lock.releaseLock };
  };
  assert.throws(()=>c.homeExecute("token-admin",{
    id:"representation-stale", type:"LOAN_DECIDE", payload:{loanId:loan.id,decision:"accept"},
    representation:{personId:person.id,reason:"Solicitud presencial",confirmed:true,review},
  }),/vinculado/);
  assert.equal(rows.some(row=>row[3]==="LOAN_DECIDE"),false);
  assert.equal(h.locked,false);
});

test("la revisión administrativa presenta importes exactos de compras, acuerdos y préstamos", () => {
  const h = createHarness(), [ana] = h.seed(), c = h.context;
  const debtor = h.execute("PERSON", {name:"Sin sesión"}).state.people.at(-1);
  const other = h.execute("PERSON", {name:"Otro integrante sin sesión"}).state.people.at(-1);
  const participants = [{personId:debtor.id,value:"50"},{personId:other.id,value:"50"}];
  h.execute("EXPENSE_PURCHASE", {
    resourceId:"review-purchase", expectedVersion:0, name:"Revisión de compra", provider:"Tienda de prueba",
    date:"2026-11-05", mode:"percent", amount:"100.01", payerId:ana.id, participants,
  }, "ana");
  h.execute("EXPENSE_SERVICE", {
    resourceId:"review-service", expectedVersion:0, name:"Revisión de servicio",
    mode:"percent", participants,
  });
  const loan = h.execute("LOAN_REQUEST", {
    debtorId:debtor.id, name:"Revisión de préstamo", amount:"90.12", date:"2026-11-05",
  }, "ana");
  const view = user => c.homeGetState("token-" + user, {view:"inbox"});
  const admin = view("admin");
  const reviews = admin.administrativeReviews;
  assert.equal(admin.administrativePending.filter(row=>row.key==="agreement:review-purchase:1").length,2);
  assert.equal(Object.keys(reviews).length,3);
  const purchase = reviews["agreement:review-purchase:1"];
  assert.equal(purchase.payerId,ana.id);
  assert.equal(purchase.amountCents,10001);
  assert.equal(purchase.date,"2026-11-05");
  assert.equal(purchase.provider,"Tienda de prueba");
  assert.deepEqual(js(purchase.shares),[
    {personId:debtor.id,basis:5000,cents:5001},{personId:other.id,basis:5000,cents:5000},
  ]);
  assert.match(purchase.effects.accept,/completan las aceptaciones/);
  const service = reviews["agreement:review-service:1"];
  assert.equal(service.amountCents,undefined);
  assert.equal(service.shares[0].basis,5000);
  assert.equal(service.shares[0].cents,undefined);
  assert.match(service.effects.accept,/futuras facturas/);
  const pendingLoan = reviews["loan:"+loan.id];
  assert.equal(pendingLoan.amountCents,9012);
  assert.equal(pendingLoan.debtorId,debtor.id);
  assert.equal(pendingLoan.creditorId,ana.id);
  assert.equal(pendingLoan.due,null);
  assert.match(pendingLoan.effects.reject,/sin crear una deuda/);
  for (const user of ["ana","maria"]) {
    assert.equal(view(user).administrativePending.length,0);
    assert.equal(Object.keys(view(user).administrativeReviews).length,0);
  }
  // Los importes del cliente no intervienen en la deuda anotada.
  const request = {
    id:"review-loan-tamper-01", type:"LOAN_DECIDE", payload:{loanId:loan.id,decision:"accept",amount:"0.01"},
    representation:{personId:debtor.id,reason:"Validación ficticia",confirmed:true,
      review:h.administrativeReviewRef("loan:"+loan.id,debtor.id)},
  };
  assert.equal(c.homeExecute("token-admin",request).ok,true);
  assert.equal(c.homeExecute("token-admin",request).duplicate,true);
  assert.equal(c.homeGetState("token-admin","compact").obligations.find(o=>o.loanId===loan.id).pending,9012);
});

test("el modo representado conserva el alcance y atiende compras, servicios y préstamos entrantes", () => {
  const h = createHarness(), [ana,luis,maria] = h.seed(), c = h.context;
  const subject = h.execute("PERSON",{name:"Sin cuenta"}).state.people.at(-1);
  const archived = h.execute("PERSON",{name:"Archivado",active:false}).state.people.at(-1);
  const buy = { resourceId:"represent-entering-purchase", expectedVersion:0, name:"Compra compartida",
    date:"2026-11-04", mode:"equal", amount:"100.01", payerId:ana.id,
    participants:[{personId:subject.id},{personId:luis.id}] };
  h.execute("EXPENSE_PURCHASE",buy,"ana");
  const resourceId = "represent-entering-service";
  h.execute("EXPENSE_SERVICE",{resourceId,expectedVersion:0,name:"Servicio",mode:"equal",
    participants:[{personId:subject.id},{personId:luis.id}]});
  const loan=h.execute("LOAN_REQUEST",{name:"Anticipo",debtorId:subject.id,date:"2026-11-05",amount:"30.01"},"ana");
  h.execute("LOAN_REQUEST",{name:"Ajeno",debtorId:maria.id,date:"2026-11-05",amount:"50"},"luis");
  const mode = view => ({view,representedId:subject.id});
  const token = "token-admin";
  h.users[0].rol = "super_admin";
  const inbox = c.homeGetState(token,mode("inbox"));
  assert.equal(inbox.representation.id,subject.id);
  assert.equal(inbox.admin,false);
  assert.deepEqual([...inbox.inboxRows],[]);
  const kinds = [...inbox.administrativePending].map(row=>row.command);
  for (const type of ["EXPENSE_RESPOND","AGREEMENT_RESPOND","LOAN_DECIDE"]) assert.ok(kinds.includes(type));
  assert.deepEqual(Array.from(c.homeGetState(token,mode("debts")).loans, l=>l.id),[loan.id]);
  assert.equal(c.homeGetHistory(token,{representedId:subject.id,type:"loan"},1).rows.some(row=>row.concept==="Ajeno"),false);
  assert.throws(()=>c.homeGetState("token-ana",mode("debts")),/administrador/);
  assert.throws(()=>c.homeGetState(token,{view:"charges",representedId:luis.id}),/vinculado/);
  assert.throws(()=>c.homeGetState(token,{view:"charges",representedId:archived.id}),/desactivado/);
  function decide(type, payload, id, view, key) {
    const review=h.administrativeReviewRef(key,subject.id,subject.id);
    const request={type,payload,id,representation:{personId:subject.id,confirmed:true,reason:"Decisión ficticia",review}};
    assert.equal(c.homeExecute(token,request,mode(view)).ok,true);
    assert.equal(c.homeExecute(token,request,mode(view)).duplicate,true);
  }
  decide("EXPENSE_RESPOND",{resourceId:buy.resourceId,version:1,decision:"accept"},"mode-buy-approve-01","charges","agreement:"+buy.resourceId+":1");
  decide("AGREEMENT_RESPOND",{resourceId,version:1,decision:"accept"},"mode-service-approve-01","charges","agreement:"+resourceId+":1");
  decide("LOAN_DECIDE",{loanId:loan.id,decision:"accept"},"mode-loan-approve-01","debts","loan:"+loan.id);
  const result=c.homeGetState(token,"compact");
  assert.equal(result.agreements.filter(a=>a.pending?.status==="pending").length,2);
  assert.equal(result.obligations.filter(o=>o.loanId===loan.id).length,1);
  assert.equal(result.charges.length,0);
  assert.equal(result.agreements[0].pending.participants.find(p=>p.personId===luis.id).decision,"pending");
});

test("la creación, facturación y cancelación representadas respetan la parte y conservan autoría real", () => {
  const h=createHarness(),[ana,luis]=h.seed(),c=h.context;
  const subject=h.execute("PERSON",{name:"Sin cuenta"}).state.people.at(-1);
  h.users[0].rol="admin";
  const token="token-admin";
  const representation={personId:subject.id,confirmed:true,reason:"Instrucción documentada"};
  const mode={view:"charges",representedId:subject.id};
  const apply=(type,payload,id,format=mode)=>c.homeExecute(token,{type,payload,id,representation},format);
  function decide(type,payload,id,key,format=mode) {
    const review=h.administrativeReviewRef(key,subject.id,subject.id);
    return c.homeExecute(token,{type,payload,id,representation:{...representation,review}},format);
  }
  const service={resourceId:"mode-new-service",expectedVersion:0,name:"Servicio ficticio",mode:"equal",
    participants:[{personId:subject.id},{personId:ana.id}]};
  assert.throws(()=>apply("EXPENSE_SERVICE",{...service,participants:[{personId:luis.id}]},"mode-unrelated-001"),/disponible/);
  assert.throws(()=>c.homeExecute(token,{type:"EXPENSE_SERVICE",payload:service,id:"mode-no-confirming"},mode),/corresponde/);
  const creation=apply("EXPENSE_SERVICE",service,"mode-create-service");
  assert.deepEqual(Array.from(creation.state.agreements[0].pending.participants, p=>p.personId),[subject.id,ana.id]);
  assert.equal(creation.state.agreements[0].pending.participants[0].decision,"pending");
  assert.throws(()=>decide("AGREEMENT_CANCEL",{resourceId:service.resourceId,version:1,decision:"cancel"},
    "mode-mismatched-cancel","agreement:"+service.resourceId+":1"),/La solicitud cambió/);
  decide("AGREEMENT_RESPOND",{resourceId:service.resourceId,version:1,decision:"accept"},
    "mode-own-service-vote","agreement:"+service.resourceId+":1");
  h.execute("AGREEMENT_RESPOND",{resourceId:service.resourceId,version:1,decision:"accept"},"ana");
  const invoice=apply("EXPENSE_INVOICE",{resourceId:service.resourceId,version:1,period:"2026-11",amount:"81.01",
    date:"2026-11-05",due:"2026-11-30"},"mode-create-invoice");
  const paying={chargeId:invoice.id,payerId:subject.id,date:"2026-11-07",amount:"81.01"};
  assert.ok(apply("EXPENSE_PAY",paying,"mode-confirm-provider").ok);
  assert.ok(apply("EXPENSE_PAY",paying,"mode-confirm-provider").duplicate);
  const buy={resourceId:"mode-new-purchase",expectedVersion:0,name:"Compra cancelable",date:"2026-11-05",
    mode:"equal",amount:"40",payerId:subject.id,participants:[{personId:ana.id}]};
  assert.throws(()=>apply("EXPENSE_PURCHASE",{...buy,payerId:luis.id},"mode-wrong-payer-01"),/pagaste tú/);
  const purchase=apply("EXPENSE_PURCHASE",buy,"mode-create-purchase");
  assert.ok(purchase.state.administrativePending.some(r=>r.command==="AGREEMENT_CANCEL" && r.personId===subject.id));
  const cancel = {resourceId:buy.resourceId,version:1,decision:"cancel"};
  assert.throws(()=>apply("AGREEMENT_CANCEL",cancel,"mode-withdraw-purchase"),/La solicitud cambió/);
  decide("AGREEMENT_CANCEL",cancel,"mode-withdraw-purchase","agreement:"+buy.resourceId+":1:cancel");
  const loan=apply("LOAN_REQUEST",{name:"Anticipo cancelable",debtorId:luis.id,date:"2026-11-05",amount:"26.01"},
    "mode-create-loan",{view:"debts",representedId:subject.id});
  const loanKey = "loan:"+loan.id;
  const loanView = {view:"debts",representedId:subject.id};
  assert.throws(()=>decide("LOAN_DECIDE",{loanId:loan.id,decision:"accept"},"mode-cannot-vote-both",loanKey,loanView),
    /La solicitud cambió/);
  const withdrawLoan = {loanId:loan.id,decision:"cancel"};
  assert.throws(()=>apply("LOAN_DECIDE",withdrawLoan,"mode-withdraw-loan",loanView),/La solicitud cambió/);
  decide("LOAN_DECIDE",withdrawLoan,"mode-withdraw-loan",loanKey,loanView);
  const history=c.homeGetHistory(token,{},1).rows.map(r=>r.decisionAudit).filter(r=>r?.mode==="administrative");
  for (const type of ["EXPENSE_SERVICE","EXPENSE_INVOICE","EXPENSE_PAY","EXPENSE_PURCHASE","AGREEMENT_CANCEL","LOAN_REQUEST","LOAN_DECIDE"]) {
    const item=history.find(r=>r.operation===type);
    assert.equal(item.actorId,"admin");
    assert.equal(item.actorRole,"admin");
    assert.equal(item.personId,subject.id);
    assert.equal(item.reason,"Instrucción documentada");
    assert.ok(item.at);
  }
});

test("un vínculo nuevo invalida la representación abierta y conserva la decisión anterior", () => {
  const h = createHarness(), [ana, luis] = h.seed(), app = h.context;
  const subject = h.execute("PERSON", { name: "Persona pendiente de vínculo" }).state.people.at(-1);
  const token = "token-admin";
  const mode = { view: "debts", representedId: subject.id };
  const rep = { personId: subject.id, confirmed: true, reason: "Decisión antes de vincular" };
  const loan = h.execute("LOAN_REQUEST", {
    name: "Anticipo ficticio", debtorId: subject.id, date: "2026-11-05", amount: "15",
  }, "ana");
  const review = h.administrativeReviewRef("loan:" + loan.id, subject.id, subject.id);
  const request = { id: "mode-loan-before-link", type: "LOAN_DECIDE",
    payload: { loanId: loan.id, decision: "accept" }, representation: {...rep, review} };
  assert.equal(app.homeExecute(token, request, mode).ok, true);
  assert.equal(app.homeExecute(token, request, mode).duplicate, true);
  h.execute("PERSON", { id: luis.id, name: luis.name, userId: "", active: true });
  h.execute("PERSON", { id: subject.id, name: subject.name, userId: luis.userId, active: true });
  assert.throws(() => app.homeExecute(token, request, mode), /vinculado/);
  assert.throws(() => app.homeGetState(token, mode), /vinculado/);
  const history = app.homeGetHistory("token-luis", { type: "loan" }, 1);
  const previous = history.rows.find(row => row.decisionAudit?.personId === subject.id);
  assert.equal(previous.decisionAudit.actorId, "admin");
  assert.equal(previous.decisionAudit.reason, rep.reason);
  const state = app.homeGetState(token, "compact");
  assert.equal(state.obligations.filter(ob => ob.loanId === loan.id).length, 1);
});

test("el mismo administrador no puede reasignar el pagador de una compra anterior por representación", () => {
  const h = createHarness(), [ana] = h.seed(), app = h.context;
  const first = h.execute("PERSON", { name: "Pagador original" }).state.people.at(-1);
  const second = h.execute("PERSON", { name: "Otro integrante sin cuenta" }).state.people.at(-1);
  const resourceId = "mode-legacy-purchase";
  const body = payer => ({ resourceId, kind: "occasional", mode: "equal", payerId: payer,
    amountCents: 1234, participants: [{ personId: ana.id }] });
  const represent = personId => ({ personId, confirmed: true, reason: "Instrucción de prueba" });
  app.homeExecute("token-admin", { id: "mode-original-purchase", type: "AGREEMENT_PROPOSE",
    payload: { expectedVersion: 0, proposal: body(first.id) }, representation: represent(first.id) });
  h.execute("AGREEMENT_RESPOND", { resourceId, version: 1, decision: "reject" }, "ana");
  assert.throws(() => app.homeExecute("token-admin", { id: "mode-invalid-purchase-edit", type: "AGREEMENT_PROPOSE",
    payload: { expectedVersion: 1, proposal: body(second.id) }, representation: represent(second.id) }), /registró la compra/);
});

test("la revisión debe pertenecer al integrante y a la solicitud de la decisión nueva", () => {
  const h = createHarness(), [ana] = h.seed(), app = h.context;
  const subject = h.execute("PERSON", { name: "Primer participante" }).state.people.at(-1);
  const other = h.execute("PERSON", { name: "Segundo participante" }).state.people.at(-1);
  for (const resourceId of ["review-first-purchase", "review-other-purchase"]) {
    h.execute("EXPENSE_PURCHASE", {
      resourceId, name: "Compra ficticia", expectedVersion: 0, date: "2026-11-05", amount: "50.01",
      payerId: ana.id, mode: "equal", participants: [{ personId: subject.id }, { personId: other.id }],
    }, "ana");
  }
  const key = "agreement:review-first-purchase:1";
  const review = h.administrativeReviewRef(key, subject.id);
  const otherMember = h.administrativeReviewRef(key, other.id);
  const otherRequest = h.administrativeReviewRef("agreement:review-other-purchase:1", subject.id);
  const request = {
    id: "review-required-purchase", type: "EXPENSE_RESPOND",
    payload: { resourceId: "review-first-purchase", version: 1, decision: "accept" },
    representation: { personId: subject.id, reason: "Autorización de prueba", confirmed: true },
  };
  const rows = h.db.getSheetByName("HOME_EVENTOS").rows;
  const initialSize = rows.length;
  assert.throws(() => app.homeExecute("token-admin", request), /La solicitud cambió/);
  for (const invalid of [null, [], {}, { key }, { key, revision: 123 }, { key: "", revision: review.revision },
    { ...review, revision: "0".repeat(64) }, otherMember, otherRequest]) {
    assert.throws(() => app.homeExecute("token-admin", {
      ...request, representation: { ...request.representation, review: invalid },
    }), /La solicitud cambió/);
  }
  assert.equal(rows.length, initialSize);
  assert.equal(h.locked, false);
  const confirmed = { ...request, representation: { ...request.representation, review } };
  assert.equal(app.homeExecute("token-admin", confirmed).ok, true);
  assert.equal(app.homeExecute("token-admin", confirmed).duplicate, true);
  assert.throws(() => app.homeExecute("token-admin", request), /operación original/);
  assert.equal(rows.length, initialSize + 1);
});

test("confirmar o rechazar abonos anteriores por representación exige revisar cada abono", () => {
  const h = createHarness(), [ana] = h.seed(), app = h.context;
  const subject = h.execute("PERSON", { name: "Acreedor representado" }).state.people.at(-1);
  const debt = h.execute("DEBT", {
    name: "Saldo anterior", debtorId: ana.id, creditorId: subject.id, date: "2026-11-05", due: "2026-11-12", amount: "100.00",
  });
  const obligationId = debt.state.obligations[0].id;
  for (const [type, decision, amount] of [["CONFIRM", "confirm", "20.01"], ["REJECT", "reject", "15.00"]]) {
    const payment = h.execute("PAYMENT", { obligationId, date: "2026-11-06", amount }, "ana");
    const request = {
      id: "review-legacy-" + decision, type, payload: { paymentId: payment.id, decision, reason: "Prueba de recepción" },
      representation: { personId: subject.id, reason: "Prueba de representación", confirmed: true },
    };
    assert.throws(() => app.homeExecute("token-admin", request), /La solicitud cambió/);
    const review = h.administrativeReviewRef("payment:" + payment.id, subject.id);
    assert.equal(app.homeExecute("token-admin", {
      ...request, representation: { ...request.representation, review },
    }).ok, true);
  }
  const [balance] = app.homeGetState("token-admin", { view: "debts", section: "balances" }).obligations;
  assert.equal(balance.pending, 7999);
  assert.equal(balance.reserved, 0);
});

test("reconoce el reintento de una decisión registrada antes de exigir la revisión", () => {
  const h = createHarness(), [ana] = h.seed(), app = h.context;
  const subject = h.execute("PERSON", { name: "Integrante representado" }).state.people.at(-1);
  const loan = h.execute("LOAN_REQUEST", {
    name: "Préstamo ficticio", debtorId: subject.id, amount: "15.00", date: "2026-11-05",
  }, "ana");
  const request = {
    id: "review-legacy-retry", type: "LOAN_DECIDE", payload: { loanId: loan.id, decision: "accept" },
    representation: { personId: subject.id, reason: "Decisión histórica ficticia", confirmed: true },
  };
  const review = h.administrativeReviewRef("loan:" + loan.id, subject.id);
  assert.equal(app.homeExecute("token-admin", {
    ...request, representation: { ...request.representation, review },
  }).ok, true);

  // Recrea la metadata de un evento que ya estaba guardado con el contrato anterior.
  const rows = h.db.getSheetByName("HOME_EVENTOS").rows;
  const row = rows.at(-1);
  row[4] = JSON.stringify({ ...JSON.parse(row[4]), representationJson: JSON.stringify(request.representation) });
  const beforeRetry = JSON.stringify(rows);

  assert.equal(app.homeExecute("token-admin", request).duplicate, true);
  assert.throws(() => app.homeExecute("token-admin", {
    ...request, representation: { ...request.representation, reason: "Motivo diferente" },
  }), /operación original/);
  assert.throws(() => app.homeExecute("token-admin", { ...request, id: "review-legacy-new-id" }), /La solicitud cambió/);
  assert.equal(JSON.stringify(rows), beforeRetry);
});
