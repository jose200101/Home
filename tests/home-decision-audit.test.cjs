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
  const command = {id:"audit-purchase-0001",type:"EXPENSE_RESPOND",payload,
    representation:{personId:subject.id,reason:"Autorizó presencialmente",confirmed:true}};
  const inbox = c.homeGetState("token-admin",{view:"inbox"});
  assert.equal(inbox.administrativePending.some(r=>r.personId===subject.id),true);
  assert.equal(Object.hasOwn(c.homeGetState("token-luis",{view:"inbox"}).administrativePending || {}, "0"),false);
  assert.throws(()=>c.homeExecute("token-ana",command), /administrador/);
  assert.throws(()=>c.homeExecute("token-admin",{ ...command, representation:{ ...command.representation,personId:luis.id } }), /vinculado/);
  assert.equal(c.homeExecute("token-admin",command).ok,true);
  assert.equal(c.homeExecute("token-admin",command).duplicate,true);
  assert.throws(()=>c.homeExecute("token-admin",{ ...command, representation:{ ...command.representation,reason:"Otro motivo" }}), /original/);
  const key="agreement:audit-purchase:1";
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
  function decide(type,payload,id) {
    const request={id,type,payload,representation:{personId:subject.id,confirmed:true,reason:"Asentimiento presencial"}};
    assert.equal(c.homeExecute("token-admin",request).ok,true);
    assert.equal(c.homeExecute("token-admin",request).duplicate,true);
  }
  decide("AGREEMENT_RESPOND",{resourceId:"new-service",version:1,decision:"accept"},"represent-service-1");
  decide("LOAN_DECIDE",{loanId:loan.id,decision:"accept"},"represent-loan-001");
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
    representation:{personId:person.id,reason:"Solicitud presencial",confirmed:true},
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
    representation:{personId:debtor.id,reason:"Validación ficticia",confirmed:true},
  };
  assert.equal(c.homeExecute("token-admin",request).ok,true);
  assert.equal(c.homeExecute("token-admin",request).duplicate,true);
  assert.equal(c.homeGetState("token-admin","compact").obligations.find(o=>o.loanId===loan.id).pending,9012);
});
