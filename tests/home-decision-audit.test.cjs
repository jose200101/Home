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
