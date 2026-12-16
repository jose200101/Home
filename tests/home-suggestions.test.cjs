const {test}=require("node:test");
const assert=require("node:assert/strict");
const {createHarness}=require("../tools/harness.cjs");

test("sugerencias priorizan coincidencias recientes y excluyen repetidos e identificadores sensibles",()=>{
  const {context:c}=createHarness();
  const actual=c.homeRankSuggestions_([
    [" ENEE ","2026-11-12"],["enee","2026-11-11"],["Internet","2026-08-01"],
    ["Persona <email@example.invalid>","2026-11-16"],["Factura 123456789","2026-11-16"],
  ],"2026-11-16");
  assert.deepEqual([...actual],["ENEE","Internet"]);
});

test("las sugerencias solo contienen conceptos autorizados y las fuentes históricas requieren administrador",()=>{
  const h=createHarness(),[ana,luis]=h.seed(),c=h.context;
  h.execute("LOAN_REQUEST",{name:"Concepto privado",debtorId:luis.id,amount:"45.80",date:"2026-10-10"},"ana");
  assert.ok(c.homeGetSuggestions("token-ana","modern").description.includes("Concepto privado"));
  assert.ok(!c.homeGetSuggestions("token-maria","modern").description.includes("Concepto privado"));
  assert.throws(()=>c.homeGetSuggestions("token-maria","legacyFixed"),/administrador/);
  assert.throws(()=>c.homeGetSuggestions("invalido","modern"),/Sesión/);
});
