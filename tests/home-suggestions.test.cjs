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

test("al reenfocar no se reconstruyen las opciones ni se consulta otra vez dentro de la sesión", async () => {
  const fs = require("node:fs"), path = require("node:path"), vm = require("node:vm");
  const src = fs.readFileSync(path.join(__dirname, "../dist/Frontend/_HomeSuggestions.html"), "utf8");
  const lists = [];
  let focus, calls = 0;
  const document = {
    addEventListener(_, fn) { focus = fn; },
    body: { append(list) { lists.push(list); } },
    createElement() {
      return { writes: 0, replaceChildren(...values) { this.writes++; this.values = values; },
        remove() { this.removed = true; } };
    },
  };
  const model = vm.runInNewContext(src.match(/<script>([\s\S]*?)<\/script>/)[1] + "\nhomeSuggestions", {
    document, window: { addEventListener() {} },
    homeRpc: async (_, token) => { calls++; return { description: [token + " ejemplo"], provider: ["Proveedor"] }; },
  });
  const open = kind => focus({target: { type: "text", dataset: { homeSuggest: kind }, setAttribute() {} }});
  const clear = model.initialize("sesion-1");
  open("description");
  await new Promise(resolve => setImmediate(resolve));
  const writes = lists[0].writes;
  open("description");
  open("provider");
  open("description");
  assert.equal(calls, 1);
  assert.equal(lists[0].writes, writes);
  assert.equal(lists[1].values[0].value, "Proveedor");
  clear();
  assert.ok(lists.every(list => list.removed));
  model.initialize("sesion-2");
  open("description");
  await new Promise(resolve => setImmediate(resolve));
  assert.equal(calls, 2);
  assert.equal(lists[2].values[0].value, "sesion-2 ejemplo");
});
