const { test } = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const vm = require("node:vm");
const { createAuthHarness, DEMO_PASSWORD } = require("../tools/auth-harness.cjs");

function fixture() {
  const { context: c, db } = createAuthHarness();
  const personas = db.insertSheet("PERSONAS");
  personas.appendRow(["id_persona", "nombre_persona", "estado"]);
  personas.appendRow(["ana", "Ana", "Activo"]);
  personas.appendRow(["luis", "Luis", "Activo"]);
  const auth = user => ({ homeToken: c.login(user, DEMO_PASSWORD).token });
  return { c, db, admin: auth("admin"), member: auth("ana") };
}

test("Otorgar convierte su porcentaje visible a tasa decimal antes de guardar", () => {
  const { c, admin } = fixture();
  const html = fs.readFileSync(require.resolve("../dist/Frontend/views/PrestamosOtorgar.html"), "utf8");
  const helper = html.match(/function homeGrantedLoanRate\(.*?\n  }/s)?.[0] || "function homeGrantedLoanRate(value) { return Number(value); }";
  const rate = vm.runInNewContext(helper + "\nhomeGrantedLoanRate");
  assert.match(html, /tasaMensual: homeGrantedLoanRate\(tasaMensualPct\)/);
  for (const [percent, months, expected] of [[5, 1, 145.95], [0, 1, 139], [2.5, 1, 142.48], [5, 3, 51.04], [0, 3, 46.33]]) {
    const loan = c.guardarPrestamo({ idPersona: "ana", montoPrincipal: 139, plazoMeses: months,
      tasaMensual: rate(percent), fechaDesembolso: "2026-11-01", diaPago: 15 }, admin);
    const detail = c.obtenerDetallePrestamo(loan.idPrestamo, admin);
    assert.equal(detail.prestamo.tasaMensual, percent / 100);
    assert.equal(detail.cuotas[0].cuota, expected);
  }
});

test("los RPC históricos administran desembolso, pagos y lectura sin tocar HOME_EVENTOS", () => {
  const { c, db, admin, member } = fixture();
  const loan = c.guardarPrestamo({ idPersona: "ana", montoPrincipal: 600, plazoMeses: 3,
    fechaDesembolso: "2026-11-01", estado: "Solicitado", diaPago: 15 }, admin);
  assert.equal(loan.ok, true);
  const idPrestamo = loan.idPrestamo;
  const payload = { idPrestamo, expectedStatus: "Solicitado",
    fechaDesembolso: "2026-11-05", metodoDesembolso: "Transferencia" };
  assert.throws(() => c.registrarDesembolso(payload, member), /administrador/i);
  assert.equal(c.registrarDesembolso(payload, admin).estado, "Activo");
  assert.throws(() => c.registrarDesembolso(payload, admin), /estado del préstamo cambió/);
  assert.equal(c.obtenerDetallePrestamo(idPrestamo, admin).prestamo.metodoDesembolso, "Transferencia");
  assert.equal(c.getPagoSugerido({ idPrestamo, modo: "MONTO_LIBRE", monto: 50 }, admin).ok, true);
  assert.equal(c.registrarPagoPrestamo({ idPrestamo, monto: 50, nota: "Pago ficticio" }, admin).ok, true);
  const detail = c.obtenerDetallePrestamo(idPrestamo, admin);
  assert.equal(detail.pagos.length, 1);
  assert.equal(detail.pagos[0].monto, 50);
  assert.equal(db.getSheetByName("HOME_EVENTOS"), undefined);
});

test("gastos anteriores fijos, variables y netos permanecen administrativos y separados", () => {
  const { c, db, admin, member } = fixture();
  const fixed = c.guardarGastoFijo({ servicio: "Prueba fija", periodo: "2026-11",
    vence: "2026-11-20", totalFactura: 200,
    aportes: [{ personaId: "ana", personaNombre: "Ana", monto: 200 }] }, admin);
  assert.equal(fixed.ok, true);
  const entry = c.listarGastosFijos({}, admin)[0];
  assert.equal(entry.totalFactura, 200);
  assert.equal(c.marcarGastoFijoPagado(entry.id, admin).ok, true);
  const variable = c.guardarGastoVariable({ tipo: "DEUDA", fecha: "2026-11-01", deudorId: "ana",
    deudorNombre: "Ana", acreedorId: "luis", acreedorNombre: "Luis", descripcion: "Prueba variable", monto: 100 }, admin);
  assert.equal(variable.ok, true);
  assert.throws(() => c.registrarPagoGastoVariable({ gastoId: variable.id, monto: 15 }, member), /administrador/i);
  assert.equal(c.registrarPagoGastoVariable({ gastoId: variable.id, monto: 15, fechaPago: "2026-11-15" }, admin).ok, true);
  assert.equal(c.listarGastosVariables({ id: variable.id }, admin)[0].pendiente, 85);
  assert.doesNotThrow(() => c.getGastosNetosResumen({}, admin));
  assert.doesNotThrow(() => c.getGastosNetosPlanLiquidacion({}, admin));
  assert.equal(db.getSheetByName("HOME_EVENTOS"), undefined);
});
