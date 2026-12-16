const { test } = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const vm = require("node:vm");
const { createAuthHarness, DEMO_PASSWORD } = require("../tools/auth-harness.cjs");

function fixture() {
  const { context: c, db, advance } = createAuthHarness();
  advance(Date.parse("2026-11-16T18:00:00Z") - c.Date.now());
  const personas = db.insertSheet("PERSONAS");
  personas.appendRow(["id_persona", "nombre_persona", "estado"]);
  personas.appendRow(["ana", "Ana", "Activo"]);
  personas.appendRow(["luis", "Luis", "Activo"]);
  const auth = user => ({ homeToken: c.login(user, DEMO_PASSWORD).token });
  return { c, db, admin: auth("admin"), member: auth("ana") };
}

function loanFixture() {
  const env = fixture();
  const loan = env.c.guardarPrestamo({ idPersona: "ana", montoPrincipal: 139,
    plazoMeses: 1, fechaDesembolso: "2026-11-01", estado: "Activo", diaPago: 15 }, env.admin);
  return { ...env, idPrestamo: loan.idPrestamo };
}

test("recargar recupera el mismo pago desde el almacenamiento de la pestaña sin enviarlo", async () => {
  const { c, admin, idPrestamo } = loanFixture();
  const html = fs.readFileSync(require.resolve("../dist/Frontend/views/PrestamosOtorgar.html"), "utf8");
  const script = html.match(/<script>([\s\S]*?)<\/script>/)[1];
  const storage = new Map();
  const calls = [];
  let sequence = 0;
  let lose = true;
  const load = () => {
    const globals = vm.createContext({
      sessionStorage: { getItem: key => storage.get(key) || null, setItem: (key, value) => storage.set(key, value),
        removeItem: key => storage.delete(key) },
      homeRequestId: () => "recovered-operation-" + ++sequence,
      gasCall: async (name, request) => {
        calls.push(request);
        const result = c[name](request, admin);
        if (lose) throw Error("Respuesta perdida");
        return result;
      },
    });
    vm.runInContext(script, globals);
    return globals;
  };
  const payload = { idPrestamo, monto: 11.23, fechaPago: "2026-11-05", nota: "prueba" };
  await assert.rejects(load().homeSaveLegacyPayment("admin", payload), /respuesta perdida/i);
  const reloaded = load();
  const pending = reloaded.homeLegacyPaymentRecovery("admin", idPrestamo, []);
  assert.equal(calls.length, 1);
  assert.equal(pending.pending.operationId, calls[0].operationId);
  assert.deepEqual(JSON.parse(JSON.stringify(pending.pending.payload)), payload);
  assert.equal(reloaded.homeLegacyPaymentRecovery("other", idPrestamo, []).pending, undefined);
  lose = false;
  const repeated = await reloaded.homeSaveLegacyPayment("admin", pending.pending.payload);
  assert.equal(repeated.duplicate, true);
  assert.equal(calls[0].operationId, calls[1].operationId);
  assert.equal(c.listarPagosPrestamo(idPrestamo, admin).length, 1);
  // Si la lectura confirma el pago por su ID, una operación legítima idéntica obtiene una clave nueva.
  lose = true;
  await assert.rejects(reloaded.homeSaveLegacyPayment("admin", payload), /respuesta perdida/i);
  const confirmed = load().homeLegacyPaymentRecovery("admin", idPrestamo, c.listarPagosPrestamo(idPrestamo, admin));
  assert.equal(confirmed.confirmed, true);
  assert.equal(confirmed.pending, undefined);
  lose = false;
  await reloaded.homeSaveLegacyPayment("admin", payload);
  assert.equal(new Set(calls.map(call => call.operationId)).size, 3);
  assert.equal(c.listarPagosPrestamo(idPrestamo, admin).length, 3);
});

test("la segunda operación con clave propia no puede sobrepasar el saldo revalidado", () => {
  const { c, admin, idPrestamo } = loanFixture();
  const payment = { idPrestamo, monto: 80, fechaPago: "2026-11-05" };
  assert.equal(c.registrarPagoPrestamo({ ...payment, operationId: "concurrency-first-payment" }, admin).ok, true);
  assert.throws(() => c.registrarPagoPrestamo({ ...payment, operationId: "concurrency-second-payment" }, admin), /saldo disponible/i);
  assert.equal(c.listarPagosPrestamo(idPrestamo, admin).length, 1);
  assert.equal(c.obtenerDetallePrestamo(idPrestamo, admin).resumen.totalPendiente, 59);
});

test("Otorgar convierte su porcentaje visible a tasa decimal antes de guardar", () => {
  const { c, admin } = fixture();
  const html = fs.readFileSync(require.resolve("../dist/Frontend/views/PrestamosOtorgar.html"), "utf8");
  const helper = html.match(/function homeGrantedLoanRate\(.*?\n  }/s)?.[0] || "function homeGrantedLoanRate(value) { return Number(value); }";
  const rate = vm.runInNewContext(helper + "\nhomeGrantedLoanRate");
  assert.match(html, /tasaMensual:\s*homeGrantedLoanRate\(tasaMensualPct\)/);
  for (const [percent, months, expected] of [[5, 1, 145.95], [0, 1, 139], [2.5, 1, 142.48], [5, 3, 51.04], [0, 3, 46.33]]) {
    const loan = c.guardarPrestamo({ idPersona: "ana", montoPrincipal: 139, plazoMeses: months,
      tasaMensual: rate(percent), fechaDesembolso: "2026-11-01", diaPago: 15 }, admin);
    const detail = c.obtenerDetallePrestamo(loan.idPrestamo, admin);
    assert.equal(detail.prestamo.tasaMensual, percent / 100);
    assert.equal(detail.cuotas[0].cuota, expected);
  }
});

test("reintentar el mismo pago histórico tras perder la respuesta solo deja una fila", () => {
  const { c, db, admin, idPrestamo } = loanFixture();
  const payment = { idPrestamo, operationId: "test-payment-retry", monto: 11.23, fechaPago: "2026-11-05" };
  const sheet = db.getSheetByName("Prestamos_Pagos");
  const append = sheet.appendRow;
  sheet.appendRow = row => {
    assert.throws(() => c.registrarPagoPrestamo(payment, admin), /bloqueo concurrente/i);
    append(row);
    throw new Error("Respuesta perdida después de guardar");
  };
  assert.throws(() => c.registrarPagoPrestamo(payment, admin), /respuesta perdida/i);
  sheet.appendRow = append;
  const retry = c.registrarPagoPrestamo(payment, admin);
  assert.equal(retry.duplicate, true);
  assert.equal(c.listarPagosPrestamo(idPrestamo, admin).length, 1);
  assert.throws(() => c.registrarPagoPrestamo({ ...payment, monto: 12 }, admin), /operación/i);
  const other = c.registrarPagoPrestamo({ ...payment, operationId: "test-payment-separate" }, admin);
  assert.notEqual(other.idPago, retry.idPago);
  assert.equal(c.listarPagosPrestamo(idPrestamo, admin).length, 2);
  c.registrarPagoPrestamo({ ...payment, operationId: "test-payment-settles", monto: 116.54 }, admin);
  assert.throws(() => c.registrarPagoPrestamo({ ...payment, operationId: "test-already-settled" }, admin), /saldo pendiente/i);
  assert.equal(c.registrarPagoPrestamo(payment, admin).idPago, retry.idPago);
});

test("el pago usa la fecha efectiva de Honduras y registra por separado el momento de escritura", () => {
  const { c, admin, idPrestamo } = loanFixture();
  const payment = { idPrestamo, operationId: "test-effective-date", monto: 11.23 };
  c.registrarPagoPrestamo({ ...payment, fechaHora: "2026-11-06T02:00:00Z" }, admin);
  const [saved] = c.listarPagosPrestamo(idPrestamo, admin);
  assert.equal(saved.fechaHora, "2026-11-05T20:00:00");
  assert.ok(saved.fechaRegistro);
  for (const fechaPago of ["2026-02-30", "2026-12-01", "2026-10-31"]) {
    assert.throws(() => c.registrarPagoPrestamo({ ...payment, operationId: "test-invalid-date", fechaPago }, admin), /fecha/i);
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
  assert.equal(c.registrarPagoPrestamo({ idPrestamo, operationId: "legacy-payment-one", monto: 50, nota: "Pago ficticio" }, admin).ok, true);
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
