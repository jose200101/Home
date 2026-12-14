const assert = require("node:assert/strict");
const { test } = require("node:test");
const { createAuthHarness, DEMO_PASSWORD } = require("../tools/auth-harness.cjs");
const { createHarness } = require("../tools/harness.cjs");

test("el login real del harness lee nombre_persona, revalida estado y rol y rechaza credenciales antiguas", () => {
  const { context: c, userRows } = createAuthHarness();
  const login = c.login(" ANA ", DEMO_PASSWORD);
  assert.equal(login.user.nombreCompleto, "Ana");
  assert.match(login.token, /^[a-f0-9]{64}$/);
  assert.equal(login.user.contrasenia, undefined);
  userRows[2][4] = "Admin";
  assert.equal(c.validateToken(login.token).user.rol, "Admin");
  userRows[2][5] = "Inactivo";
  assert.equal(c.validateToken(login.token).ok, false);
  const denied = JSON.stringify(c.login("ana", DEMO_PASSWORD));
  assert.equal(denied, JSON.stringify(c.login("nadie", DEMO_PASSWORD)));
  userRows[2][5] = "Activo";
  userRows[2][3] = DEMO_PASSWORD;
  assert.equal(JSON.stringify(c.login("ana", DEMO_PASSWORD)), denied);
  userRows[2][5] = "";
  assert.equal(JSON.stringify(c.login("ana", DEMO_PASSWORD)), denied);
});

test("caducidad absoluta, cierre y expulsión de caché revocan el acceso", () => {
  const { context: c, advance, cache } = createAuthHarness();
  const first = c.login("ana", DEMO_PASSWORD).token;
  const second = c.login("ana", DEMO_PASSWORD).token;
  c.logout(first);
  assert.equal(c.validateToken(first).ok, false);
  assert.equal(c.validateToken(second).ok, true);
  advance(6 * 60 * 60 * 1000 - 1);
  assert.equal(c.validateToken(second).ok, true);
  advance(1);
  assert.equal(c.validateToken(second).ok, false);
  const third = c.login("ana", DEMO_PASSWORD).token;
  cache.clear();
  assert.equal(c.validateToken(third).ok, false);
});

test("cinco intentos fallidos bloquean temporalmente y el bucket caduca", () => {
  const { context: c, advance } = createAuthHarness();
  for (let i = 0; i < 5; i++) assert.equal(c.login("ana", "Clave-ficticia-incorrecta").ok, false);
  assert.equal(c.login("ana", DEMO_PASSWORD).ok, false);
  advance(15 * 60 * 1000);
  assert.equal(c.login("ana", DEMO_PASSWORD).ok, true);
});

test("alta y restablecimiento son administrativos y la clave temporal solo permite cambiarla", () => {
  const { context: c, userRows } = createAuthHarness();
  const admin = { homeToken: c.login("admin", DEMO_PASSWORD).token };
  const member = { homeToken: c.login("ana", DEMO_PASSWORD).token };
  const data = { nombre_usuario: "familiar", nombre_persona: "Persona ficticia", rol: "usuario", estado: "Activo" };
  assert.throws(() => c.guardarUsuario(data, member), /administrador/);
  assert.throws(() => c.restablecerUsuario("luis", member), /administrador/);
  const created = c.guardarUsuario(data, admin);
  assert.equal(created.ok, true);
  assert.ok(!JSON.stringify(userRows).includes(created.temporaryPassword));
  assert.ok(!JSON.stringify(c.listarUsuarios({}, admin)).includes("$2b$"));
  const guest = c.login("familiar", created.temporaryPassword);
  assert.equal(guest.user.mustChangePassword, true);
  assert.throws(() => c.homeGetState(guest.token), /temporal/);
  assert.throws(() => c.listarUsuarios({}, { homeToken: guest.token }), /temporal/);
  const updated = "Otra-clave-ficticia-001";
  assert.equal(c.homeChangePassword(guest.token, created.temporaryPassword, updated).ok, true);
  assert.equal(c.validateToken(guest.token).ok, false);
  assert.equal(c.login("familiar", created.temporaryPassword).ok, false);
  const personal = c.login("familiar", updated);
  assert.equal(personal.user.mustChangePassword, false);
  const reset = c.restablecerUsuario(created.id, admin);
  assert.equal(c.validateToken(personal.token).ok, false);
  assert.equal(c.login("familiar", reset.temporaryPassword).user.mustChangePassword, true);
  assert.equal(c.login("familiar", updated).ok, false);
});

test("el restablecimiento heredado conserva identidad, rol y estado, y vence a las 24 h", () => {
  const { context: c, userRows, advance } = createAuthHarness();
  const admin = { homeToken: c.login("admin", DEMO_PASSWORD).token };
  const original = [...userRows[2]];
  userRows[2][3] = DEMO_PASSWORD;
  const temp = c.restablecerUsuario("ana", admin).temporaryPassword;
  assert.deepEqual(userRows[2].filter((_, index) => index !== 3), original.filter((_, index) => index !== 3));
  advance(24 * 60 * 60 * 1000);
  assert.equal(c.login("ana", temp).ok, false);
});

test("desactivar y reactivar nunca restaura una sesión revocada", () => {
  const { context: c } = createAuthHarness();
  const admin = { homeToken: c.login("admin", DEMO_PASSWORD).token };
  const member = c.login("ana", DEMO_PASSWORD);
  const data = { id: "ana", nombre_usuario: "ana", nombre_persona: "Ana", rol: "Integrante" };
  c.guardarUsuario({ ...data, estado: "Inactivo" }, admin);
  assert.equal(c.validateToken(member.token).ok, false);
  c.guardarUsuario({ ...data, estado: "Activo" }, admin);
  assert.equal(c.validateToken(member.token).ok, false);
  assert.equal(c.login("ana", DEMO_PASSWORD).ok, true);
  assert.throws(() => c.eliminarUsuario("admin", admin), /propia/);
});

test("el arranque combinado conserva la privacidad y el historial con sesiones reales del harness", () => {
  const fixture = createHarness();
  const [ana, luis] = fixture.seed();
  fixture.execute("DEBT", { name: "Cuenta privada", debtorId: ana.id, creditorId: luis.id,
    amount: "125.45", date: "2026-11-01", due: "2026-11-25" });
  const eventSheet = fixture.sheets.get("HOME_EVENTOS");
  const original = structuredClone(eventSheet.rows);
  const { context: c } = createAuthHarness(fixture);
  const anaSession = c.login("ana", DEMO_PASSWORD);
  const mariaSession = c.login("maria", DEMO_PASSWORD);
  assert.equal(anaSession.state.obligations[0].cents, 12545);
  assert.equal(c.homeStart(anaSession.token).state.obligations[0].name, "Cuenta privada");
  assert.equal(mariaSession.state.obligations.length, 0);
  assert.throws(() => c.listarAdministracionUsuarios({ homeToken: mariaSession.token }), /administrador/);
  assert.deepEqual(eventSheet.rows, original);
});
