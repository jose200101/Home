const assert = require("node:assert/strict");
const { test } = require("node:test");
const { createAuthHarness, DEMO_PASSWORD } = require("../tools/auth-harness.cjs");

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
