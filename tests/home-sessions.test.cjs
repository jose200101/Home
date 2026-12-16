const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");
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

test("super_admin administra cuentas y operaciones del hogar sin delegar poderes a usuario", () => {
  const fixture = createHarness();
  const [ana, luis] = fixture.seed();
  fixture.users.find(user => user.id === "admin").rol = "super_admin";
  fixture.users.find(user => user.id === "ana").rol = "usuario";
  const { context: c } = createAuthHarness(fixture);
  const admin = c.login("admin", DEMO_PASSWORD);
  const member = c.login("ana", DEMO_PASSWORD);
  const adminEnvelope = { homeToken: admin.token };
  const memberEnvelope = { homeToken: member.token };
  assert.equal(admin.user.rol, "super_admin");
  assert.equal(admin.state.admin, true);
  assert.equal(member.state.admin, false);
  assert.ok(c.listarUsuarios({}, adminEnvelope).some(user => user.id === "ana"));
  assert.throws(() => c.listarUsuarios({}, memberEnvelope), /administrador/);

  const account = { nombre_usuario: "familiar", nombre_persona: "Persona ficticia", rol: "usuario", estado: "Activo" };
  assert.throws(() => c.guardarUsuario(account, memberEnvelope), /administrador/);
  assert.equal(c.guardarUsuario(account, adminEnvelope).ok, true);

  const debt = {
    id: "super-admin-debt-01",
    type: "DEBT",
    payload: { name: "Deuda ficticia", debtorId: ana.id, creditorId: luis.id,
      amount: "125.45", date: "2026-11-01", due: "2026-11-25" },
  };
  assert.throws(() => c.homeExecute(member.token, debt), /administrador/);
  assert.equal(c.homeExecute(admin.token, debt).state.obligations[0].cents, 12545);

  assert.throws(() => c.restablecerUsuario("ana", memberEnvelope), /administrador/);
  const reset = c.restablecerUsuario("ana", adminEnvelope);
  assert.equal(reset.ok, true);
  assert.equal(c.validateToken(member.token).ok, false);
  assert.equal(c.login("ana", reset.temporaryPassword).user.mustChangePassword, true);
});

test("el control de navegación de React y el servidor coinciden para roles existentes y super_admin", () => {
  const c = createHarness().context;
  const html = fs.readFileSync(path.join(__dirname, "../src/client/app/_App.html"), "utf8");
  const adminCheck = html.match(/function ProtectedApp\([^\n]*\)\s*\{\s*const admin = ([^;]+);/);
  assert.ok(adminCheck, "Debe comprobarse el rol dentro de ProtectedApp");
  const isReactAdmin = vm.runInNewContext(`user => (${adminCheck[1]})`);
  for (const role of ["admin", "administrador", "propietario", "super_admin", " SUPER_ADMIN "]) {
    assert.equal(c.homeIsAdminRole_(role), true, role);
    assert.equal(isReactAdmin({ rol: role }), true, role);
  }
  for (const role of ["usuario", "integrante", "super-admin", "", undefined]) {
    assert.equal(c.homeIsAdminRole_(role), false, role);
    assert.equal(isReactAdmin({ rol: role }), false, role);
  }
});

test("la búsqueda única detecta duplicados normalizados y observa filas movidas sin caché", () => {
  const { context: c, userRows } = createAuthHarness();
  const issued = c.login(" ANA ", DEMO_PASSWORD);
  assert.equal(issued.ok, true);
  const ana = userRows.find(row => row[0] === "ana");
  userRows.push([...ana]);
  assert.equal(c.validateToken(issued.token).ok, false);
  userRows.pop();
  userRows.splice(userRows.indexOf(ana), 1);
  userRows.push(ana);
  assert.equal(c.validateToken(issued.token).user.id, "ana");
  const duplicate = [...ana];
  duplicate[0] = "otra-cuenta";
  duplicate[2] = "  aNa ";
  userRows.push(duplicate);
  assert.deepEqual(JSON.parse(JSON.stringify(c.login("ana", DEMO_PASSWORD))), {
    ok: false, message: "Usuario o contraseña inválidos.",
  });
});

test("login revalida la fila tras bcrypt antes de emitir una sesión", () => {
  const { context: c, userRows } = createAuthHarness();
  const verify = c.homeVerifyPassword_;
  c.homeVerifyPassword_ = (password, credential) => {
    const ok = verify(password, credential);
    userRows.find(row => row[0] === "ana")[5] = "Inactivo";
    return ok;
  };
  const result = c.login("ana", DEMO_PASSWORD);
  assert.equal(result.ok, false);
  assert.equal(result.token, undefined);
});

test("login comparte la referencia de la hoja pero vuelve a leer filas y detecta identificadores duplicados", () => {
  const { context: c, db, userRows } = createAuthHarness();
  const sheet = db.getSheetByName("USUARIOS");
  const open = c.homeUsersSheet_;
  const read = sheet.getDataRange.bind(sheet);
  let opens = 0;
  let reads = 0;
  c.homeUsersSheet_ = () => { opens++; return open(); };
  sheet.getDataRange = () => { reads++; return read(); };
  const verify = c.homeVerifyPassword_;
  c.homeVerifyPassword_ = (password, credential) => {
    const ok = verify(password, credential);
    const index = userRows.findIndex(row => row[0] === "ana");
    userRows.push(userRows.splice(index, 1)[0]);
    return ok;
  };
  assert.equal(c.login(" ANA ", DEMO_PASSWORD).user.id, "ana");
  assert.equal(opens, 1);
  assert.equal(reads, 2);
  c.homeVerifyPassword_ = (password, credential) => {
    const ok = verify(password, credential);
    const duplicate = [...userRows.find(row => row[0] === "ana")];
    duplicate[2] = "otro-nombre";
    userRows.push(duplicate);
    return ok;
  };
  assert.equal(c.login("ana", DEMO_PASSWORD).ok, false);
});

test("el login entrega el mismo resumen sin adjuntar el registro financiero al cliente", () => {
  const h = createHarness();
  const [ana, luis] = h.seed();
  h.execute("LOAN_REQUEST", {
    debtorId: luis.id, name: "Préstamo ficticio pendiente", amount: "100.01", date: "2026-11-10",
  }, "ana");
  h.execute("DEBT", {
    debtorId: luis.id, creditorId: ana.id, name: "Saldo de ejemplo", amount: "50.01",
    date: "2026-10-12", due: "2026-10-16",
  });
  createAuthHarness(h);
  const res = h.context.login("luis", DEMO_PASSWORD, "summary");
  assert.equal(res.ok, true);
  assert.equal(res.state.personalPendingCount, 1);
  assert.equal(res.state.summaryView.memberDue, 5001);
  assert.deepEqual(
    JSON.parse(JSON.stringify(Object.keys(res.state).sort())),
    ["admin","household","initialized","me","people","personalPendingCount","summaryFilters","summaryView","today"].sort(),
  );
  const compact = h.context.homeGetState(res.token, "compact");
  const filtered = h.context.homeGetState(res.token, "summary", { selected: ana.id, period: "2026-11" });
  assert.equal(filtered.summaryView.personId, luis.id);
  assert.equal(filtered.summaryView.memberDue, 0);
  assert.equal(compact.obligations.length, 1);
  assert.equal(h.context.homeStart(res.token, "summary").state.summaryView.memberDue, 5001);
});
