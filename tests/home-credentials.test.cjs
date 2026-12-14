const assert = require("node:assert/strict");
const { randomUUID } = require("node:crypto");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");
const { test } = require("node:test");

const scope = vm.createContext({ Utilities: { getUuid: randomUUID } });
for (const file of ["bcryptjs.js", "HomeCredentials.js"]) {
  vm.runInContext(fs.readFileSync(path.join(__dirname, "../dist/Backend/auth", file), "utf8"), scope);
}

test("bcryptjs en el entorno sin Web Crypto coincide con el vector bcrypt", () => {
  assert.equal(vm.runInContext(
    'homeBcrypt_.hashSync("password", "$2b$10$abcdefghijklmnopqrstuu")', scope),
  "$2b$10$abcdefghijklmnopqrstuu5Lo0g67CiD3M4RpN1BmBb4Crp5w7dbK");
});

test("la credencial usa salt individual, coste 10 y nunca acepta texto plano", () => {
  const password = "Una clave ficticia 🌿";
  const first = scope.homeHashPassword_(password, true);
  const second = scope.homeHashPassword_(password, false);
  const a = scope.homeCredential_(first);
  const b = scope.homeCredential_(second);
  assert.notEqual(a.hash.slice(0, 29), b.hash.slice(0, 29));
  assert.equal(a.hash.slice(0, 7), "$2b$10$");
  assert.ok(a.temporaryUntil > Date.now());
  assert.equal(b.temporaryUntil, 0);
  assert.equal(scope.homeVerifyPassword_(password, b), true);
  assert.equal(scope.homeVerifyPassword_(password + " ", b), false);
  assert.equal(scope.homeVerifyPassword_(password, scope.homeCredential_(password)), false);
  assert.equal(first.includes(password), false);
});

test("las contraseñas de más de 72 bytes UTF-8 se rechazan sin truncarlas", () => {
  assert.equal(scope.homePasswordShape_("🎉".repeat(6)), false);
  assert.equal(scope.homePasswordShape_("é".repeat(36)), true);
  assert.equal(scope.homePasswordShape_("é".repeat(36) + "a"), false);
  assert.throws(() => scope.homeHashPassword_("🎉".repeat(19), false), /72 bytes/);
});
