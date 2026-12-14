const assert = require("node:assert/strict");
const crypto = require("node:crypto");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");
const { test } = require("node:test");

const source = fs.readFileSync(path.join(__dirname, "../tools/auth/pbkdf2-probe.js"), "utf8");
const signed = (value) => Array.from(new Int8Array(value));
const context = vm.createContext({
  Utilities: {
    computeHmacSha256Signature(input, key) {
      return signed(crypto.createHmac("sha256", Buffer.from(key)).update(Buffer.from(input)).digest());
    },
  },
});
vm.runInContext(source, context);

test("la sonda PBKDF2 coincide con Node para distintas longitudes y bytes UTF-8", () => {
  const salt = Buffer.from("sal ficticia de 16 bytes");
  for (const [password, rounds] of [["password", 1], ["árbol ☀", 64], ["ñ".repeat(64), 4096]]) {
    const key = Buffer.from(password);
    const result = context.derivePbkdf2Probe_(signed(key), signed(salt), rounds, () => 0);
    assert.equal(result.completed, true);
    assert.equal(result.rounds, rounds);
    assert.equal(result.hex, crypto.pbkdf2Sync(key, salt, rounds, 32, "sha256").toString("hex"));
  }
});

test("la sonda PBKDF2 interrumpe una muestra lenta y no devuelve un derivado parcial", () => {
  let clockRead = 0;
  const result = context.derivePbkdf2Probe_([1], [2], 600000, () => clockRead++ ? 4001 : 0);
  assert.equal(result.completed, false);
  assert.equal(result.rounds, 256);
  assert.equal(result.hex, undefined);
});
