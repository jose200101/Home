/** Herramienta manual y local. Nunca lee ni modifica Google Sheets. */
const crypto = require("node:crypto");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");

if (!process.stdout.isTTY) {
  process.stderr.write("Ejecuta este comando en una terminal privada, sin redirigir ni grabar su salida.\n");
  process.exit(1);
}

const scope = vm.createContext({ Utilities: { getUuid: crypto.randomUUID } });
const auth = path.join(__dirname, "../../src/server/auth");
for (const file of ["vendor/bcryptjs.js", "HomeCredentials.js"]) {
  vm.runInContext(fs.readFileSync(path.join(auth, file), "utf8"), scope);
}
const password = "HOME-" + scope.homeRandomHex_(16);
const encoded = scope.homeHashPassword_(password, true);
process.stdout.write([
  "Contraseña temporal (uso privado, vence en 24 h):",
  password,
  "Registro para la celda de credencial de la cuenta administradora existente:",
  encoded,
  "",
].join("\n"));
