const HOME_BCRYPT_COST_ = 10;
const HOME_TEMP_PASSWORD_MS_ = 24 * 60 * 60 * 1000;
const HOME_CREDENTIAL_FORMAT_ = /^home1:([a-f0-9]{32}):(\d{1,13}):(\$2b\$10\$[./A-Za-z0-9]{53})$/;
const HOME_DUMMY_HASH_ = "$2b$10$abcdefghijklmnopqrstuu5Lo0g67CiD3M4RpN1BmBb4Crp5w7dbK";

function homeRandomBytes_(length) {
  const bytes = [];
  while (bytes.length < length) {
    // Apps Script documents the same construction as Java UUID.randomUUID.
    // Discard both bytes with fixed version/variant bits.
    const uuid = Utilities.getUuid().toLowerCase();
    if (!/^[0-9a-f]{8}-[0-9a-f]{4}-4[0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/.test(uuid))
      throw new Error("No hay una fuente de aleatoriedad disponible.");
    const hex = uuid.replace(/-/g, "");
    for (let i = 0; i < 32 && bytes.length < length; i += 2) {
      if (i !== 12 && i !== 16) bytes.push(parseInt(hex.slice(i, i + 2), 16));
    }
  }
  return bytes;
}

function homeRandomHex_(length) {
  return homeRandomBytes_(length).map(byte => byte.toString(16).padStart(2, "0")).join("");
}

function homeCredential_(value) {
  const parts = HOME_CREDENTIAL_FORMAT_.exec(String(value || ""));
  return parts && { revision: parts[1], temporaryUntil: Number(parts[2]), hash: parts[3] };
}

function homePasswordShape_(password) {
  return typeof password === "string" && password.length <= 72 &&
    Array.from(password).length >= 12 && Boolean(password.trim()) && !homeBcrypt_.truncates(password);
}

function homeEncodeCredential_(credential) {
  return ["home1", homeRandomHex_(16), credential.temporaryUntil, credential.hash].join(":");
}

function homeHashPassword_(password, temporary) {
  if (!homePasswordShape_(password))
    throw new Error("Usa una contraseña de al menos 12 caracteres y hasta 72 bytes UTF-8.");
  homeBcrypt_.setRandomFallback(homeRandomBytes_);
  const hash = homeBcrypt_.hashSync(password, HOME_BCRYPT_COST_);
  return homeEncodeCredential_({ hash, temporaryUntil: temporary ? Date.now() + HOME_TEMP_PASSWORD_MS_ : 0 });
}

function homeVerifyPassword_(password, credential) {
  const valid = homePasswordShape_(password);
  const matches = homeBcrypt_.compareSync(valid ? password : "invalid-home-password", credential?.hash || HOME_DUMMY_HASH_);
  return valid && Boolean(credential) && matches;
}
