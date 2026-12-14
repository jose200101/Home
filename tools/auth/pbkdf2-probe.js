/** Prueba aislada de RFC 8018 §5.2. No se incluye en dist ni accede a datos. */
function derivePbkdf2Probe_(password, salt, iterations, now) {
  // Una salida de 32 bytes usa solo el primer bloque de HMAC-SHA256.
  const start = now();
  let round = Utilities.computeHmacSha256Signature(salt.concat([0, 0, 0, 1]), password);
  const result = round.slice();
  for (let i = 1; i < iterations; i++) {
    if (i % 256 === 0 && now() - start >= 4000) {
      return { completed: false, rounds: i, elapsedMs: now() - start };
    }
    round = Utilities.computeHmacSha256Signature(round, password);
    for (let j = 0; j < result.length; j++) result[j] ^= round[j];
  }
  const hex = result.map((byte) => (byte & 255).toString(16).padStart(2, "0")).join("");
  return { completed: true, rounds: iterations, elapsedMs: now() - start, hex };
}

// Ejecutar manualmente desde el editor de un proyecto Apps Script vacío y aislado.
function medirPbkdf2Home() {
  const password = Utilities.base64Decode("cGFzc3dvcmQ=");
  const salt = Utilities.base64Decode("c2FsdA==");
  const vector = derivePbkdf2Probe_(password, salt, 2, Date.now);
  if (vector.hex !== "ae4d0c95af6b46d32d0adff928f06dd02a303f8ef3c251dfd6e2d85a95474c43") {
    throw new Error("El vector fijo PBKDF2 no coincide.");
  }
  const target = 600000;
  for (let i = 0; i < 3; i++) {
    const sample = derivePbkdf2Probe_(password, salt, target, Date.now);
    console.log(JSON.stringify({
      vector: "PASS",
      target,
      completed: sample.completed,
      rounds: sample.rounds,
      elapsedMs: sample.elapsedMs,
    }));
  }
}
