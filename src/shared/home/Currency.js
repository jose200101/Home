/** Conversión exacta. Los decimales se interpretan como enteros antes de multiplicar. */
function homeCurrencyRate_(value) {
  const text = String(value ?? "").trim().replace(",", ".");
  if (!/^\d{1,4}(\.\d{1,8})?$/.test(text) || Number(text) <= 0)
    throw new Error("Ingresa una tasa positiva con hasta ocho decimales.");
  const [whole, fraction = ""] = text.split(".");
  return Number(whole) + (fraction.replace(/0+$/, "") ? "." + fraction.replace(/0+$/, "") : "");
}

function homeCurrencyCents_(value, allowZero) {
  const text = String(value ?? "").trim().replace(",", ".");
  if (!/^\d{1,9}(\.\d{1,2})?$/.test(text))
    throw new Error("Ingresa el importe original con hasta dos decimales.");
  const [whole, fraction = ""] = text.split(".");
  const cents = Number(whole) * 100 + Number(fraction.padEnd(2, "0"));
  if (cents > 10000000000 || (!allowZero && !cents))
    throw new Error("El importe original está fuera del rango permitido.");
  return cents;
}

function homeCurrencyRateUnits_(rate) {
  const [whole, fraction = ""] = homeCurrencyRate_(rate).split(".");
  return BigInt(whole + fraction.padEnd(8, "0"));
}

function homeCurrencyConvert_(originalCents, rate, allowZero = false) {
  const units = homeCurrencyRateUnits_(rate);
  const cents = Number((BigInt(originalCents) * units + 50000000n) / 100000000n);
  if (cents > 10000000000 || cents < (allowZero && originalCents === 0 ? 0 : 1))
    throw new Error("El equivalente en lempiras está fuera del rango permitido.");
  return cents;
}

function homeCurrencyDay_(value) {
  if (typeof value !== "string" || !/^\d{4}-\d{2}-\d{2}$/.test(value)) return false;
  const day = new Date(value + "T12:00:00Z");
  return Number.isFinite(day.getTime()) && day.toISOString().slice(0, 10) === value;
}

function homeCurrencyDecimal_(cents) {
  return (cents / 100).toFixed(2);
}


/** Distribuye el redondeo del total en el orden de mayor residuo decimal. */
function homeCurrencyAllocate_(snapshot, original) {
  const rate = homeCurrencyRateUnits_(snapshot.rate);
  const scaled = original.map(value => BigInt(value) * rate);
  const cents = scaled.map(value => Number(value / 100000000n));
  const order = scaled.map((value, index) => ({ index, remainder: Number(value % 100000000n) }))
    .sort((a, b) => b.remainder - a.remainder || a.index - b.index);
  const remaining = snapshot.hnlCents - cents.reduce((sum, value) => sum + value, 0);
  for (let index = 0; index < remaining; index++) cents[order[index].index]++;
  return cents;
}
