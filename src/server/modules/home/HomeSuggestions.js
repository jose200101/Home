function homeRankSuggestions_(candidates, today) {
  const groups = new Map();
  const now = Date.parse(today);
  for (const [raw, day] of candidates) {
    const value = typeof raw === "string" ? raw.trim().replace(/\s+/g, " ") : "";
    // Evitar sugerir números de cuenta, correos y otros identificadores de texto libre.
    if (!value || value.length > 100 || /@|(?:\d[ .-]?){7}|https?:\/\//i.test(value)) continue;
    const key = value.normalize("NFKC").toLocaleLowerCase("es-HN");
    const time = Date.parse(day) || 0;
    const entry = groups.get(key);
    if (!entry) groups.set(key, { value, time, count: 1 });
    else {
      entry.count++;
      if (time > entry.time) Object.assign(entry, { value, time });
    }
  }
  const score = item => Math.min(item.count, 10) * 3 +
    (item.time ? Math.max(0, 30 - Math.max(0, (now - item.time) / 86400000)) : 0);
  return [...groups.values()].sort((a,b) => score(b)-score(a) || b.time-a.time || a.value.localeCompare(b.value))
    .slice(0, 25).map(item => item.value);
}

function homeGetSuggestions(token, source) {
  const session = homeSession_(token);
  const descriptions = [], providers = [];
  if (source === "legacyFixed" || source === "legacyVariable") {
    if (!session.admin) throw new Error("Esta operación requiere administrador.");
    const fixed = source === "legacyFixed";
    const name = fixed ? _gfSheetName_("SH_GASTOS_FIJOS","GASTOS_FIJOS") :
      _gvSheetName_("SH_GASTOS_VARIABLES","GASTOS_VARIABLES");
    const sh = conexion_().getSheetByName(name);
    if (sh) {
      const {rows,idx} = fixed ? _gfRead_(sh) : _gvRead_(sh);
      const get = fixed ? _gfGet_ : _gvGet_;
      for (const row of rows) {
        const date = get(row,idx,"fechaCreacion");
        descriptions.push([get(row,idx,"descripcion"),date]);
        if (fixed) providers.push([get(row,idx,"proveedor"),date]);
      }
    }
  } else if (source === "modern") {
    const state = homeProject_(homeRead_());
    const visible = homeVisible_(state, session, "compact");
    for (const item of [...visible.templates,...visible.charges]) {
      if (item.paymentOnly) continue;
      descriptions.push([item.name,item.date || item.period]);
      providers.push([item.provider,item.date || item.period]);
    }
    for (const resource of visible.expenseResources) for (const details of resource.versions) {
      descriptions.push([details.name,details.date]);
      providers.push([details.provider,details.date]);
    }
    for (const loan of visible.loans) descriptions.push([loan.name,loan.date]);
    for (const ob of visible.obligations) if (!ob.reimbursement && !ob.sourceId)
      descriptions.push([ob.name,ob.date]);
  } else throw new Error("Consulta no disponible.");
  const today = homeToday_();
  return { description:homeRankSuggestions_(descriptions,today), provider:homeRankSuggestions_(providers,today) };
}
