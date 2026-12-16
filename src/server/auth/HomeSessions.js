const HOME_SESSION_MS_ = 6 * 60 * 60 * 1000;
const HOME_LOGIN_WINDOW_MS_ = 15 * 60 * 1000;
const HOME_LOGIN_LIMIT_ = 5;
const HOME_GLOBAL_LOGIN_LIMIT_ = 60;

function homeDigest_(value) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, value, Utilities.Charset.UTF_8)
    .map(byte => (byte & 255).toString(16).padStart(2, "0")).join("");
}

function homeSessionKey_(token) {
  return typeof token === "string" && /^[a-f0-9]{64}$/.test(token)
    ? "HOME_SESSION_1_" + homeDigest_(token) : "";
}

function homeUserActive_(user) {
  return Boolean(user?.id) && String(user.estado).trim().toLowerCase() === "activo";
}

function homeSessionUser_(user, credential) {
  return {
    id: user.id, nombreCompleto: user.nombreCompleto, nombre_usuario: user.nombre_usuario,
    rol: user.rol, mustChangePassword: Boolean(credential.temporaryUntil),
  };
}

function homeIssueSession_(user, credential) {
  const token = homeRandomHex_(32);
  const now = Date.now();
  const expires = Math.min(now + HOME_SESSION_MS_, credential.temporaryUntil || Infinity);
  const ttl = Math.floor((expires - now) / 1000);
  if (ttl < 1) return { ok: false, message: "Usuario o contraseña inválidos." };
  CacheService.getScriptCache().put(homeSessionKey_(token), JSON.stringify({
    id: user.id, revision: credential.revision, expires,
  }), ttl);
  return { ok: true, token, user: homeSessionUser_(user, credential) };
}

function homeReadSession_(token, currentUsers) {
  const key = homeSessionKey_(token);
  if (!key) return null;
  const raw = CacheService.getScriptCache().get(key);
  if (!raw) return null;
  let ticket;
  try { ticket = JSON.parse(raw); } catch (_) { return null; }
  if (!ticket?.id || !Number.isFinite(ticket.expires) || ticket.expires <= Date.now()) return null;
  const user = currentUsers ? homeUniqueAccount_(currentUsers, ticket.id)
    : homeLookupUser_("id", ticket.id);
  const credential = homeCredential_(user?.contrasenia);
  if (!homeUserActive_(user) || !credential || credential.revision !== ticket.revision ||
      (credential.temporaryUntil && credential.temporaryUntil <= Date.now())) return null;
  return { user, credential };
}

function validateToken(token) {
  const session = homeReadSession_(token);
  return session ? { ok: true, user: homeSessionUser_(session.user, session.credential) } : { ok: false };
}

function homeStart(token, format) {
  const result = validateToken(token);
  if (!result.ok || result.user.mustChangePassword) return result;
  return { ...result, ...homeStartState_(result.user, format) };
}

function homeStartState_(user, format) {
  try { return { state: homeStateForActor_(homeActor_(user), format === "summary" ? "summary" : undefined) }; }
  catch (_) { return { stateError: "No se pudieron cargar las cuentas. Usa Actualizar para reintentar." }; }
}

function logout(token) {
  const key = homeSessionKey_(token);
  if (key) CacheService.getScriptCache().remove(key);
  return { ok: true };
}

function homeWithAuthLock_(callback) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try { return callback(); } finally { lock.releaseLock(); }
}

function homeLoginBucket_(username) {
  return parseInt(homeDigest_(username).slice(0, 2), 16) % 128;
}

function homeLoginBudget_(username) {
  const bucket = homeLoginBucket_(username);
  return homeWithAuthLock_(() => homeLoginBudgetLocked_(bucket));
}

// Read and update the budget only under the authorization lock.
function homeLoginBudgetLocked_(bucket, reservation) {
  // 128 fixed buckets bound persistent storage even for arbitrary unknown names.
  const key = "HOME_LOGIN_LIMIT_1";
  const props = PropertiesService.getScriptProperties();
  const now = Date.now();
  let state = JSON.parse(props.getProperty(key) || "null");
  if (reservation !== undefined && (!state || state.start !== reservation)) return null;
  if (!state || now - state.start >= HOME_LOGIN_WINDOW_MS_)
    state = { start: now, total: 0, counts: {} };
  const count = state.counts[bucket] || 0;
  if (reservation === undefined && (count >= HOME_LOGIN_LIMIT_ || state.total >= HOME_GLOBAL_LOGIN_LIMIT_))
    return null;
  const step = reservation === undefined ? 1 : -1;
  state.total = Math.max(0, state.total + step);
  state.counts[bucket] = Math.max(0, count + step);
  props.setProperty(key, JSON.stringify(state));
  return state.start;
}

// Call only while holding the same lock as homeLoginBudget_.
function homeClearAccountLoginBudget_(username) {
  const props = PropertiesService.getScriptProperties();
  const state = JSON.parse(props.getProperty("HOME_LOGIN_LIMIT_1") || "null");
  if (!state) return;
  delete state.counts[homeLoginBucket_(username)];
  props.setProperty("HOME_LOGIN_LIMIT_1", JSON.stringify(state));
}

function login(username, password, format) {
  const rejected = { ok: false, message: "Usuario o contraseña inválidos." };
  const name = typeof username === "string" && username.length <= 100
    ? username.trim().toLowerCase() : "";
  if (!name || typeof password !== "string" || password.length > 72) return rejected;
  const reservation = homeLoginBudget_(name);
  if (reservation === null) return rejected;
  const sh = homeUsersSheet_();
  const user = homeLookupUser_("nombre_usuario", name, sh);
  const credential = homeCredential_(user?.contrasenia);
  const usable = homeUserActive_(user) && credential &&
    (!credential.temporaryUntil || credential.temporaryUntil > Date.now());
  if (!homeVerifyPassword_(password, usable ? credential : null)) return rejected;
  const issued = homeWithAuthLock_(() => {
    const fresh = homeLookupUser_("nombre_usuario", name, sh);
    const current = homeCredential_(fresh?.contrasenia);
    // A reset, disablement or rename while bcrypt was running invalidates the attempt.
    if (!homeUserActive_(fresh) || fresh.id !== user.id ||
        fresh.contrasenia !== user.contrasenia || !current ||
        (current.temporaryUntil && current.temporaryUntil <= Date.now())) return rejected;
    const result = homeIssueSession_(fresh, current);
    if (result.ok) homeLoginBudgetLocked_(homeLoginBucket_(name), reservation);
    return result;
  });
  if (issued.ok && !issued.user.mustChangePassword)
    Object.assign(issued, homeStartState_(issued.user, format));
  return issued;
}
