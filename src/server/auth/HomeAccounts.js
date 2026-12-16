function homeUniqueAccount_(users, id) {
  const key = String(id || "");
  if (!key) return null;
  let account = null;
  for (const user of users) {
    if (user.id !== key) continue;
    if (account) return null;
    account = user;
  }
  return account;
}

function homeFindAccount_(table, id) {
  const account = homeUniqueAccount_(table.users, id);
  if (!account) throw new Error("La cuenta no está disponible.");
  return account;
}

function homeNewTemporary_() {
  const password = "HOME-" + homeRandomHex_(16);
  return { password, encoded: homeHashPassword_(password, true) };
}

function homeSetCredential_(table, user, encoded) {
  table.sh.getRange(user.row, table.cols.contrasenia + 1).setValues([[encoded]]);
  SpreadsheetApp.flush();
}

function homeResetAccount_(id, envelope) {
  const temp = homeNewTemporary_();
  return homeWithAuthLock_(() => {
    const session = homeLegacyAuthorize_([envelope]);
    if (session.id === String(id)) throw new Error("Para tu cuenta, usa Cambiar contraseña.");
    const table = homeUsersTable_();
    const user = homeFindAccount_(table, id);
    homeClearAccountLoginBudget_(user.nombre_usuario.toLowerCase());
    homeSetCredential_(table, user, temp.encoded);
    return { ok: true, temporaryPassword: temp.password };
  });
}

function homeChangePassword(token, current, next) {
  const session = homeReadSession_(token);
  if (!session) throw new Error("Sesión vencida. Vuelve a ingresar.");
  const name = session.user.nombre_usuario.toLowerCase();
  const reservation = homeLoginBudget_(name);
  if (reservation === null || !homeVerifyPassword_(current, session.credential))
    throw new Error("No se pudo verificar la contraseña actual. Intenta más tarde.");
  homeWithAuthLock_(() => homeLoginBudgetLocked_(homeLoginBucket_(name), reservation));
  if (current === next) throw new Error("Elige una contraseña diferente.");
  const encoded = homeHashPassword_(next, false);
  return homeWithAuthLock_(() => {
    const table = homeUsersTable_();
    const fresh = homeReadSession_(token, table.users);
    if (fresh?.credential.revision !== session.credential.revision)
      throw new Error("Sesión vencida. Vuelve a ingresar.");
    homeSetCredential_(table, fresh.user, encoded);
    logout(token);
    return { ok: true };
  });
}
