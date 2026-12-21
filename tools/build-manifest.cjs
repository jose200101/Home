/** Mapa explícito de fuentes -> nombres usados por Google Apps Script.
 * Mantener destinos estables hasta finalizar la sustitución funcional.
 */
module.exports = [
  [
    "src/server/bootstrap/Código.js",
    "Código.js"
  ],
  [
    "src/server/api/Code.js",
    "Backend/Code.js"
  ],
  [
    "src/server/auth/HomeAccess.js",
    "Backend/HomeAccess.js"
  ],
  ["src/server/auth/vendor/bcryptjs.js", "Backend/auth/bcryptjs.js"],
  ["src/server/auth/HomeCredentials.js", "Backend/auth/HomeCredentials.js"],
  ["src/server/auth/HomeSessions.js", "Backend/auth/HomeSessions.js"],
  ["src/server/auth/HomeAccounts.js", "Backend/auth/HomeAccounts.js"],
  [
    "src/server/modules/home/HomeLedger.js",
    "Backend/HomeLedger.js"
  ],
  [
    "src/server/legacy/LegacyEndpoints.js",
    "Backend/LegacyEndpoints.js"
  ],
  [
    "src/server/legacy/GastosFijos.js",
    "Backend/GastosFijos.js"
  ],
  [
    "src/server/legacy/GastosNetos.js",
    "Backend/GastosNetos.js"
  ],
  [
    "src/server/legacy/GastosVariables.js",
    "Backend/GastosVariables.js"
  ],
  [
    "src/server/legacy/PersonasUsuarios.js",
    "Backend/PersonasUsuarios.js"
  ],
  [
    "src/server/legacy/Prestamos.js",
    "Backend/Prestamos.js"
  ],
  [
    "src/server/infrastructure/config/env.js",
    "Backend/config/env.js"
  ],
  [
    "src/server/infrastructure/sheets/conexion.js",
    "Backend/database/conexion.js"
  ],
  [
    "src/client/Index.html",
    "Frontend/Index.html"
  ],
  [
    "src/client/app/_App.html",
    "Frontend/_App.html"
  ],
  ["src/client/app/_HomeTheme.html", "Frontend/_HomeTheme.html"],
  ["src/client/app/_HomeNotifications.html", "Frontend/_HomeNotifications.html"],
  ["src/server/modules/home/HomeSuggestions.js", "Backend/HomeSuggestions.js"],
  ["src/client/app/_HomeSuggestions.html", "Frontend/_HomeSuggestions.html"],
  ["src/client/app/_HomeFormGuard.html", "Frontend/_HomeFormGuard.html"],
  ["src/client/app/_HomeRpc.html", "Frontend/_HomeRpc.html"],
  [
    "src/client/styles/_Styles.html",
    "Frontend/_Styles.html"
  ],
  [
    "src/client/styles/_HomeStyles.html",
    "Frontend/_HomeStyles.html"
  ],
  [
    "src/client/pages/home/HomeCuentas.html",
    "Frontend/views/HomeCuentas.html"
  ],
  ["src/client/pages/home/HomePurchases.html", "Frontend/views/HomePurchases.html"],
  ["src/client/pages/home/HomeServices.html", "Frontend/views/HomeServices.html"],
  [
    "src/client/pages/home/HomeDashboard.html",
    "Frontend/views/HomeDashboard.html"
  ],
  ["src/client/pages/home/HomeLoans.html", "Frontend/views/HomeLoans.html"],
  ["src/client/pages/home/HomeReimbursements.html", "Frontend/views/HomeReimbursements.html"],
  ["src/client/pages/home/HomeCredits.html", "Frontend/views/HomeCredits.html"],
  ["src/client/pages/home/HomeCorrections.html", "Frontend/views/HomeCorrections.html"],
  [
    "src/client/pages/legacy/Inicio.html",
    "Frontend/views/Inicio.html"
  ],
  [
    "src/client/pages/legacy/Personas.html",
    "Frontend/views/Personas.html"
  ],
  [
    "src/client/pages/legacy/Usuarios.html",
    "Frontend/views/Usuarios.html"
  ],
  [
    "src/client/pages/legacy/GastosFijos.html",
    "Frontend/views/GastosFijos.html"
  ],
  [
    "src/client/pages/legacy/GastosNetos.html",
    "Frontend/views/GastosNetos.html"
  ],
  [
    "src/client/pages/legacy/GastosVariables.html",
    "Frontend/views/GastosVariables.html"
  ],
  [
    "src/client/pages/legacy/PrestamosOtorgar.html",
    "Frontend/views/PrestamosOtorgar.html"
  ],
  [
    "src/client/pages/legacy/PrestamosSolicitar.html",
    "Frontend/views/PrestamosSolicitar.html"
  ],
  [
    "src/server/domain/agreements/AgreementRules.js",
    "Backend/domain/AgreementRules.js"
  ],
  [
    "src/server/modules/home/AgreementEvents.js",
    "Backend/AgreementEvents.js"
  ],
  [
    "src/gas/appsscript.json",
    "appsscript.json"
  ],
  [
    "src/server/modules/home/ExpenseEvents.js",
    "Backend/ExpenseEvents.js"
  ],
  [
    "src/server/modules/home/ReimbursementEvents.js",
    "Backend/ReimbursementEvents.js"
  ],
  [
    "src/server/modules/home/LoanEvents.js",
    "Backend/LoanEvents.js"
  ],
  [
    "src/server/modules/home/CorrectionEvents.js",
    "Backend/CorrectionEvents.js"
  ],
  [
    "src/server/modules/home/CreditEvents.js",
    "Backend/CreditEvents.js"
  ],
  ["src/shared/home/Currency.js", "Backend/domain/Currency.js"],
  ["src/server/modules/home/HomeCurrency.js", "Backend/HomeCurrency.js"],
  ["src/client/app/_HomeCurrency.html", "Frontend/_HomeCurrency.html"],
  ["src/server/modules/home/HomeActivity.js", "Backend/HomeActivity.js"],
  ["src/shared/home/DashboardModel.js", "Backend/domain/DashboardModel.js"],
  ["src/shared/home/InboxModel.js", "Backend/domain/InboxModel.js"],
  ["src/server/modules/home/HomeDecisionAudit.js", "Backend/HomeDecisionAudit.js"],
  ["src/server/modules/home/HomeModuleViews.js", "Backend/HomeModuleViews.js"],
  ["src/client/pages/home/HomeInbox.html", "Frontend/views/HomeInbox.html"],
  ["src/client/pages/home/HomeHistory.html", "Frontend/views/HomeHistory.html"],
];
