# Cobertura funcional de HOME

Base de producción v56, commit `9c094a8`. La revisión incorpora las compras del PR #16. La matriz identifica el contrato y la disponibilidad de cada operación. **Funcional** indica que hay una ruta directa. **Condicionada** indica que la acción depende del perfil o del estado. **Compatibilidad** identifica RPC mantenidos para versiones anteriores o lecturas equivalentes a otra pantalla.

**A** es una cuenta administradora autenticada. **I** es el integrante vinculado que participa en la operación. La columna de entrada incluye las funciones públicas y el manejador de dominio. En el libro moderno los comandos pasan por `homeExecute`; la autorización de cada fila sigue aplicándose en el servidor.

## Libro de eventos

| Operación | Manejador | Pantalla y acción | Rol y condición | Estado |
| --- | --- | --- | --- | --- |
| `INIT` | `homeCommand_` | Inicio → Configurar hogar | A; libro sin eventos válidos previos | Condicionada |
| `PERSON` | `homeCommand_` | Integrantes → Agregar / Editar / Archivar | A; vínculo único a una cuenta existente por integrante | Funcional |
| `EXPENSE_SERVICE` | `homeExpenseProposal_` | Gastos → Servicios recurrentes → Proponer servicio / Proponer cambios | A; integrantes activos, versión vigente y propuesta previa resuelta | Sin interfaz → condicionada |
| `AGREEMENT_PROPOSE` | `homeAgreementCommand_` | Gastos → Reparto directo → Proponer reparto con aceptación; después, Servicios recurrentes → Proponer cambios | A; plantilla anterior activa. Para recursos modernos se utiliza `EXPENSE_SERVICE` | Sin interfaz → condicionada |
| `AGREEMENT_RESPOND` | `homeAgreementCommand_` | Gastos → Servicios recurrentes y Acuerdos de compras anteriores → Aceptar reparto / Rechazar reparto | I activo, incluido en la versión y sin decisión previa. Los acuerdos ocasionales del esquema 2 no generan obligaciones por responderlos | Condicionada |
| `AGREEMENT_CANCEL` | `homeAgreementCommand_` | Gastos → Servicios recurrentes, Compras ocasionales y Acuerdos de compras anteriores → Cancelar propuesta | A para recurrentes; A o autor para ocasionales. Propuesta abierta, incluso rechazada | Condicionada |
| `EXPENSE_INVOICE` | `homeExpenseCommand_` | Servicios recurrentes → Registrar factura | A; versión activa y aprobada, acuerdos sin cambios pendientes y período único | Sin interfaz → condicionada |
| `homeSetProviderPayer` | `homeSetProviderPayer` | Facturas y reparto → Autorizar pagador adicional / Editar autorización de pago | A; factura recurrente impagada y cuenta activa vinculada fuera del reparto. Admite sustituir o retirar un permiso. | Condicionada |
| `EXPENSE_PAY` | `homeExpenseCommand_` | Facturas y reparto → Registrar mi pago al proveedor | Integrante activo en el reparto o autorizado para esa factura y cuenta. Pago propio íntegro entre emisión y hoy; factura sin pagar. | Condicionada |
| `EXPENSE_PURCHASE` | `homeExpenseProposal_` | Compras ocasionales → Registrar compra ocasional / Revisar reparto / Usar el mismo reparto | I activo; compra propia pagada. Revisión por autor sobre versión rechazada o cancelada, con datos originales. El reparto reutilizado exige nuevas aceptaciones | Condicionada; se añadieron revisión y reutilización |
| `EXPENSE_RESPOND` | `homeExpenseCommand_` | Compras ocasionales → Aceptar / Rechazar | I activo, incluido y sin decisión previa. Solo la última aceptación crea factura y obligaciones | Condicionada |
| `TEMPLATE` | `homeCommand_` | Gastos con reparto directo → Nuevo gasto / Editar / Archivar | A; plantillas anteriores y participantes activos | Funcional |
| `CHARGE` | `homeCommand_`, `homeAgreementChargeTerms_` | Plantillas → Registrar factura; para plantillas con acuerdo, Servicios recurrentes | A; período único y plantilla activa. Si existe acuerdo, se utiliza la versión aprobada | Condicionada |
| `FUND` | `homeCommand_` | Factura anterior → Un integrante pagó la factura completa | A; factura de reparto directo sin financiación ni abonos incompatibles | Condicionada |
| `DEBT` | `homeCommand_` | Préstamos → Registrar deuda | A; deuda directa entre dos integrantes. Para un préstamo familiar con aceptación se usa `LOAN_REQUEST` | Funcional |
| `LOAN_REQUEST` | `homeLoanCommand_` | Préstamos → Solicitar préstamo | I activo y vinculado; contraparte distinta, fecha e importe válidos | Condicionada |
| `LOAN_DECIDE` | `homeLoanCommand_` | Préstamos → Aceptar / Rechazar / Cancelar solicitud | Deudor activo acepta; deudor vinculado rechaza; acreedor vinculado cancela. Solicitud pendiente | Condicionada |
| `REIMBURSEMENT_DECLARE` | `homeReimbursementCommand_` | Gastos / Préstamos → Registrar abono | Deudor vinculado, incluso si el integrante se archivó; obligación de gasto moderno o préstamo aceptado, disponible y sin corrección pendiente | Condicionada |
| `REIMBURSEMENT_DECIDE` | `homeReimbursementCommand_` | Gastos / Préstamos / Historial → Confirmar recepción / Rechazar abono | Acreedor vinculado; abono pendiente, motivo obligatorio al rechazar | Condicionada |
| `PAYMENT` | `homeCommand_` | Préstamos y cuentas → Registrar pago | A o deudor activo para obligación de reparto directo o deuda anterior del libro; pago al proveedor solo A | Condicionada |
| `CONFIRM`, `REJECT` | `homeCommand_` | Préstamos y cuentas → Confirmar recepción / Rechazar | A o acreedor activo; pago directo pendiente | Condicionada |
| `VOID` | `homeCommand_` | Gastos → Anular factura; Préstamos → Anular deuda; Historial → Revertir pago | A; solo eventos directos compatibles; motivo, sin movimientos dependientes incompatibles | Condicionada |
| `CORRECTION_PROPOSE` | `homeCorrectionCommand_` | Gastos / Préstamos → Proponer corrección | A; obligación moderna existente, versión y saldo elegibles, sin reservas pendientes | Condicionada |
| `CORRECTION_DECIDE` | `homeCorrectionCommand_` | Gastos / Préstamos / Historial → Aprobar o rechazar corrección | Cada parte vinculada responde por sí misma; versión pendiente | Condicionada |
| `CREDIT_REFUND_DECLARE` | `homeCreditCommand_` | Créditos → Declarar devolución | Tenedor vinculado y saldo disponible | Condicionada |
| `CREDIT_APPLY_PROPOSE` | `homeCreditCommand_` | Créditos → Aplicar crédito | Una de las partes; otro gasto compartido pagado entre las mismas partes, saldo disponible y sin corrección pendiente | Condicionada |
| `CREDIT_DECIDE` | `homeCreditCommand_` | Créditos → Aprobar o rechazar operación | Contraparte de la solicitud; reserva pendiente | Condicionada |
| `homeGetState`, `homeStart` | `homeStateForActor_`, `homeVisible_` | Inicio, Actualizar, filtros y secciones | Sesión válida; proyección acotada por perfil; auditoría completa solo A | Funcional |
| Resumen al proveedor | `homeDashboardModel` | Inicio → Por pagar y Próximos movimientos | Facturas recurrentes impagas del período. Total en vista hogar, cuota para el integrante. La autorización de pago externo por sí sola no asigna cuota | Funcional |
| `homeMigrationPreview` | `homeMigrationPreview` | Configuración → Revisar estructura anterior | A; inventario de solo lectura | Funcional |

## Administración y módulos anteriores

Las RPC anteriores se ejecutan mediante `homeLegacyAuthorize_`, que requiere A. Sus registros están separados de `HOME_EVENTOS`.

| RPC pública | Implementación | Pantalla y acción | Condición | Estado |
| --- | --- | --- | --- | --- |
| `listarPersonas`, `guardarPersona`, `eliminarPersona` | `PersonasUsuarios.js` | Personas anteriores → Personas → Buscar / Nueva / Editar / Eliminar | A; el registro existe para editar o eliminar | Funcional |
| `listarAdministracionUsuarios`, `listarUsuarios` | `PersonasUsuarios.js` / `LegacyEndpoints.js` | Personas anteriores → Usuarios; selector de cuenta en Integrantes | A | Funcional |
| `guardarUsuario`, `eliminarUsuario`, `restablecerUsuario` | `PersonasUsuarios.js`, `homeResetAccount_` | Usuarios → Nuevo / Editar / Eliminar / Restablecer acceso | A; reglas de cuenta vigentes | Condicionada |
| `homeChangePassword` | `HomeSessions.js` | Más → Cambiar contraseña; cambio obligatorio en login temporal | Titular de la sesión | Funcional |
| `listarUsuariosActivos`, `listarPersonasActivas`, `listarPersonasNetosActivas` | `PersonasUsuarios.js`, `GastosNetos.js` | Selectores administrativos de gastos y préstamos antiguos | A | Funcional |
| `listarGastosFijos`, `guardarGastoFijo`, `eliminarGastoFijo` | `GastosFijos.js` | Gastos anteriores → Fijos → Buscar / Nuevo / Editar / Eliminar | A; registro existente para editar o eliminar | Funcional |
| `marcarGastoFijoPagado`, `marcarAportePagado` | `GastosFijos.js` | Fijos → Marcar pagado / Detalle → Aportes | A; gasto o aporte existente | Condicionada |
| `listarGastosVariables`, `guardarGastoVariable`, `eliminarGastoVariable` | `GastosVariables.js` | Gastos anteriores → Variables → Buscar / Nuevo / Editar / Eliminar | A; registro existente para editar o eliminar | Funcional |
| `registrarPagoGastoVariable` | `GastosVariables.js` | Variables → Registrar pago | A; saldo de participante | Condicionada |
| `getGastosNetosResumen`, `getGastosNetosPlanLiquidacion`, `getGastosNetosDetallePersona` | `GastosNetos.js` | Gastos anteriores → Netos → Resumen / Plan / Detalle | A; filtros y registros anteriores | Funcional |
| `getGastosNetosDashboard`, `getGastosNetosBalance` | `GastosNetos.js` | Lecturas de compatibilidad. La pantalla Netos usa Resumen y Detalle | A | Compatibilidad |
| `listarPrestamos`, `obtenerDetallePrestamo` | `Prestamos.js` | Préstamos anteriores → Solicitar / Otorgar → Listado y detalle | A | Funcional |
| `guardarPrestamo`, `eliminarPrestamo` | `Prestamos.js` | Solicitar → Guardar / Editar / Eliminar; Otorgar → Nuevo préstamo | A; el formulario convierte el porcentaje mensual a tasa decimal antes de persistir | Funcional |
| `registrarDesembolso` | `registrarDesembolsoPrestamo_` | Otorgar → Ficha de préstamo → Registrar desembolso | A; borrador o solicitado; confirma entrega ya realizada. El servidor coteja el estado bajo bloqueo para evitar un segundo desembolso desde esta interfaz | Sin interfaz → condicionada |
| `getPagoSugerido`, `registrarPagoPrestamo` | `Prestamos.js` | Otorgar → Pagar próxima / Abono libre / Liquidar; Solicitar → Pago de cuota | A; préstamo con saldo y fecha efectiva entre desembolso y hoy en Honduras. Identificador estable por operación | Condicionada |
| `listarPagosPrestamo` | `Prestamos.js` | Otorgar → Ficha → Pagos y Solicitar → Historial; ambos leen el mismo detalle con `obtenerDetallePrestamo` | A | Compatibilidad; pestaña de Otorgar reparada |
| `diagnosticoAcceso` | `diagnosticoAccesoLegacy_` | Diagnóstico técnico sin acción familiar | A | Administrativo técnico |

## Límites

- La autorización de un pagador ajeno se guarda en Script Properties con una clave por hoja y factura. El permiso está ligado al integrante y a su cuenta, se valida bajo el mismo bloqueo que el pago y queda consumido cuando se registra el evento. El miembro autorizado solo ve los datos básicos de esa factura; no recibe el reparto, el acuerdo ni las obligaciones ajenas.
- La autorización es metadato operativo. No añade eventos, modifica facturas ni cambia el esquema 3. El pago conserva `EXPENSE_PAY`, el importe y las cuotas originales. El pagador externo queda como acreedor sin cuota propia. Su confirmación explícita se valida en el servidor y queda en la solicitud registrada. Es una declaración del integrante, sin verificación externa del proveedor.
- Para una futura publicación, actualizar las rutas familiares al mismo código de autorización. Activar una versión anterior de `EXPENSE_PAY` volvería a permitir que una cuenta vinculada pague una factura ajena sin este control. Script Properties vive en el proyecto y no se incluye en un respaldo de Sheets; en otro proyecto se vuelven a conceder las autorizaciones pendientes mediante la interfaz.
- `AGREEMENT_PROPOSE` sin plantilla o para compras del esquema anterior queda como RPC de compatibilidad. Para los flujos nuevos se usan `EXPENSE_SERVICE` y `EXPENSE_PURCHASE`; los acuerdos anteriores visibles pueden responderse o cancelarse según su contrato y rol.
- Los registros anteriores conservan sus hojas y permisos. El reporte de cobertura identifica rutas existentes. El estado indicado en cada fila no sustituye las pruebas de escritura de cada módulo.
- El pago histórico usa `fechaHora` como fecha efectiva en Honduras y añade `fechaRegistro` y la huella de la solicitud a la misma fila. Las columnas se añaden al primer pago nuevo y las filas anteriores se pueden seguir leyendo. La pestaña conserva el identificador y el formulario del pago incierto por cuenta y préstamo. Al volver a abrir el detalle tras recargar, HOME confirma por lectura los pagos registrados y ofrece un reintento explícito para los pendientes. La recuperación requiere la misma pestaña y su almacenamiento de sesión.
- El registro de pagos históricos vuelve a leer el saldo bajo el bloqueo y rechaza importes que excedan la deuda, incluso cuando dos solicitudes llevan claves diferentes. Un abono con fecha anterior también se coteja con los pagos posteriores para evitar que al reconstruir el historial se genere un excedente nuevo.
- La cuota de un préstamo histórico existente conserva su tasa persistida. El cambio de la UI solo se aplica a nuevas altas desde Otorgar. Las fechas efectivas de pagos nuevos pueden cambiar la reconstrucción de saldos de un préstamo sin reescribir las filas anteriores.

## Correcciones de la auditoría integral

| Hallazgo | Causa y corrección | Evidencia local |
| --- | --- | --- |
| FIX-01 | Otorgar enviaba 5 como tasa decimal. Convierte el porcentaje mostrado antes de guardar | Pruebas de tasa cero, entera y decimal con uno y varios meses. L 139.00 al 5 % mensual durante un mes produce L 145.95 |
| FIX-02 | Cada reintento insertaba otra fila. El identificador y huella persistente se cotejan bajo bloqueo y se vuelve a calcular el saldo | Reintento de L 11.23, pérdida simulada después de persistir, intercalación bajo bloqueo, conflicto de contenido y dos pagos legítimos iguales con claves distintas |
| FIX-03 | El servidor reemplazaba la fecha declarada por la actual. Acepta fecha local o instante con zona, valida el día en Honduras y registra por separado el momento de escritura | Pruebas de cambio de día por zona, fechas imposibles, futuras y previas al desembolso |
| FIX-04 | El resumen solo sumaba obligaciones. Distingue facturas recurrentes impagas de deudas directas y de facturas ya pagadas | L 444.01 para el hogar, L 222.00 para una cuota y L 0.00 para un tercero bajo el filtro de septiembre |
| FIX-05 | Gastos solo renderizaba compras que tenían un recurso de gasto. Añade una ruta para los acuerdos ocasionales anteriores sin ese recurso | Rol, privacidad, aceptación/rechazo, cancelación y actualización del contador con datos ficticios de esquema 2 |

Concurrencia con ejecuciones independientes de Apps Script y Sheets: **PENDIENTE**. Las pruebas usan un harness local en memoria. Esta etapa no incluye un entorno de Google aislado autorizado.

## Hallazgos de la interfaz anterior

- Los cinco comandos prioritarios existían sin un flujo completo en Gastos. Se conectaron con su versión y las identidades obtenidas de la sesión. El pago de una factura nueva utiliza el total de la factura y la identidad del pagador vinculado.
- También faltaban la cancelación, revisión y reutilización del reparto en compras ocasionales, y el inicio del acuerdo bilateral para una plantilla anterior. La compra ya registrada conserva su concepto, proveedor, pagador, fecha e importe al revisarla.
- Otorgar pedía préstamos sin indicar origen y el servidor devolvía únicamente solicitudes. El préstamo desaparecía al otorgarse. Ahora la pantalla carga ambos orígenes y permite confirmar el desembolso histórico y consultar sus pagos.
- Las vistas sin reembolsos o correcciones muestran los requisitos para que aparezcan sus acciones.

## Pruebas aisladas

- Chromium a 375 y 1280 px con administrador y tres integrantes simulados. Alta, decisiones, revisión rechazada, cancelación y recuperación del reparto de un servicio, factura de L 600.01 y pago íntegro. Deuda resultante de L 300.00.
- El abono de L 250.00 se reservó y confirmó. Otro abono rechazado liberó su reserva. Una corrección aceptada por las dos partes produjo un crédito de L 50.00. Se devolvieron L 20.00 y se aplicaron L 30.00 a otra compra. El nuevo gasto conservó un saldo de L 70.00.
- Préstamos propuestos, aceptados, rechazados y cancelados en Chromium. Solo el préstamo aceptado produjo L 90.03 de deuda. En préstamos anteriores se registró un desembolso con la sesión administrativa y se comprobó la ficha y el pago visible de L 50.00.
- Las pruebas de integración cubren el rechazo de solicitudes no autorizadas, duplicados, plantillas y acuerdos anteriores, reutilización del reparto, gastos anteriores fijos, variables y netos, y pagos históricos. Se utilizó el backend del repositorio con servicios de Apps Script simulados en memoria.
- No se escribieron operaciones en producción ni en HOME-QA. Las capturas se obtuvieron de la vista previa local con datos ficticios.
