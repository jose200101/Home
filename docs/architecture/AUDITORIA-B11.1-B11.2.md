# HOME · Validación de Mis pendientes y del historial

PR #19. Candidato funcional `d414b6225a078f6872f23eecc906b569483263d3`. Validación del 15 de diciembre de 2026.

## Matriz

| Comprobación | Entorno | Resultado |
| --- | --- | --- |
| Compra, acuerdo recurrente, préstamo, corrección y devolución abren el formulario existente del integrante | Apps Script aislado, Chromium a 375 px, oscuro | PASS |
| Abono y aplicación de crédito abren el formulario existente del administrador cuando es parte de la operación | Apps Script aislado, Chromium a 1280 px, claro | PASS |
| Los pendientes generales se muestran al administrador sin acciones de terceros. Una solicitud enviada aparece en «Esperando respuesta de otros» | Apps Script aislado, dos perfiles | PASS |
| Los pendientes siguen visibles con un período financiero anterior. El historial administrativo permite seleccionar un integrante | Apps Script aislado, integrante y administrador | PASS |
| Los filtros por tipo y estado muestran el préstamo rechazado | Apps Script aislado, administrador | PASS |
| El orden va de la solicitud más antigua a la más reciente, con las fechas ausentes al final | Regresión automatizada | PASS |
| El rechazo en una segunda sesión gana frente a la aceptación obsoleta. La bandeja retira el préstamo, actualiza el contador y muestra un aviso | Apps Script aislado, dos sesiones independientes | PASS |
| Criterio inicial de actividad. Un movimiento efectivo en noviembre y registrado en diciembre aparece en noviembre solo al usar la fecha efectiva | Apps Script aislado, integrante | PASS |
| Cambio de mes entre registro y decisión, incluido el cambio de día entre UTC y Honduras | Regresión automatizada con eventos ficticios | PASS |
| Una decisión ausente se muestra como «No disponible». Los registros históricos con fecha de registro ausente conservan su valor vacío | Apps Script aislado y regresión automatizada, respectivamente | PASS |
| Privacidad de votos, estado de aceptación y reparto exacto en centavos | Regresión automatizada con tres integrantes | PASS |
| Compatibilidad de la bandeja y del historial en móvil y escritorio con temas claro y oscuro | Chromium local, tres perfiles, 12 combinaciones | PASS |

La compilación, smoke y política de despliegue pasaron. Las 145 pruebas previas y las cuatro regresiones nuevas sumaron 149 PASS.

La revisión inicial detectó encabezados duplicados en ambas vistas. El candidato validado expone un encabezado principal único en cada vista.

## Integridad financiera

HOME-CONCURRENCY-TEST ejecutó el candidato en la versión privada 11, con 50 archivos coincidentes con la compilación y acceso `MYSELF`. Los dos respaldos de Sheets conservaron las siete pestañas, sus seis pestañas ajenas a HOME_EVENTOS y las 50 filas previas. Se agregaron ocho eventos ficticios y quedaron 58 en total. Los once registros de obligación conservaron principal, importe pagado y saldo pendiente. Las dos propuestas de crédito reservaron L 20.00 en conjunto. El reintento del préstamo resuelto por la otra sesión no produjo evento ni obligación adicional.

La prueba de concurrencia utilizó dos sesiones autenticadas del mismo integrante ficticio en Chromium. Safari físico quedó diferido. No hubo cambios en producción ni en HOME-QA.

## Evidencias

- [Bandeja del integrante y revisión de la compra](evidence/b11-pendientes/revision-compra-movil.png)
- [Actualización desde dos sesiones](evidence/b11-pendientes/actualizacion-dos-sesiones.png)
- [Comparación de los respaldos](evidence/b11-pendientes/integridad.json)
- [Bandeja administrativa en escritorio](evidence/b11-pendientes/pendientes-admin.png)
- [Historial filtrado por fecha efectiva en móvil](evidence/b11-pendientes/historial-fechas-movil.png)
- [Préstamo rechazado en el historial de escritorio](evidence/b11-pendientes/historial-rechazo-escritorio.png)
- [Resultados de Apps Script y retirada del despliegue temporal](evidence/b11-pendientes/resultados-aislado.json)
