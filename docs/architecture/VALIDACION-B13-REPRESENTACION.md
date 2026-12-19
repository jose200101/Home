# Validación del modo de representación administrativa

El modo se inicia en Integrantes → Gestionar en su representación. Admin y Super Admin conservan su sesión y ven el nombre del integrante en la barra superior y en los diálogos. Al salir, vuelven a Integrantes. La bandeja del modo se llama Pendientes administrativos y se distingue de Mis pendientes.

## Operaciones disponibles

| Flujo | Acciones en representación | Comprobación |
| --- | --- | --- |
| Compras ocasionales | Proponer o reenviar una compra pagada por el integrante, retirar la propuesta propia y responder como participante. | PASS. Chromium guardó una respuesta y el otro participante siguió pendiente. La suite comprobó propuesta, cancelación, permisos del pagador y reparto. |
| Servicios recurrentes | Proponer o revisar el reparto, responder como participante, cancelar la propuesta y registrar factura o pago al proveedor cuando corresponda. | PASS. Chromium abrió la revisión desde Gastos. La suite comprobó facturación tras el acuerdo y registro del pago. Apps Script comprobó concurrencia real de una decisión. |
| Préstamos | Registrar como acreedor, cancelar la solicitud propia o responder como deudor. | PASS. Chromium abrió una solicitud entrante y registró y canceló una solicitud saliente. Apps Script comprobó el alta representada y la suite comprobó la aceptación, la cancelación y una sola obligación. |
| Abonos | Declarar desde la obligación del deudor y confirmar o rechazar desde la cuenta receptora. | PASS. Chromium confirmó un abono. La suite comprobó reserva, confirmación e idempotencia. |
| Correcciones | Proponer sobre una obligación del integrante y decidir individualmente como parte. | PASS. Chromium mostró el importe propuesto y registró un rechazo. La suite comprobó que la primera aceptación mantiene la propuesta pendiente. |
| Aplicaciones de crédito | Proponer si existe saldo disponible y responder como contraparte. | PASS. Chromium confirmó una aplicación desde Créditos. La suite verificó la actualización de los dos saldos. |
| Devoluciones de crédito | Declarar como quien devuelve y responder como receptor. | PASS. Chromium confirmó una devolución desde Créditos. La suite comprobó reservas y consumo del crédito. |

## Seguridad y trazabilidad

- El modo limita las lecturas a los registros visibles del integrante y permite actuar solo como parte autorizada. El registro conserva el ID y rol históricos de la cuenta administradora, el integrante, la operación, la decisión, el motivo y la fecha. Cada voto colectivo se guarda por separado.
- Cada escritura vuelve a comprobar el permiso administrativo y el vínculo dentro del bloqueo del registro. Si el integrante pasa a tener una cuenta, se bloquean la vista representada y los reintentos. La cuenta vinculada puede consultar la autoría de sus operaciones anteriores.
- Las decisiones conservan la revisión de importes, participantes y consecuencias de B13-FIX-01. Cambiar la decisión o el contexto de revisión exige volver a confirmar. Los reintentos conservan el identificador y el contenido.
- La gestión de servicios sigue siendo administrativa. En el modo representado, la edición del reparto y la facturación se circunscriben a servicios en los que participa el integrante. Registrar un pago sigue exigiendo que el miembro haya pagado al proveedor.

## Evidencias y alcance

- **171/171** pruebas, build de **58 archivos**, smoke, política de despliegue privado y revisión del diff.
- **Chromium a 1280 y 375 px** con Admin, Super Admin y miembro vinculado. Se comprobó el acceso desde cada módulo, la salida del modo, el tema global único y la conservación del borrador en móvil. Sin excepciones JavaScript en los recorridos. El servidor local de vista previa carece de favicon.
- **Apps Script y Sheets reales**, versión temporal privada **30**, con datos exclusivamente ficticios. Se compararon 58 archivos compilados más un verificador temporal. Cinco solicitudes simultáneas con el mismo ID produjeron un evento y cuatro reintentos reconocidos. Se comprobó el rechazo de terceros y de miembros vinculados, el cambio de vínculo con el modo abierto y la separación de autorías. Se retiró el despliegue temporal y se verificaron el proyecto editable y la versión privada de referencia.
- La prueba real de concurrencia cubrió una respuesta a un servicio recurrente. El resto de tipos se verificó en la suite y con recorridos focalizados en Chromium. Queda pendiente un recorrido táctil en un teléfono físico.

El PR permanece en borrador. Producción y HOME-QA quedaron fuera de la validación.
