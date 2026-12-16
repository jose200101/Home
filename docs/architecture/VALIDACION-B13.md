# HOME · Validación de B13

Base v62, `b71d6f7b17cde714b1c3142ff5a742f08d832b75`. PR #22 en borrador. Producción y HOME-QA quedaron intactas.

| Bloque | Validación | Resultado |
| --- | --- | --- |
| Tema | Un selector en la barra superior, tema oscuro en Chromium y ausencia de selectores duplicados al abrir el modal. | PASS |
| Formularios | Compra moderna y gasto fijo histórico. Cancelar, Escape, conservar el borrador, descartar y cerrar un formulario intacto. Tras guardar la decisión de representación no apareció un aviso de descarte. | PASS |
| Envío incierto | Aviso específico, con explicación de que el movimiento podría estar registrado. Se mantiene el mismo identificador en los flujos con reintento idempotente. | PASS |
| Sugerencias | Una consulta al enfocar y escribir, valores disponibles sin repetición por pulsación y privacidad probada con un tercero. Los módulos históricos solo consultan su fuente autorizada. | PASS |
| Representación | Compras, servicios, préstamos, abonos, correcciones, aplicaciones y devoluciones. Se comprobaron las proyecciones, el registro append-only, el reintento y los saldos en la suite. | PASS |
| Roles y trazabilidad | Chromium con Super Admin, Admin e integrante. El integrante carece de la acción administrativa. La autoría se comprobó en Historial y desde el detalle directo del servicio. | PASS |
| Móvil | Chromium a 375 px, gesto táctil con desplazamiento de 322 px y campo enfocado visible al reducir el área disponible de 600 a 350 px. Escritorio a 1280 px. | PASS |
| Regresión | 165 pruebas, build de 58 archivos, política de manifiesto y smoke. | PASS |

## Reglas de trazabilidad verificadas

El evento de decisión registra la cuenta que ejecutó la acción, su rol de ese momento, el integrante sujeto a la decisión, la modalidad, la fecha y hora, la decisión y el motivo suministrado. Cada respuesta ocupa su propio evento. La autorización y la ausencia de vínculo se validan dentro del bloqueo. Las operaciones anteriores conservan sus eventos, y el detalle muestra «No disponible» cuando falta el metadato. El historial de una persona puede recuperar su propia decisión después de vincularla. Los terceros no reciben la autoría ajena.

El historial del formulario usa los datos aprobados por la proyección de permisos. La aplicación no ofrece una operación para editar una autoría ya registrada. Los cambios de fecha, nombre, rol o vínculo posteriores no actualizan la autoría histórica. La confirmación de retroceso o recarga que abandona la página depende del diálogo nativo que permita el navegador.

## Apps Script y Sheets aislados

La prueba se ejecutó en una versión temporal v28 con acceso MYSELF, usando los 58 archivos compilados, un verificador privado y una conexión a pestañas ficticias independientes del entorno aislado. En el caso de un servicio recurrente, una respuesta personal y otra representada quedaron con autoría individual. De cinco peticiones concurrentes de la misma representación, se registró una decisión y cuatro se reconocieron como reintentos. Un integrante vinculado quedó excluido de la representación, y una cuenta de integrante no pudo representar a terceros ni consultar la autoría ajena.

Se retiró la implementación de prueba. La versión v7 y el código editable del entorno aislado se verificaron nuevamente. La integración de Apps Script cubrió el escenario concurrente de servicio recurrente. Las siete operaciones se cubrieron en la suite automatizada. El teclado se emuló en Chromium y la prueba en un teléfono físico queda pendiente.

**GO técnico para revisión del PR.** La publicación requiere una decisión separada.
