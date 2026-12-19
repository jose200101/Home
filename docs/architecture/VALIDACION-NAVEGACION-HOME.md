# Navegación de HOME y revisión bajo demanda

Base comparada: `5e1620080b499c4c325e18315dc7874bc59ebb11`, PR #22.

## Organización

| Navegación principal | Contenido |
| --- | --- |
| Inicio | Saldos, actividad y acciones rápidas. |
| Gastos | Compras ocasionales, servicios y facturas en vistas independientes. Las plantillas de reparto directo se despliegan dentro de Facturas. |
| Cuentas | Préstamos, deudas y correcciones, abonos y créditos. |
| Pendientes | Recibidos, enviados o en espera, todo el hogar y administrativos cuando el perfil tiene acceso. |
| Más | Integrantes, historial, opciones de cuenta y, para administradores, configuración y módulos anteriores. |

La navegación móvil y de escritorio tiene los mismos cinco destinos. El selector de apariencia permanece en la barra superior. La barra también muestra el integrante representado y la opción para salir del modo. Las acciones y advertencias financieras se mantienen en sus vistas correspondientes. Los iconos azules abren ayuda sobre el período y los requisitos para facturar.

## Proyección y confirmación

- La paginación opera sobre la proyección de lectura del registro financiero. Las vistas filtran por permisos y criterios antes de devolver hasta 40 resultados por página. Los saldos y conteos utilizan el conjunto autorizado completo. Las acciones administrativas de responder y retirar una misma propuesta se agrupan bajo una solicitud por integrante.
- Cada módulo recibe solo las referencias de las acciones administrativas asociadas a sus resultados visibles. Las bandejas devuelven contadores y los resultados de la pestaña activa.
- Al abrir una revisión, el servidor vuelve a comprobar el rol y el vínculo y proyecta los importes, participantes, fechas y efectos. Al confirmar, comprueba bajo bloqueo que ese contexto sigue vigente. Si cambió, conserva el motivo escrito y exige una nueva confirmación. Un reintento idéntico después de una respuesta perdida conserva la idempotencia.
- Se conserva la compatibilidad con las consultas anteriores. La optimización reduce las respuestas y el trabajo de renderizado en el cliente. La lectura y reconstrucción del registro financiero siguen usando el mecanismo anterior.

## Comparación de rendimiento

Chromium a 1280 px, entorno local, datos ficticios y el mismo integrante representado. Se midieron ocho aperturas por vista y revisión, tras una apertura inicial de calentamiento. Las cifras de apertura se toman desde el clic hasta el segundo cuadro de renderizado. El tiempo de renderizado mide el intervalo desde el fin de la respuesta RPC hasta que aparece el encabezado del destino en el DOM. Los bytes son los del cuerpo JSON.

| Vista | Respuesta | Apertura mediana | Renderizado mediano | Nodos del contenido |
| --- | ---: | ---: | ---: | ---: |
| Gastos → vista inicial de Compras | 62 905 → 3 880 B (−93,8 %) | 31,4 → 35,9 ms | 4,7 → 2,1 ms | 649 → 93 |
| Pendientes administrativos | 44 395 → 22 376 B (−49,6 %) | 39,0 → 24,2 ms | 5,5 → 2,6 ms | 446 → 352 |

La mediana de la RPC local fue de 4,2 a 3,5 ms en Gastos y de 4,1 a 3,6 ms en Pendientes. La apertura completa de Gastos subió 4,5 ms en la muestra, pese al menor cuerpo de respuesta y al menor tiempo de renderizado. La comparación corresponde al primer destino, que ahora es una vista dedicada. Estas cifras no incluyen la latencia de Google Apps Script ni el acceso real a Sheets.

## Validación

- 176/176 pruebas. Se conservan las 171 anteriores y se agregan cinco regresiones sobre rutas, permisos, separación de proyecciones, paginación, reparto al centavo y cambio de saldo durante la revisión.
- Build de 58 archivos, smoke y política de despliegue privado aprobados.
- Chromium a 375 y 1280 px. Doce combinaciones con Admin, Super Admin e integrante en claro y oscuro. Se recorrieron las vistas actuales, Más y los módulos anteriores habilitados por rol. Se verificaron el conteo administrativo, la segunda página, la carga del detalle bajo demanda, el selector único y la salida del modo representado.
- Se guardaron con datos ficticios decisiones de servicios, compras, préstamos, abonos, correcciones, aplicaciones y devoluciones de crédito. La suite verificó que un abono confirmado mientras otro se revisa obliga a revisar el saldo nuevo y que el reintento de la decisión confirmada no duplica el movimiento.
- Capturas comparativas de Gastos en móvil y Pendientes administrativos en escritorio, además de capturas de la revisión financiera.

La validación se realizó sobre la vista previa local. No se desplegó la versión ni se accedió a producción o a HOME-QA. El PR sigue en borrador.
