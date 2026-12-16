# HOME · B12.6.1 Acceso a datos

PR #21 en borrador. Candidato anterior `0029b59ff0b231ca8f8448bbb8bbc00c094d8013`. Cambios funcionales `fb3de68` y `ad13a01`.

## Autenticación

El login reutiliza la referencia de la pestaña USUARIOS. Realiza una lectura fresca antes de bcrypt y otra bajo el bloqueo, con validación de usuario, ID único, credencial y vencimiento. La referencia permite evitar una segunda apertura de la hoja. La búsqueda usa la matriz leída, sin copiar todas sus filas, y el reintegro de la cuota de intentos usa el mismo bloqueo que la emisión de sesión. Las dos lecturas de valores siguen siendo deliberadas.

Una lectura selectiva con TextFinder o una caché de filas exigiría validar igualmente duplicados y cambios de posición hechos fuera de HOME. La coincidencia exacta tampoco reproduce por sí sola `trim().toLowerCase()`. Construir un índice completo requiere el mismo acceso a Sheets y O(U) de espacio adicional para una consulta única por lectura. Se conservan el registro de intentos, el mensaje genérico, bcrypt ficticio para cuentas no utilizables y bcrypt de coste 10. [Documentación de TextFinder](https://developers.google.com/apps-script/reference/spreadsheet/text-finder).

## Carga por módulo

| Vista | Datos solicitados |
| --- | --- |
| Inicio | Resumen autorizado y contador personal. |
| Historial | Una página de 40 movimientos, nombres y acción de revisión solo si la sesión puede decidir. |
| Gastos | Facturas paginadas de a 40, acuerdos y operaciones de gastos requeridas por la vista. |
| Préstamos | Préstamos, saldos históricos paginados de a 40, reembolsos y correcciones aplicables. |
| Créditos | Créditos, operaciones y referencias autorizadas a obligaciones vinculadas. |
| Mis pendientes | Operaciones pendientes según la identidad, independientemente del período financiero. |
| Integrantes y Configuración | Datos del hogar y directorio según permisos. |

El servidor aplica visibilidad por rol antes de filtrar y paginar. El cliente comparte solicitudes idénticas en curso e ignora respuestas de una vista anterior. Las escrituras devuelven la misma proyección del módulo utilizado por el formulario.

## Medición en Apps Script y Chromium

Versiones privadas de comparación A v25 y B v26 en HOME-CONCURRENCY-TEST. Ambas se ejecutaron como propietario con `MYSELF` y una hoja independiente de datos ficticios. Se usó una sesión de navegador nueva por muestra, alternando A/B y B/A. El inicio se midió desde el clic en **Ingresar** hasta que el resumen financiero estuvo visible. El módulo se midió desde el clic hasta el primer resultado listo. Se registraron todas las respuestas RPC de esas fases en Chromium y se sumaron sus cuerpos decodificados. Los bytes excluyen cabeceras y compresión de transporte. Con cuatro pares, el p95 descriptivo es la muestra más alta de cada grupo.

| Usuarios | Eventos | Primer módulo | Pares | Login p50 / p95 (ms) | Módulo p50 / p95 (ms) | Bytes del módulo | Reducción | RPC |
| ---: | ---: | --- | ---: | --- | --- | --- | ---: | --- |
| 5 | 100 | Historial | 4 | 4,233 → 3,744 / 6,033 → 4,001 | 5,746 → 6,502 / 10,085 → 12,146 | 69,259 → 15,974 | 76.9 % | 2 → 1 |
| 20 | 1,000 | Historial | 4 | 3,984 → 3,735 / 5,067 → 4,498 | 4,956 → 3,952 / 5,441 → 4,465 | 556,350 → 16,076 | 97.1 % | 2 → 1 |
| 5 | 10,000 | Historial | 4 | 4,538 → 3,986 / 7,075 → 4,537 | 9,420 → 3,942 / 10,594 → 5,006 | 5,475,940 → 16,178 | 99.7 % | 2 → 1 |
| 20 | 10,000 | Historial | 4 | 4,516 → 4,006 / 6,537 → 5,541 | 9,436 → 3,426 / 10,653 → 3,925 | 5,475,940 → 16,178 | 99.7 % | 2 → 1 |
| 100 | 10,000 | Historial | 4 | 4,774 → 4,258 / 6,576 → 4,531 | 8,856 → 3,176 / 9,068 → 3,928 | 5,475,940 → 16,178 | 99.7 % | 2 → 1 |
| 100 | 10,000 | Gastos | 4 | 4,748 → 4,262 / 6,033 → 5,520 | 6,248 → 3,450 / 6,447 → 3,932 | 5,459,906 → 12,154 | 99.8 % | 1 → 1 |

## Regresiones y alcance

- 158 pruebas automatizadas, build de 54 archivos, smoke y política de manifiesto privado.
- Chromium local a 375 y 1280 px con respuestas entregadas fuera de orden. Volver a Gastos mientras su petición seguía en curso reutilizó esa petición. Historial cargó con una solicitud por página.
- Chromium real verificó 48 recorridos comparativos de administrador y un recorrido del integrante a 375 px. El integrante recibió 40 filas de Historial en una llamada de 13,882 bytes. Los totales visibles del resumen coincidieron entre A y B para todas las parejas.
- Se comprobaron los hashes de los eventos antes y después de cada conjunto de recorridos. En la prueba de escritura aislada, cinco peticiones simultáneas con el mismo ID dejaron 1 obligación de L 125.01, 4 reintentos reconocidos y 2 eventos nuevos, solicitud y aceptación. Una tercera cuenta no pudo consultar ni aceptar el préstamo. Se compararon por separado las primeras 100 filas de eventos y las hojas de 1,000 y 10,000 eventos tras esa prueba. El contenido anterior coincidió.
- Los ensayos usaron una conexión temporal a los datos ficticios y un verificador privado. Se cerraron los despliegues temporales y se verificó la recuperación del código editable y del despliegue v7 del entorno aislado. Producción y HOME-QA quedaron intactas.

La reducción de transferencia fue consistente. El caso de 5 usuarios y 100 eventos tuvo una mediana mayor de apertura de Historial, de 5.75 a 6.50 segundos. Con 10,000 eventos las aperturas medidas fueron más rápidas. El tiempo de inicio incluye red, Sheets, bcrypt y renderizado.

El servidor conserva la reconstrucción de eventos desde Sheets. La paginación acota lo enviado al navegador. Los listados de operaciones vigentes de acuerdos y créditos conservan sus acciones completas y todavía crecen con el número de registros autorizados de esos tipos.
