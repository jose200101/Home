# HOME · B12.6 Acceso a datos y rendimiento

Base productiva v61, `555b9e21a6b307585cc39c9ff4b5baada563d92a`. Candidato funcional `5f9c9c2160edd968729f1813e9048b7cca9a650e`. PR #21 en borrador.

## Inicio y seguridad

HOME solicita la proyección de resumen al iniciar sesión o recuperar la sesión. La respuesta contiene totales, contador personal y las listas breves de Inicio. El servidor calcula esos resultados con el mismo modelo compartido por React y el backend. El primer módulo financiero que requiere detalle solicita el estado compacto. Esta descarga sigue siendo grande con 10,000 eventos. En Historial, los movimientos siguen saliendo del servidor en páginas de 40. El flujo de inicio anterior se conserva para clientes que no solicitan el resumen.

La autenticación toma una instantánea de la hoja y recorre una clave normalizada. Materializa solo la coincidencia única y descarta duplicados. Seleccioné una lectura de Sheets por búsqueda, sin caché de ubicación. En un inicio válido hay una segunda lectura bajo bloqueo después de bcrypt para detectar cambios de cuenta o credenciales ocurridos durante la verificación. Se conservan bcrypt de coste 10, el mismo error genérico y bcrypt ficticio para cuentas desconocidas, inválidas o inactivas. Las consultas de sesión comprueban el ID único, su estado y la revisión de credenciales frescos. Ningún índice nuevo almacena contraseñas o hashes.

## Comparación de búsquedas

A 10,000 filas, 25 muestras del harness local. La búsqueda que construía toda la lista pasó de **19.94 a 2.05 ms p50**. Google Sheets conserva el coste de transferir la instantánea. El muestreo directo en Sheets alternó las tres estrategias sobre la misma hoja y tomó 15 muestras por volumen.

| Filas | Lectura y búsqueda anterior (p50) | Lectura y búsqueda candidata (p50) | TextFinder exacto y fila coincidente (p50) |
| ---: | ---: | ---: | ---: |
| 100 | 144 ms | 159 ms | 96 ms |
| 1,000 | 125 ms | 141 ms | 92 ms |
| 5,000 | 522 ms | 454 ms | 109 ms |
| 10,000 | 778 ms | 701 ms | 128 ms |

TextFinder se midió con claves ASCII exactas de prueba. Las cuentas existentes se comparan con `trim().toLowerCase()`. Una búsqueda de Sheets por coincidencia exacta no equivale a esa normalización ni proporciona una instantánea conjunta al hidratar la fila. Se dejó fuera de autenticación. Construir un Hash Map cuesta O(U) tiempo y espacio, con consultas O(1) amortizadas. Ordenar para búsqueda binaria cuesta O(U log U) y buscar O(log U). Ambos resultan útiles si se repiten consultas sobre el mismo conjunto estable. Cada autenticación parte de una consulta única sobre datos actuales. Un índice persistente o una caché de localización exigiría revalidar tanto las filas modificadas fuera de HOME como los duplicados. Ninguna de esas estructuras se incorporó. [Referencia de TextFinder](https://developers.google.com/apps-script/reference/spreadsheet/text-finder).

## Matriz por módulo

Medianas locales a 10,000 registros, 15 muestras tras cuatro iteraciones de calentamiento. Los JSON incluyen los cuatro tamaños y p95. El heap transitorio es la mediana del aumento observado tras una llamada en tres muestras con GC previo. Incluye objetos temporales del runtime, por lo que no representa memoria retenida ni demuestra una fuga. Todos los resultados de los escenarios locales coincidieron por huella.

| Módulo | Cambio | Complejidad | p50 A → B (ms) | Mejora | Heap transitorio A → B (KiB) |
| --- | --- | --- | ---: | ---: | ---: |
| Usuarios | Listado administrativo lineal, con filtro y orden. Conservado. | O(U + k log k) | 20.15 → 22.59 | -12.1 % | 7010 → 6928 |
| Personas | El formulario de edición reutiliza los encabezados y la fila leídos bajo bloqueo. | O(P), menos lecturas al escribir | 36.25 → 34.52 | +4.8 % | 6900 → 6900 |
| Gastos fijos | Map por gasto y filtros antes de calcular aportes. Una consulta por ID hidrata solo sus detalles. | O(G + D), menos objetos | 37.68 → 9.67 | +74.3 % | 8315 → 4046 |
| Gastos variables | Map por gasto y filtros antes de ordenar y sumar pagos. | O(G + D + Σ p log p), solo grupos visibles | 36.71 → 9.66 | +73.7 % | 8551 → 4063 |
| Gastos netos | Tres pasadas de fijos y cuatro de variables → una por cada conjunto. | O(F + V) | 26.05 → 21.15 | +18.8 % | 23 → 423 |
| Compras ocasionales | Índice de acuerdos ya presente. Se conserva la búsqueda de una versión por compra. | O(C + versiones) | 2.10 → 2.04 | +2.6 % | 3996 → 3996 |
| Servicios recurrentes | Map de plantillas y Set de integrantes activos en las verificaciones repetidas. | O(S × T) → O(S + T), más versiones | 279.71 → 4.76 | +98.3 % | 4811 → 6847 |
| Préstamos | Visibilidad moderna sin cambios. Histórico ordena pagos solo para préstamos retenidos y reutiliza la lectura de idempotencia. | O(L + P + Σ p log p), menos ordenamientos y una lectura | 1.01 → 1.22 | -21.0 % | 1947 → 1947 |
| Abonos | Visibilidad lineal. En React, Map de obligaciones reemplaza búsqueda por cada abono y se memoriza la vista. | O(A × O) → O(A + O) en React | 4.99 → 4.85 | +2.8 % | 5132 → 5126 |
| Facturas | Índices de recursos, pagos y repartos de B12. Se omite generar permisos de pago al proyectar Inicio. | O(F + repartos), trabajo omitido en Inicio | 10.89 → 9.42 | +13.5 % | 13258 → 13151 |
| Créditos | Índice por acreedor y deudor para obligaciones elegibles. Inicio no construye destinos. | O(C × O) → O(C + O + destinos) | 2691.90 → 11.14 | +99.6 % | 5900 → 5436 |
| Correcciones | Decisiones lineales y oferta omitida en Inicio. Se conservan las ofertas y restricciones en el módulo. | O(R + O) | 1.02 → 0.96 | +5.5 % | 2504 → 2504 |
| Pendientes | Reutiliza el índice de plantillas y el resumen solo transporta el contador personal. | O(S × T + k log k) → O(S + T + k log k) | 387.32 → 158.23 | +59.1 % | 13638 → 14412 |
| Historial | Map por versión para los metadatos de cada acto. Filtrado y página de 40 conservados. | O(E + versiones), menor coste en acuerdos multiversión | 84.85 → 83.04 | +2.1 % | 12771 → 12873 |
| Resumen | Selección acotada de cinco vencimientos y seis movimientos, con el desempate anterior. | O(N log N) → O(N × k), espacio de listas O(k) | 64.56 → 52.80 | +18.2 % | 7500 → 7915 |

Los tiempos de Usuarios corresponden al listado administrativo. Los de Préstamos y Abonos corresponden a la proyección moderna, mientras que los cambios de historial de pagos y de listas React se describen por separado. Diferencias pequeñas en rutas lineales sin cambios, por ejemplo el listado de usuarios y la visibilidad de préstamos, se reportan como resultados observados. Los índices y la agrupación intercambian memoria por tiempo en servicios y pendientes.

## Sesiones y alcance de la validación

La versión 22 con 52 archivos se probó en HOME-CONCURRENCY-TEST con acceso privado. En navegador real se verificó el resumen y Mis pendientes con administrador a 1280 px e integrante a 375 px, sin exponer la vista administrativa al integrante. El formulario anterior de reparto mostró sus siete participantes. La verificación no generó movimientos financieros. En Chromium local se abrió la segunda página del historial con ambos perfiles y se verificó una sola llamada inicial al servidor.

En la comparación local con CPU a 4× de ralentización, 10,000 eventos y cinco muestras por variante, el login del integrante pasó de 6,379,382 a 2,402 bytes. Su mediana hasta mostrar el resumen pasó de 742 a 459 ms. Abrir un módulo detallado aún requiere el estado compacto inicial. Para ese mismo volumen, la primera hidratación detallada de administrador tuvo 4.77 MB en el navegador. El historial entregó páginas de aproximadamente 12–14 KB.

La lectura con cardinalidades artificiales de usuarios evidencia el costo de la segunda lectura bajo bloqueo para logins válidos. Se conserva esta revalidación de seguridad. La caché previa de consultas históricas de Gastos Netos mantiene su alcance existente de lectura. No incorporé una caché de cuentas, permisos, saldos ni proyecciones para autorizar escrituras.

154 pruebas PASS, incluidas las 151 previas, más build y smoke. Se verificó igualdad financiera en cada muestra del benchmark. Se conservaron las siete pestañas y los 58 eventos del entorno aislado original. Solo se usaron copias y cuentas ficticias en los ensayos, sin publicar cambios en producción ni HOME-QA.

## Inicio de sesión en Apps Script y Sheets reales

Ocho muestras por variante y volumen. Se alternó el orden A/B. Todos los tiempos se expresan en milisegundos. El p95 de ocho muestras coincide con el máximo observado y es orientativo. La localización total incluye lectura y es la suma de ambas búsquedas para el login válido del candidato. El RPC del verificador transporta métricas y no el cuerpo completo de login. El tamaño medido corresponde al cuerpo completo que produciría el login. La prueba de Chromium anterior sí recibió la respuesta completa desde la vista previa.

| Registros | Lectura de usuarios p50 | Localización total p50 | bcrypt p50 | Emisión p50 | Estado financiero p50 | Login servidor p50 | RPC p50 / p95 | Respuesta login |
| ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: |
| 100 | 350 → 522 | 435 → 568 | 144 → 136 | 71 → 66 | 185 → 160 | 1,137 → 1,337 | 2,978 / 4,537 → 3,294 / 5,438 | 78,704 → 2,529 B |
| 1,000 | 384 → 527 | 401 → 616 | 156 → 116 | 80 → 88 | 217 → 224 | 1,428 → 1,738 | 3,522 / 4,119 → 3,896 / 5,370 | 795,989 → 2,545 B |
| 5,000 | 486 → 1,120 | 548 → 1,256 | 150 → 140 | 92 → 121 | 628 → 492 | 1,793 → 3,145 | 4,024 / 5,748 → 5,376 / 7,233 | 4,013,474 → 2,558 B |
| 10,000 | 681 → 1,636 | 728 → 1,712 | 116 → 134 | 87 → 70 | 803 → 835 | 2,140 → 3,467 | 5,168 / 6,383 → 5,780 / 7,393 | 8,040,974 → 2,558 B |

[Mediciones completas](evidence/b126/metricas.json) · [Inicio de administrador](evidence/b126/inicio-admin.png) · [Inicio de integrante](evidence/b126/inicio-ana.png).
