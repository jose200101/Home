# HOME · B12 Rendimiento y estabilidad

Base v60, `3e4285e1c53ad10d1e65abb4303f184eda5ed999`. Candidato funcional `3441c831467a437cc290463c1599698e2cd01804`. PR #20 en borrador. [Mediciones](evidence/b12/metricas.json).

## B12.1 · Desplazamiento

En la base, el encabezado y su botón de cierre estaban dentro del área desplazable, con alturas máximas independientes para el diálogo y su contenido. En la prueba táctil regresaron fuera del área visible a 780, 435 y 340 px de altura. Durante una reducción, además, una medición conservó temporalmente 756 px de altura con solo 435 px de viewport. La prueba de laboratorio sí pudo alcanzar el botón inferior en la base. El bloqueo completo reportado en el celular queda como una reproducción pendiente.

El diálogo moderno usa un encabezado fijo y un solo cuerpo desplazable. A 600 px o menos ocupa el área visible, incluidos los márgenes seguros. Las acciones quedan al final del contenido, para no consumir permanentemente el espacio del teclado. Los modales Bootstrap mantienen un solo desplazamiento vertical exterior en móvil. La altura dinámica combina CSS y `visualViewport`. Las actualizaciones se agrupan en un frame y evitan reflujo por zoom.

- Chromium táctil, ancho 375 px y alturas 780, 435 y 340 px. Después del desplazamiento, se conservaron visibles el encabezado, el cierre y las acciones al alcanzar el final.
- En el iframe de Apps Script, el área visible interna se redujo a 360 px. «Revisar datos» quedó dentro de la pantalla a 342 px y el contenido se desplazó 912 px. Cambiar a oscuro conservó el borrador y el cierre no guardó el formulario.
- Gastos Fijos y Variables se abrieron, desplazaron y cerraron a 375 × 430 px con un único contenedor vertical y retirada del fondo del modal.
- La reducción y restauración del área visible simulan la geometría del teclado. La interacción con un teclado físico y Safari quedan sin verificar.

[Antes a 340 px](evidence/b12/antes-compra-340.png) · [Después a 340 px](evidence/b12/despues-compra-340.png) · [Iframe real](evidence/b12/real-scroll-movil.png)

## B12.2 · Carga en Chromium

A es la base con React Development y Babel. B usa React Production fijado, JSX precompilado con esbuild, CSS minificado y el historial bajo demanda. El build de B contiene 51 archivos y se probó con el manifiesto privado. Las mediciones se hicieron con CPU a 4× de ralentización y viewport móvil de 375 px. Cada par es un recorrido independiente con la misma cantidad de eventos ficticios. La métrica de primera interacción mide desde navegación hasta el campo de usuario visible, y la de historial incluye la navegación, RPC de B y primer render completo de la vista.

| Eventos | Primera interacción A → B | Entrada a historial A → B | Heap observado A → B |
| ---: | ---: | ---: | ---: |
| 100 | 14,911 → 1,116 ms (−92.5 %) | 489 → 529 ms (+8.2 %) | 29.5 → 7.1 MB |
| 1,000 | 14,397 → 1,160 ms (−91.9 %) | 2,452 → 593 ms (−75.8 %) | 31.6 → 6.5 MB |
| 5,000 | 15,007 → 3,423 ms (−77.2 %) | 10,621 → 1,111 ms (−89.5 %) | 96.3 → 12.0 MB |
| 10,000 | 15,923 → 1,185 ms (−92.6 %) | 22,730 → 1,111 ms (−95.1 %) | 136.2 → 16.9 MB |

- JavaScript decodificado, incluidos scripts inline y dependencias cargadas, bajó de 5.81 MB a 0.61 MB (−89.5 %). A 10,000 eventos, la mayor tarea larga pasó de 18,811 a 201 ms y su cantidad bajó de 14 a 7.
- La escritura en la compra a 10,000 eventos pasó de 67 a 66 ms por interacción medida, incluidos dos frames. El desplazamiento local rondó 60 FPS en ambos candidatos. El beneficio medido del scroll es la accesibilidad de los controles y la desaparición de la compilación en el hilo principal.
- A 10,000 eventos el historial pasó de 9,992 tarjetas simultáneas a 40. Los filtros se agrupan antes de consultar y las respuestas tardías de filtros anteriores se descartan. El resumen conserva el cálculo memoizado existente. No se añadió memoización de todos los componentes ni carga diferida de Bootstrap, pues el trabajo dominante medido fue compilar en el navegador y renderizar el historial completo.
- Inicio mantuvo una llamada de login en el escenario. Abrir Historial agrega una lectura por página. Con 10,000 eventos esa página pesó 12 KB en Chromium. El login continúa enviando el estado completo en el flujo existente para conservar su contrato, con 6.38 MB medidos en ese caso extremo.

## B12.3 · Million.js

El prototipo explícito no mejoró el tiempo visible de actualización y añadió 12.6 % de JavaScript. [Evaluación B contra C](B12-MILLION.md).

## B12.4 y B12.5 · Google Apps Script y Google Sheets

Cinco muestras independientes por volumen y variante. Software probado en las versiones privadas aisladas A=14 y B=15, con una hoja ficticia por volumen en un libro independiente y de propietario único. El receptor remoto empleó Apps Script real, lectura de Sheets y reconstrucción completa. RPC incluye red, ejecución y redirección de Apps Script. En cinco muestras p95 coincide con el máximo observado y es orientativo.

| Eventos | Lectura Sheets p50 A → B | Reconstrucción p50 A → B | Servidor total p50 A → B | RPC p50 A → B | RPC p95 A → B |
| ---: | ---: | ---: | ---: | ---: | ---: |
| 100 | 314 → 139 ms | 3 → 2 ms | 322 → 144 ms (−55.3 %) | 2,114 → 2,303 ms | 2,635 → 2,476 ms |
| 1,000 | 271 → 166 ms | 34 → 7 ms | 356 → 256 ms (−28.1 %) | 2,501 → 1,854 ms | 2,808 → 2,244 ms |
| 5,000 | 444 → 366 ms | 1,197 → 26 ms | 1,739 → 434 ms (−75.0 %) | 3,644 → 2,534 ms | 12,646 → 3,121 ms |
| 10,000 | 733 → 482 ms | 6,716 → 54 ms | 7,651 → 678 ms (−91.1 %) | 10,012 → 2,892 ms | 10,228 → 3,042 ms |

El replay de cada pago al proveedor recorría todas las obligaciones y buscaba linealmente la factura. Los índices por ID y el recorrido limitado al reparto de esa factura eliminaron ese coste. Se indexaron acuerdos y recursos, se evitó duplicar la elegibilidad y se reutilizó la hoja abierta al escribir. La lectura se limita a las cinco columnas del registro. La proyección compacta evita reconstruir y serializar actividad en las lecturas y escrituras de las vistas que no muestran historial. En 10,000 eventos, el estado compacto pasó de 8.04 a 4.63 millones de caracteres. El historial aplica permisos antes de filtrar y paginar.

151/151 pruebas, con las 149 originales y dos regresiones nuevas, además de build y smoke.

Se conservan la validación del actor, el replay de los datos vigentes, los bloqueos y las comprobaciones de idempotencia. La huella de facturas, obligaciones y su plan coincidió en cada muestra de los cuatro volúmenes. Una proyección persistente o caché requeriría invalidar correctamente cambios concurrentes y preservar anulaciones históricas. Los índices fueron suficientes para obtener la mejora medida sin introducir ese riesgo. El historial devuelve una página, mientras que Sheets sigue leyendo las filas necesarias para reconstruir el estado íntegro.

Los despliegues temporales se retiraron. El entorno aislado original conserva su versión 7, sus siete pestañas y sus 58 eventos. Producción y HOME-QA quedaron intactos.
