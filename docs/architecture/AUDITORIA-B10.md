# HOME B10 · Auditoría UI/UX y temas

La línea base es v58, commit `9282d4131a6b569e64255c9e9a8a4286e5048f2f`. La auditoría se ejecutó en vistas previas locales con integrantes, operaciones y credenciales ficticios. Se utilizaron los módulos y RPC del repositorio con un adaptador de Sheets en memoria.

## Hallazgos

| Código | Prioridad | Causa observada | Corrección y evidencia |
| --- | --- | --- | --- |
| UX-01 | Alta | La regla móvil aplicaba `display: grid` también a las filas del encabezado de saldos. Las columnas podían comprimirse y partir texto. | Solo las filas del cuerpo se convierten en fichas. El encabezado conserva sus semánticas y la tabla vuelve al formato convencional a partir de 761 px. [Mediciones](evidence/b10/mediciones-chromium.csv) |
| UX-02 | Media | Espaciado uniforme entre secciones con diferente densidad y filas vacías demasiado altas. | Se compactaron paneles, tarjetas, filas y secciones sin solicitudes. La altura de Préstamos, con la misma muestra administrativa, bajó de 4.341 a 4.116 px a 375 px y de 2.463 a 2.238 px a 1280 px. [Antes](evidence/b10/escritorio-antes.png) · [Después](evidence/b10/escritorio-claro.png) |
| UX-03 | Media | El estado vacío de saldos conservaba el encabezado y usaba el mismo mensaje con y sin filtro. | Se explica si faltan cuentas o si el filtro excluyó los resultados, con indicación de cómo ampliar la búsqueda. |
| UX-04 | Media | La bitácora administrativa anteponía identificadores y códigos técnicos a la descripción del movimiento. | Las filas muestran un nombre y una descripción. Las referencias quedan en detalles dentro de la bitácora administrativa. |
| UX-05 | Media | Las secciones, módulos anteriores y acciones de cuenta compartían una lista. | Más agrupa navegación adicional, módulos anteriores y cuenta. La visibilidad sigue derivada del perfil. |
| UX-06 | Media | Había estilos rígidos y controles históricos con etiquetas sin asociación. | Paleta, botones, foco y campos comparten variables. Se añadieron etiquetas a controles históricos. [Modal anterior](evidence/b10/modal-historico.png) |
| UX-07 | Media | Al limpiar un filtro, «Ver todos» dejaba ambiguo cuál de los dos filtros se quitaba. | Cuenta y período tienen etiquetas independientes y «Quitar período» hace explícita la acción. [Antes](evidence/b10/movil-antes.png) · [Después](evidence/b10/movil-claro.png) |
| UX-08 | Alta | Los avisos flotantes podían interceptar clics. La altura del diálogo dependía de la ventana completa y WebKit no siempre enfocaba el botón pulsado. | La navegación reserva las áreas seguras. El aviso intercepta solo su control de cierre. Los diálogos ajustan su altura al viewport visual y los flujos que dependen de él pasan explícitamente el botón de apertura. [Altura reducida](evidence/b10/modal-altura-reducida.png) |
| UX-09 | Media | Los diálogos y tablas anteriores heredaban fondos, bordes y colores ajenos al tema. | Bootstrap y los estilos de HOME consumen la misma paleta. Las tablas que requieren desplazamiento interno pueden enfocarse con teclado. [Escritorio oscuro](evidence/b10/escritorio-oscuro.png) · [Modal anterior](evidence/b10/modal-historico.png) |
| UX-10 | Alta | El indicador de mora de préstamos anteriores heredaba el rojo de Bootstrap. axe-core midió 3,66:1 en claro y 3,65:1 en oscuro. | El indicador usa texto y superficie de alerta de HOME. La inspección automatizada pasó en ambos temas. |

## Temas y accesibilidad

- Claro, Oscuro y Sistema están disponibles desde login, la aplicación y sus diálogos. El tema se resuelve en el encabezado del documento y actualiza `data-bs-theme` para que Bootstrap lo aplique desde el inicio. El cambio conserva el borrador. [Bootstrap 5.3](https://getbootstrap.com/docs/5.3/customize/color-modes/)
- Las pruebas automatizadas cubren persistencia, cambio del sistema, almacenamiento bloqueado, contraste de 18 pares principales y estructura responsive de la tabla. El umbral de texto normal verificado es 4,5:1. [WCAG 2.2, contraste mínimo](https://www.w3.org/WAI/WCAG22/Understanding/contrast-minimum.html)
- Treinta y ocho combinaciones de vista, tema y perfil pasaron las reglas automatizadas seleccionadas de axe-core 4.10.3. Incluyen login, las vistas modernas, las siete vistas anteriores y el diálogo de Personas. La comprobación automatizada tiene cobertura parcial de WCAG.
- Chromium y WebKit con emulación de iPhone comprobaron persistencia, cambio de preferencia del sistema, borradores, Escape, retorno del foco y movimiento reducido. A 393 × 420 px simulados, el diálogo de compra midió hasta 408 px desde el borde superior y el contenido se pudo desplazar internamente.

## Matriz de Chromium

Cada celda indica los recorridos de administrador e integrante. Se verificaron pantallas modernas, menú Más y las siete vistas anteriores accesibles al administrador. La matriz incluye apertura de un formulario por perfil a 320 y 375 px. Todas las celdas pasaron sin desbordamiento horizontal del documento ni excepciones JavaScript.

| Ancho | Base clara | Candidato claro | Candidato oscuro |
| ---: | --- | --- | --- |
| 320 px | 16 + 8 | 16 + 8 | 16 + 8 |
| 375 px | 16 + 8 | 16 + 8 | 16 + 8 |
| 393 px | 15 + 7 | 15 + 7 | 15 + 7 |
| 430 px | 15 + 7 | 15 + 7 | 15 + 7 |
| 768 px | 15 + 7 | 15 + 7 | 15 + 7 |
| 1024 px | 15 + 7 | 15 + 7 | 15 + 7 |
| 1280 px | 15 + 7 | 15 + 7 | 15 + 7 |
| 1920 px | 15 + 7 | 15 + 7 | 15 + 7 |
| **Total** | **180** | **180** | **180** |

[Mediciones por pantalla](evidence/b10/mediciones-chromium.csv) · [Móvil oscuro](evidence/b10/movil-oscuro.png) · [Escritorio oscuro](evidence/b10/escritorio-oscuro.png)

## Regresión y límites

- `npm test` pasó 144/144, incluidas las 141 pruebas existentes. También pasaron `npm run smoke`, `npm run build` con 47 archivos y `npm run check:deployment`.
- Los recorridos anteriores de Fijos, Variables y Netos pasaron a 375 y 1280 px. El gasto fijo quedó liquidado, el abono de L 15.00 dejó L 85.00 pendientes en el gasto variable y Netos mostró el movimiento correspondiente.
- Una compra ficticia de L 6.300,00 en modo oscuro pasó la validación de importes, conservó el borrador al corregir un monto y se reintentó con el mismo comando tras simular una respuesta perdida. El reintento conservó exactamente una compra. Tras la aceptación del integrante se registró una sola obligación por L 6.300,00. El recorrido mostró los cinco tipos de aviso y verificó el aviso de error dentro del diálogo. [Aviso en móvil](evidence/b10/modal-error-oscuro.png) · [Aceptación en escritorio](evidence/b10/compra-aprobada-oscuro.png)
- Queda pendiente la prueba con Safari y teclado virtual en un iPhone físico. La emulación de WebKit cubrió un viewport reducido. La validación posterior en el contenedor real se describe abajo.
- El único cambio de servidor añade `viewport-fit=cover` al HTML. La matriz anterior usó la vista previa local. La prueba posterior usó exclusivamente HOME-CONCURRENCY-TEST.

## Cierre en el contenedor real de Apps Script

La versión privada 7 sirvió los 47 archivos del candidato `0c556467ef7ee85ae900a1fb3103bc66d6ff0115`. Los temas se conservaron al recargar en el iframe. También pasaron el borrador en el diálogo, el aviso en su capa superior, el retorno de foco, los permisos de los dos perfiles y el escenario de compra ficticia de L 100.01.

### Destello de carga

La secuencia de recarga muestra primero la página blanca del contenedor de Google con su aviso visible. En ese cuadro todavía falta el contenido de HOME. El siguiente cuadro observado del documento de HOME ya tiene fondo oscuro y precede al formulario de ingreso. El destello corresponde a la espera en la envoltura de Apps Script. En la captura no se observó una pintura blanca de la interfaz de HOME. [Contenedor previo al arranque](evidence/b10/apps-script-antes-del-iframe.png) · [Primera pintura oscura del contenido](evidence/b10/apps-script-primera-pintura.png)

### Opciones oficiales

La API revisada no documenta una opción compatible para pintar el documento exterior o ajustar el ancho de su aviso. `HtmlService` usa el sandbox `IFRAME`. `addMetaTag` permite `viewport`, que HOME ya envía, y su lista no incluye `theme-color` ni `color-scheme`. `setWidth`, `setHeight` y `google.script.host` se aplican a diálogos de los editores. `setXFrameOptionsMode` regula quién puede incrustar la salida, con efectos de seguridad, y no estiliza el contenedor de Google. El aislamiento entre orígenes delimita dónde puede actuar el CSS de HOME. [HtmlOutput](https://developers.google.com/apps-script/reference/html/html-output) · [Restricciones del sandbox](https://developers.google.com/apps-script/guides/html/restrictions) · [API de diálogos de editor](https://developers.google.com/apps-script/guides/html/reference/host) · [Política de mismo origen](https://developer.mozilla.org/en-US/docs/Web/Security/Defenses/Same-origin_policy)

### Uso táctil a 320 px

En Chromium con eventos táctiles emulados, el documento exterior midió 320 px de viewport y 337 px de ancho desplazable. El aviso de Google y su iframe midieron aproximadamente 337 px. En las 24 mediciones, el documento de HOME tuvo 337 px de ancho visible y de ancho desplazable, con cero desbordamiento interno.

| Perfil | Resultado |
| --- | --- |
| Administración | 30 pulsaciones en 10 secciones, incluidos Más, filtros, Configuración, las siete vistas históricas, el formulario de alta de Personas y cierre de sesión. |
| Integrante | 22 pulsaciones en 7 recorridos, incluidos Más, filtros, compra ocasional, préstamo, abono y cierre de sesión. El aviso de compra se pudo cerrar con la altura exterior reducida a 420 px y el borrador se conservó. |

Los centros de los controles pulsados quedaron dentro de los 320 px visibles. Ningún paso requirió desplazar horizontalmente el documento exterior. Las operaciones financieras llegaron hasta la revisión o la apertura del formulario según el caso. Las pruebas terminaron sin guardar movimientos. [Mediciones y pulsaciones](evidence/b10/apps-script-uso-tactil-320.json) · [Formulario a 320 × 420](evidence/b10/apps-script-formulario-320.png)

### Limitaciones residuales y decisión

- El arranque blanco del contenedor externo puede seguir apareciendo al abrir o recargar la página. Mantener la pestaña abierta evita repetir el arranque cuando se cambia el tema. HOME ya aplica la preferencia antes de mostrar el formulario de entrada.
- El margen exterior de 17 px es visible a 320 px. A 375 px, el iframe real ocupó el ancho disponible. Usar una ventana más ancha o girar el teléfono puede reducir el recorte si se presenta. Las pulsaciones verificadas a 320 px funcionaron con el margen presente.
- No se identificó un defecto propio de HOME en los recorridos de cierre. El cambio de cierre es documental y el despliegue privado queda en la versión 7.
- **GO técnico para los recorridos de Chromium. NO-GO de publicación hasta completar Safari en el iPhone físico.** La prueba física queda a cargo del propietario y debe cubrir teclado, desplazamiento, persistencia del tema y alcance táctil.
