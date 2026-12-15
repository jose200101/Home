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
- Queda pendiente la prueba con Safari y teclado virtual en un iPhone físico. La emulación de WebKit valida el comportamiento al reducir el viewport. La integración visual dentro del contenedor publicado de Apps Script se reserva para una validación autorizada.
- El único cambio de servidor añade `viewport-fit=cover` al HTML. Las pruebas se ejecutaron sin acceder a Sheets, HOME-QA o producción.
