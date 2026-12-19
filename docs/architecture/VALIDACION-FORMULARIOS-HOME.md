# Formularios y modales de HOME

Base comparada `4ba95606a8b31953a467c85061d1299383ee5f52`, PR #22.

## Cambios

- Los modales modernos y los de Bootstrap usan encabezado, contenido desplazable y acciones separadas. Las acciones permanecen disponibles al reducir la altura visible. El tema se elige en la barra superior.
- Las altas sencillas y las decisiones personales que ya muestran sus efectos se resuelven en una pantalla. Compras, servicios, facturas y otras operaciones con datos que cotejar conservan el paso de revisión. El reparto, las partes, el importe y las consecuencias aparecen cuando corresponden. Las decisiones en representación conservan el motivo y la revisión financiera obligatoria del servidor.
- Los ejemplos y las aclaraciones secundarias se muestran bajo los iconos azules. Los errores de campos se leen junto al control. Las sugerencias siguen reutilizando la caché de sesión por origen al enfocar los campos.
- Cerrar un borrador editado pide confirmar el descarte y permite continuar con sus valores. Si una respuesta se pierde después de un envío, el aviso ofrece reintentar la misma operación. Recuperar un envío representado conserva su identificador, motivo y referencia de revisión.
- Los formularios anteriores ocultan los identificadores internos de Personas y Usuarios. Los préstamos anteriores agrupan mora, cargos y calendario. Cambiar el importe de un abono anterior invalida la revisión previa. Consultar su aplicación es una acción explícita. La ficha y el modal de pago se alternan y el foco vuelve a la acción que abrió el pago.

## Validación

| Entorno | Evidencia |
| --- | --- |
| Chromium con perfil Android, 393 px | Compra con reparto, formularios moderno y anterior en claro y oscuro, errores de campo, ayuda, teclado simulado, desplazamiento, descarte y reintento con el mismo ID tras perder una respuesta. |
| WebKit con perfil iPhone, 390 px | Compra con reparto y envío, formularios moderno y anterior en claro y oscuro, teclado simulado, desplazamiento y retorno del foco. |
| Chromium de escritorio, 1280 px | Altas de servicio, plantilla, préstamo y deuda. Formularios de cuenta, personas, usuarios, gastos fijos y variables, préstamo solicitado y otorgado. Navegación a netos. Revisiones de compra, corrección y crédito en representación y apertura de abono. |
| Pago de préstamo anterior | Cero consultas al editar el monto, nueva consulta explícita antes de confirmar, un pago ficticio registrado y foco devuelto a la ficha. |

181 pruebas aprobadas, incluidas las 179 anteriores, la regresión de errores asociados a campos del préstamo y la de recuperación de una solicitud representada. Build de 58 archivos, smoke y política de despliegue privado aprobados.

## Medición local

Ocho aperturas por versión y formulario tras una apertura de calentamiento. Se midió desde el clic hasta el segundo cuadro con el modal abierto en Chromium. La comparación usa datos ficticios, el mismo formulario y el mismo tamaño de ventana en cada par.

| Formulario | Apertura mediana antes → después | Acciones a la vista al abrir |
| --- | ---: | ---: |
| Compra ocasional, 393 × 700 px | 23,10 → 22,85 ms | 0/8 → 8/8 |
| Nueva Persona anterior, 1280 × 900 px | 162,15 → 148,50 ms | 8/8 → 8/8 |

El tiempo de apertura de Compra es prácticamente igual en la muestra. El cambio medido es la disponibilidad de las acciones mientras se desplaza el formulario. Los tiempos se obtuvieron en una vista previa local y el teclado se simuló reduciendo la altura visible. Queda fuera de esta validación el teclado de un teléfono físico y la latencia de Apps Script y Sheets en producción.

Las capturas comparan Compra en móvil y Nueva Persona en escritorio. También se capturaron la revisión en WebKit, la revisión representada y la aplicación del pago anterior. Producción y HOME-QA quedaron intactas.
