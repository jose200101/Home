# HOME · Interacción táctil y revisión de pagos anteriores

PR #22. Referencias de código `b71d6f7` (v62) y `e36cd53` (inicio del ajuste). Todos los movimientos y perfiles son ficticios. Producción y HOME-QA quedan fuera de esta prueba.

## Hallazgos y cambios

- Con teclado abierto, un evento de desplazamiento del viewport podía volver a llevar el campo activo a la vista mientras la persona desplazaba el formulario en sentido contrario. Se ajusta la posición visible del modal sin recentrar salvo cambio de foco o altura. El documento de fondo se bloquea durante el diálogo y se libera al cerrar el último. La regresión reproduce el evento con foco y altura constantes. Falta confirmar en hardware qué parte del bloqueo reportado explica este mecanismo.
- El observador de avisos recorría el documento por cambios de texto y filas. Ahora sincroniza solo al cambiar la clase de un modal o al desconectarse el destino. En el recorrido de edición del candidato inicial se contaron 28 búsquedas globales de `.modal.show`. En el final fueron cero. Sigue existiendo la sincronización inicial dentro de la raíz de React.
- Se reutilizan tarjetas de compras, servicios, opciones de reparto y sugerencias mientras sus entradas no cambien. Se agrupan comprobaciones simultáneas de borrador. Se mantiene la invalidación por sesión. En Chromium táctil se difiere el layout de tarjetas de compra fuera de pantalla. En WebKit esa variante experimental llegó a 202 ms p95 y se descartó para ese motor.
- En Chrome emulado un toque de 90 ms no activó el sombreado CSS a tiempo. Se añade respuesta al contacto mediante eventos pasivos de puntero, sin interceptar el scroll. La señal termina al soltar, cancelar, perder la captura o salir de la ventana. Acciones principales de 48 px como mínimo. Los botones del formulario permanecen separados del cuerpo desplazable.
- Abonos antes enviaba solo la referencia a la pantalla de rechazo. Pendientes incluía información que el formulario no mostraba. Ahora ambas rutas presentan el mismo concepto, importe, origen, receptor y efecto. El servidor sigue resolviendo el pago desde su ID. Rechazar exige motivo, libera la reserva y mantiene la deuda. El flujo de representación conserva la revisión obligatoria del servidor.

## Comparación local

Tres recorridos por motor y versión en Windows con Playwright. Pixel 7, Chromium a 4× de ralentización de CPU, 393 × 800, oscuro. iPhone 13, WebKit, 390 × 800, claro. El motor WebKit de escritorio emulado no reproduce el hardware ni todas las condiciones de iOS. Cada recorrido abre la compra ocho veces con 32 propuestas ficticias, cierra siete, escribe la descripción, selecciona porcentaje y dos personas y reduce el alto a 420 px. Se excluyen login y red de las latencias de interacción. Los eventos incluyen click, input y change y se miden hasta el segundo requestAnimationFrame. Es una aproximación de respuesta visual, no una medición de INP en campo. La apertura se mide desde click hasta detectar el diálogo y alcanzar el siguiente frame, incluida la espera de automatización. Percentiles por rango más próximo.

| Indicador | Chromium v62 | Chromium candidato | WebKit v62 | WebKit candidato |
|---|---:|---:|---:|---:|
| Eventos medidos | 147 | 147 | 147 | 144 |
| Interacción p50 / p95 (ms) | 26,8 / 90,5 | 27,4 / 73,4 | 97 / 148 | 103 / 151 |
| Máximo (ms) | 142,2 | 116 | 159 | 180 |
| Entrada p95 (ms) | 30,2 | 29,6 | 149 | 157 |
| Apertura p50 / p95 (ms) | 82,4 / 134,2 | 72,7 / 121,3 | 97 / 146 | 32 / 124 |
| Tareas largas totales (Long Tasks API) | 14 | 3 | Sin API | Sin API |
| Intervalos de frames mayores de 50 ms | 7 | 4 | 122 | 105 |
| Heap JS final tras GC, mediana (KiB) | 4 554 | 4 393 | Sin API | Sin API |
| RPC de login, vista y sugerencias | 2 | 3 | 2 | 3 |
| Bytes JSON por recorrido | 22 704 | 22 686 | 22 704 | 22 686 |
| RPC al escribir tras enfocar | 0 | 0 | 0 | 0 |
| Borde inferior de acciones a 420 px | 804 | 420 | 804 | 420 |

Chromium mejoró 18,9 % en p95. WebKit subió 3 ms. Ambos quedaron bajo el objetivo de 200 ms en la serie final. Una compilación intermedia registró dos interacciones de más de 200 ms y un máximo de 299 ms en WebKit. No se puede garantizar el mismo resultado en un iPhone. Los intervalos de frames no equivalen a tareas largas. La llamada adicional del candidato carga sugerencias una vez por origen (595 bytes). Los tamaños representan JSON sin compresión, no tráfico de red.

## Apps Script y Sheets privados

Se midió el mismo hogar de cinco eventos en HOME-CONCURRENCY-TEST con acceso MYSELF. Seis sesiones por versión, mediante un adaptador temporal de prueba, invocando login y homeGetState reales. v62 solicita Gastos y el candidato la sección Compras. Las versiones instrumentadas 31 y 32 se retiraron. Los tiempos internos se miden dentro de Apps Script. La ida y vuelta incluye HTTPS, arranque y redirección del adaptador. El adaptador devuelve medidas, no el estado completo al navegador. El tamaño corresponde a la serialización de la respuesta de la función. Esta prueba no mide la carga completa de una pantalla en un teléfono.

| Medianas en ms y bytes | v62 | Candidato |
|---|---:|---:|
| Login interno | 1 743 | 1 663 |
| Login ida y vuelta | 3 267,5 | 3 195 |
| Login JSON | 1 510 | 1 510 |
| Gastos interno | 1 293 | 855,5 |
| Gastos ida y vuelta | 2 796,5 | 2 947,5 |
| Gastos JSON | 1 416 | 1 364 |

La variación de red y del servicio domina la espera. No se atribuye una aceleración de servidor a cambios de interfaz. La versión 34 de prueba manual tiene el mismo backend del candidato medido sin el verificador. Se comprobó MYSELF, 58 archivos, coincidencia de los 28 HTML y presencia del feedback táctil, login, posicionamiento y revisión de pago en el HTML servido. Se conservaron el HEAD original y el despliegue de referencia v7 del entorno aislado. Las únicas adaptaciones de servidor para el laboratorio separan hojas ficticias y claves de sesión de prueba.

## Comprobaciones

- 185 pruebas locales (181 existentes y cuatro regresiones), build, smoke y política de despliegue aprobados.
- A 320 px se comprobaron las cinco rutas sin exceso de ancho interno. A 320 × 360 los botones modernos midieron 142 × 48 y los anteriores 86 × 48 y 83 × 48. Al salir no quedaron bloqueos de fondo ni diálogos superpuestos.
- Chromium emulado recibió el gesto táctil de 180 px y desplazó 165 px el cuerpo. Cinco toques con respuesta retrasada 1,7 s produjeron un único envío, con estado ocupado y sin marca de pulsación residual. Una respuesta perdida después de guardar permitió reintentar con el mismo ID.
- Ambas entradas de rechazo mostraron Cable e internet, L 100,00, María y Ana. Un motivo vacío no generó solicitudes. Con motivo hubo un REJECT. La regresión independiente probó el rechazo de L 75,01 sobre L 150,03, saldo preservado, reserva cero, autorización e idempotencia.
- Modos claro y oscuro, formularios modernos y anteriores, continuar editando, descartar, retorno de foco y 16 estados de escritorio, incluida una decisión representada. El servidor local carece de favicon y responde 404 a ese recurso. No hubo excepciones JavaScript en los recorridos.

## Guía de validación física pendiente

1. Utilizar solo la URL privada entregada al propietario. Abrirla en Chrome de Android y Safari de iPhone con la cuenta Google propietaria. Entrar como `admin` de prueba y comprobar el hogar **HOME · Simulación móvil**. Si aparece otra base, detenerse. No usar cuentas de la familia ni pegar claves en incidencias.
2. En Gastos, abrir Registrar compra ocasional diez veces y alternar entre cerrar, cancelar y volver. Tocar rápidamente, desplazar desde el centro y los bordes, y cambiar entre compras, servicios, cuentas y pendientes. Observar si alguna capa intercepta gestos al cerrar.
3. Escribir con el teclado real. Alternar texto y teclado numérico, marcar reparto porcentual y editar la última cuota. Desplazar sin quitar el foco, cerrar y abrir el teclado, girar el teléfono y comprobar que se alcanza el último campo y que las acciones siguen accesibles.
4. Cambiar un valor, cancelar y continuar editando. Verificar todos los valores. Descartar y comprobar que el siguiente formulario abre limpio. Cerrar sin editar no debe pedir confirmación.
5. En Más → Integrantes gestionar a María en su representación. Revisar la compra de prueba en Pendientes, comprobar importe, cuota, identidad y efectos. Escribir el motivo y confirmar solo en el hogar ficticio. Salir del modo. Usar `member` para comprobar la otra parte. Para repetir en el otro dispositivo crear otra propuesta ficticia con los mismos participantes.
6. Para simular mala conexión, desconectar brevemente el teléfono al enviar una operación ficticia. Si falta confirmación, esperar el aviso y usar Reintentar envío en el mismo formulario. No crear otra operación. Verificar que exista una sola entrada en Historial. Si el resultado fue inmediato, indicar que no se reprodujo la pérdida de respuesta.
7. Registrar dispositivo, versión de sistema y navegador, paso, demora, si estaba abierto el teclado y resultado. No fotografiar credenciales. Tras la validación se debe retirar la URL temporal. No compartir la hoja ni cambiar el acceso privado.

**Estado** · Apto para revisión y prueba física. Android y Safari físicos pendientes. No se autoriza publicación con esta evidencia.
