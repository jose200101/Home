# HOME B11 · Validación de uso cotidiano

**GO para revisión.** La línea base es HOME v59, `9fc68fce87f44daf0ca2ce8020b61ead1943e6c0`. El mes ficticio se ejecutó en HOME-CONCURRENCY-TEST v7 privado, con fechas efectivas de noviembre de 2026. Se usaron una cuenta administradora vinculada a un integrante y otra cuenta de integrante. Chromium mostró la aplicación real y ejecutó el RPC de Apps Script sobre la hoja aislada. La propuesta y aceptación de la compra individual se comprobaron desde la interfaz. Los restantes movimientos se ejecutaron mediante ese RPC y se reconciliaron con el estado leído del servidor. El candidato se validó en vista previa local con administrador y dos perfiles de integrante.

## Mes ficticio e integridad

| Escenario | Resultado comprobado |
| --- | --- |
| Compra individual | L 100,01. La propuesta pendiente dejó cero obligaciones y la aceptación creó una sola. |
| Compra compartida | L 100,01. El participante que no pagó asumió L 50,01 y el pagador cubrió su propia cuota de L 50,00. |
| Servicio recurrente | Dos personas aceptaron el reparto. La factura impaga de L 1.200,00 no creó deuda entre integrantes. El pago al proveedor generó un único reembolso de L 600,00. |
| Rechazo y abono parcial | El rechazo liberó la reserva de L 100,00. Un abono confirmado posterior de L 500,00 dejó L 100,00 pendientes. |
| Corrección bilateral | La primera aceptación conservó los L 100,00 pendientes. La segunda dejó la obligación liquidada y generó un crédito de L 100,00. |
| Devolución | La solicitud reservó L 60,00. La confirmación dejó L 40,00 disponibles y cero reservados. |
| Préstamo aceptado y abono completo | La solicitud pendiente no creó deuda. Una vez aceptados los L 300,00, el abono confirmado liquidó la obligación. |
| Préstamo rechazado y otro por decidir | Ninguno creó una obligación. Una solicitud quedó pendiente al cierre del mes. |

Los 24 eventos originales conservaron sus valores y el orden de sus filas. El historial terminó con 50 eventos, todos los nuevos correspondientes al escenario. Las otras seis pestañas conservaron su contenido. [Integridad y tiempos del mes](evidence/b11/integridad-mes.json)

## Hallazgos y cambios

| Hallazgo | Corrección |
| --- | --- |
| Inicio mostraba cuántas decisiones faltaban, pero la lista carecía de acciones. Al seguir la navegación general con un período seleccionado, las solicitudes podían seguir filtradas. | Cada categoría lleva a su módulo existente. El acceso desde la lista avisa que quita el período y conserva la cuenta seleccionada. La navegación normal sigue conservando sus filtros. |
| Un integrante necesitaba abrir Gastos y encontrar «Registrar compra ocasional». Para el administrador, «Crear gasto» abría un servicio recurrente sin anticiparlo en el nombre. | Inicio abre el formulario de compra ocasional en una pulsación para cuentas vinculadas. «Proponer servicio» identifica la acción de administrador. |
| El cálculo del resumen se volvía a ejecutar cuando cambiaba el contexto de presentación. | El resumen reutiliza el cálculo mientras permanezcan iguales los datos, la cuenta y el período. En Chromium, los recorridos del candidato no agregaron lecturas de estado al cambiar de tema, navegar o abrir y cancelar la compra. |
| Las esperas del servidor se notan en tareas consecutivas. | En la muestra real, la mediana fue de 2,86 s para lecturas y 3,76 s para comandos. La medición incluye el RPC, sin atribuir esas cifras al renderizado. Se mantuvieron los contratos de lectura y guardado vigentes. |

[Inicio de integrante en el entorno aislado](evidence/b11/inicio-base-movil.png) · [Accesos a pendientes en el candidato](evidence/b11/atencion-candidato-movil.png) · [Compra desde Inicio](evidence/b11/compra-candidato-movil.png) · [Historial en escritorio](evidence/b11/historial-real-escritorio.png)

## Propuestas para aprobar

- **Bandeja personal de decisiones.** Mostrar el concepto, la contraparte y el importe de cada operación que espera una acción, con acceso al registro concreto. El cambio de B11 llega al módulo y reutiliza sus controles.
- **Fecha efectiva y fecha de actividad.** Mostrar juntas la fecha financiera y la de registro o decisión cuando sean distintas. En el mes simulado, las fechas efectivas fueron de noviembre y las aceptaciones se registraron en diciembre. Antes de cambiar el filtro del historial conviene acordar cuál fecha debe usar.

## Validación del candidato

- 145/145 pruebas aprobadas, incluidas las 144 existentes. Smoke, build y política de despliegue aprobados.
- Diez combinaciones locales de perfil, ancho y tema en Chromium. Administración y un integrante a 375 y 1280 px en ambos temas, más un segundo integrante a 375 px en claro y oscuro. [Matriz del candidato](evidence/b11/candidato-chromium.json)
- Se comprobó que el acceso a pendientes muestra la sección, limpia el período, conserva la cuenta y hace visible la decisión. La compra abre desde Inicio y devuelve el foco al cerrar. Se mantuvo la restricción visual de la acción administrativa, sin desbordamiento ni excepciones JavaScript.
- El mes real usó la versión aislada aprobada de la línea base. El candidato permanece sin publicar. Producción y HOME-QA quedaron fuera del procedimiento.
