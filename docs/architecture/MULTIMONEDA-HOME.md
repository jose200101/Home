# B15 · Monedas y tipos de cambio

HOME usa HNL como moneda base. Las nuevas operaciones del registro HOME_EVENTOS pueden usar USD o EUR con una tasa expresada en lempiras por unidad extranjera. Abarca compras, planes de servicios con monto fijo, facturas, pago íntegro al proveedor, préstamos, deudas, abonos, correcciones y devoluciones. El pago íntegro al proveedor conserva la conversión de la factura. Las aplicaciones de crédito y los cálculos internos se expresan en HNL. Las pantallas anteriores que escriben en sus propias pestañas conservan sus importes en HNL.

## Conversión y registro

- El servidor calcula el equivalente desde el importe original, con hasta dos decimales, y la tasa, con hasta ocho. Redondea al centavo más cercano. Divide el producto en bloques enteros seguros, compatibles con el runtime de Apps Script. Si el total extranjero es positivo, el equivalente debe ser de al menos un centavo.
- El evento guarda moneda, centavos originales, tasa decimal, fecha de vigencia, fuente y centavos HNL. Una operación sin metadatos de conversión se interpreta como HNL a tasa 1.
- En repartos por montos, los aportes originales deben sumar el total original. Los centavos restantes se asignan por mayor fracción, desempatando por orden del reparto, hasta alcanzar el equivalente exacto. El reparto porcentual e igualitario se aplica al total en HNL.
- Las propuestas conservan la tasa revisada en el momento de registrar la solicitud. La aceptación toma esos centavos de la propuesta y no vuelve a consultar el BCH. Un nuevo intento con el mismo identificador conserva el resultado ya registrado.
- Un servicio fijo en USD o EUR mantiene su moneda e importe acordados. Cada factura guarda su propia tasa. Para importes fijos extranjeros con reparto igualitario y porcentual, los metadatos de la versión del servicio conservan el importe acordado y el lector lo incorpora a la vista del acuerdo. El formato de HOME_EVENTOS permanece compatible. Las correcciones, los abonos y las devoluciones son eventos independientes, sujetos a los límites en HNL de la obligación o el crédito.
- Los acuerdos igualitarios y porcentuales conservan sus integrantes y proporciones. En servicios variables cada factura indica su moneda, importe y tasa. Si se fija un importe en moneda extranjera, la facturación conserva ese importe y moneda y registra la tasa de cada factura. En un acuerdo fijo en HNL, el equivalente de un comprobante extranjero debe coincidir exactamente con el total acordado. En uno fijo en USD o EUR, la factura conserva moneda, total y aportes originales. Solo varían la tasa y el equivalente de esa factura.
- Reutilizar una compra por montos conserva los aportes aprobados en su moneda original y permite elegir una nueva tasa para la nueva compra. Se solicita de nuevo la aceptación del reparto.

## Cobertura de las pantallas activas

| Pantalla | Operación | Moneda del registro |
| --- | --- | --- |
| Gastos → Compras | Compra nueva, reenvío y reutilización. Decide cada participante | HNL, USD y EUR. El reenvío conserva la conversión original |
| Gastos → Servicios y Facturas | Acuerdo, emisión y pago total al proveedor | HNL, USD y EUR. El pago conserva la conversión de esa factura |
| Cuentas → Préstamos y Deudas | Solicitud, aceptación y deuda directa | HNL, USD y EUR |
| Cuentas → Abonos | Abonos, confirmaciones y rechazos del registro central, incluidos los pagos directos | HNL, USD y EUR |
| Cuentas → Créditos y correcciones | Corrección y devolución | HNL, USD y EUR. La aplicación de un crédito transfiere saldo existente en HNL |
| Inicio, Historial, Pendientes y Gastos anteriores → Netos | Consulta, liquidación sugerida y revisión de decisiones | Saldos consolidados en HNL. El historial central conserva el importe original |
| Más → Gastos anteriores → Fijos y Variables | Altas, edición, pagos y aportes de las pestañas anteriores | HNL. Enlaces a las compras, servicios y facturas actuales para nuevas operaciones |
| Más → Préstamos anteriores → Solicitar y Otorgar | Préstamos con cuotas e intereses, desembolsos y abonos de sus pestañas | HNL. Los préstamos personales actuales admiten multimoneda y conservan sus propias reglas |

Las operaciones de las pestañas anteriores se mantienen en su registro de origen. El flujo central no cancela una cuota o un cargo de esas pestañas. La representación administrativa utiliza los mismos comandos del registro central y sus validaciones de moneda.

## Reversión que conserva acuerdos extranjeros

1. Antes de publicar, verificar un respaldo privado completo de la hoja y de la configuración, guardar la versión publicada y preparar una compilación de recuperación. Si ya se escribieron eventos con `fx`, esa compilación debe conservar los lectores, las proyecciones y las validaciones multimoneda de esta revisión.
2. Ante un incidente, bloquear las escrituras antes de cambiar el destino. Respaldar el estado **actual**, incluidos los eventos posteriores a la publicación. No restaurar el respaldo anterior sobre HOME_EVENTOS.
3. Con datos ficticios, comprobar que la compilación de recuperación reconstruya los saldos y conserve moneda, total, aportes originales, versión y estado de los acuerdos. Facturar en el entorno aislado los tres repartos con una tasa distinta y verificar que la factura anterior permanezca idéntica.
4. Si el primer incidente requiere volver temporalmente a v63, usarlo solo para lectura con las mutaciones efectivamente bloqueadas. Si no se dispone de ese bloqueo, retirar temporalmente el acceso. v63 interpreta los centavos en HNL y carece de la validación que exige conservar la moneda original al emitir facturas.
5. Reanudar escrituras únicamente con una versión compatible verificada que aplique esas condiciones. Mantener la configuración de acceso y la URL del despliegue familiar al promover esa versión.

## Banco Central de Honduras

El [portal oficial del BCH](https://bchapi-am.developer.azure-api.net/) documenta el catálogo y la consulta de cifras. La serie EC-TCR-01, indicador 97, se usa para USD. El catálogo publicado no contiene una serie directa HNL/EUR identificada para esta integración. EUR se registra con tasa manual.

La publicación inicial conserva los permisos de v63 y usa tasa manual. Para activar las consultas automáticas, configurar la clave de suscripción del BCH mediante la propiedad de secuencia de comandos `BCH_API_KEY` en el entorno autorizado. En Apps Script se utiliza `UrlFetchApp`, con el permiso `script.external_request` que ya figura en el manifiesto base. Al preparar una publicación, verificar que la configuración de ese despliegue conserve ese alcance si se habilita el BCH. El navegador recibe la tasa, fecha, moneda y fuente. La clave queda en el servidor.

La consulta selecciona la cifra publicada más reciente con fecha válida. La caché dura una hora para una tasa disponible y cinco minutos para una respuesta sin tasa. Si la fecha de vigencia es posterior a la operación, puede ingresarse una tasa manual con una fecha que corresponda. Editar el valor o la fecha cambia la fuente a «Tasa manual». La validación de la tasa BCH utiliza el valor cacheado al guardar, sin llamar al servicio externo durante el bloqueo del libro.

La consulta pública sin clave devolvió HTTP 401. Las respuestas válidas, errores, vencimiento de caché y modo manual se verifican con datos ficticios. Queda pendiente una consulta autenticada con una clave del BCH en el entorno que se autorice.
