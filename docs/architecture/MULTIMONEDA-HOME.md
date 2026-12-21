# B15 · Monedas y tipos de cambio

HOME usa HNL como moneda base. Las nuevas operaciones del registro HOME_EVENTOS pueden usar USD o EUR con una tasa expresada en lempiras por unidad extranjera. Abarca compras, planes de servicios con monto fijo, facturas, pago íntegro al proveedor, préstamos, deudas, abonos, correcciones y devoluciones. El pago íntegro al proveedor conserva la conversión de la factura. Las aplicaciones de crédito y los cálculos internos se expresan en HNL. Las pantallas anteriores que escriben en sus propias pestañas conservan sus importes en HNL.

## Conversión y registro

- El servidor calcula el equivalente desde el importe original, con hasta dos decimales, y la tasa, con hasta ocho. Redondea al centavo más cercano. Si el total extranjero es positivo, el equivalente debe ser de al menos un centavo.
- El evento guarda moneda, centavos originales, tasa decimal, fecha de vigencia, fuente y centavos HNL. Una operación sin metadatos de conversión se interpreta como HNL a tasa 1.
- En repartos por montos, los aportes originales deben sumar el total original. Los centavos restantes se asignan por mayor fracción, desempatando por orden del reparto, hasta alcanzar el equivalente exacto. El reparto porcentual e igualitario se aplica al total en HNL.
- Las propuestas conservan la tasa revisada en el momento de registrar la solicitud. La aceptación toma esos centavos de la propuesta y no vuelve a consultar el BCH. Un nuevo intento con el mismo identificador conserva el resultado ya registrado.
- Un servicio fijo en USD o EUR mantiene su moneda e importe acordados. Cada factura guarda su propia tasa. Las correcciones, los abonos y las devoluciones son eventos independientes, sujetos a los límites en HNL de la obligación o el crédito.
- No se requieren migraciones ni nuevas columnas. En caso de reversión después de registrar nuevos eventos, v63 puede reconstruir los saldos en HNL. Antes de reanudar escrituras, conservar un lector que entienda los importes originales de los acuerdos extranjeros, para mantener las condiciones de facturación.

## Banco Central de Honduras

El [portal oficial del BCH](https://bchapi-am.developer.azure-api.net/) documenta el catálogo y la consulta de cifras. La serie EC-TCR-01, indicador 97, se usa para USD. El catálogo publicado no contiene una serie directa HNL/EUR identificada para esta integración. EUR se registra con tasa manual.

Configurar la clave de suscripción del BCH mediante la propiedad de secuencia de comandos `BCH_API_KEY` en el entorno autorizado. En Apps Script se utiliza `UrlFetchApp`, con el permiso `script.external_request` que ya figura en el manifiesto base. Al preparar una publicación, verificar que la configuración de ese despliegue conserve ese alcance si se habilita el BCH. El navegador recibe la tasa, fecha, moneda y fuente. La clave queda en el servidor.

La consulta selecciona la cifra publicada más reciente con fecha válida. La caché dura una hora para una tasa disponible y cinco minutos para una respuesta sin tasa. Si la fecha de vigencia es posterior a la operación, puede ingresarse una tasa manual con una fecha que corresponda. Editar el valor o la fecha cambia la fuente a «Tasa manual». La validación de la tasa BCH utiliza el valor cacheado al guardar, sin llamar al servicio externo durante el bloqueo del libro.

La consulta pública sin clave devolvió HTTP 401. Las respuestas válidas, errores, vencimiento de caché y modo manual se verifican con datos ficticios. Queda pendiente una consulta autenticada con una clave del BCH en el entorno que se autorice.
