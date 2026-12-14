# Bloque A · Evaluación de PBKDF2 y preparación de la migración

Estado: evaluación parcial. Este cambio añade una sonda y pruebas locales. La autenticación de la aplicación conserva su comportamiento actual. La sonda no se empaqueta en `dist`.

## Probar la derivación en Apps Script

El runtime V8 de Apps Script no incluye `crypto` ni `SubtleCrypto`. La sonda usa el HMAC-SHA256 de `Utilities` como primitiva y sigue PBKDF2 según RFC 8018. La salida de 32 bytes requiere un bloque. La primera muestra comprueba un vector fijo y las demás intentan 600 000 rondas. Los 4 segundos por muestra son un límite de diagnóstico para evitar una ejecución excesiva. [Runtime V8](https://developers.google.com/apps-script/guides/v8-runtime#unavailable_apis) · [RFC 8018](https://www.rfc-editor.org/rfc/rfc8018#section-5.2) · [Parámetros de OWASP](https://cheatsheetseries.owasp.org/cheatsheets/Password_Storage_Cheat_Sheet.html#pbkdf2)

Con autorización, ejecutar `medirPbkdf2Home` desde el editor de un proyecto Apps Script vacío y aislado, con V8, sin Sheets conectado y sin despliegue web. Pegar únicamente `tools/auth/pbkdf2-probe.js`. El código usa datos ficticios fijos y registra vector, número de rondas y tiempo.

Si la sonda termina, repetir en ejecuciones independientes y medir el tiempo total antes de decidir si el algoritmo es viable para login, cambio y restablecimiento. Si la sonda se interrumpe, conservar las muestras y evaluar una implementación estándar compatible dentro del alcance autorizado. Evitar reducir las rondas para alcanzar un tiempo más bajo sin revisión de seguridad.

## Diseño de credenciales sujeto a la medición

- Guardar un formato versionado con algoritmo, coste, salt por registro y derivado. Mantener la columna de credenciales fuera de las proyecciones de usuario. Aceptar únicamente tipos y costes soportados y rechazar registros desconocidos.
- Validar contraseñas en el servidor. Verificar el derivado y devolver un mensaje genérico ante credenciales incorrectas, cuenta inexistente o inactiva. Aplicar límites de intentos antes de disparar la operación costosa.
- Usar una contraseña temporal en altas y restablecimientos administrados. Una sesión emitida a partir de esa contraseña solo debe permitir cambiarla o cerrar sesión. Al completar el cambio, revocar las sesiones anteriores. El restablecimiento sustituye la credencial sin revelar su valor anterior.
- Antes de escribir una credencial en Sheets, comprobar que las filas de usuarios tienen identificadores y nombres de inicio de sesión únicos y que hay una cuenta administrativa recuperable.

## Migración y reversión propuestas

1. Probar altas, cambios, restablecimientos y revocación en un conjunto aislado de usuarios ficticios. Validar que existe un administrador operativo antes de considerar la migración.
2. En la ventana de cambio autorizada, conservar un respaldo restringido de los datos y registrar por separado los identificadores, vínculos, roles y estados que deben permanecer intactos. Mantener las credenciales fuera de los informes. Verificar acceso restringido a la hoja y al respaldo antes de continuar.
3. Preparar el restablecimiento administrado de las cuentas heredadas. Usar credenciales temporales derivadas con cambio obligatorio. Probar primero la cuenta administrativa y completar el resto de las cuentas conservando su identidad y asociaciones. Las cuentas inactivas permanecen inactivas.
4. Verificar las altas, un cambio obligatorio y el rechazo de credenciales anteriores con cuentas de prueba. Comparar los metadatos de las cuentas y la integridad de las hojas financieras antes y después.
5. Tras la primera escritura de un derivado, usar únicamente una versión de reversión que entienda el formato de credenciales y los esquemas financieros ya registrados. Si no está disponible, suspender temporalmente el acceso web y corregir hacia adelante. No reintroducir credenciales en texto plano.

## Resultados en esta rama

El código de la sonda coincide con la implementación nativa de Node en pruebas con bytes UTF-8 y distintas longitudes. La comprobación simulada pasó el vector fijo y completó tres muestras de 600 000 rondas en 2,50–3,25 s. Node con PBKDF2 nativo tardó 97–99 ms. Estos tiempos miden un adaptador local y Node. La latencia, las cuotas y la aceptación del algoritmo en Apps Script quedan pendientes de la ejecución real aislada.

La línea base de Chromium usa la vista previa con datos ficticios. Cada recarga hizo `validateToken` y `homeGetState`, y la actualización manual hizo otro `homeGetState`. Se midieron tres recargas y actualizaciones por perfil.

| Perfil y viewport | Recarga hasta el resumen | Clic en Actualizar hasta respuesta RPC |
| --- | ---: | ---: |
| Administrador, 1280 px | 1299–1363 ms | 894–933 ms |
| Integrante, 375 px | 1367–1631 ms | 898–923 ms |

Ambas pantallas cargaron sin desbordamiento horizontal. El filtro administrativo apareció solo para el administrador. La vista previa simula sesiones y respuestas. La prueba real de login, las mediciones del acceso a Sheets y la comparación posterior a las optimizaciones siguen pendientes.
