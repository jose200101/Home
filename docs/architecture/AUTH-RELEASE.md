# HOME · Preparación de la publicación de acceso familiar

## Credenciales y sesiones

El build incluye bcryptjs 3.0.3, UMD del [release oficial](https://github.com/dcodeIO/bcrypt.js/releases/tag/v3.0.3), con coste 10. Se verificó el tarball de npm con el SHA-512 `GlF5wPWnSa/X5LKM1o0wz0suXIINz1iHRLvTS+sLyi7XPbe5ycmYI3DlZqVGZZtDgl4DmasFg7gOB3JYbphV5g==`. El archivo conserva el aviso de licencia, con un envoltorio local que expone únicamente su API dentro del servidor. Apps Script usa la API síncrona y no descarga código externo durante el login.

Cada derivado usa un salt independiente. El adaptador extrae bytes de `Utilities.getUuid()`, descarta los bytes que contienen la versión y variante del UUID y aborta si el proveedor entrega un formato inesperado. La aleatoriedad documentada es equivalente a Java `UUID.randomUUID()`. La revisión de la credencial y los tokens se generan por la misma ruta. El SHA-256 del servidor solo sirve como índice del token y del límite de intentos. [Utilities](https://developers.google.com/apps-script/reference/utilities/utilities#getUuid())

Las contraseñas tienen un mínimo de 12 caracteres y un máximo de 72 bytes UTF-8. Las temporales vencen en 24 horas y solo habilitan cambio de contraseña o salida. La contraseña temporal se muestra una vez al administrador. El identificador opaco del navegador dura hasta seis horas en almacenamiento de sesión. En cada RPC protegido se vuelve a leer la cuenta y la revisión de su credencial. El cierre elimina la clave del token de caché. Al cambiar de contraseña, rol, usuario o estado, la revisión anterior deja de servir. Si `CacheService` expulsa una entrada, HOME pide volver a ingresar.

Los intentos fallidos se limitan en una ventana compartida de 15 minutos, con cinco fallos por índice de usuario y 60 globales. Los índices agrupados limitan el almacenamiento y pueden producir bloqueos compartidos entre dos nombres. La reserva se toma antes de bcrypt y las verificaciones válidas la devuelven. No se guardan nombres ni contraseñas en los contadores.

## Validar en HOME-QA

1. Identificar la versión activa, el Script ID y `SPREADSHEET_ID`. Tomar un respaldo restringido antes de cambiar una implementación. Para pruebas de escritura usar otra hoja que contenga únicamente cuentas ficticias. Confirmar que su ID difiere del de producción y del histórico de QA.
2. Construir con `npm run build` y ejecutar el preflight apuntando al Script ID de QA. Usar `USER_DEPLOYING` y el acceso privado `MYSELF` del manifiesto base. Verificar el acceso efectivo de la cuenta propietaria sin compartir la hoja.
3. Preparar una cuenta administradora ficticia con el procedimiento inicial descrito abajo. Desde el mismo navegador, comprobar login, alta, restablecimiento, cambio obligatorio y cierre. Probar con una cuenta integrante, además de una identidad de Google sin acceso directo a la hoja. Para este último caso se requiere un despliegue aislado autorizado que admita visitantes autenticados de Google.
4. Comparar calidad de acceso y tiempos con datos equivalentes. Validar que afiliación, roles, centavos y eventos se conservan. Registrar cierres, expiración, bloqueo, revocación y visibilidad por cuenta.

## Migrar en una ventana autorizada

1. Inventariar los despliegues originales y sus URLs. Con la autorización correspondiente, cerrar las rutas antiguas que todavía aceptan contraseñas heredadas antes de activar la revisión. Confirmar a qué hoja apuntan y cómo se hará la reversión.
2. Retirar el permiso general de lectura de la hoja con autorización explícita. Verificar que el propietario mantiene acceso y que una persona externa ya no puede abrirla. Restringir también las copias y exportaciones. Tratar todas las contraseñas antiguas como expuestas si estaban almacenadas en la hoja compartida.
3. Identificar una cuenta administrativa activa y existente por ID. Comprobar unicidad de IDs y nombres de usuario. En una terminal privada y sin grabación, el propietario puede ejecutar `node tools/auth/bootstrap-credential.cjs`. Pegar solo el registro bcrypt en la celda de credencial de esa cuenta. Dejar el ID, nombre, rol, estado y posición intactos. Usar la contraseña temporal para entrar y cambiarla enseguida. La herramienta se ejecuta localmente y no tiene acceso a Drive.
4. Restablecer las cuentas restantes desde Usuarios, incluidas las inactivas para eliminar las credenciales anteriores de sus filas. Conservar su estado. Entregar las contraseñas temporales por un canal privado solo a los usuarios que deban ingresar. Verificar la presencia del formato nuevo sin exportar ni copiar contraseñas.
5. Para permitir el acceso familiar sin compartir Google Sheets, usar una configuración de producción autorizada que ejecute como propietario y admita cuentas Google autenticadas, con el login de HOME y cuentas precreadas como segundo control. Mantener el manifiesto de repo privado. Verificar en otro perfil de Google el acceso al portal y el rechazo de datos directos de Sheets.
6. Ante un fallo, suspender el acceso web o volver a una versión comprobada que acepte tanto el formato nuevo de credenciales como los esquemas financieros presentes. Conservar IDs y eventos. Evitar restaurar credenciales en texto plano o reactivar versiones que las aceptan.

No se requiere agregar columnas ni modificar el esquema financiero.
