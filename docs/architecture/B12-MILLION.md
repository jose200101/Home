# B12.3 · Evaluación de Million.js

Decisión: conservar React 18 de producción con compilación previa y paginación. Million.js queda fuera del runtime y del lockfile de HOME.

## Prueba aislada

Se compararon el mismo componente de historial con 40 filas, actualización de un importe por iteración y verificación de 40 filas y del contador después de cada cambio. B usó React Production y esbuild. C aplicó el compilador de Million 3.1.11 y el bloque explícito de la fila. Chromium usó CPU a 4× de ralentización, seis actualizaciones de calentamiento y 20 muestras por variante. Las medidas incluyen dos frames de espera por iteración y se refieren al componente aislado.

| Variante | JavaScript | Actualización p50 / p95 | Heap observado | Errores |
| --- | ---: | ---: | ---: | ---: |
| B · React Production | 142,889 B | 33.3 / 33.6 ms | 3.39 MB | 0 |
| C · React Production y Million | 160,832 B | 33.3 / 33.7 ms | 4.53 MB | 0 |

El prototipo compilado funciona como un script inline en Chromium. Añade 12.6 % de JavaScript y el heap observado subió 33.6 % en esta corrida. Al incluir dos frames, la prueba mide la respuesta visible y puede ocultar diferencias inferiores a un frame. No hubo una mejora medible que justificara probar una integración completa de C dentro de Apps Script. El candidato B se probó en el contenedor real.

El paquete 3.1.11 se publicó en junio de 2024, según npm. La dependencia introduciría otro compilador y un runtime auxiliar que tendrían que mantenerse junto con las plantillas de Apps Script. [Registro de npm](https://www.npmjs.com/package/million/v/3.1.11) · [Repositorio de Million](https://github.com/aidenybai/million)
