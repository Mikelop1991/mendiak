# Versión 30 · visual 5 · 29 de diciembre de 2026

Ajustes muestra la conexión, los envíos pendientes y avisos de copia. Si se deja la clave vacía se conserva exclusivamente para la misma dirección. La clave sigue almacenada en el dispositivo. Evita usar un perfil compartido.

La actualización web es compatible con el servidor anterior. Para aplicar las protecciones del servidor, sigue el despliegue privado de este documento. Conserva la configuración existente. En instalaciones nuevas ejecuta configurar una vez y consulta CLAVE en Configuración del proyecto → Propiedades del script. Comprueba en la copia que el registro no contiene la clave y que abrir /exec sin parámetros no devuelve información de la hoja. Los registros antiguos no cambian.

## Historial de la versión inicial

# Versión 30 · candidata del 18 de diciembre de 2026

Base de GitHub Pages comprobada en d8b1cb7, caché v29. La rama mejora/panel no modifica por sí misma la aplicación publicada.

Calendario anual interactivo, filtro de año y grupos por proximidad visual en Leaflet. La ficha reúne visitas y compañía. El anuario incorpora un gráfico mensual. El mapa mantiene OpenTopoMap, con créditos de OpenStreetMap, SRTM y CC BY-SA. No se descargan mosaicos en bloque.

## Qué cambia en las tres aplicaciones

Se conservan los formatos de Google Sheets y la cola local. Los identificadores repetidos ya no duplican altas al reproducir la cola. La respuesta abreviada requiere una copia con la misma versión. Si falta, se pide una lectura completa. Ajustes muestra la conexión, avisos de persistencia y versión. No borres datos del navegador si quedan cambios pendientes.

El frontend admite el servidor anterior. Las lecturas POST abreviadas, validación de fechas reales, protección de texto que empieza por igual y conflictos requieren instalar Code.gs. La comparación bajo bloqueo solo cubre operaciones de edición y borrado con fila de origen. No garantiza transacciones entre filas, varias pestañas, ediciones directas en Sheets ni protección de clientes antiguos. Ante conflicto, descarga los rechazados desde Ajustes, contrasta con la hoja y vuelve a aplicar únicamente los cambios que siguen siendo válidos.

## Despliegue privado de Apps Script

1. Sincroniza todos los dispositivos, verifica cero pendientes y descarga copias desde Ajustes. En Google Sheets usa Archivo → Hacer una copia. Guarda en privado el código actual, propiedades del script, activadores, permisos, versión y URL de la implementación. No publiques estos datos.
2. En la copia privada usa Extensiones → Apps Script. Identifica el archivo que contiene doPost y sustituye su contenido por el de `mendiak/Code.gs` de esta rama. No dupliques funciones. Trabaja con una copia aislada y filas ficticias, sin activadores ni destinos reales. No ejecutes configurar en producción.
3. Conserva las propiedades CLAVE, PLANTILLA_ID, EXCEL_ID y la configuración actual del propietario. Comprueba en Listas que la primera columna contiene el propietario a partir de la fila 2. El nombre ya no viene escrito en el código público. Si quieres conservar el nombre de archivo anterior, conserva la constante privada NOMBRE_EXCEL. En la copia retira cualquier referencia al Excel de producción antes de probar la generación. Comprueba Salidas, Listas y Coordenadas si ya existe. No actives la tarea automática en la copia.
4. Prueba en una implementación aislada con un perfil limpio. Usa dos sesiones para leer la misma fila, edita y sincroniza la primera y después intenta guardar la segunda sin refrescar. Comprueba que queda una operación rechazada y que prevalece la primera edición. Prueba también sin red, recuperación de conexión, borrado y recuperación. Si no coincide el recuento de filas, detente y revisa la copia.
5. Tras validar, aplica el mismo cambio en el proyecto original preservando la configuración privada. En Implementar → Gestionar implementaciones → lápiz, selecciona Nueva versión y conserva ejecución, acceso y URL /exec. Verifica lectura desde la app antigua antes de desplegar el frontend. Para publicar fusiona la rama validada en main, comprueba el despliegue de Pages y la versión en Ajustes.

## Reversión y recuperación

Conserva cualquier cola local y las copias descargadas. Para volver al servidor previo selecciona su versión en la misma implementación. Restaura también el código guardado para los activadores. No retires las marcas de correo ya enviado. Para revertir el frontend recupera desde `d8b1cb7` los archivos web modificados, asigna en sw.js una versión de caché superior a las desplegadas y publica un commit nuevo. Cierra y abre las pestañas tras sincronizar. No borres localStorage.

Si faltan filas, compara por identificador con Papelera si existe y con la copia privada. Ensaya la recuperación primero en una copia. Conserva las columnas y los identificadores, incluidos los códigos comunes de sobre. Restaura solo filas verificadas como ausentes. Comprueba recuentos, totales y sincronización antes de usar el original. Una copia de navegador comparte el riesgo de borrado del perfil.

## Pruebas y dependencias

Ejecuta desde la raíz `node tests/static-check.cjs` y `node tests/fiabilidad.cjs`. Para las pruebas de navegador usa las versiones y los comandos de .github/workflows/fiabilidad.yml con Chromium y WebKit de Playwright. No se necesitan credenciales de Google. Los servicios externos se simulan. Las pruebas no certifican el script desplegado ni Safari físico.

PDF bajo demanda con jsPDF 4.2.1 y AutoTable 5.0.9 (MIT) por jsDelivr, con comprobación SHA-384. Playwright (Apache-2.0) solo se usa para pruebas. Se mantienen los módulos independientes y no se añade infraestructura.
