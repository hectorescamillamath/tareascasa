# Casa en Equipo

App web familiar de tareas y estrellas para niños: marcan sus tareas de la mañana, la tarde y la noche, ganan estrellas, hacen crecer una planta y canjean premios. Incluye misión de limpieza con cronómetro, calendario, menú semanal, lista de compras y una zona de papás con PIN.

**Abrir la app:** https://hectorescamillamath.github.io/tareascasa/

Para probarla, usa el código `demo`. El PIN de la zona de papás en la demo es `1234`.

## Conectar una familia en línea

Los datos de cada familia (nombres, código, PIN y avances) viven en una hoja de Google privada, no en este repositorio.

1. Crea una hoja de Google vacía y abre **Extensiones > Apps Script**.
2. Pega `google/Codigo.gs` y cambia allí `CODIGO_INICIAL`, `PIN_INICIAL` y los niños de `CONFIG_INICIAL`. No subas a este repositorio la copia con tus datos.
3. Ejecuta la función `instalar` y autoriza.
4. **Implementar > Nueva implementación > Aplicación web**, ejecutar como «Yo» y acceso «Cualquier usuario».
5. Copia la dirección que termina en `/exec` en `config.js`.

El código y el PIN se cambian en la pestaña «Familias» de la hoja. La pestaña «Historial» muestra lo que va haciendo cada niño.

Sin conexión la app sigue funcionando y envía los cambios al volver a conectarse.

`nucleo.js` contiene las reglas que comparten la app y Google; si se cambia, hay que copiarlo también en `google/Codigo.gs` y publicar una nueva versión de la implementación.
