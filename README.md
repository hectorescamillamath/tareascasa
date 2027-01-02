# Casa en Equipo

App web familiar de tareas y estrellas para niños: marcan sus tareas de la mañana, la tarde y la noche, ganan estrellas, hacen crecer una planta y canjean premios. Incluye misión de limpieza con cronómetro, calendario, menú semanal, lista de compras y una zona de papás con PIN.

**Abrir la app:** https://hectorescamillamath.github.io/tareascasa/

Para probarla, usa el código `demo`. El PIN de la zona de papás en la demo es `1234`.

## Conectar una familia en línea

Los datos de cada familia (nombres, código, PIN y avances) viven en una hoja de Google privada, no en este repositorio.

1. Crea una hoja de Google vacía y abre **Extensiones > Apps Script**.
2. Pega `google/Codigo.gs`. No hay que cambiarle nada y no contiene datos personales.
3. Ejecuta la función `instalar` y autoriza. Crea las pestañas que falten.
4. En la pestaña «Familias», escribe el código, el PIN y el nombre de la familia. En «Integrantes», una fila por persona (niños y adultos).
5. **Implementar > Nueva implementación > Aplicación web**, ejecutar como «Yo» y acceso «Cualquier usuario».
6. Copia la dirección que termina en `/exec` en `config.js`.

Las pestañas «Integrantes», «Tareas» y «Compras» se sincronizan en los dos sentidos con la app. En «Tareas», la columna «Para» acepta nombres separados por comas, `Niños` o `Todos`. La lista de compras solo se edita con el PIN de papás; cualquiera puede marcar lo que ya se compró. «Historial» muestra lo que va haciendo cada uno.

Para actualizar el código de una hoja ya conectada: pega la versión nueva y usa **Implementar > Administrar implementaciones > Editar > Nueva versión**. La dirección no cambia.

Sin conexión la app sigue funcionando y envía los cambios al volver a conectarse.

`nucleo.js` contiene las reglas que comparten la app y Google; si se cambia, hay que copiarlo también en `google/Codigo.gs` y publicar una nueva versión de la implementación.
