# Colaboración

Varias personas pueden editar un mismo libro al mismo tiempo. El editor asigna el libro a un documento de Yjs mediante `ooxml-core/xlsx/collab` y se une a una sala a través de la sesión compartida `ooxml-core/collab` (la misma sesión y los mismos proveedores que usan los editores de Word y Visio). Cada edición se envía en el momento en que se realiza, las ediciones simultáneas en celdas distintas se fusionan y cada persona ve dónde están las demás.

## Empezar a compartir

Desde el editor: el botón Compartir en el extremo derecho de la fila de pestañas de la cinta (o **Archivo > Compartir > Compartir con otras personas**) abre el cuadro de diálogo Compartir que usan todos los editores de Office: inicie una sesión (nombre de sesión, su nombre y un servidor opcional) o únase a una con un vínculo de invitación o un nombre de sesión; después copie el vínculo de invitación, vea quién está en la sesión y deje de compartir. Otra ventana o pestaña que tenga un libro abierto e inicie la misma sesión o se una a ella se une a la sesión. Sin un servidor, nada sale del navegador: la sesión se ejecuta sobre un `BroadcastChannel`. El botón Compartir se anuncia primero como el `file-command` `share`, de modo que un host con su propio uso compartido puede cancelarlo.

Desde el código, defina la propiedad `collaboration` (o prop, en cada enlace):

```ts
editor.newWorkbook(); // a window joining an existing room still needs a workbook open
editor.collaboration = {
	roomId: 'budget-2026',
	serverUrl: 'wss://collab.example.com/rooms', // y-websocket compatible; omit for same-browser only
	user: { name: 'Ada', color: '#2563eb' },
};
editor.addEventListener('collaboration-change', (event) => console.log(event.detail));
```

| Opción      | Notas                                                                                                                                                                        |
| ----------- | ---------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `roomId`    | De 1 a 128 letras, dígitos, guiones o guiones bajos.                                                                                                                         |
| `serverUrl` | URL base de un servidor compatible con y-websocket; se le añade el identificador de la sala.                                                                                 |
| `authToken` | Se envía como parámetro de consulta `token` a `serverUrl`, y como contraseña de la sala sobre WebRTC.                                                                        |
| `provider`  | Una fábrica de proveedor propia (cualquier transporte, o un proveedor de Yjs existente envuelto con `adaptYjsProvider` de `ooxml-core/collab`). Prevalece sobre `serverUrl`. |
| `webrtc`    | Sincronización entre pares mediante el `y-webrtc` del host, creado con `webrtcProvider` de `ooxml-core/collab`.                                                              |
| `session`   | Una `CollabSession` existente creada con `sanitizePayload: sanitizeXlsxPresence`. El editor nunca destruye una sesión que se le ha entregado.                                |
| `user`      | `name` (por defecto `authorName`), `color` (por defecto un color de la paleta), `role` (`viewer` pone el editor en modo de solo lectura).                                    |

Mientras `collaboration` está definida, un libro que se abra después se une a la misma sala; cuando la sala ya tiene un libro, el contenido de la sala sustituye al abierto. Si se establece en `null`, se abandona la sala. Las formas imperativas son `startCollaboration(options)` (se resuelve una vez unido), `stopCollaboration()`, `reconnectCollaboration()`, `collaborationState` y `share()` (abre el cuadro de diálogo Compartir). Todos los enlaces reenvían `collaboration`, notifican `collaboration-change` (`onCollaborationChange`, en Vue `collaboration-change`, en Angular `collaborationChange`, en Svelte `oncollaborationchange`) y exponen `share()` en su manejador; al desmontar el editor se abandona la sala.

## Qué se comparte

- Valores de celda, fórmulas (con sus valores en caché), formatos numéricos y formato de celda.
- Hojas: añadir, cambiar el nombre, mover, eliminar, ocultar y color de la pestaña.
- Alturas de fila, anchuras de columna, filas y columnas ocultas, celdas combinadas y nombres definidos.
- Los filtros y sus criterios, la ordenación guardada, la inmovilización de paneles, los tamaños de una división y las opciones de vista (líneas de cuadrícula, encabezados, valores cero, de derecha a izquierda, fórmulas), la configuración de página, las opciones de impresión y la protección de hoja, cada ajuste por separado; las propiedades del documento y la protección de la estructura del libro.
- Las notas y respuestas, los hipervínculos, los formatos condicionales, la validación de datos, las tablas, los gráficos, la entrada de lápiz, las tablas dinámicas y las imágenes (flotantes y en celdas), cada elemento por separado.
- Las formas, los cuadros de texto, WordArt, las líneas y los conectores, y los grupos de estos con las imágenes y gráficos que contengan; y el orden en que todos los dibujos se superponen. La posición de una forma y lo que es se fusionan por separado, de modo que una persona puede mover un cuadro de texto mientras otra escribe en él.
- Los controles de formulario: una casilla de verificación, un botón de opción, una lista, un control de número o una barra de desplazamiento que una persona pulsa cambia para todos, junto con su celda vinculada.
- SmartArt con sus textos, diseño, colores y estilo.
- El tema (colores, fuentes y efectos), los estilos de celda con nombre, el cálculo manual o automático e iteración, dónde los esquemas tienen su resumen, la imagen de fondo de una hoja, las imágenes de encabezados y pies de página, y las vistas personalizadas.
- La selección de cada persona, dibujada en las cuadrículas de las demás como un contorno de su color con su nombre, y las personas de la sesión como avatares en la barra de título.

Deshacer (Ctrl+Z, la cinta y la Barra de herramientas de acceso rápido) solo deshace sus propias ediciones mientras el libro está compartido; el trabajo de un colaborador nunca se revierte. Cuando se pierde la conexión, el editor lo indica y conserva sus ediciones; se envían cuando la conexión vuelve, y un segundo aviso confirma la reconexión.

Los archivos XLSX, DOCX, PPTX y VSDX incrustados se comparten íntegros aunque se muestren como iconos. Si una persona mueve un objeto mientras otra edita su contenido, se conservan ambos cambios. Cada archivo puede ocupar hasta 16 MB y su vista previa PNG, JPEG o GIF hasta 4 MB. Cada editor lee hasta 512 archivos con un total de 32 MB por hoja. Las versiones anteriores pueden permanecer en la sala tras editar o eliminar el objeto.

Mientras llega la nueva versión de un archivo, puedes mover o eliminar el objeto. Espera a que llegue el archivo antes de editar el contenido. Si dos personas ocupan el último espacio a la vez, una de ellas puede ver un objeto más hasta que haya espacio para que todos lo reciban.

## Qué no se comparte

Cuando dos personas cambian a la vez el mismo elemento o el mismo ajuste, gana el último cambio, igual en todas las ventanas. El zoom, las vistas Normal y Diseño de página, la posición de desplazamiento y la selección son propios de cada persona. Los controles ActiveX, los objetos incrustados no compatibles, SmartArt con un diseño que no es uno de los de Office, y las imágenes de más de 4 MB o en un formato distinto de PNG, JPEG o GIF permanecen en cada ventana y se guardan desde ella (al insertar una imagen así o un objeto no compatible mientras se comparte, un aviso indica que solo está en este dispositivo). La macro de una forma o botón, el hipervínculo de una forma, aquello a lo que está unido un conector y el formato de textos sueltos en SmartArt nunca se envían: permanecen en el archivo que los contiene. Los gráficos y las imágenes no se pueden agrupar ni desagrupar mientras alguien del libro use una versión anterior. Las inserciones y eliminaciones de filas y columnas viajan como las celdas que desplazan, de modo que una edición simultánea de una celda desplazada llega a su dirección anterior. Una fórmula que un colaborador escribió con el nombre de una hoja que se renombró al mismo tiempo conserva el nombre antiguo. Las reglas de conflicto se enumeran en el repositorio `ooxml` (`docs/shared/collab.md`).

## Qué corresponde al anfitrión

El editor no incluye ningún servidor. Su aplicación es responsable del transporte (la URL del servidor o el proveedor), de la autenticación y la autorización (los roles son orientativos en el cliente), de la persistencia de las salas y de cuándo y desde qué ventana se guarda el libro: el editor no coordina guardados simultáneos. Esto no es la coautoría de Excel ni afirma paridad con ella.
