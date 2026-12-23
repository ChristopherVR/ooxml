---
title: Colaboración gestionada por el host
description: Aporte un documento Yjs, la conciencia (awareness) y el estado de sincronización existentes sin dar al visualizador la propiedad del transporte.
---

# Colaboración gestionada por el host

Use `collaboration.externalSession` cuando su aplicación ya gestione la autenticación, un proveedor de Yjs, el almacenamiento sin conexión o una conexión compartida. React, Vue, Angular, Svelte y Vanilla aceptan el mismo contrato. El visualizador gestiona su esquema de diapositivas y la presencia; el host gestiona la conexión, la reconexión, la autorización y la vida útil de los recursos.

```ts
import type { CollaborationConfig, ExternalCollaborationSession } from 'pptx-react-viewer';

// These resources and the store belong to your application, not to a viewer mount.
const session: ExternalCollaborationSession = {
	doc: hostDocument,
	awareness: hostAwareness,
	getSnapshot: () => connectionStore.getSnapshot(),
	subscribe: (listener) => connectionStore.subscribe(listener),
};

const collaboration: CollaborationConfig = {
	roomId: 'presentation-123',
	serverUrl: '', // Required by the shared config, but unused for an external session.
	userName: 'Alice',
	sessionIntent: 'join',
	externalSession: session,
};
```

Importe los tipos desde el paquete de su framework. Pase `collaboration` a la prop o opción habitual del visualizador. El documento debe ser un `Y.Doc` real; la conciencia debe pertenecer a ese documento. Mantenga estable el objeto de sesión y notifique a los suscriptores cuando cambien `status` o `synced`. Una suscripción devuelve una función para cancelarla.

El host y el visualizador deben resolver el mismo runtime de Yjs. El visualizador deja Yjs fuera de su paquete y lo declara como par opcional. Instale `yjs` en la aplicación, tanto para la colaboración integrada como para la gestionada por el host:

```sh
npm install yjs
```

Ver y editar sin colaboración no requiere este par. El host también instala el proveedor y la implementación de conciencia que elija. Deduplique Yjs si su árbol de dependencias contiene varias versiones: los tipos de copias de runtime distintas no pueden mezclarse de forma segura.

## Mantener las imágenes originales en el PPTX {#keeping-original-pictures-in-the-pptx}

Si todos los participantes tienen una copia del paquete de origen, importe `preparePackageSlides` y `packagePictureView` desde `ooxml-core/pptx/editor/render/collaboration-sync`. Es una alternativa opcional a subir las imágenes rasterizadas originales a la sala. No requiere una superposición con base inmutable.

1. Antes de inicializar una sala **vacía**, llame a `preparePackageSlides(slides, fileBytes, budgetBytes)` con las diapositivas cargadas, editadas o no. Pase las diapositivas devueltas a `writeSlidesToYDoc`. Las imágenes y los fondos sin editar, incluida una imagen de diseño o de patrón que muestran muchas diapositivas, se comparten por su ruta en el paquete. Si el resultado es `'unsupported-media'` o `'size-limit'`, no inicialice la sala. El presupuesto cubre cada imagen que las diapositivas preparadas llevan en línea, tanto las URL de datos que se conservan como las URL locales convertidas, pero no el resto del documento codificado. Compruebe el límite de su transporte por separado.
2. Solo para mostrar, llame a `packagePictureView(roomSlides, urls)`. Cargue cada ruta de `missing` con `getImageData(path)` del controlador abierto, guarde los resultados (incluido `undefined`) en un mapa limitado a esa carga, vuelva a llamar a la función y muestre `display`. Siga editando y guardando las diapositivas originales de la sala.

Use esto solo cuando todos los clientes admitan esta convención. Un cliente que se une necesita las mismas partes multimedia en las rutas originales, en cualquier carpeta del paquete. En las diapositivas de la sala, `backgroundImagePath` sustituye a la imagen de fondo. Al cargar, se anota `packageFingerprint` en todas las diapositivas y en cada elemento cuyas rutas de imagen se establecen: un resumen de los nombres, los valores CRC-32 y los tamaños de las partes de imagen del paquete. Son datos simples, así que las ediciones, deshacer, `structuredClone`, los mensajes a workers y JSON los conservan. Una ruta solo es de confianza cuando la huella que la acompaña coincide con `fileBytes` y la parte existe. Guardar mantiene válida la huella, salvo que añada, quite o reescriba una parte de imagen. Después de guardar así, inicialice con el archivo que cargó o vuelva a cargar el archivo guardado. Las imágenes de otra presentación, como las de diapositivas que añade `mergePresentation` o los elementos pegados, conservan la huella de esa presentación. Conservan sus datos en línea, y `preparePackageSlides` devuelve `'unsupported-media'` cuando esa imagen solo tiene una ruta o una URL local de la página. Como el directorio ZIP, la huella distingue las partes por CRC-32 y tamaño, no por un resumen criptográfico de sus bytes. Una ruta que coincide se acepta tal cual, así que una edición debe eliminarla. Edite los fondos con `mergeSlidePatch` de `ooxml-core/pptx/editor/render/slide-background-patch` o con los parches de fondo integrados, que eliminan la ruta cuando la imagen se reemplaza o se quita. Reemplace una imagen con `replacePicturePatch` de `ooxml-core/pptx`, que elimina sus rutas y establece `imageDataEdited`. Después de eliminar y guardar, deshacer puede volver a conectar las imágenes normales de las diapositivas si sus partes siguen en el paquete. No restaura las imágenes de una parte de notas eliminada ni los datos multimedia que faltan. Las viñetas de imagen locales requieren una subida asíncrona y devuelven `'unsupported-media'`. Para exportar a PDF, pase las diapositivas de la sala y `loadImage: path => handler.getMediaArrayBuffer(path)`, también para las páginas de notas y los fondos. El renderizador de impresión necesita bytes, no URL de visualización.

## Compartir solo los cambios de un PPTX inmutable {#sharing-only-changes-to-an-immutable-pptx}

Si todos los participantes tienen el mismo archivo original, importe `openPptxOverlay` de `ooxml-core/pptx/editor/render/collaboration-overlay`. Use `initialize: true` solo al crear en exclusiva una sala vacía. Antes de unirse, restaure y sincronice la sala. Use una sola capa activa por objeto `room` para evitar que dos editores compartan el mismo ID de cliente de Yjs.

Después de llamar a `await openPptxOverlay({ source, room, initialize, onError })`, pase `room` y `overlay.awareness` al proveedor. Configure el visor con `externalSession: overlay.session(connectionStore)` y `sessionIntent: 'join'`.

Guarde `room` por separado del original inmutable `source` (`Uint8Array`). No sustituya el original por una exportación. El registro solo crece: coordine el cambio a una nueva base y sala antes de alcanzar el límite. Compruebe `overlay.error` antes de confirmar el guardado. Si se produce un error, detenga la edición y permita recuperar los cambios locales. Llame a `overlay.destroy()` tras desmontar el visor, guardar los cambios y desconectar el proveedor.

Cada cliente guarda las copias de los gráficos en su propio paquete. Si un colaborador elimina la diapositiva de origen mientras otro pega su gráfico, el siguiente guardado aún puede resolver el gráfico a partir de la presentación original. Use el mismo archivo base para todos los participantes. La sala por sí sola no puede aportar un gráfico de origen ni un objeto incrustado que falte.

## Uso del contrato de colaboración compartido {#using-the-shared-collaboration-contract}

Word, Excel y Visio aceptan una única forma de opción `collaboration` desde `ooxml-core/collab` (`CollaborationOptions`: `roomId`, `serverUrl`, `provider`, `session`, `user`, `intent`). PowerPoint acepta la misma forma en su prop `collaboration`, junto con su propio `CollaborationConfig`, de modo que un host que integre varios productos puede entregarles una sola sesión:

```ts
import { createCollabSession, transportProvider } from 'ooxml-core/collab';

const session = createCollabSession({ roomId, provider: transportProvider({ transport }), user });
// <PowerPointViewer collaboration={{ session, user: { name: 'Ada' }, intent: 'join' }} />
```

- `session` es prestada: pasa a ser el `externalSession`, y el visualizador nunca la destruye. El host la crea, la conecta y la destruye. `roomId` toma por defecto la sala de la sesión.
- `user.name`, `color`, `avatar` y `role` se asignan a `userName`, `userColor`, `userAvatar` y `role`; `intent` se asigna a `sessionIntent`. Los campos heredados explícitos prevalecen cuando se establecen ambos.
- Cada enlace ejecuta el mismo `resolveCollaborationConfig` (desde `ooxml-ui/pptx`) donde lee la prop, de modo que se comportan de forma idéntica. Un `CollaborationConfig` heredado se devuelve sin cambios.

Sin una `session`, las mismas opciones también cubren los casos en que un host no quiere construir una sesión:

```ts
// Your own transport: the viewer opens and destroys the session around it.
collaboration = { roomId, provider: transportProvider({ transport }), user: { name: 'Ada' } };
// No server: tabs and windows of this browser share over a BroadcastChannel.
collaboration = { roomId, user: { name: 'Ada' } };
```

El transporte se elige en el orden compartido: `session` (prestada, nunca destruida) > `provider` > `serverUrl` > BroadcastChannel. Para `provider` y para la sala de BroadcastChannel, el visualizador llama a `openCollaborationSession` (el runtime de `ooxml-core/collab` solo se importa entonces, compartiendo la única copia de Yjs), presenta la sesión por el mismo camino de sesión prestada que sigue una `session` del host, y la destruye al detener, al desmontar o cuando cambia la configuración. La sesión es editable una vez sincronizada, o tras el periodo de gracia para un par solitario en una malla; `intent: 'join'` sigue esperando la presentación de la sala, y `role: 'viewer'` permanece de solo lectura. El estado informa `connecting` mientras se abre la sesión y `error` si el nombre de la sala no es válido o el navegador no tiene BroadcastChannel.

Una `CollaborationConfig` heredada conserva sus transportes: `serverUrl` selecciona y-websocket, y `transport: 'webrtc'` o un `serverUrl` vacío selecciona y-webrtc sin servidor (que también sincroniza las pestañas del mismo navegador). Solo la entrada del contrato compartido que no indica `serverUrl` ni `transport` usa la sala de BroadcastChannel. La presencia del visualizador y el latido de identidad de la sesión comparten el campo `presence` de la conciencia; el visualizador conserva su carga de diapositiva y cursor entre latidos, de modo que los cursores remotos siguen visibles.

## Informar del estado compartido {#reporting-the-shared-state}

Cada enlace informa del mismo `CollaborationState` que informan Word, Excel y Visio (`active`, `roomId`, `status`, `synced`, `people`, con la persona local marcada como `self`; el tipo se importa de `ooxml-core/collab` y también lo reexporta cada paquete). Se dispara cuando una sesión empieza o se detiene (el estado apagado, `status: 'off'`) y cuando cambian el estado, la marca de sincronizado o las personas, tanto en sesiones gestionadas por el host como en las gestionadas por el visualizador, y nunca repite un estado sin cambios:

| Enlace  | Notificación                                               |
| ------- | ---------------------------------------------------------- |
| React   | prop `onCollaborationChange`                               |
| Vue     | evento `collaboration-change`                              |
| Angular | salida `collaborationChange`                               |
| Svelte  | prop de callback `oncollaborationchange`                   |
| Vanilla | opción `onCollaborationChange` y `getCollaborationState()` |

Vanilla conserva `onCollaborationStatus` y `getCollaborationStatus()` para el estado de conexión sin procesar.

## La preparación es decisión del host {#readiness-is-the-host-s-decision}

`getSnapshot()` devuelve `{ status, synced }`. El estado es `connecting`, `connected`, `disconnected` o `error`. `synced` significa que el documento autoritativo está disponible y que el visualizador puede publicar ediciones. Es independiente del estado de la red:

- Mantenga `synced: false` mientras se carga o se hidrata el documento compartido. Ningún tiempo de espera habilita las escrituras en nombre del host.
- Ponga `synced: true` tras la sincronización inicial. Las diapositivas existentes de la sala se adoptan antes de que pueda publicarse cualquier presentación local de arranque.
- Manténgalo en true durante un periodo sin conexión si las ediciones pueden quedar en cola en el proveedor de Yjs del host.
- Póngalo en false para que el editor sea de solo lectura y suspenda la escritura duradera durante una nueva sincronización. La edición se reanuda cuando se adopta el estado autoritativo de la sala.

El texto aceptado en línea y las vistas previas de gestos se escriben de forma síncrona en el documento prestado, de modo que un cambio posterior de preparación no puede descartar una pulsación final en cola. El proveedor del host puede seguir agrupando el tráfico de red. Una edición de texto activa se cierra cuando se revoca la preparación; al reanudar se adopta la sala autoritativa en lugar de reproducir un borrador local obsoleto.

Use `sessionIntent: 'create'` para el participante que puede sembrar una sala vacía, y `'join'` para los participantes cuya presentación de arranque no debe sembrarla. Un File > Open explícito sigue siendo una sustitución intencionada. Coordine la creación de la sala en el host; esto no es autorización en el servidor ni un protocolo de elección.

## Propiedad y persistencia {#ownership-and-persistence}

El visualizador nunca crea un segundo proveedor, no desconecta el proveedor del host y no destruye el documento o la conciencia suministrados. Al desmontarse, elimina sus escuchas y restaura solo el campo de presencia que todavía le pertenece. Los demás campos de conciencia y las escrituras posteriores del host se conservan. Use un único escritor activo de presencia de diapositiva por instancia de conciencia.

El host puede persistir las actualizaciones de Yjs directamente. Como alternativa, designe a un participante con `role: 'owner'` y `onWriteBack(bytes)` para recibir instantáneas PPTX con antirrebote, usando el mismo PPTX de origen y las mismas opciones de guardado que el editor. Las instantáneas pendientes y en vuelo se cancelan si la sesión termina o el host revoca la preparación. La elección del escritor sigue siendo responsabilidad del host. Devuelva una promesa desde `onWriteBack` para confirmar el almacenamiento: el visualizador informa `saving`, `saved` o `failed` en `collaborationState.writeBack` (solo para propietarios), serializa las escrituras (una en vuelo; los cambios posteriores se agrupan en un único seguimiento) y reintenta un rechazo como `writeBackRetry` (`{ attempts, baseDelayMs?, maxDelayMs? }`) indica; un retorno simple se cuenta como confirmado de inmediato. Una escritura pendiente se vacía en `pagehide` y cuando la página pasa a estado oculto. Los navegadores no esperan el trabajo asíncrono al descargar una página, así que una escritura que necesite un viaje de red todavía puede perderse al cerrar. Un host cuya `write` deba sobrevivir a un cierre debe enviar los bytes con `navigator.sendBeacon(url, bytes)` o con `fetch(url, { method: 'PUT', body: bytes, keepalive: true })`, que el navegador completa después de que la página desaparezca (los cuerpos keepalive están limitados a unos 64 KiB, así que un documento grande puede seguir sin llegar).
Una sesión activa con `role: 'viewer'` hace que el editor sea de solo lectura y bloquea la publicación, tanto para la colaboración integrada como para la gestionada por el host. El servidor debe aplicar el control de acceso de forma independiente.

## Límites de integración {#integration-boundaries}

El visor controla `pptx:slides`, `pptx:assets` y `pptx:media` y sus tipos Yjs anidados. La sala transfiere las imágenes y los medios incrustados mediante `pptx:media` (hasta 16 MiB por sala o 128 KiB en una sala entre pares). Proporcione a todos el mismo PPTX para los patrones, diseños y tema. Use claves Yjs separadas para datos de la aplicación. Evite conciliar instantáneas completas desde el host.

Los archivos insertados durante la sesión, y lo que trae consigo un elemento pegado desde otra presentación (el libro de un gráfico, por ejemplo), cuentan para el mismo presupuesto. Un archivo que ya no cabe se queda con la persona que lo añadió: allí la diapositiva lleva el aviso `COLLABORATION_MEDIA_UNSENT`, y para los demás `COLLABORATION_MEDIA_WITHHELD`, y el visualizador lo indica. Al pegar desde otra presentación, lo que no cabe se omite para todos y el aviso lo nombra. Con `storeMedia` solo cuenta lo que contiene la propia sala: un archivo guardado en su almacenamiento es una referencia y no cuesta nada, pero las partes de un elemento pegado se quedan en la sala y nunca se entregan a `storeMedia`.

Compruebe los límites de mensajes y de persistencia del host con presentaciones representativas, incluidas la actualización inicial del documento y `Y.encodeStateAsUpdate(doc)` tras editar. El tamaño de un archivo PPTX comprimido no es su tamaño de instantánea Yjs: el esquema compartido también transporta XML analizado, metadatos de formas y grupos y cargas de recursos. Mover las imágenes fuera del documento por sí solo puede no bastar. Esta API de sesión no añade fragmentación de transporte ni cambia los límites del host.

No añade integración con un backend de comentarios, una implementación nueva de deshacer solo local, ni sincronización de cada campo de nivel de presentación. Valide esos flujos por separado antes de exponerlos en un producto colaborativo. Reabrir la presentación en PowerPoint nativo también es una comprobación de fidelidad distinta de la convergencia entre dos pares en el navegador.

### Versiones distintas en una sala {#mixed-versions}

Actualice a todos los participantes antes de que se pegue entre presentaciones. Una imagen, un gráfico, un SmartArt, un clip o un objeto incrustado que se pega desde otra presentación lleva sus propias partes a la sala. La versión 3.0.0 no las conoce: un participante que aún la tenga no puede guardar mientras haya un elemento así en una diapositiva. Podrá guardar de nuevo cuando se elimine el elemento o cuando tenga la versión nueva. Lo mismo vale para un owner cuyo `onWriteBack` almacena la presentación, así que actualice primero ese cliente.

### Medios en el almacenamiento del host {#host-stored-media}

Un host que ya almacena archivos puede mantener fuera de la sala las imágenes y los medios nuevos. Configure el documento de la sala antes de que el visualizador escriba en él:

```ts
import { configureCollaborationMedia } from 'ooxml-core/pptx/editor/render/collaboration-sync';

configureCollaborationMedia(doc, {
	// Se llama una vez por cada archivo nuevo que comparte esta página. Devuelva la referencia que
	// se debe conservar, o undefined para poner los bytes en la sala como antes.
	storeMedia: async ({ bytes, type }) => (await uploadFile(bytes, type)).id,
	// Se llama en cada participante que muestra el archivo. Cualquier participante puede escribir
	// cualquier referencia en la sala: compruebe que el archivo se almacenó para esta sala o
	// presentación, y que este usuario puede leerlo.
	loadMedia: async (reference) =>
		new Uint8Array(await (await downloadFile(reference)).arrayBuffer()),
	// Opcional: mostrar los medios leídos mediante URL data:, para una política de seguridad de
	// contenido que no permita a la página leer de nuevo sus propias URL blob: (guardar la
	// presentación las lee).
	preferDataUrls: true,
});
```

La sala guarda entonces `{ t: <tipo MIME>, r: <referencia>, n: <tamaño> }` por cada archivo nuevo en lugar de sus bytes, y la referencia no cuenta para el presupuesto de medios de la sala. Con `storeMedia` configurado, una imagen insertada desde una URL `data:` también se comparte como token de medio, en lugar de como su texto base64 en la diapositiva. Una URL `data:` que la sala ya tiene como texto se mantiene como está.

Un participante dibuja el archivo cuando su `loadMedia` devuelve los bytes; hasta entonces la diapositiva conserva el token y no dibuja nada. Se leen algunos archivos a la vez, así que `loadMedia` siempre debe resolverse. Cuando una lectura falla, o un participante no tiene `loadMedia`, la diapositiva lleva un aviso `COLLABORATION_MEDIA_UNREADABLE` y el visualizador indica que no se pudo leer el archivo. Configure una nueva función `loadMedia` para volver a intentar esos archivos. Un participante con una versión anterior informa del archivo como retenido (`COLLABORATION_MEDIA_WITHHELD`). Dé a todos los participantes el mismo `loadMedia`.

::: warning Compruebe a qué pertenece una referencia
"Este usuario puede leer el archivo" no basta. Un participante puede escribir en la sala la referencia del archivo privado de otro usuario, y el visualizador de un usuario que sí puede leerlo lo mostraría allí. El visualizador nunca devuelve a la sala ni a `storeMedia` los bytes que obtuvo de `loadMedia`, pero solo su comprobación mantiene fuera de esta sala los archivos de otras presentaciones.
:::

Si `storeMedia` rechaza o no devuelve nada, los bytes van a la sala como antes. Mientras se ejecuta, la diapositiva ya tiene el token del archivo: si la página se cierra antes de que `storeMedia` termine, ningún participante puede mostrar ese archivo. Espere a que terminen las subidas en curso antes de cerrar el visualizador.

## Probar las demostraciones {#trying-the-demos}

Inicie el relé de demostración (`bun run collab`) y una demostración de framework, y luego abra:

```text
/?externalSession=1&room=example&sample=1&server=ws://localhost:1234
```

Un segundo participante usa la misma sala sin `sample=1`. La franja del host expone los controles de preparación y de montaje del editor, conservando el documento y el proveedor. La demostración desactiva BroadcastChannel para que la sincronización use el relé WebSocket.

Añada `&headless=1` para probar una interfaz personalizada en cualquiera de las cinco demostraciones. Estos ejemplos usan los bloques públicos del enlace sin montar un visualizador completo oculto. Su botón Guardar, gestionado por el host, llama a la ruta pública de serialización; el selector de zoom le permite comprobar los cursores remotos y los contornos de selección a distintas escalas.

Consulte [Hooks de React](/react/hooks), [Colaboración en Vue](/vue/collaboration), [Colaboración en Angular](/angular/collaboration), [Colaboración en Svelte](/svelte/collaboration) y [Interfaces personalizadas en Vanilla](/vanilla/api#custom-shell-collaboration) para cada composición.

Para una aplicación completa alrededor de esta opción (cuentas, relé con permisos comprobados, cambios de acceso en vivo, versiones del propietario y una ruta de IA protegida), consulte [Revisión dentro de su aplicación](/es/guide/review-workflow).
