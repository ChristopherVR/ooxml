# Componente web

Todos los adaptadores montan el mismo elemento personalizado `<docx-editor>`. Úselo directamente cuando su página no tenga framework, o tenga uno sin adaptador. `docx-vanilla-viewer` lo registra (`registerDocxEditor()`); `ooxml-ui/docx` es el mismo elemento.

[Pruebe la demo](/demo-vanilla/) · [Contrato de los adaptadores](/es/bindings) · [API del elemento](/es/api)

## Instalación

```bash
npm install docx-vanilla-viewer
```

Dependencia de pares: ninguna; no requiere framework. El paquete incorpora `docx-core`, `ooxml-core` y `ooxml-ui`, y reexporta la API del modelo de Word (`createDocument`, `loadDocument`, `loadDocx`, `saveDocx` y los tipos), así que basta una instalación. Use un solo paquete de editor de Word por aplicación: cada uno registra el mismo elemento `<docx-editor>`. El editor se da estilo en su propio shadow root; dé a su host una altura.

## Uso

```html
<docx-editor id="editor" file-name="Report.docx" locale="de" theme="dark"></docx-editor>
<script type="module">
	import { registerDocxEditor } from 'docx-vanilla-viewer';
	registerDocxEditor();
	const editor = document.querySelector('#editor');
	editor.addEventListener('document-load', (event) => console.log(event.detail.fileName));
	editor.addEventListener('zoom-change', (event) => console.log(`${event.detail}%`));
	const bytes = await (await fetch('/report.docx')).arrayBuffer();
	await editor.load(bytes);
</script>
```

Atributos: `locale`, `read-only`, `file-name`, `review-author`, `review-display`, `theme`, `show-thumbnails` y `show-toolbar` (`DOCX_EDITOR_ATTRIBUTES`). Todo lo demás es una propiedad.

## Propiedades

Todas las propiedades son opcionales.

| Propiedad                     | Tipo                                         | Predeterminado                | Qué hace                                                                                                                                                                                                |
| ----------------------------- | -------------------------------------------- | ----------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `documentModel`               | `DocumentModel`                              | ninguno (documento en blanco) | El documento que se muestra. Un objeto distinto reemplaza el documento; el modelo que emitió el editor nunca se vuelve a asignar.                                                                       |
| `readOnly`                    | `boolean`                                    | `false`                       | El interruptor de solo lectura del host. Un rol `viewer`, `capabilities.edit` desactivado, un documento firmado o un archivo en la nube que no se puede editar también hacen el editor de solo lectura. |
| `fileName`                    | `string`                                     | `Document1.docx`              | Nombre en la barra de título, usado por Guardar y Descargar. Se reenvía al establecerse o cambiar.                                                                                                      |
| `reviewAuthor`                | `string`                                     | `Author`                      | Autor de los cambios con seguimiento y de los comentarios.                                                                                                                                              |
| `reviewDisplay`               | `'all' \| 'simple' \| 'final' \| 'original'` | `'all'`                       | Cómo se muestran los cambios con seguimiento.                                                                                                                                                           |
| `locale`                      | `string`                                     | `'en'`                        | Idioma de la interfaz: `en`, `fr`, `de`, `es`, `zh-CN`, `ja`, `ko` o una etiqueta que se asigna a uno de ellos.                                                                                         |
| `theme`                       | `'light' \| 'dark' \| 'auto'`                | `'auto'`                      | Esquema de color del marco; consulte [Temas](/es/theming).                                                                                                                                              |
| `themeColors`                 | `Partial<EditorTheme>`                       | ninguno                       | Sustituciones que se aplican como propiedades personalizadas `--dve-*`.                                                                                                                                 |
| `showToolbar`                 | `boolean`                                    | `true`                        | Muestra la cinta.                                                                                                                                                                                       |
| `showThumbnails`              | `boolean`                                    | `false`                       | Panel de miniaturas de página (Diseño de impresión).                                                                                                                                                    |
| `hiddenActions`               | `RibbonActionInput[]`                        | `[]`                          | Controles de la cinta que se ocultan por id (`RIBBON_ACTION_IDS`).                                                                                                                                      |
| `ribbonAddIns`                | `RibbonAddInTab[]`                           | ninguno                       | Pestañas de la cinta del host, después de las de Word.                                                                                                                                                  |
| `customization`               | `WordCustomization \| null`                  | `null`                        | Capacidades, pestañas ocultas, páginas de backstage y comandos del menú contextual. Mantenga estable el objeto.                                                                                         |
| `atomicFields`                | `boolean`                                    | `false`                       | Cada campo del cuerpo es una unidad.                                                                                                                                                                    |
| `highlightEditableControls`   | `boolean`                                    | `false`                       | Sombrea los controles de contenido editables en el Diseño de impresión.                                                                                                                                 |
| `contentLockAllowsFormatting` | `boolean`                                    | `false`                       | Formato de carácter dentro de los controles de contenido bloqueados.                                                                                                                                    |
| `fieldShading`                | `'never' \| 'always' \| 'selected'`          | `'never'`                     | Sombreado de campos de Word (solo visualización).                                                                                                                                                       |
| `decorations`                 | `DocxDecoration[]`                           | `[]`                          | Recuadros del host sobre los destinos en el Diseño de impresión (solo visualización).                                                                                                                   |
| `readAloud`                   | `ReadAloudOptions \| null`                   | `null`                        | Opciones de Leer en voz alta (`stopOnEdit`).                                                                                                                                                            |
| `collaboration`               | `DocxCollaborationOptions \| null`           | `null`                        | Comparte el documento en una sala mientras está definido; `null` sale. Mantenga estable el objeto.                                                                                                      |
| `storage`                     | `DocumentStorage \| null`                    | `null`                        | Almacenamiento del host para Archivo > Guardar y Abrir.                                                                                                                                                 |
| `fileProviders`               | `CloudFileProvider[] \| null`                | `null`                        | Ubicaciones en la nube en Archivo > Abrir.                                                                                                                                                              |
| `onlineVideoHosts`            | `string[] \| null`                           | `null`                        | Sitios que puede incrustar Insertar > Vídeo en línea.                                                                                                                                                   |
| `onlineVideoSearch`           | `OnlineVideoSearchProvider \| null`          | `null`                        | Búsqueda de vídeos del host.                                                                                                                                                                            |
| `buildingBlocksStore`         | `WordBuildingBlocksStore \| null`            | `null`                        | Bloques de construcción compartidos por todos los documentos.                                                                                                                                           |
| `fieldFileSource`             | `WordFieldFileSource \| null`                | `null`                        | Abre los archivos que nombran INCLUDETEXT e INCLUDEPICTURE al actualizar campos.                                                                                                                        |
| `documentSigner`              | `PackageSigner \| null`                      | `null`                        | Clave de firma para Firmar.                                                                                                                                                                             |
| `fonts`                       | `HostFontsOption`                            | ninguno                       | Archivos de fuente registrados antes del diseño e incrustados en la exportación a PDF.                                                                                                                  |
| `limits`                      | `DocxLoadLimits`                             | predeterminados del núcleo    | Límites del paquete para las cargas posteriores.                                                                                                                                                        |

`collaboration`, `customization`, `storage`, `fileProviders` y los demás objetos se reenvían cuando cambia el objeto, así que manténgalos estables en lugar de crear un literal nuevo en cada actualización. Un `documentModel` distinto reemplaza el documento; nunca cambie un modelo in situ.

## Eventos

| Evento DOM             | Carga                                            | Cuándo                                                                      |
| ---------------------- | ------------------------------------------------ | --------------------------------------------------------------------------- |
| `document-change`      | `DocumentModel`                                  | Se editó el documento.                                                      |
| `document-error`       | `Error`                                          | Falló una carga, un guardado, una impresión o una edición.                  |
| `document-warning`     | `string`                                         | Un aviso no fatal.                                                          |
| `document-load`        | `{ model, fileName, source }`                    | Se muestra un documento y está listo (`source`: `file`, `cloud` o `model`). |
| `live-status`          | `{ state, connection, received }`                | Han empezado los cambios en vivo, o ha cambiado su estado.                  |
| `dirty-change`         | `boolean`                                        | Aparecieron o se borraron los cambios sin guardar.                          |
| `page-change`          | `{ page, pageCount }`                            | Cambió la página o el número de páginas del Diseño de impresión.            |
| `zoom-change`          | `number`                                         | Cambió el zoom, en porcentaje.                                              |
| `mode-change`          | `{ mode, view }`                                 | Cambió el modo de edición o la vista del documento.                         |
| `readonly-change`      | `(readOnly, { readOnly, locked, hostReadOnly })` | Cambió Edición / Visualización; refleje `hostReadOnly`.                     |
| `selection-change`     | `DocxSelectionRange \| null`                     | La selección del cuerpo se movió.                                           |
| `field-select`         | `FieldSelection`                                 | La selección llegó a otro campo del cuerpo.                                 |
| `file-command`         | `CustomEvent<FileCommandDetail>`                 | Cancelable: `preventDefault()` asume un comando de Archivo.                 |
| `ribbon-action`        | `RibbonAction`                                   | Se usó un control de la cinta.                                              |
| `ribbon-customize`     | `string[]`                                       | Cambiaron los comandos de la cinta mostrados; guarde los ids.               |
| `office-ribbon-add-in` | `{ tab, command }`                               | Se eligió un comando de una pestaña del host.                               |
| `collaboration-change` | `DocxCollaborationState`                         | Empezó o se detuvo la compartición, se reconectó o cambiaron las personas.  |

`readonly-change` lleva `{ readOnly, locked, hostReadOnly }`; `file-command` es el propio evento cancelable. Cuando refleje `readOnly`, guarde `hostReadOnly`, para que un rol `viewer` en una sala compartida nunca se convierta en su propia configuración.

## El manejador imperativo

El elemento es su propio manejador. Sus métodos son los del manejador (salvo `getSelection`, que es `getSelectionRange()` en el elemento) más el resto de la [API del elemento](/es/api): `saveBytes()`, `exportPdf()`, `reveal()`, `applyDocumentModel()`, `focusText()` y los métodos de colaboración.

```ts
editor.goToPage(2);
editor.setMode('view');
console.log(editor.getZoom(), editor.getView(), editor.dirty);
```

| Miembro                                                  | Devuelve                     | Qué hace                                                                          |
| -------------------------------------------------------- | ---------------------------- | --------------------------------------------------------------------------------- |
| `element`                                                | `DocxEditorElement`          | El `<docx-editor>`, para la [API del elemento](/es/api).                          |
| `load(bytes)`                                            | `Promise<void>`              | Abre bytes de `.docx`, `.doc` o PDF.                                              |
| `save()`                                                 | `Promise<Blob>`              | El `.docx` guardado; `dirty` se mantiene hasta `markClean()`.                     |
| `download(fileName?)`                                    | `Promise<void>`              | Guarda, descarga y marca como limpio.                                             |
| `markClean()`                                            | `void`                       | Declara guardado el contenido.                                                    |
| `openCloudFile(file)`                                    | `Promise<void>`              | Abre un archivo de un `CloudFileProvider`.                                        |
| `setLiveEnabled(isEnabled)`                              | `void`                       | Activa o desactiva el autoguardado y los cambios en vivo.                         |
| `dirty`                                                  | `boolean`                    | Cambios sin guardar (vuelva a leerlo en `dirty-change`).                          |
| `getPage()`, `getPageCount()`                            | `number`                     | Página y número de páginas del Diseño de impresión; `1` sin páginas.              |
| `goToPage(page)`, `nextPage()`, `previousPage()`         | `boolean`                    | Navegación por páginas; `false` cuando no hay adónde ir.                          |
| `getZoom()`, `setZoom(percent)`, `zoomIn()`, `zoomOut()` | `number` / `boolean`         | Zoom en porcentaje (de 25 a 200, en pasos de 10).                                 |
| `undo()`, `redo()`, `canUndo()`, `canRedo()`             | `boolean`                    | Historial; `false` mientras es de solo lectura, se carga o no hay nada que hacer. |
| `getSelection()`                                         | `DocxSelectionRange \| null` | La selección del cuerpo en posiciones de automatización.                          |
| `getMode()`, `setMode(mode)`                             | `'edit' \| 'view'`           | Modo de edición efectivo; `setMode` fija el interruptor del host.                 |
| `getView()`, `setView(view)`                             | `DocumentView` / `boolean`   | `print`, `draft`, `web`, `read`, `outline` o `focus`.                             |

Antes del montaje y después del desmontaje, los métodos lanzan `Editor is not mounted` (los asíncronos rechazan la promesa), `markClean()` no hace nada y `dirty` vale `false`. Ejecute el código que necesite un documento desde el evento de carga del documento: el número de páginas, el zoom y la selección entonces lo describen.

## Estado reactivo

Escuche los eventos; cada uno indica qué getter debe volver a leer. El mapa de eventos del elemento (`DocxEditorEventMap`) tipa `addEventListener` para TypeScript. Para una única instantánea que siga a todos ellos, `createWordEditorState(element)` de `docx-vanilla-viewer` funciona con un elemento que usted creó: `current`, `subscribe(run)` y `dispose()`.

## Bloques de construcción

`mountEditorSurface(host, options)` (de cualquier paquete) monta solo la superficie del documento, sin la cinta; los [bloques de construcción](/es/building-blocks#vanilla) de vanilla se construyen sobre ella.

Consulte [Bloques de construcción](/es/building-blocks) para cada campo y el modelo de `actions`.

## Limpieza

Quitar el elemento de la página libera sus vistas, sus ventanas emergentes y sus fuentes del host; una sala a la que se unió se abandona cuando permanece fuera más allá de la tarea actual (un cambio de padre conserva la sala). Llame usted mismo a `stopCollaboration()` para salir de inmediato.

## Colaboración

Defina `collaboration` para compartir el documento cargado en una sala, y `null` para salir; `collaboration-change` informa del estado (`{ active, roomId, status, synced, people }`) y los bloques de construcción lo conservan como `collaboration`. Un rol `viewer` bloquea la edición (`getMode()` devuelve `view`). Consulte [Colaboración](/es/collaboration).

## Temas

`theme` es `light`, `dark` o `auto` (sigue el ámbito `data-office-theme` más cercano y, después, el sistema). El marco lee los tokens compartidos `--office-*`, así que un ancestro `data-office-theme` da al editor el mismo tema que al resto de la página; `themeColors` aplica encima las sustituciones `--dve-*` de Word. El tema nunca cambia el documento. Consulte [Temas](/es/theming).

## Colaboración, valores predeterminados y asistente

El elemento `<docx-editor>` no tiene gancho de framework. Para la sala y el asistente, use los ayudantes de `docx-vanilla-viewer` y siga el elemento: `createWordCollaboration()` y `createWordAssistant(options?)`, cada uno con `follow(element)`. La propiedad `collaboration` del elemento comparte el documento como se describe en [Colaboración](/es/collaboration).

```js
import { createWordAssistant } from 'docx-vanilla-viewer';
const assistant = createWordAssistant({ mode: 'review' });
assistant.follow(element); // el elemento <docx-editor>
```

Las reglas, los modos y los límites están en [Colaboración, valores predeterminados y asistente](/es/host-features).
