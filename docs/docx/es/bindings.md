# Adaptadores de framework

Todos los adaptadores montan `<docx-editor>` mediante la misma función `mountEditor`. Una asignación de propiedad es una sustitución externa del documento, no un evento de edición. `document-change` transporta directamente un `DocumentModel`; `document-error` transporta un `Error`. Ambos eventos burbujean a través del límite del shadow DOM.

Todos los adaptadores, incluido `mountEditorSurface`, aceptan `limits?: DocxLoadLimits`. Por ejemplo, pase `limits: { maxInputBytes: 100 * 1024 * 1024 }` para admitir paquetes DOCX de hasta 100 MiB en lugar de los 50 MiB predeterminados. Los campos omitidos conservan sus valores predeterminados. Los cambios se aplican a las cargas posteriores, incluidas `load(bytes)` y Archivo > Abrir. Si usa el elemento directamente, defina `<docx-editor>.limits`.

React:

```tsx
import { WordEditor } from 'docx-react-viewer';
<WordEditor documentModel={model} readOnly={false} onDocumentChange={setModel} />;
```

`ref` expone el [manejador imperativo](#el-manejador-imperativo): `element`, `load(bytes)`, `save()`, `download()`, `markClean()`, `openCloudFile()`, `setLiveEnabled()`, `dirty`, y los miembros de página, zoom, historial y modo.

Vue:

```vue
<script setup>
import { WordEditor } from 'docx-vue-viewer';
</script>
<template>
	<WordEditor :document-model="model" @document-change="model = $event" />
</template>
```

Angular:

```ts
import { WordEditorComponent } from 'docx-angular-viewer';
// Add WordEditorComponent to your standalone component imports.
```

```html
<word-editor [documentModel]="model" [readOnly]="false" (documentChange)="model = $event" />
```

Svelte 5:

```svelte
<script>
	import WordEditor from 'docx-svelte-viewer';
	let model = $state(initialDocument);
</script>

<WordEditor documentModel={model} ondocumentchange={(next) => (model = next)} />
```

SolidJS:

```tsx
import { createSignal } from 'solid-js';
import { WordEditor } from 'docx-solid-viewer';

function DocumentEditor() {
	const [model, setModel] = createSignal(initialDocument);
	return <WordEditor documentModel={model()} onDocumentChange={setModel} />;
}
```

Solid utiliza las mismas opciones `documentModel`, `readOnly`, `locale`, `onDocumentChange` y `onDocumentError` que el adaptador compartido. Use `editorRef` para obtener el [manejador](#el-manejador-imperativo) del editor montado. El propietario de Solid limpia el editor y sus escuchadores cuando el componente se desmonta.

Elemento personalizado:

```ts
import { registerDocxEditor } from 'docx-vanilla-viewer';
registerDocxEditor();
const element = document.createElement('docx-editor');
element.documentModel = model;
document.body.append(element);
```

El adaptador de montaje vanilla se exporta desde `docx-vanilla-viewer` y devuelve las operaciones update, destroy, load, save y element. Evita reinicios por realimentación cuando un componente padre devuelve el modelo emitido. Proporcione un objeto nuevo para los cambios de modelo externos; modificar un modelo in situ no es un mecanismo de reactividad admitido.

Los paquetes de framework usan sus propias APIs nativas de ciclo de vida y de referencias. Ninguna plantilla de framework contiene una barra de herramientas, un renderizador de páginas ni una implementación de comandos de documento. Las importaciones de SSR no registran elementos; el montaje es una operación del cliente. El contrato actual del navegador valida las versiones instaladas, no todas las versiones históricas de las dependencias peer.

Defina la propiedad opcional `locale` en cualquier editor de framework para localizar la cinta de opciones y los controles de búsqueda (`en`, `fr`, `de`, `es`, `zh-CN`, `ja` o `ko`; por ejemplo, `locale="de"`). Esto afecta solo al texto de la interfaz; no traduce el contenido del documento.

## Marco de la ventana y comandos de archivo {#window-chrome-and-file-commands}

El editor dibuja el marco estilo Word dentro de su shadow root: una barra de título (Guardar, Deshacer y Rehacer de acceso rápido, el nombre del archivo y el estado de guardado, y una búsqueda de comandos "Dígame qué desea hacer"), el selector de modo Edición/Lectura, **Comentarios** y **Compartir** en el extremo derecho de la fila de pestañas de la cinta (como en Word 365), una pestaña **Archivo** con su vista backstage (Información con notas de compatibilidad, Nuevo, Abrir, Guardar, Guardar una copia como DOCX, Imprimir), y una barra de estado (página, palabras, notas de compatibilidad, diseño Web/Impresión y zoom).

Defina `element.fileName` para dar nombre al documento abierto. Los comandos de archivo se anuncian primero como un evento `file-command` cancelable cuyo `detail.command` es `new`, `open`, `save`, `saveAs`, `export`, `exportText`, `exportPdf`, `print` o `share`. Llame a `preventDefault()` para gestionarlo en su aplicación (por ejemplo, para guardar en su propio almacenamiento); en caso contrario, el editor usa su comportamiento predeterminado solo para navegador: un selector de archivos, una descarga o el diálogo de impresión. `share` (el botón Compartir) abre el diálogo Compartir que usan todos los editores de Office: inicie una sesión (nombre de la sesión, su nombre y un servidor opcional) o únase a una desde un enlace de invitación o un nombre de sesión, después copie el enlace de invitación, vea quién está en la sesión y deje de compartir, lo que establece la propiedad `collaboration`; cancélelo para compartir a su manera. Al elegir **Lectura** se emite `readonly-change`.

```ts
editor.fileName = 'Quarterly report.docx';
editor.addEventListener('file-command', (event) => {
	const { command } = (event as CustomEvent<{ command: string }>).detail;
	if (command === 'save') {
		event.preventDefault();
		void editor.save().then(uploadToMyStorage);
	}
});
```

## Guardado, estado de cambios sin guardar y opciones de la interfaz {#saving-dirty-state-and-ui-options}

`save()` se resuelve en un `Blob` del documento serializado (`saveBytes()` devuelve el `Uint8Array` sin procesar), `download(fileName?)` guarda e inicia una descarga del navegador, y `dirty` / `dirty-change` informan de las ediciones sin guardar. `dirty` pasa a ser verdadero en `document-change` y a falso tras Archivo > Guardar, `download()`, cargar un documento o `markClean()`; `save()` por sí solo no lo borra, porque solo el anfitrión sabe si el Blob se ha persistido. Cada adaptador expone `save`, `download`, `markClean` y `dirty` en su manejador, así como `onDirtyChange` / `onPageChange` (o el equivalente de evento del framework).

| Propiedad (atributo)                 | Predeterminado | Efecto                                                                                                                                                                                                                                                                                                                                                            |
| ------------------------------------ | -------------- | ----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `showThumbnails` (`show-thumbnails`) | `false`        | Panel izquierdo con miniaturas de página. Las miniaturas requieren el diseño de Impresión; en la vista Borrador, el panel lo indica en lugar de listar páginas.                                                                                                                                                                                                   |
| `readAloud`                          | `null`         | Opciones de Leer en voz alta. `stopOnEdit` (por defecto `false`) detiene también la reproducción al editar el documento; reemplazar, cargar o desmontar siempre la detiene.                                                                                                                                                                                       |
| `showToolbar` (`show-toolbar`)       | `true`         | `show-toolbar="false"` oculta la cinta; la barra de título y la barra de estado permanecen.                                                                                                                                                                                                                                                                       |
| `hiddenActions`                      | `[]`           | Controles de la cinta que se ocultan por su id estable en kebab-case (`RIBBON_ACTION_IDS`, por ejemplo `'bold'`, `'insert-table'`, `'track-changes'`, `'paste'`, `'word-count'`); los grupos y pestañas vacíos también se ocultan. Un botón de color y su flecha desplegable se ocultan juntos. Los ids desconocidos se ignoran. Los ids no cambian con `locale`. |
| `ribbonAddIns`                       | ninguno        | Pestañas que el anfitrión añade después de las integradas; consulte [Pestañas de complementos de la cinta](#ribbon-add-in-tabs).                                                                                                                                                                                                                                  |

**Obsoleto:** antes de que existieran los ids, `hiddenActions` recibía la etiqueta en inglés del control (`'Bold'`, `'Insert table'`). Esas cadenas `LegacyRibbonLabel` todavía se aceptan durante una versión más: se asignan a ids y el elemento emite un `document-warning` por cada asignación. Leer `hiddenActions` siempre devuelve ids. Los eventos `ribbon-action` nunca transportaron etiquetas (su detalle se identifica por el tipo de comando), así que no cambian.

`page-change` (`{ page, pageCount }`) se emite solo desde el diseño de Impresión. La paginación procede del propio motor de diseño de este editor y es una aproximación, no la paginación de Word; la barra de estado y los textos emergentes de las miniaturas lo indican así.

## Pestañas de complementos de la cinta {#ribbon-add-in-tabs}

Un anfitrión puede añadir sus propias pestañas de la cinta después de las de Word, como lo hace un complemento de Office.
`ribbonAddIns` acepta datos simples y es una propiedad de todos los adaptadores; un comando elegido ejecuta su callback `run` y se notifica mediante `onRibbonAddIn` (en Vue `office-ribbon-add-in`, en Angular `ribbonAddIn`, en Svelte `onribbonaddin`) con `{ tab, command }`.

```tsx
const tabs = [
	{
		id: 'reports',
		label: 'Reports',
		groups: [
			{
				label: 'Export',
				commands: [
					{ id: 'export', label: 'Export', icon: 'save', run: () => exportReport() },
					{ id: 'options', label: 'Options', size: 'small' },
					{ id: 'send', label: 'Send', items: [{ id: 'send-mail', label: 'By mail' }] },
				],
			},
		],
	},
];

<WordEditor ribbonAddIns={tabs} onRibbonAddIn={({ tab, command }) => track(tab, command)} />;
```

`size: 'small'` hace que los comandos llenen columnas de tres, y `items` crea un menú desplegable.
Pasar de nuevo un descriptor igual, como hace un framework en cada renderizado, conserva los paneles y solo sustituye los callbacks; omitir la propiedad elimina las pestañas. Una pestaña no puede usar el id de una pestaña integrada, y sus comandos nunca llegan al gestor de comandos del propio editor. El mismo descriptor (`RibbonAddInTab`, de `ooxml-core/ribbon`, reexportado por cada paquete de framework) funciona en los editores de Word, Excel, PowerPoint y Visio. El editor no incluye ninguna pestaña de complemento.

## Propiedades y eventos de los adaptadores {#binding-props-and-events}

Cada adaptador de framework reenvía las mismas propiedades del elemento y vuelve a emitir los mismos eventos, de modo que los nombres siguientes significan lo mismo en todos los adaptadores. Los nombres de evento son los del elemento (`file-command`); cada framework los escribe según su propio idioma.

| Propiedad del elemento | React / Solid / Vanilla | Propiedad en Vue | Input de Angular | Propiedad de Svelte |
| ---------------------- | ----------------------- | ---------------- | ---------------- | ------------------- |
| `fileName`             | `fileName`              | `fileName`       | `fileName`       | `fileName`          |
| `reviewAuthor`         | `reviewAuthor`          | `reviewAuthor`   | `reviewAuthor`   | `reviewAuthor`      |
| `reviewDisplay`        | `reviewDisplay`         | `reviewDisplay`  | `reviewDisplay`  | `reviewDisplay`     |
| `themeColors`          | `themeColors`           | `themeColors`    | `themeColors`    | `themeColors`       |

`fileName`, `reviewAuthor` y `themeColors` se reenvían cuando la propiedad se define o cambia, de modo que un cambio de nombre hecho con Archivo > Abrir no lo revierte un nuevo renderizado que pase el nombre anterior.

También se reenvían los cambios de `reviewDisplay`. Use `final` para abrir el documento sin marcas, incluso en una vista previa de solo lectura.

Las demás propiedades se reenvían con su propio nombre, igual en todos los adaptadores: `documentModel`, `readOnly`, `locale`, `theme`, `showThumbnails`, `atomicFields`, `highlightEditableControls`, `contentLockAllowsFormatting`, `fieldShading`, `decorations`, `readAloud`, `showToolbar`, `hiddenActions`, `ribbonAddIns`, `collaboration`, `storage`, `fileProviders`, `onlineVideoHosts`, `onlineVideoSearch`, `buildingBlocksStore`, `fieldFileSource`, `documentSigner`, `fonts`, `limits` y `customization`. Su significado está en [la API del elemento](/api). La lista completa es `EDITOR_PROP_KEYS` en el contrato compartido (`viewers/docx/packages/bindings/src/contract.ts`).

| Evento del elemento    | Opción React / Solid / Vanilla      | Evento en Vue          | Output de Angular     | Callback de Svelte      |
| ---------------------- | ----------------------------------- | ---------------------- | --------------------- | ----------------------- |
| `document-change`      | `onDocumentChange(model)`           | `document-change`      | `documentChange`      | `ondocumentchange`      |
| `document-error`       | `onDocumentError(error)`            | `document-error`       | `documentError`       | `ondocumenterror`       |
| `page-change`          | `onPageChange(detail)`              | `page-change`          | `pageChange`          | `onpagechange`          |
| `dirty-change`         | `onDirtyChange(dirty)`              | `dirty-change`         | `dirtyChange`         | `ondirtychange`         |
| `office-ribbon-add-in` | `onRibbonAddIn(detail)`             | `office-ribbon-add-in` | `ribbonAddIn`         | `onribbonaddin`         |
| `collaboration-change` | `onCollaborationChange(state)`      | `collaboration-change` | `collaborationChange` | `oncollaborationchange` |
| `field-select`         | `onFieldSelect(field)`              | `field-select`         | `fieldSelect`         | `onfieldselect`         |
| `selection-change`     | `onSelectionChange(range)`          | `selection-change`     | `selectionChange`     | `onselectionchange`     |
| `file-command`         | `onFileCommand(event)`              | `file-command`         | `fileCommand`         | `onfilecommand`         |
| `document-warning`     | `onDocumentWarning(message, event)` | `document-warning`     | `documentWarning`     | `ondocumentwarning`     |
| `readonly-change`      | `onReadOnlyChange(readOnly)`        | `readonly-change`      | `readOnlyChange`      | `onreadonlychange`      |
| `ribbon-action`        | `onRibbonAction(detail)`            | `ribbon-action`        | `ribbonAction`        | `onribbonaction`        |
| `ribbon-customize`     | `onRibbonCustomize(ids)`            | `ribbon-customize`     | `ribbonCustomize`     | `onribboncustomize`     |
| `document-load`        | `onDocumentLoad(detail)`            | `document-load`        | `documentLoad`        | `ondocumentload`        |
| `live-status`          | `onLiveStatus(detail)`              | `live-status`          | `liveStatus`          | `onlivestatus`          |
| `zoom-change`          | `onZoomChange(percent)`             | `zoom-change`          | `zoomChange`          | `onzoomchange`          |
| `mode-change`          | `onModeChange(detail)`              | `mode-change`          | `modeChange`          | `onmodechange`          |

`file-command` es cancelable, así que su gestor recibe el propio evento y no su detalle. Llame a `event.preventDefault()` para asumir un comando de archivo (Guardar, Abrir, Nuevo y similares); `event.detail.command` indica cuál es. Los gestores de Vue, Angular y Svelte reciben el mismo objeto `CustomEvent`. `document-warning` pasa `(message, event)`: el propio editor muestra los [avisos de un documento compartido](/collaboration#notices), y `event.preventDefault()` lo evita cuando los muestra usted (en Angular, escuche el evento DOM, `(document-warning)="..."`). Los demás eventos pasan su detalle directamente.

## El manejador imperativo {#el-manejador-imperativo}

Todos los adaptadores exponen un único manejador con los mismos miembros (`EDITOR_HANDLE_KEYS` en el contrato compartido): la `ref` de React, la referencia de plantilla de Vue, la instancia del componente de Angular (`viewChild`), el callback `editorRef` de Solid, las exportaciones del componente de Svelte (`bind:this`) y el objeto que devuelve `mountEditor`. Los bloques de construcción devuelven el mismo manejador como `handle`.

| Miembro                                                  | Tipo                         | Qué hace                                                                                                                  |
| -------------------------------------------------------- | ---------------------------- | ------------------------------------------------------------------------------------------------------------------------- |
| `element`                                                | `DocxEditorElement`          | El `<docx-editor>` montado, para todo lo que el manejador no envuelve ([API del elemento](/es/api)).                      |
| `load(bytes)`                                            | `Promise<void>`              | Abre bytes de DOCX, DOC heredado o PDF; después se emite `document-load`.                                                 |
| `save()`                                                 | `Promise<Blob>`              | El documento guardado. No borra `dirty`; llame a `markClean()` cuando lo haya persistido.                                 |
| `download(fileName?)`                                    | `Promise<void>`              | Guarda, descarga y marca el documento como limpio.                                                                        |
| `markClean()`                                            | `void`                       | Declara guardado el contenido.                                                                                            |
| `openCloudFile(file)`                                    | `Promise<void>`              | Abre un archivo de un `CloudFileProvider`, como hace Archivo > Abrir.                                                     |
| `setLiveEnabled(isEnabled)`                              | `void`                       | Activa o desactiva el autoguardado y los cambios en vivo.                                                                 |
| `dirty`                                                  | `boolean`                    | Cambios sin guardar. Es un getter simple: use `onDirtyChange` (o `dirty` de los bloques de construcción) para reaccionar. |
| `getPage()`, `getPageCount()`                            | `number`                     | Página y número de páginas del Diseño de impresión (paginación aproximada); `1` sin páginas.                              |
| `goToPage(page)`, `nextPage()`, `previousPage()`         | `boolean`                    | Se mueve por las páginas del Diseño de impresión; `false` cuando no hay adónde ir.                                        |
| `getZoom()`, `setZoom(percent)`, `zoomIn()`, `zoomOut()` | `number` / `boolean`         | El zoom en porcentaje, ajustado entre 25 y 200, en pasos de 10.                                                           |
| `undo()`, `redo()`, `canUndo()`, `canRedo()`             | `boolean`                    | El historial de edición; `false` mientras es de solo lectura, se carga o no hay nada que deshacer o rehacer.              |
| `getSelection()`                                         | `DocxSelectionRange \| null` | La selección del cuerpo en posiciones de automatización (`getSelectionRange()` en el elemento).                           |
| `getMode()`, `setMode(mode)`                             | `'edit' \| 'view'`           | El modo de edición efectivo; `setMode` fija el interruptor de solo lectura del host (un bloqueo por rol se mantiene).     |
| `getView()`, `setView(view)`                             | `DocumentView` / `boolean`   | La vista del documento (`print`, `draft`, `web`, `read`, `outline`, `focus`).                                             |

Antes de que el editor se monte, y después de que se desmonte, todo método lanza `Editor is not mounted` (los asíncronos rechazan la promesa), `markClean()` no hace nada y `dirty` vale `false`. Vue y Angular leen `element` como `undefined` hasta entonces. Ejecute el código que necesite un documento desde `onDocumentLoad` (Vue `@document-load`, Angular `(documentLoad)`, Svelte `ondocumentload`): para entonces el número de páginas, el zoom y la selección describen el nuevo documento.

## Estado reactivo {#estado-reactivo}

Cada adaptador tiene un único accesor para el estado del editor, una instantánea `WordEditorState` con `dirty`, `mode`, `view`, `zoom`, `page`, `pageCount`, `canUndo`, `canRedo`, `selection`, `collaboration`, `loading` y `fileName`. Es `null` antes de montarse y después de desmontarse, y conserva el mismo objeto mientras nada cambie, de modo que un host solo vuelve a renderizar ante un cambio real:

| Framework     | Accesor                                                                                    |
| ------------- | ------------------------------------------------------------------------------------------ |
| React         | `useWordEditorState(ref)`                                                                  |
| Vue           | `useWordEditorState(templateRef)`, un `shallowRef` de solo lectura                         |
| Solid         | `createWordEditorState(handleAccessor)`, un accesor                                        |
| Angular       | la señal `state` de solo lectura de `WordEditorComponent` y `WordEditorSignalsComponent`   |
| Svelte        | el store `getState()` del componente, o `useWordEditorState(() => element)` desde `/runes` |
| Vanilla       | `createWordEditorState(element)`: `current`, `subscribe(run)`, `dispose()`                 |
| Web component | los eventos, o `createWordEditorState(element)` desde `docx-vanilla-viewer`                |

Cada adaptador también acepta los callbacks de ciclo de vida estándar que comparten los adaptadores de todos los productos: `onReady(handle)`, una vez tras el montaje, y `onLoad` y `onError`, los nombres compartidos de `onDocumentLoad` y `onDocumentError` (Angular no tiene salida `load`, porque `load` es un método del manejador; use `documentLoad`). `onDirtyChange`, `onModeChange`, `onZoomChange` y `onSelectionChange` son eventos propios de Word con los mismos nombres, así que nada se dispara dos veces.

Angular también tiene `WordEditorSignalsComponent` (`<word-editor-signals>`), escrito con `input()` de señales, un `model()` para `[(readOnly)]`, `output()` y un campo `handle`; consulte la [página de Angular](/es/frameworks/angular#signal-component). `WordEditorComponent` conserva sus campos `@Input` / `EventEmitter`.

Los eventos de un solo valor (`onDirtyChange`, `onPageChange`, `onZoomChange`, `onModeChange`, `onSelectionChange`, `onCollaborationChange`) siguen funcionando para un host que necesita un solo valor. Los [bloques de construcción](/es/building-blocks) conservan su estado como valores reactivos nativos (estado de React, computed refs de Vue, señales de Angular, stores o runes de Svelte, accesores de Solid), incluido un objeto `actions` cuyo `availability` indica qué operaciones pueden ejecutarse ahora.

## Limpieza {#limpieza}

Cada adaptador destruye el editor junto con su propietario: React al desmontar, Vue en `onBeforeUnmount`, Angular en `ngOnDestroy`, Svelte cuando se destruye la acción, Solid en `onCleanup` y `mountEditor` en `destroy()`. Destruir el editor elimina todos los escuchadores, abandona una sala de colaboración a la que se unió el adaptador (una sesión que el host inició por sí mismo sigue siendo del host) y elimina el elemento; el `collaboration-change` que informa de la salida sí llega al host.

## Colaboración, valores predeterminados y asistente {#colaboracion-valores-predeterminados-y-asistente}

Los ganchos de colaboración, el proveedor de tema e idioma y el puente del asistente tienen los mismos nombres en todos los paquetes: `useWordCollaboration`, `useWordAssistant`, `OfficeDefaultsProvider` (o `provideOfficeDefaults`, `setOfficeDefaults`) y `createAssistantBridge`. La importación de cada framework está en la página de su guía, y el comportamiento está en [Colaboración, valores predeterminados y asistente](/es/host-features).
