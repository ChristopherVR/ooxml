# Angular

`WordEditorComponent` (`<word-editor>`) es un componente standalone: una `@Input` por propiedad del editor, una `@Output` por evento, y los miembros del manejador en la instancia del componente.

[Pruebe la demo](/demo-angular/) · [Contrato de los adaptadores](/es/bindings) · [API del elemento](/es/api)

## Instalación

```bash
npm install docx-angular-viewer
```

Dependencia de pares: `@angular/core` 19 o posterior. El paquete incorpora `docx-core`, `ooxml-core` y `ooxml-ui`, y reexporta la API del modelo de Word (`createDocument`, `loadDocument`, `loadDocx`, `saveDocx` y los tipos), así que basta una instalación. Use un solo paquete de editor de Word por aplicación: cada uno registra el mismo elemento `<docx-editor>`. El editor se da estilo en su propio shadow root; dé a su host una altura.

## Uso

```ts
import { Component, viewChild } from '@angular/core';
import { createDocument, WordEditorComponent } from 'docx-angular-viewer';

@Component({
	standalone: true,
	imports: [WordEditorComponent],
	template: `
		<button (click)="editor().zoomIn()">Acercar ({{ zoom }}%)</button>
		<word-editor
			class="editor"
			[documentModel]="model"
			[(readOnly)]="readOnly"
			(documentChange)="model = $event"
			(zoomChange)="zoom = $event"
			(documentLoad)="onLoad()"
		/>
	`,
})
export class EditorComponent {
	readonly editor = viewChild.required(WordEditorComponent);
	model = createDocument();
	readOnly = false;
	zoom = 100;
	onLoad() {
		console.log(this.editor().getPageCount());
	}
}
```

## Propiedades

Todas las propiedades son opcionales.

| Input                           | Tipo                                         | Predeterminado                | Qué hace                                                                                                                                                                                                |
| ------------------------------- | -------------------------------------------- | ----------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `[documentModel]`               | `DocumentModel`                              | ninguno (documento en blanco) | El documento que se muestra. Un objeto distinto reemplaza el documento; el modelo que emitió el editor nunca se vuelve a asignar.                                                                       |
| `[readOnly]`                    | `boolean`                                    | `false`                       | El interruptor de solo lectura del host. Un rol `viewer`, `capabilities.edit` desactivado, un documento firmado o un archivo en la nube que no se puede editar también hacen el editor de solo lectura. |
| `[fileName]`                    | `string`                                     | `Document1.docx`              | Nombre en la barra de título, usado por Guardar y Descargar. Se reenvía al establecerse o cambiar.                                                                                                      |
| `[reviewAuthor]`                | `string`                                     | `Author`                      | Autor de los cambios con seguimiento y de los comentarios.                                                                                                                                              |
| `[reviewDisplay]`               | `'all' \| 'simple' \| 'final' \| 'original'` | `'all'`                       | Cómo se muestran los cambios con seguimiento.                                                                                                                                                           |
| `[locale]`                      | `string`                                     | `'en'`                        | Idioma de la interfaz: `en`, `fr`, `de`, `es`, `zh-CN`, `ja`, `ko` o una etiqueta que se asigna a uno de ellos.                                                                                         |
| `[theme]`                       | `'light' \| 'dark' \| 'auto'`                | `'auto'`                      | Esquema de color del marco; consulte [Temas](/es/theming).                                                                                                                                              |
| `[themeColors]`                 | `Partial<EditorTheme>`                       | ninguno                       | Sustituciones que se aplican como propiedades personalizadas `--dve-*`.                                                                                                                                 |
| `[showToolbar]`                 | `boolean`                                    | `true`                        | Muestra la cinta.                                                                                                                                                                                       |
| `[showThumbnails]`              | `boolean`                                    | `false`                       | Panel de miniaturas de página (Diseño de impresión).                                                                                                                                                    |
| `[hiddenActions]`               | `RibbonActionInput[]`                        | `[]`                          | Controles de la cinta que se ocultan por id (`RIBBON_ACTION_IDS`).                                                                                                                                      |
| `[ribbonAddIns]`                | `RibbonAddInTab[]`                           | ninguno                       | Pestañas de la cinta del host, después de las de Word.                                                                                                                                                  |
| `[customization]`               | `WordCustomization \| null`                  | `null`                        | Capacidades, pestañas ocultas, páginas de backstage y comandos del menú contextual. Mantenga estable el objeto.                                                                                         |
| `[atomicFields]`                | `boolean`                                    | `false`                       | Cada campo del cuerpo es una unidad.                                                                                                                                                                    |
| `[highlightEditableControls]`   | `boolean`                                    | `false`                       | Sombrea los controles de contenido editables en el Diseño de impresión.                                                                                                                                 |
| `[contentLockAllowsFormatting]` | `boolean`                                    | `false`                       | Formato de carácter dentro de los controles de contenido bloqueados.                                                                                                                                    |
| `[fieldShading]`                | `'never' \| 'always' \| 'selected'`          | `'never'`                     | Sombreado de campos de Word (solo visualización).                                                                                                                                                       |
| `[decorations]`                 | `DocxDecoration[]`                           | `[]`                          | Recuadros del host sobre los destinos en el Diseño de impresión (solo visualización).                                                                                                                   |
| `[readAloud]`                   | `ReadAloudOptions \| null`                   | `null`                        | Opciones de Leer en voz alta (`stopOnEdit`).                                                                                                                                                            |
| `[collaboration]`               | `DocxCollaborationOptions \| null`           | `null`                        | Comparte el documento en una sala mientras está definido; `null` sale. Mantenga estable el objeto.                                                                                                      |
| `[storage]`                     | `DocumentStorage \| null`                    | `null`                        | Almacenamiento del host para Archivo > Guardar y Abrir.                                                                                                                                                 |
| `[fileProviders]`               | `CloudFileProvider[] \| null`                | `null`                        | Ubicaciones en la nube en Archivo > Abrir.                                                                                                                                                              |
| `[onlineVideoHosts]`            | `string[] \| null`                           | `null`                        | Sitios que puede incrustar Insertar > Vídeo en línea.                                                                                                                                                   |
| `[onlineVideoSearch]`           | `OnlineVideoSearchProvider \| null`          | `null`                        | Búsqueda de vídeos del host.                                                                                                                                                                            |
| `[buildingBlocksStore]`         | `WordBuildingBlocksStore \| null`            | `null`                        | Bloques de construcción compartidos por todos los documentos.                                                                                                                                           |
| `[fieldFileSource]`             | `WordFieldFileSource \| null`                | `null`                        | Abre los archivos que nombran INCLUDETEXT e INCLUDEPICTURE al actualizar campos.                                                                                                                        |
| `[documentSigner]`              | `PackageSigner \| null`                      | `null`                        | Clave de firma para Firmar.                                                                                                                                                                             |
| `[fonts]`                       | `HostFontsOption`                            | ninguno                       | Archivos de fuente registrados antes del diseño e incrustados en la exportación a PDF.                                                                                                                  |
| `[limits]`                      | `DocxLoadLimits`                             | predeterminados del núcleo    | Límites del paquete para las cargas posteriores.                                                                                                                                                        |

`collaboration`, `customization`, `storage`, `fileProviders` y los demás objetos se reenvían cuando cambia el objeto, así que manténgalos estables en lugar de crear un literal nuevo en cada actualización. Un `documentModel` distinto reemplaza el documento; nunca cambie un modelo in situ.

## Eventos

| Output                  | Carga                                            | Cuándo                                                                      |
| ----------------------- | ------------------------------------------------ | --------------------------------------------------------------------------- |
| `(documentChange)`      | `DocumentModel`                                  | Se editó el documento.                                                      |
| `(documentError)`       | `Error`                                          | Falló una carga, un guardado, una impresión o una edición.                  |
| `(documentWarning)`     | `string`                                         | Un aviso no fatal.                                                          |
| `(documentLoad)`        | `{ model, fileName, source }`                    | Se muestra un documento y está listo (`source`: `file`, `cloud` o `model`). |
| `(liveStatus)`          | `{ state, connection, received }`                | Han empezado los cambios en vivo, o ha cambiado su estado.                  |
| `(dirtyChange)`         | `boolean`                                        | Aparecieron o se borraron los cambios sin guardar.                          |
| `(pageChange)`          | `{ page, pageCount }`                            | Cambió la página o el número de páginas del Diseño de impresión.            |
| `(zoomChange)`          | `number`                                         | Cambió el zoom, en porcentaje.                                              |
| `(modeChange)`          | `{ mode, view }`                                 | Cambió el modo de edición o la vista del documento.                         |
| `(readOnlyChange)`      | `(readOnly, { readOnly, locked, hostReadOnly })` | Cambió Edición / Visualización; refleje `hostReadOnly`.                     |
| `(selectionChange)`     | `DocxSelectionRange \| null`                     | La selección del cuerpo se movió.                                           |
| `(fieldSelect)`         | `FieldSelection`                                 | La selección llegó a otro campo del cuerpo.                                 |
| `(fileCommand)`         | `CustomEvent<FileCommandDetail>`                 | Cancelable: `preventDefault()` asume un comando de Archivo.                 |
| `(ribbonAction)`        | `RibbonAction`                                   | Se usó un control de la cinta.                                              |
| `(ribbonCustomize)`     | `string[]`                                       | Cambiaron los comandos de la cinta mostrados; guarde los ids.               |
| `(ribbonAddIn)`         | `{ tab, command }`                               | Se eligió un comando de una pestaña del host.                               |
| `(collaborationChange)` | `DocxCollaborationState`                         | Empezó o se detuvo la compartición, se reconectó o cambiaron las personas.  |
| `(ready)`               | `EditorHandle`                                   | Una vez, justo después de montar el editor (antes de cargar un documento).  |
| `(error)`               | `Error`                                          | El nombre compartido de `(documentError)`.                                  |

El gestor de `file-command` recibe el propio evento cancelable; los demás reciben el detalle. Cuando refleje `readOnly`, guarde `hostReadOnly`, para que un rol `viewer` en una sala compartida nunca se convierta en su propia configuración.

Las últimas filas son los callbacks de ciclo de vida estándar que comparten los adaptadores de todos los productos; cada uno se dispara una vez por evento, junto a su nombre de Word. No hay una salida `(load)`: `load` es el método del manejador que abre bytes, así que escuche `(documentLoad)`.

## El manejador imperativo

La instancia del componente es el manejador: acceda a él con `viewChild(WordEditorComponent)` (o `@ViewChild`). `element` es `undefined` hasta que se inicializa la vista; antes de eso los métodos lanzan un error.

```ts
this.editor().setMode('view');
const page = this.editor().getPage();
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

Antes del montaje y después del desmontaje, los métodos lanzan `Editor is not mounted` (los asíncronos rechazan la promesa), `markClean()` no hace nada y `dirty` vale `false`. Ejecute el código que necesite un documento desde el evento document-load: el número de páginas, el zoom y la selección entonces lo describen.

## Estado reactivo

El `state` del componente es una señal que contiene una instantánea `WordEditorState` (`loading`, `dirty`, `mode`, `view`, `zoom`, `page`, `pageCount`, `canUndo`, `canRedo`, `selection`, `collaboration` y `fileName`); vale `null` antes de inicializar la vista y después de destruirla, y conserva su identidad mientras nada cambie. `handle` es el manejador como un único objeto.

```ts
readonly editor = viewChild.required(WordEditorComponent);
readonly saved = computed(() => !this.editor().state()?.dirty);
```

`state` es de solo lectura (`Signal`, no `WritableSignal`): el editor lo escribe, el host lo lee.

Las entradas y salidas de `WordEditorComponent` son campos `@Input` / `EventEmitter`, así que un host puede asignar una entrada desde código (`editor.readOnly = true`) y encauzar una salida con RxJS. Los enlaces de plantilla, `setInput` y `[(readOnly)]` funcionan como con cualquier componente, y `toSignal(editor.zoomChange)` convierte una salida en una señal.

### Componente con señales {#signal-component}

`WordEditorSignalsComponent` (`<word-editor-signals>`) es el mismo editor escrito con señales: cada entrada es un `input()`, `readOnly` es un `model()` (así que `[(readOnly)]` funciona), cada salida es un `output()`, el estado es la misma señal `state` de solo lectura y el manejador es su campo `handle` en lugar de métodos de la clase. Sus entradas y salidas tienen los mismos nombres que las de `WordEditorComponent`, incluido `documentLoad`. Enlace sus entradas en una plantilla o con `setInput` (una señal de entrada no se puede asignar desde código), y suscríbase a una salida con `subscribe`, que devuelve un `OutputRefSubscription` en lugar de uno de RxJS (`outputToObservable` lo convierte). `WordEditorComponent` no cambia, así que los hosts existentes siguen funcionando; elija uno de los dos.

```ts
@Component({
	standalone: true,
	imports: [WordEditorSignalsComponent],
	template: `
		<word-editor-signals
			#editor
			[documentModel]="model()"
			[(readOnly)]="locked"
			(documentLoad)="opened($event)"
		/>
		<button (click)="editor.handle.undo()" [disabled]="!editor.state()?.canUndo">Deshacer</button>
	`,
})
export class DocumentComponent {
	readonly model = input<DocumentModel>();
	readonly locked = signal(false);
	opened(detail: DocxDocumentLoadDetail) {
		console.log(detail);
	}
}
```

El paquete se compila sin el compilador de Angular, así que cada campo de señal también lleva los metadatos de decorador que añadiría el compilador (una `@Input` y una `@Output` de señal, aplicadas mediante alias que una compilación anticipada ignora); funciona igual en aplicaciones AOT y JIT.

## Bloques de construcción

Proporcione `ViewerBuildingBlocks` por componente anfitrión y llame a `createViewerBuildingBlocks(() => options)` en un contexto de inyección. Expone las señales de solo lectura `toolbarProps`, `navigationProps`, `statusProps`, `loading`, `error`, `mode`, `dirty`, `selection`, `collaboration` y `actions`, el `canvasProps` para `<word-document-canvas>`, el `handle` y los emisores `documentChange`, `documentError`, `dirtyChange` y `pageChange`.

```html
<button [disabled]="!blocks.actions().availability.undo" (click)="blocks.actions().undo()">
	Deshacer
</button>
<word-document-canvas [canvasProps]="blocks.canvasProps" />
```

Consulte [Bloques de construcción](/es/building-blocks) para cada campo y el modelo de `actions`.

## Limpieza

`ngOnDestroy` destruye el editor: se eliminan los escuchadores, se abandona la sala a la que se unió el adaptador y se elimina el elemento. El servicio de bloques de construcción se libera mediante `DestroyRef`.

## Colaboración

Defina `collaboration` para compartir el documento cargado en una sala, y `null` para salir; `collaboration-change` informa del estado (`{ active, roomId, status, synced, people }`) y los bloques de construcción lo conservan como `collaboration`. Un rol `viewer` bloquea la edición (`getMode()` devuelve `view`). Consulte [Colaboración](/es/collaboration).

## Temas

`theme` es `light`, `dark` o `auto` (sigue el ámbito `data-office-theme` más cercano y, después, el sistema). El marco lee los tokens compartidos `--office-*`, así que un ancestro `data-office-theme` da al editor el mismo tema que al resto de la página; `themeColors` aplica encima las sustituciones `--dve-*` de Word. El tema nunca cambia el documento. Consulte [Temas](/es/theming).

## Colaboración, valores predeterminados y asistente

Importe desde `docx-angular-viewer`: `injectWordCollaboration`, `injectWordAssistant`, `provideOfficeDefaults` e `injectOfficeDefaults`. Llame a los inyectores en un contexto de inyección, como un inicializador de campo, y pase la señal `viewChild` del editor. Tanto `WordEditorComponent` como `WordEditorSignalsComponent` aceptan los valores predeterminados.

```ts
providers: [provideOfficeDefaults(() => ({ theme: 'dark', locale: 'de' }))];

export class HostComponent {
	private readonly editor = viewChild(WordEditorComponent);
	protected readonly sharing = injectWordCollaboration(this.editor);
	protected readonly assistant = injectWordAssistant(this.editor, () => ({ mode: 'review' }));
}
```

`state` es una señal en ambos. Las entradas `locale` y `theme` valen `undefined` hasta que se establecen; el editor arranca igualmente con `en` y `auto`. Las reglas, los modos y los límites están en [Colaboración, valores predeterminados y asistente](/es/host-features).
