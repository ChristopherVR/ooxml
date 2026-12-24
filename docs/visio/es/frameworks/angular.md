# Angular

`visio-angular-viewer` le ofrece el `<visio-viewer>` compartido como dos componentes independientes de Angular con las mismas entradas, salidas, la signal `state` de solo lectura y los miembros del handle en la instancia:

- `VisioViewerComponent` (selector `visio-viewer-host`) usa decoradores: campos `@Input()` que también puede asignar en el código, salidas `EventEmitter` a las que puede aplicar `pipe()` con RxJS, y `ngOnChanges`.
- `VisioViewerSignalsComponent` (selector `visio-viewer-signals`) está escrito con signals: `input()` basados en signals (se lee uno en el código llamándolo, `viewer.zoom()`; el código no puede asignarlo) y `output()` (`subscribe`, o `outputToObservable` para RxJS). Un `effect()` reenvía los cambios de entrada.

Los bindings de plantilla (`[zoom]`, `(dirtyChange)`) y `ComponentRef.setInput` funcionan igual en ambos, así que puede cambiar de uno a otro cambiando la importación y el selector.

## Instalación

```bash
npm install visio-angular-viewer @angular/core
```

## Uso

```ts
import { Component, signal, viewChild } from '@angular/core';
import { VisioViewerComponent, type VisioViewerMode } from 'visio-angular-viewer';

@Component({
	selector: 'app-diagram',
	imports: [VisioViewerComponent],
	template: `
		<input type="file" accept=".vsdx,.vsd" (change)="open($event)" />
		<span>Page {{ (viewer().state()?.pageIndex ?? 0) + 1 }}</span>
		<visio-viewer-host
			theme="auto"
			(dirtyChange)="dirty.set($event)"
			(modeChange)="mode.set($event)"
			(documentError)="onError($event)"
		/>
	`,
	styles: ['visio-viewer-host { display: block; height: 600px }'],
})
export class Diagram {
	readonly viewer = viewChild.required(VisioViewerComponent);
	readonly dirty = signal(false);
	readonly mode = signal<VisioViewerMode>('view');
	async open(event: Event) {
		const file = (event.target as HTMLInputElement).files?.[0];
		if (file) await this.viewer().load(file);
	}
	onError(error: Error) {
		console.error(error);
	}
}
```

El selector es `visio-viewer-host` (`visio-viewer-signals` para el componente de signals); asígnele `display: block` y una altura. Con signals, `viewChild.required(VisioViewerSignalsComponent)` y la misma plantilla funcionan sin cambios.

## Entradas

| Entrada         | Tipo                                | Qué hace                                                                                                                                                                           |
| --------------- | ----------------------------------- | ---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `document`      | `VisioDocument \| null`             | Un dibujo analizado que mostrar, o `null` para limpiarlo. Use `load()` para bytes, un `Blob` o un `File`.                                                                          |
| `pageIndex`     | `number`                            | La página con base cero que mostrar.                                                                                                                                               |
| `zoom`          | `number`                            | El zoom, donde `1` equivale al 100 % (del 10 % al 800 %).                                                                                                                          |
| `showToolbar`   | `boolean`                           | Muestra u oculta la cinta.                                                                                                                                                         |
| `canEdit`       | `boolean`                           | Permiso de edición. El visor es editable salvo que pase `false`.                                                                                                                   |
| `readOnly`      | `boolean`                           | `true` hace el dibujo de solo lectura y prevalece sobre `canEdit`; omitirla levanta únicamente esta restricción.                                                                   |
| `locale`        | `string`                            | Idioma de la interfaz, como `fr` o `zh-CN`. Si está vacía, sigue Archivo > Opciones, `lang`, la página y el navegador.                                                             |
| `theme`         | `'light' \| 'dark' \| 'auto'`       | Aplica el tema Office solo a este visor; `auto` (el predeterminado, también al quitar la prop) sigue a la página. Véase [temas](/es/theming#the-theme-and-themecolors-properties). |
| `themeColors`   | `VisioThemeColors \| null`          | Sobrescrituras de color `--vv-*`, como `{ accent: '#0f6cbd' }`; quitar la prop las elimina.                                                                                        |
| `ribbonAddIns`  | `RibbonAddInTab[]`                  | Pestañas que añade su aplicación después de Ayuda, como lo hace un complemento de Office.                                                                                          |
| `collaboration` | `VisioCollaborationOptions \| null` | Comparte el dibujo abierto en una sala mientras esté definida; `null` lo deja.                                                                                                     |
| `storage`       | `DocumentStorage \| null`           | Guardar, Abrir y Recuperación automática gestionados por el anfitrión, en lugar de descargas e IndexedDB.                                                                          |
| `fileProviders` | `CloudFileProvider[]`               | Ubicaciones en la nube para Archivo > Abrir, como OneDrive.                                                                                                                        |
| `customization` | `VisioCustomization \| null`        | Capacidades, pestañas de la cinta ocultas, páginas de la pestaña Archivo del anfitrión y comandos del menú contextual.                                                             |
| `fonts`         | `HostFontsOption`                   | Archivos de fuentes que suministra su aplicación: se dibujan, se imprimen y se incrustan en PDF.                                                                                   |
| `limits`        | `Partial<VisioPackageLimits>`       | Límites de paquete para los dibujos abiertos después; quitar la prop restaura los valores predeterminados.                                                                         |
| `events`        | `ViewerCallbacks`                   | El mapa de callbacks de eventos, indexado por nombre de evento. Devuelva `false` desde `file-command` para cancelarlo.                                                             |

## Salidas

Cada salida se dispara después del callback `events` correspondiente. `fileCommand` solo informa de un comando de Archivo: para cancelarlo, devuelva `false` desde el callback `events['file-command']`.

| Salida                | Carga útil                                                                                                                              |
| --------------------- | --------------------------------------------------------------------------------------------------------------------------------------- |
| `documentLoad`        | El `VisioDocument` cargado.                                                                                                             |
| `documentChange`      | `{ document, dirty, kind }`, donde `kind` es `edit`, `undo`, `redo`, `remote` o `save`.                                                 |
| `documentError`       | Un `Error`, con su mensaje en el idioma del visor.                                                                                      |
| `dirtyChange`         | `true` cuando aparecen cambios sin guardar, `false` cuando se guardan (o se deshacen hasta el punto guardado). Una vez por transición.  |
| `modeChange`          | `'edit'` o `'view'`: el dibujo pasó a ser editable o de solo lectura (permiso, rol `viewer`, archivo de solo lectura, dibujo heredado). |
| `pageChange`          | El nuevo índice de página.                                                                                                              |
| `zoomChange`          | El nuevo zoom, una vez por gesto de zoom.                                                                                               |
| `shapeSelect`         | La forma seleccionada principal, o `null`.                                                                                              |
| `selectionChange`     | Todas las formas seleccionadas, en orden.                                                                                               |
| `ribbonAddIn`         | Se eligió un comando de una de sus pestañas de `ribbonAddIns`.                                                                          |
| `collaborationChange` | Empezó o terminó el uso compartido, o cambiaron su estado, su sincronización o las personas.                                            |
| `liveStatus`          | Qué hace Autoguardado con un dibujo cuyo almacenamiento ofrece cambios en directo.                                                      |
| `fileCommand`         | Nuevo, Abrir, Guardar o Compartir está a punto de ejecutarse; se puede cancelar a través de `events`.                                   |

## Callbacks del ciclo de vida

Las salidas anteriores son los callbacks estándar del ciclo de vida que ofrece cada enlace de visor OOXML (`documentLoad`, `documentError`, `dirtyChange`, `modeChange`, `zoomChange`, `selectionChange`), y cada una se emite una vez por evento. `(ready)` añade la última: emite el handle cuando la vista se ha inicializado y los miembros funcionan. El handle es el argumento de `onReady` en Visio (y en Word); Excel pasa su elemento de editor, y Teams el detalle `teams-ready`.

```html
<visio-viewer-host (ready)="$event.fit()" (dirtyChange)="dirty.set($event)" />
```

## Handle imperativo

Los miembros del handle están en la instancia del componente (`viewChild(VisioViewerComponent)`, o el componente de signals), y `viewer.handle` es el mismo handle como un único objeto. Lanzan una excepción (o rechazan) antes de `ngAfterViewInit` y después de `ngOnDestroy`.

| Miembro                                        | Qué hace                                                                                                                                                       |
| ---------------------------------------------- | -------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `element`                                      | El elemento `<visio-viewer>` (miembros exclusivos del elemento, como `googleFonts`, `collaborationState`, `reconnectCollaboration()` y `stopCollaboration()`). |
| `controller`                                   | El controlador de estado: `state`, `subscribe(listener)`, `markClean()`, `commitTextEdit()`.                                                                   |
| `load(source, fileName?)`                      | Abre un `File`, `Blob`, `Uint8Array` o `ArrayBuffer`.                                                                                                          |
| `createBlankDrawing(options?)`                 | Crea un dibujo en blanco.                                                                                                                                      |
| `openCloudFile(file)`                          | Abre un archivo de un `CloudFileProvider`, como lo hace Archivo > Abrir.                                                                                       |
| `applyEdits(edits)`                            | Ediciones validadas por el núcleo, un solo paso de deshacer.                                                                                                   |
| `replacePlainText(pageId, shapeId, text)`      | Sustituye el texto sin formato de una forma.                                                                                                                   |
| `selectShapes(shapes)`                         | Selecciona formas por identidad con ámbito de página.                                                                                                          |
| `selectAll()`                                  | Selecciona todas las formas de la página.                                                                                                                      |
| `clearSelection()`                             | Borra la selección.                                                                                                                                            |
| `duplicateSelection()`                         | Duplica la selección.                                                                                                                                          |
| `copySelection()`                              | Copia la selección (necesita un gesto del usuario).                                                                                                            |
| `cutSelection()`                               | Corta la selección (necesita un gesto del usuario).                                                                                                            |
| `pasteSelection()`                             | Pega formas (necesita un gesto del usuario).                                                                                                                   |
| `undo()`                                       | Deshace un paso.                                                                                                                                               |
| `redo()`                                       | Rehace un paso.                                                                                                                                                |
| `cancelEdit()`                                 | Cancela una edición en curso.                                                                                                                                  |
| `exportVsdx()`                                 | Devuelve `{ bytes, dirty, diagnostics }`; nunca cambia `dirty`.                                                                                                |
| `saveDrawing()`                                | Como `exportVsdx()`, y además escribe las ediciones pendientes del proyecto VBA.                                                                               |
| `fit()`                                        | Ajusta la página a la ventana.                                                                                                                                 |
| `setLayerVisibility(pageId, layerId, visible)` | Muestra u oculta una capa solo en esta vista.                                                                                                                  |
| `resetLayerVisibility(pageId?)`                | Restaura la visibilidad de capas guardada.                                                                                                                     |
| `exportSvg(options?)`                          | SVG estático de la página actual.                                                                                                                              |
| `createPrintSnapshot(options?)`                | Páginas congeladas y listas para imprimir.                                                                                                                     |

## Estado reactivo

`viewer.state` es una signal de solo lectura con el estado del controlador (página, zoom, selección, búsqueda, estado de edición y deshacer), que es `null` hasta que la vista se inicializa y de nuevo después de destroy.

```ts
readonly canUndo = computed(() => this.viewer().state()?.edit.canUndo ?? false);
```

## Bloques de construcción

Proporcione `ViewerBuildingBlocks` en el host del editor y use `DiagramCanvasComponent`, `ToolbarComponent`, `PageNavigationComponent`, `InspectorComponent` y `ShapesPaneComponent`, o envuélvalos en `<visio-building-blocks>` (`ViewerBuildingBlocksComponent`, con las entradas `content`, `canEdit`, `locale` y `onOpen...` y las salidas `documentChange`, `dirtyChange`, `modeChange` y `documentError`). `createViewerBuildingBlocks(() => ({ content: bytes(), canEdit: allowed() }))` conecta signals en un contexto de inyección. El servicio expone las signals `state`, `toolbarProps`, `loading`, `error` y `mode`.

`toolbarProps` contiene la lista de páginas, el zoom, la selección, la búsqueda, las `labels` localizadas, los indicadores `can...`, todos los callbacks de acción y `actions`, es decir, la disponibilidad de cada acción con un código de fallo (`not-ready`, `read-only`, `no-selection` y otros; véase [disponibilidad de acciones](/es/building-blocks#action-availability)). Los bloques son de solo lectura hasta que pase `canEdit: true`. `onDirtyChange` y `onModeChange` se emiten una vez por transición, y `markClean()` confirma un guardado.

## Limpieza

`ngOnDestroy` destruye el visor y restablece `state` a `null`. El servicio de bloques de construcción se destruye con el inyector que lo proporciona, así que proporciónelo por cada host de editor.

## Colaboración

Defina la entrada `collaboration` para compartir el dibujo abierto en una sala; `null` lo deja. El estado del uso compartido llega como el evento `collaboration-change`, y el `element` del handle tiene `collaborationState`, `reconnectCollaboration()` y `stopCollaboration()`. Véase [colaboración](/es/collaboration).

## Temas

`theme` elige el modo claro u oscuro solo para este visor y `themeColors` sobrescribe sus colores `--vv-*`; ninguno de los dos recarga el dibujo ni cambia sus colores. Sin ellos, el visor sigue los tokens compartidos `--office-*` de la página (y `data-office-theme` en la raíz del documento). Véase [temas](/es/theming).

## Colaboración, valores predeterminados y asistente

`visio-angular-viewer` exporta `injectVisioCollaboration(viewer)`, `injectVisioAssistant(viewer, options)`, `provideOfficeDefaults(source)` e `injectOfficeDefaults()`. Llame a las funciones inject en un contexto de inyección, como un inicializador de campo. Reciben una función que devuelve el visor (por ejemplo, una señal `viewChild`) y devuelven una señal `state` con los comandos. El asistente no hace ninguna petición de red y el paquete no incluye panel de chat.

```ts
import { Component, viewChild } from '@angular/core';
import { VisioViewerComponent, injectVisioCollaboration } from 'visio-angular-viewer';

@Component({
	selector: 'app-sharing',
	imports: [VisioViewerComponent],
	template: `
		<button (click)="sharing.join({ roomId: 'plan' })">
			Compartir ({{ sharing.state().status }})
		</button>
		<visio-viewer-host style="display: block; height: 600px" />
	`,
})
export class SharingComponent {
	readonly viewer = viewChild.required(VisioViewerComponent);
	readonly sharing = injectVisioCollaboration(this.viewer);
}
```

Lea las reglas y los límites en [colaboración, valores predeterminados y asistente](/es/host-features).

Véanse también: el [contrato de enlaces](/es/bindings), la [API del visor](/es/api) y los [bloques de construcción](/es/building-blocks). [Pruebe la demostración de Angular](/demo-angular/){target="_self"}.
