# Svelte 5

`visio-svelte-viewer` le ofrece el `<visio-viewer>` compartido como componente nativo de Svelte 5 con props, métodos exportados y un store de estado.

## Instalación

```bash
npm install visio-svelte-viewer svelte
```

## Uso

```svelte
<script lang="ts">
	import VisioViewer from 'visio-svelte-viewer';
	let viewer = $state<VisioViewer>();
	let dirty = $state(false);
	let page = $state(1);
	// The state store; the effect's return value unsubscribes.
	$effect(() => viewer?.getState().subscribe((state) => (page = (state?.pageIndex ?? 0) + 1)));

	async function open(event: Event) {
		const file = (event.currentTarget as HTMLInputElement).files?.[0];
		if (file) await viewer?.load(file);
	}
</script>

<input type="file" accept=".vsdx,.vsd" onchange={open} />
<span>Page {page}{dirty ? ' (unsaved)' : ''}</span>
<VisioViewer
	bind:this={viewer}
	theme="auto"
	style="height: 600px"
	events={{
		'dirty-change': (value) => (dirty = value),
		'mode-change': (mode) => console.log('now', mode),
		'document-error': console.error,
	}}
/>
```

`class`, `style` y `aria-label` pasan al host, que necesita una altura. Use `$state.raw` para documentos grandes e inmutables.

## Props

| Prop            | Tipo                                | Qué hace                                                                                                                                                                           |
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
| `class`         | `string`                            | Clase del elemento host.                                                                                                                                                           |
| `style`         | `string`                            | Estilo del elemento host; necesita una altura.                                                                                                                                     |
| `aria-label`    | `string`                            | Nombre accesible del host.                                                                                                                                                         |

## Eventos

Los eventos llegan a través de la prop `events`, indexados por nombre de evento. Devuelva `false` desde `file-command` para cancelar el comando.

| Evento                 | Carga útil                                                                                                                              |
| ---------------------- | --------------------------------------------------------------------------------------------------------------------------------------- |
| `document-load`        | El `VisioDocument` cargado.                                                                                                             |
| `document-change`      | `{ document, dirty, kind }`, donde `kind` es `edit`, `undo`, `redo`, `remote` o `save`.                                                 |
| `document-error`       | Un `Error`, con su mensaje en el idioma del visor.                                                                                      |
| `dirty-change`         | `true` cuando aparecen cambios sin guardar, `false` cuando se guardan (o se deshacen hasta el punto guardado). Una vez por transición.  |
| `mode-change`          | `'edit'` o `'view'`: el dibujo pasó a ser editable o de solo lectura (permiso, rol `viewer`, archivo de solo lectura, dibujo heredado). |
| `page-change`          | El nuevo índice de página.                                                                                                              |
| `zoom-change`          | El nuevo zoom, una vez por gesto de zoom.                                                                                               |
| `shape-select`         | La forma seleccionada principal, o `null`.                                                                                              |
| `selection-change`     | Todas las formas seleccionadas, en orden.                                                                                               |
| `office-ribbon-add-in` | Se eligió un comando de una de sus pestañas de `ribbonAddIns`.                                                                          |
| `collaboration-change` | Empezó o terminó el uso compartido, o cambiaron su estado, su sincronización o las personas.                                            |
| `live-status`          | Qué hace Autoguardado con un dibujo cuyo almacenamiento ofrece cambios en directo.                                                      |
| `file-command`         | Nuevo, Abrir, Guardar o Compartir está a punto de ejecutarse; se puede cancelar a través de `events`.                                   |

## Callbacks del ciclo de vida

Los callbacks estándar del ciclo de vida que ofrece cada enlace de visor OOXML, con los mismos nombres (Word, Excel, PowerPoint y Visio). Cada uno se llama una vez por evento, después del callback `events` correspondiente, y nunca se reenvía al elemento.

| Callback            | Se llama con                                                      |
| ------------------- | ----------------------------------------------------------------- |
| `onReady`           | El handle, una vez por montaje, en cuanto sus miembros funcionan. |
| `onLoad`            | El `VisioDocument` cargado (`document-load`).                     |
| `onError`           | Un `Error` (`document-error`).                                    |
| `onDirtyChange`     | `true` o `false` (`dirty-change`).                                |
| `onModeChange`      | `'edit'` o `'view'` (`mode-change`).                              |
| `onZoomChange`      | El nuevo zoom (`zoom-change`).                                    |
| `onSelectionChange` | Todas las formas seleccionadas (`selection-change`).              |

```svelte
<VisioViewer onReady={(handle) => handle.fit()} onDirtyChange={(value) => (dirty = value)} />
```

## Handle imperativo

`bind:this` da el componente, que exporta todos los métodos del handle de abajo más `getHandle()` (el `ViewerHandle` completo, incluidos `element` y `controller`) y `getState()`. Las llamadas lanzan una excepción (o rechazan) antes del montaje y después del desmontaje.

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

Con runes, `useVisioViewerState(() => viewer)` desde `visio-svelte-viewer/runes` devuelve un objeto cuyo `current` es el estado del controlador (página, zoom, selección, búsqueda, estado de edición y deshacer), que es `null` hasta que el visor se monta y después de desmontarse. Llámelo durante la inicialización del componente; sigue al visor enlazado. Es un subpath propio porque solo el compilador de Svelte puede ejecutarlo (la condición de exportación `svelte`).

```svelte
<script lang="ts">
	import { VisioViewer } from 'visio-svelte-viewer';
	import { useVisioViewerState } from 'visio-svelte-viewer/runes';
	let viewer = $state<ReturnType<typeof VisioViewer>>();
	const viewerState = useVisioViewerState(() => viewer);
</script>

<VisioViewer bind:this={viewer} />
<p>Page {(viewerState.current?.pageIndex ?? 0) + 1}</p>
```

No llame `state` al resultado: Svelte leería `$state` como ese store en lugar de como la rune. `viewer.getState()` sigue devolviendo el mismo estado como store legible (`$store` en el marcado, `get()` en el código); es `null` antes del montaje y después del desmontaje, y los suscriptores creados antes del montaje siguen recibiendo las actualizaciones.

## Bloques de construcción

`createViewerBuildingBlocks(options)` (llámelo durante la inicialización del componente; pase un valor o un store legible) devuelve el controlador, los stores `state`, `toolbarProps`, `loading`, `error`, `mode` y `shapesProps`, además de `canvasProps`, `inspectorProps`, `markClean()`, `commitTextEdit()` y `update(options)`. Los componentes son `DiagramCanvas`, `Toolbar`, `PageNavigation`, `Inspector` y `ShapesPane`.

`toolbarProps` contiene la lista de páginas, el zoom, la selección, la búsqueda, las `labels` localizadas, los indicadores `can...`, todos los callbacks de acción y `actions`, es decir, la disponibilidad de cada acción con un código de fallo (`not-ready`, `read-only`, `no-selection` y otros; véase [disponibilidad de acciones](/es/building-blocks#action-availability)). Los bloques son de solo lectura hasta que pase `canEdit: true`. `onDirtyChange` y `onModeChange` se emiten una vez por transición, y `markClean()` confirma un guardado.

## Limpieza

Al desmontar se destruye el visor y el store de estado pasa a `null`; los bloques de construcción destruyen su controlador en `onDestroy`.

## Colaboración

Defina la prop `collaboration` para compartir el dibujo abierto en una sala; `null` lo deja. El estado del uso compartido llega como el evento `collaboration-change`, y el `element` del handle tiene `collaborationState`, `reconnectCollaboration()` y `stopCollaboration()`. Véase [colaboración](/es/collaboration).

## Temas

`theme` elige el modo claro u oscuro solo para este visor y `themeColors` sobrescribe sus colores `--vv-*`; ninguno de los dos recarga el dibujo ni cambia sus colores. Sin ellos, el visor sigue los tokens compartidos `--office-*` de la página (y `data-office-theme` en la raíz del documento). Véase [temas](/es/theming).

## Colaboración, valores predeterminados y asistente

El entry principal exporta `setOfficeDefaults(source)` y `getOfficeDefaults()`. El entry `visio-svelte-viewer/runes` exporta `useVisioCollaboration(viewer)` y `useVisioAssistant(viewer, options)`. Pase un getter del componente enlazado, por ejemplo `() => viewer`. Los hooks devuelven un `state` reactivo con los comandos. El asistente no hace ninguna petición de red y el paquete no incluye panel de chat.

```svelte
<script lang="ts">
	import VisioViewer from 'visio-svelte-viewer';
	import { useVisioCollaboration } from 'visio-svelte-viewer/runes';

	let viewer = $state<VisioViewer>();
	const sharing = useVisioCollaboration(() => viewer);
</script>

<button onclick={() => sharing.join({ roomId: 'plan' })}>Compartir ({sharing.state.status})</button>
<VisioViewer bind:this={viewer} style="height: 600px" />
```

Lea las reglas y los límites en [colaboración, valores predeterminados y asistente](/es/host-features).

Véanse también: el [contrato de enlaces](/es/bindings), la [API del visor](/es/api) y los [bloques de construcción](/es/building-blocks). [Pruebe la demostración de Svelte 5](/demo-svelte/){target="_self"}.
