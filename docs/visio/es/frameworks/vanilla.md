# JavaScript vanilla

`visio-vanilla-viewer` le ofrece el `<visio-viewer>` compartido sin framework: un objeto controlador con el handle, el estado, los eventos, los setters y `destroy()`, y funciones de montaje de bloques de construcción que devuelven cada una una función de desmontaje.

## Instalación

```bash
npm install visio-vanilla-viewer
```

## Uso

```ts
import { createVisioViewer } from 'visio-vanilla-viewer';

const viewer = createVisioViewer(document.getElementById('diagram')!, {
	theme: 'auto',
	onReady: () => console.log('mounted'),
	onDirtyChange: (dirty) => (saveButton.disabled = !dirty),
	onModeChange: (mode) => console.log('now', mode),
	onError: console.error,
});
fileInput.addEventListener('change', () => {
	const file = fileInput.files?.[0];
	if (file) void viewer.load(file);
});
const stop = viewer.subscribe((state) => (pageLabel.textContent = `Page ${state.pageIndex + 1}`));
// Later:
stop();
viewer.destroy(); // idempotent
```

El elemento host necesita una altura. También puede usar el elemento directamente (`<visio-viewer>`, registrado por `registerVisioViewer()`), o `mountViewer(host, options)`, el enlace de nivel inferior que comparten los frameworks (solo `update()` y `destroy()`).

## Opciones

`createVisioViewer(host, options)` acepta todas las propiedades siguientes, el mapa `events` y los slots de callback con nombre. `update(patch)` cambia cualquiera de ellas más adelante; las omitidas conservan su valor.

| Opción          | Tipo                                | Qué hace                                                                                                                                                                           |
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

| Slot de callback    | Se llama con                                                                          |
| ------------------- | ------------------------------------------------------------------------------------- |
| `onReady`           | La instancia, una vez montada (antes de que `createVisioViewer` devuelva el control). |
| `onLoad`            | El `VisioDocument` cargado.                                                           |
| `onError`           | Un `Error`.                                                                           |
| `onDirtyChange`     | `true` o `false`, una vez por transición.                                             |
| `onModeChange`      | `'edit'` o `'view'`.                                                                  |
| `onPageChange`      | El índice de página.                                                                  |
| `onZoomChange`      | El zoom.                                                                              |
| `onSelectionChange` | Las formas seleccionadas.                                                             |

## Eventos

Cada evento llega al mapa `events`, al slot anterior y a cualquier listener `on(name, listener)`, en ese orden. Devuelva `false` desde `events['file-command']` para cancelar un comando de Archivo.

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

## Controlador

La instancia tiene todos los miembros del handle, que lanzan una excepción (o rechazan) una vez destruida:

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

y estos otros propios:

| Miembro                                                              | Qué hace                                                                                 |
| -------------------------------------------------------------------- | ---------------------------------------------------------------------------------------- |
| `getState()`                                                         | El estado del controlador, `null` una vez destruido.                                     |
| `subscribe(listener)`                                                | Llama a `listener` ahora y en cada cambio de estado; devuelve la función de cancelación. |
| `on(event, listener)`                                                | Escucha un evento; devuelve la función de cancelación.                                   |
| `update(patch)`                                                      | Cambia propiedades y callbacks; las omitidas conservan su valor.                         |
| `setTheme(theme, colors?)`                                           | Establece `theme` y, si se indica, `themeColors`.                                        |
| `setLocale(locale)`, `setEditable(canEdit)`, `setReadOnly(readOnly)` | Atajos para `update`.                                                                    |
| `destroyed`                                                          | Si `destroy()` se ha ejecutado.                                                          |
| `destroy()`                                                          | Desmonta el visor y elimina todos los listeners; es seguro llamarlo dos veces.           |

## Bloques de construcción

`createViewerBuildingBlocks(options)` devuelve el controlador, `toolbarProps`, `state`, `loading`, `error`, `mode`, `update(options)`, `subscribe(listener)`, `markClean()`, `commitTextEdit()` y funciones de montaje que devuelven cada una su desmontaje: `mountCanvas(host)`, `mountToolbar(host, include?)`, `mountPageNavigation(select)`, `mountInspector(host)` y `mountShapes(host)`. `destroy()` desmonta lo que siga montado.

```ts
const blocks = createViewerBuildingBlocks({ content: bytes, canEdit: true, onDirtyChange });
const disposeCanvas = blocks.mountCanvas(canvasHost);
blocks.mountToolbar(toolbarHost, ['history', 'zoom']);
const paste = blocks.toolbarProps.actions.paste; // { available, reason?, needsHostUi }
```

`toolbarProps` contiene la lista de páginas, el zoom, la selección, la búsqueda, las `labels` localizadas, los indicadores `can...`, todos los callbacks de acción y `actions`, es decir, la disponibilidad de cada acción con un código de fallo (`not-ready`, `read-only`, `no-selection` y otros; véase [disponibilidad de acciones](/es/building-blocks#action-availability)). Los bloques son de solo lectura hasta que pase `canEdit: true`. `onDirtyChange` y `onModeChange` se emiten una vez por transición, y `markClean()` confirma un guardado.

## Limpieza

Llame a `destroy()` en el visor y en los bloques de construcción cuando el anfitrión desaparezca; ambos son idempotentes. La función de desmontaje de cada montaje elimina solo su propia pieza.

## Colaboración

Defina la opción `collaboration` (o `update({ collaboration })`) para compartir el dibujo abierto en una sala; `null` lo deja. El estado del uso compartido llega como el evento `collaboration-change`, y el `element` del handle tiene `collaborationState`, `reconnectCollaboration()` y `stopCollaboration()`. Véase [colaboración](/es/collaboration).

## Temas

`theme` elige el modo claro u oscuro solo para este visor y `themeColors` sobrescribe sus colores `--vv-*`; ninguno de los dos recarga el dibujo ni cambia sus colores. Sin ellos, el visor sigue los tokens compartidos `--office-*` de la página (y `data-office-theme` en la raíz del documento). Véase [temas](/es/theming).

## Colaboración, valores predeterminados y asistente

`visio-vanilla-viewer` exporta `createVisioCollaboration()` y `createVisioAssistant(options?)`. Cada una devuelve un controlador: `follow(target)` acepta un resultado de `createVisioViewer` o un elemento `<visio-viewer>`, `subscribe` y `getSnapshot` leen el estado, y `release` deja de seguir. Aquí no hay proveedor de valores predeterminados: defina `theme`, `themeColors` y `locale` en cada visor. El asistente no hace ninguna petición de red y el paquete no incluye panel de chat.

```js
import { createVisioCollaboration, createVisioViewer } from 'visio-vanilla-viewer';

const viewer = createVisioViewer(document.querySelector('#diagram'));
const sharing = createVisioCollaboration();
sharing.follow(viewer);
sharing.subscribe(() => console.log(sharing.getSnapshot().status));
sharing.join({ roomId: 'plan' });
```

Lea las reglas y los límites en [colaboración, valores predeterminados y asistente](/es/host-features).

Véanse también: el [contrato de enlaces](/es/bindings), la [API del visor](/es/api) y los [bloques de construcción](/es/building-blocks). [Pruebe la demostración de JavaScript vanilla](/demo/){target="_self"}.
