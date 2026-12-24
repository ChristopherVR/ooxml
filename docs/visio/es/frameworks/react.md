# React

`visio-react-viewer` le ofrece el `<visio-viewer>` compartido como componente nativo de React con un handle imperativo, hooks y un hook de bloques de construcción para su propia interfaz.

## Instalación

```bash
npm install visio-react-viewer react
```

React 18 o posterior. El paquete incluye el elemento, sus workers y sus estilos; no hay ninguna hoja de estilos que importar.

## Uso

```tsx
import { useRef, useState } from 'react';
import { VisioViewer, useVisioViewerState, type ViewerHandle } from 'visio-react-viewer';

export function Diagram() {
	const viewer = useRef<ViewerHandle>(null);
	const state = useVisioViewerState(viewer);
	const [dirty, setDirty] = useState(false);
	return (
		<>
			<input
				type="file"
				accept=".vsdx,.vsd"
				onChange={(event) => {
					const file = event.currentTarget.files?.[0];
					if (file) void viewer.current?.load(file);
				}}
			/>
			<span>
				Page {(state?.pageIndex ?? 0) + 1}
				{dirty ? ' (unsaved)' : ''}
			</span>
			<VisioViewer
				ref={viewer}
				theme="auto"
				style={{ height: 600 }}
				events={{
					'dirty-change': setDirty,
					'mode-change': (mode) => console.log('now', mode),
					'document-error': console.error,
				}}
			/>
		</>
	);
}
```

`<VisioViewer>` es un componente `forwardRef`. Dele una altura mediante `className` o `style`; `aria-label` también llega al host. Las props omitidas conservan el estado actual del visor, de modo que un renderizado no relacionado nunca deshace una carga ni el zoom del usuario.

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
| `className`     | `string`                            | Clase del elemento host.                                                                                                                                                           |
| `style`         | `CSSProperties`                     | Estilo del elemento host; necesita una altura.                                                                                                                                     |
| `aria-label`    | `string`                            | Nombre accesible del host.                                                                                                                                                         |

## Eventos

Los eventos llegan a través de la prop `events`, indexados por nombre de evento. Devuelva `false` desde `file-command` para cancelar el comando y gestionarlo usted mismo.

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

```tsx
<VisioViewer
	ref={viewer}
	onReady={(handle) => handle.fit()}
	onDirtyChange={setDirty}
	onModeChange={setMode}
/>
```

## Handle imperativo

La `ref` recibe el `ViewerHandle`. Todos los miembros lanzan una excepción (o rechazan) antes del montaje y después del desmontaje.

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

`useVisioViewerState(ref)` devuelve el estado del controlador (página, zoom, selección, búsqueda, estado de edición y deshacer, `canEdit`, carga y error) a través de `useSyncExternalStore`. Es `null` hasta que el visor se monta, sigue a un nuevo montaje y devuelve `null` en el servidor.

```tsx
const state = useVisioViewerState(viewer);
const canUndo = state?.edit.canUndo ?? false;
```

## Bloques de construcción

`useViewerBuildingBlocks(options)` devuelve `canvasProps`, `toolbarProps`, `inspectorProps`, `shapesProps`, `loading`, `error`, `mode`, `markClean()` y `commitTextEdit()` para los componentes `DiagramCanvas`, `Toolbar`, `PageNavigation`, `Inspector` y `ShapesPane`. Pase `handle` (una ref) para recibir el controlador.

```tsx
const blocks = useViewerBuildingBlocks({ content, canEdit, onDirtyChange: setDirty });
<DiagramCanvas {...blocks.canvasProps} />;
<Toolbar {...blocks.toolbarProps} include={['history', 'zoom']} />;
```

`toolbarProps` contiene la lista de páginas, el zoom, la selección, la búsqueda, las `labels` localizadas, los indicadores `can...`, todos los callbacks de acción y `actions`, es decir, la disponibilidad de cada acción con un código de fallo (`not-ready`, `read-only`, `no-selection` y otros; véase [disponibilidad de acciones](/es/building-blocks#action-availability)). Los bloques son de solo lectura hasta que pase `canEdit: true`. `onDirtyChange` y `onModeChange` se emiten una vez por transición, y `markClean()` confirma un guardado.

## Limpieza

Al desmontar el componente se destruyen el visor, sus workers y sus listeners; a partir de entonces el handle lanza una excepción. Un `controller` o `element` retenido se elimina con él. El hook de bloques de construcción destruye su controlador cuando el componente se desmonta (el doble montaje de StrictMode es seguro).

## Colaboración

Defina la prop `collaboration` para compartir el dibujo abierto en una sala; `null` lo deja. El estado del uso compartido llega como el evento `collaboration-change`, y el `element` del handle tiene `collaborationState`, `reconnectCollaboration()` y `stopCollaboration()`. Véase [colaboración](/es/collaboration).

## Temas

`theme` elige el modo claro u oscuro solo para este visor y `themeColors` sobrescribe sus colores `--vv-*`; ninguno de los dos recarga el dibujo ni cambia sus colores. Sin ellos, el visor sigue los tokens compartidos `--office-*` de la página (y `data-office-theme` en la raíz del documento). Véase [temas](/es/theming).

## Colaboración, valores predeterminados y asistente

`visio-react-viewer` exporta `useVisioCollaboration(ref)`, `useVisioAssistant(ref, options)`, `OfficeDefaultsProvider`, `useOfficeDefaults()` y `useAssistantBridge(bridge)`. Los hooks reciben la ref del visor (no `ref.current`) y devuelven su estado con los comandos. El asistente no hace ninguna petición de red y el paquete no incluye panel de chat.

```tsx
import { useRef } from 'react';
import {
	OfficeDefaultsProvider,
	VisioViewer,
	useVisioCollaboration,
	type ViewerHandle,
} from 'visio-react-viewer';

export function Sharing() {
	const ref = useRef<ViewerHandle>(null);
	const sharing = useVisioCollaboration(ref);
	return (
		<OfficeDefaultsProvider locale="de">
			<button onClick={() => void sharing.join({ roomId: 'plan' })}>
				Compartir ({sharing.status})
			</button>
			<VisioViewer ref={ref} style={{ height: 600 }} />
		</OfficeDefaultsProvider>
	);
}
```

Lea las reglas y los límites en [colaboración, valores predeterminados y asistente](/es/host-features).

Véanse también: el [contrato de enlaces](/es/bindings), la [API del visor](/es/api) y los [bloques de construcción](/es/building-blocks). [Pruebe la demostración de React](/demo-react/){target="_self"}.
