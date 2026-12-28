# Bloques de construcción

`visio-react-viewer` exporta `useViewerBuildingBlocks`, `DiagramCanvas` y, de forma opcional, `Toolbar`, `PageNavigation`, `Inspector` y `ShapesPane`. Estos reutilizan ViewerController, el renderizador SVG existente, el inspector de selección y la ventana de plantillas. Todos los demás frameworks tienen las mismas piezas (véase más abajo), incluido JavaScript vanilla.

```tsx
import { DiagramCanvas, PageNavigation, useViewerBuildingBlocks } from 'visio-react-viewer';

function EmbeddedDiagram({ content, canEdit, handle }) {
	const { canvasProps, toolbarProps, loading, error, markClean } = useViewerBuildingBlocks({
		content,
		canEdit,
		handle,
		onDirtyChange: (dirty) => console.log(dirty),
		onOpenSettings: () => openMySettingsDialog(),
	});
	return (
		<>
			<PageNavigation {...toolbarProps} />
			<DiagramCanvas {...canvasProps} />
			{error && <p role="alert">{error.message}</p>}
		</>
	);
}
```

`content` acepta el mismo origen de bytes o Blob que el visor. `handle` recibe el ViewerController existente; use `load`, `applyEdits`, `exportVsdx` y su `state.edit.dirty` reactivo para la persistencia en el anfitrión. `onDocumentChange`, `onDirtyChange`, `onModeChange` y `onDocumentError` son opcionales; `onDirtyChange` y `onModeChange` se llaman una vez por transición, no en cada edición. Dé al contenedor del lienzo una altura y manténgalo montado mientras se carga.

El objeto plano `toolbarProps` es todo el contrato que necesita una interfaz personalizada; cada campo procede del controlador existente, de modo que nada se almacena dos veces:

| Campo                                                                                                                               | Significado                                                                                                                                                                                                                                                                                                             |
| ----------------------------------------------------------------------------------------------------------------------------------- | ----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `mode`, `canEdit`                                                                                                                   | `mode` es `'edit'` solo cuando el anfitrión concedió `canEdit` **y** el dibujo abierto es un `.vsdx` con origen (un `.vsd` heredado o un dibujo solo de modelo indica `'view'`). `canEdit` es verdadero solo cuando el anfitrión permite la edición, el dibujo tiene origen y no hay ninguna carga ni edición en curso. |
| `pageIndex`, `pages`, `zoom`, `selection`                                                                                           | Página actual, lista de páginas, factor de zoom y formas seleccionadas.                                                                                                                                                                                                                                                 |
| `canUndo`, `canRedo`, `canDuplicate`, `canGroup`, `canUngroup`, `canDelete`, `canCut`, `canCopy`, `canPaste`                        | Indicadores de habilitación. Las acciones de edición son falsas mientras el documento es de solo lectura; `canCopy` requiere un dibujo con origen y una selección en la página actual, pero no el permiso de edición.                                                                                                   |
| `canZoomIn`, `canZoomOut`                                                                                                           | Límites de zoom (del 10 % al 800 %).                                                                                                                                                                                                                                                                                    |
| `search`                                                                                                                            | `{ query, resultCount, activeIndex, truncated }` procedente de la búsqueda del controlador. `activeIndex` es -1 hasta que el anfitrión navega.                                                                                                                                                                          |
| `tool`, `tools`, `canDraw`                                                                                                          | Herramienta activa del lienzo (`'pointer'` o una de `rectangle`, `ellipse`, `line`, `freeform`, `arc`, `pencil`, `text`, `connector`), la lista con etiquetas localizadas e indicadores de activo, y si se permite dibujar.                                                                                             |
| `labels`                                                                                                                            | Etiquetas tipadas y localizadas (`DiagramToolbarLabels`), una entrada por cada control, en `en`, `de`, `es`, `fr`, `zh-CN`, `ja` y `ko`.                                                                                                                                                                                |
| `onPageChange`, `onZoomChange`, `onZoomIn`, `onZoomOut`, `onFit`                                                                    | Acciones de visualización, siempre disponibles.                                                                                                                                                                                                                                                                         |
| `onUndo`, `onRedo`, `onDuplicate`, `onGroup`, `onUngroup`, `onDelete`, `onCut`, `onCopy`, `onPaste`, `onToolChange`, `onTextChange` | Acciones de edición. Mantienen las comprobaciones de permiso, de carga y de formato de origen del controlador. Las acciones del portapapeles usan el lienzo montado y el portapapeles del navegador, por lo que necesitan un gesto del usuario.                                                                         |
| `onSearchChange`, `onNextSearchResult`, `onPreviousSearchResult`                                                                    | Búsqueda, siempre disponible.                                                                                                                                                                                                                                                                                           |
| `actions`                                                                                                                           | La disponibilidad de cada acción y el motivo por el que no está disponible (véase más abajo). Los indicadores `can...` son `actions[id].available`.                                                                                                                                                                     |

`Inspector` consume `inspectorProps`, y `ShapesPane` consume `shapesProps`. El propio lienzo no monta barra de título, cinta, controles de página, panel de formas o plantillas, inspector, interfaz de archivos, recuperación, cuadros de configuración ni de uso compartido. Los límites existentes de edición y protección de VSDX siguen aplicándose.

## Disponibilidad de acciones {#action-availability}

`toolbarProps.actions` responde a «¿puedo hacer esto ahora, y si no, por qué?» para cada acción, de modo que una interfaz personalizada puede deshabilitar un control y explicar el motivo con sus propias palabras. Cada entrada es `{ available, reason?, needsHostUi }`; `reason` es un código, nunca texto en inglés.

| IDs de acción                                                                     | Notas                                                                              |
| --------------------------------------------------------------------------------- | ---------------------------------------------------------------------------------- |
| `undo`, `redo`, `duplicate`, `group`, `ungroup`, `delete`, `cut`, `paste`, `draw` | Edición: necesitan permiso, un origen editable y un visor inactivo.                |
| `copy`                                                                            | Necesita un dibujo con origen y una selección en la página, no el permiso.         |
| `zoomIn`, `zoomOut`, `fit`                                                        | Necesitan una página.                                                              |
| `openFile`, `pageSetup`, `settings`, `share`                                      | `needsHostUi: true`: el anfitrión dibuja el diálogo desde su callback `onOpen...`. |

| Código                               | Significado                                                                                                      |
| ------------------------------------ | ---------------------------------------------------------------------------------------------------------------- |
| `not-ready`                          | Todavía no hay dibujo, o se está cargando uno.                                                                   |
| `busy`                               | Otra edición todavía se está aplicando.                                                                          |
| `read-only`                          | La edición está desactivada (permiso del anfitrión, rol `viewer`, archivo de solo lectura, `capabilities.edit`). |
| `no-source`                          | El dibujo no tiene un origen editable (`.vsd` heredado, un modelo pasado como `document`).                       |
| `no-page`                            | El dibujo no tiene una página actual.                                                                            |
| `no-selection`                       | No hay nada seleccionado.                                                                                        |
| `needs-multiple`                     | Agrupar necesita al menos dos formas.                                                                            |
| `off-page`                           | La selección incluye una forma de otra página.                                                                   |
| `nothing-to-undo`, `nothing-to-redo` | El historial no tiene ningún paso en esa dirección.                                                              |
| `zoom-limit`                         | El zoom ya está en el 10 % o en el 800 %.                                                                        |
| `not-enabled`                        | El anfitrión no pasó el callback `onOpen...` de este diálogo.                                                    |

```tsx
const { toolbarProps } = useViewerBuildingBlocks({ content, canEdit });
const paste = toolbarProps.actions.paste;
<button disabled={!paste.available} title={paste.reason && t(`visio.${paste.reason}`)}>
	Paste
</button>;
```

`describeDiagramActions(state, callbacks)` (desde `ooxml-ui/visio`) calcula el mismo registro a partir del estado de un controlador, para un anfitrión que mantiene su propio almacén.

## Permiso y modo {#permission-and-mode}

`canEdit` sigue a los bloques de construcción de PowerPoint: el dibujo es **de solo lectura hasta que el anfitrión pase `canEdit: true`**, y el permiso se aplica al crear el controlador, antes de montar el lienzo, de modo que nada sea editable brevemente (el visor completo conserva su valor predeterminado editable). Revocarlo cancela las ediciones pendientes, quita la herramienta de dibujo y elimina los controles de cambio de tamaño, rotación y puntos finales. La navegación de páginas, la selección, la búsqueda, el desplazamiento y el paneo, el zoom, el ajuste, copiar y la serialización siguen disponibles. El soporte de edición del formato de origen es independiente del permiso del anfitrión, por eso `mode` también lo comprueba.

## Qué puede hacer el lienzo {#what-the-canvas-can-do}

El lienzo independiente usa los mismos gestos del visor completo (una conexión compartida, no una copia): mover, texto en línea (doble clic, F2 o escribir sobre una forma seleccionada), controles de cambio de tamaño y rotación, puntos finales de línea, las herramientas de dibujo, la herramienta de texto y la herramienta de conector elegidas con `onToolChange`. La herramienta de texto arrastra un cuadro y abre un borrador de texto sin formato (Ctrl+Intro añade el cuadro de texto, Escape cancela); la herramienta de conector arrastra de forma a forma o de punto de conexión a punto de conexión y une los extremos exactamente como el visor completo, con una ruta en ángulo recto. Suprimir, Ctrl+Z, Ctrl+Y y Escape (salir de la herramienta de dibujo) funcionan en el lienzo enfocado, y se respetan los eventos de copiar, cortar y pegar del navegador. Todas estas acciones están sujetas a `canEdit`, exactamente como en el visor completo. Los rechazos de edición se anuncian en una región activa de tipo cortés dentro del lienzo.

## Interfaz opcional de la biblioteca {#optional-library-ui}

`Toolbar` muestra todos los controles que admite `toolbarProps`: historial, zoom y ajuste, duplicar, agrupar, desagrupar y eliminar, cortar, copiar y pegar, las herramientas de dibujo, la búsqueda y los botones de diálogo del anfitrión que aparecen más abajo, con su estado de habilitación. Es opcional: pase `include` (`'file' | 'history' | 'zoom' | 'selection' | 'clipboard' | 'tools' | 'search'`) para mostrar solo algunos grupos, u omítalo y conecte `toolbarProps` a sus propios controles. `PageNavigation` es el selector de páginas.

`ShapesPane` es la ventana de Formas (plantillas): Buscar formas, la plantilla de documento del dibujo y las plantillas integradas. Al hacer clic en un maestro, o al soltarlo sobre el lienzo montado, se sigue el mismo flujo de creación que en el visor completo, por lo que obedece el mismo permiso. Monte el lienzo sobre el mismo controlador; sin lienzo, los maestros se añaden en el centro de la página.

## Diálogos gestionados por el anfitrión {#host-owned-dialogs}

Como en los callbacks `onOpen...` de PowerPoint, los diálogos pertenecen al anfitrión, y la biblioteca nunca monta uno en modo superficie. Pase cualquiera de `onOpenFile`, `onOpenPageSetup`, `onOpenSettings` y `onOpenShareDialog` al hook o a la factoría. Vuelven en `toolbarProps` con `canOpenFile`, `canOpenPageSetup`, `canOpenSettings` y `canOpenShareDialog`; un callback que omita queda ausente y su indicador vale `false` (no habilitado), y la `Toolbar` de la biblioteca muestra un botón solo para los que usted haya suministrado.

## Persistencia y seguimiento de cambios pendientes {#persistence-and-dirty-tracking}

`controller.exportVsdx()` devuelve los bytes y nunca cambia `dirty`. Después de que el anfitrión los haya guardado, llama a `markClean()` (en el resultado del hook, en el controlador o en el handle). Eso borra `state.edit.dirty`, dispara `onDirtyChange(false)` y un evento `document-change` de tipo `save`. Las ediciones y los pasos de deshacer posteriores se miden a partir de ese punto guardado.

## Guardar mientras se edita el texto de una forma {#saving-while-editing-text}

Cuando el usuario pulsa un Guardar gestionado por el anfitrión mientras escribe dentro de una forma, el borrador todavía no está en el documento. Llame primero a `await commitTextEdit()` (en el resultado del hook, la sesión, los bloques vanilla, el servicio de Angular o el controlador/handle) y después a `exportVsdx()`. Solo se resuelve cuando termina la edición del borrador, también si un blur o Esc ya la había iniciado, y devuelve un `TextEditOutcome`:

| `status`    | `reason`                                    | Significado                                                                                       |
| ----------- | ------------------------------------------- | ------------------------------------------------------------------------------------------------- |
| `committed` |                                             | El borrador se aplicó como una edición que se puede deshacer; `text` es lo aplicado.              |
| `unchanged` | `no-draft`, `same-text`                     | No hay nada que aplicar.                                                                          |
| `refused`   | `read-only`, `rejected`                     | El editor lo rechazó; `message` explica el motivo y `text` conserva el borrador para recuperarlo. |
| `cancelled` | `stale-document`, `superseded`, `destroyed` | El documento del borrador ya no existe o la edición fue reemplazada; `text` es el borrador.       |

Cada resultado incluye `sourceGeneration` y `documentGeneration`, y `pageId` y `shapeId` cuando había un borrador. Un borrador pertenece al documento en el que se escribió: cargar otro archivo o desmontar el lienzo lo descarta, por lo que nunca se aplica a otro documento. Si una carga descartó un borrador sin guardar, la siguiente llamada a `commitTextEdit()` lo devuelve una sola vez como `cancelled` / `stale-document` con su `text`, `pageId`, `shapeId` y la `sourceGeneration` anterior, para que un Guardar que coincida con un cambio de documento pueda recuperar lo escrito. La validación y deshacer/rehacer siguen la vía de edición normal. Guarde solo cuando `status` sea `committed` o `unchanged`:

```ts
const outcome = await blocks.commitTextEdit();
if (outcome.status === 'refused') showError(outcome.message, outcome.text);
else if (outcome.status !== 'cancelled') save(blocks.inspectorProps.controller.exportVsdx());
```

## Paquetes {#packages}

Cada paquete de framework reexporta `ooxml-ui/visio`, así que `mountDiagramCanvas(host, controller)`, `mountDiagramInspector(host, controller)`, `mountDiagramShapes(host, controller, { locale? })`, `diagramToolbarProps(controller, fit, locale?, hostCallbacks?)` y `fitDiagramCanvas` están disponibles desde cualquiera de ellos. Suscríbase a través del controlador existente y llame a los desmontadores que devuelven al desmontar. No se introduce un segundo almacén de estado.

Los paquetes del visor y `ooxml-ui` se publican juntos, y cada paquete del visor depende de la versión de `ooxml-ui` con la que se publicó, de modo que la API de composición siempre está presente. Un anfitrión que mezcle versiones a mano recibe un error explícito de una `ooxml-ui` anterior, en lugar de que la interfaz de la aplicación se monte por accidente.

## Colaboración {#collaboration}

Los bloques de construcción no tienen una opción `collaboration`: compartir un dibujo en una sala es una propiedad del `<visio-viewer>` completo (véase [colaboración](/es/collaboration)). Una interfaz personalizada puede ofrecer su propia entrada de uso compartido mediante `onOpenShareDialog`.

## Composición nativa en cada framework {#native-framework-composition}

La composición específica de cada framework vive en su propio paquete. Todos los adaptadores son propietarios de un `ViewerController`, exponen su estado a través de la reactividad del framework, cancelan las cargas reemplazadas y liberan las suscripciones y los manejadores del lienzo junto con su propietario. Un lienzo retirado de forma independiente puede volver a montarse sobre ese mismo controlador sin recargar el origen.

### Vue {#vue}

```vue
<script setup lang="ts">
import {
	DiagramCanvas,
	Toolbar,
	PageNavigation,
	Inspector,
	useViewerBuildingBlocks,
} from 'visio-vue-viewer';
const props = defineProps<{ content?: Uint8Array; canEdit?: boolean }>();
const blocks = useViewerBuildingBlocks(() => ({ content: props.content, canEdit: props.canEdit }));
const { toolbarProps, loading, error, mode } = blocks;
defineExpose({ controller: blocks.controller });
</script>
<DiagramCanvas v-bind="blocks.canvasProps" />
<Toolbar :toolbar-props="toolbarProps" />
<PageNavigation :toolbar-props="toolbarProps" />
<Inspector v-bind="blocks.inspectorProps" />
```

`toolbarProps`, `state`, `loading`, `error` y `mode` son refs; las plantillas de Vue los desenvuelven. Pase un getter de opciones o una ref reactiva para seguir los cambios de origen, de permiso y de idioma.

### Solid {#solid}

```tsx
import { createViewerBuildingBlocks, DiagramCanvas, Toolbar } from 'visio-solid-viewer';
function EmbeddedDiagram(props: { content?: Uint8Array; canEdit?: boolean }) {
	const blocks = createViewerBuildingBlocks(() => ({
		content: props.content,
		canEdit: props.canEdit,
	}));
	return (
		<>
			<DiagramCanvas {...blocks.canvasProps} />
			<Toolbar {...blocks.toolbarProps()} />
		</>
	);
}
```

`toolbarProps`, `state`, `loading`, `error` y `mode` son accessors. El controlador está disponible como `blocks.controller`; la destrucción sigue al propietario de Solid. `PageNavigation` acepta el mismo descriptor plano de la barra de herramientas, `Inspector` acepta `inspectorProps` y `ShapesPane` acepta `shapesProps`.

### Svelte 5 {#svelte-5}

```svelte
<script lang="ts">
	import { writable } from 'svelte/store';
	import { createViewerBuildingBlocks, DiagramCanvas, Toolbar } from 'visio-svelte-viewer';
	const options = writable({ canEdit: true });
	const blocks = createViewerBuildingBlocks(options);
	const toolbarProps = blocks.toolbarProps;
	// options.set({ canEdit: false }) actualiza los permisos a través de la suscripción al store.
</script>

<DiagramCanvas {...blocks.canvasProps} />
<Toolbar toolbarProps={$toolbarProps} />
```

El argumento de opciones acepta un store legible o un objeto inicial simple; los anfitriones con objetos simples pueden llamar a `blocks.update(options)` desde un efecto de runes. `toolbarProps`, `state`, `loading`, `error` y `mode` son stores legibles. `PageNavigation` toma `toolbarProps`, `Inspector` toma `inspectorProps` y `ShapesPane` toma `shapesProps`. El controlador está disponible como `blocks.controller`.

### JavaScript vanilla {#vanilla-javascript}

```ts
import { createViewerBuildingBlocks } from 'visio-vanilla-viewer';
const blocks = createViewerBuildingBlocks({ canEdit: false, onOpenSettings: openSettings });
blocks.mountCanvas(document.querySelector('#canvas')!);
blocks.mountToolbar(document.querySelector('#toolbar')!, ['history', 'zoom']);
blocks.mountPageNavigation(document.querySelector('select')!);
blocks.mountInspector(document.querySelector('#inspector')!);
blocks.mountShapes(document.querySelector('#shapes')!);
blocks.update({ content: bytes, canEdit: true });
blocks.subscribe(() => render(blocks.toolbarProps, blocks.mode));
// más tarde: blocks.markClean(); blocks.destroy();
```

La factoría vanilla ejecuta la misma sesión que los demás adaptadores. `toolbarProps`, `state`, `loading`, `error` y `mode` son getters, `subscribe(listener)` informa de cada cambio de estado u opción, y cada ayudante `mount...` devuelve su desmontador; `destroy()` desmonta lo que siga montado. La barra de herramientas montada actualiza sus elementos en su sitio, así que el foco sobrevive a las actualizaciones.

### Angular {#angular}

```ts
import { Component, Input, inject, type OnChanges } from '@angular/core';
import {
	ViewerBuildingBlocks,
	DiagramCanvasComponent,
	ToolbarComponent,
} from 'visio-angular-viewer';
@Component({
	selector: 'embedded-diagram',
	standalone: true,
	providers: [ViewerBuildingBlocks],
	imports: [DiagramCanvasComponent, ToolbarComponent],
	template: '<visio-diagram-canvas /><visio-diagram-toolbar />',
})
export class EmbeddedDiagram implements OnChanges {
	@Input() content?: Uint8Array;
	@Input() canEdit = false;
	readonly blocks = inject(ViewerBuildingBlocks);
	ngOnChanges() {
		this.blocks.update({ content: this.content, canEdit: this.canEdit });
	}
}
```

El servicio con ámbito expone las señales de solo lectura `state`, `toolbarProps`, `loading`, `error` y `mode`, el controlador existente y los emisores de eventos `documentChange`, `dirtyChange`, `modeChange` y `documentError` (también son salidas de `ViewerBuildingBlocksComponent`). `DiagramCanvasComponent`, `ToolbarComponent`, `PageNavigationComponent`, `InspectorComponent` y `ShapesPaneComponent` inyectan ese propietario. Coloque el proveedor en cada host de editor, en lugar de a nivel de toda la aplicación, para aislar varios documentos. Como alternativa, envuelva los controles en `<visio-building-blocks [content]="bytes" [canEdit]="allowed" (dirtyChange)="saveNeeded = $event">` usando `ViewerBuildingBlocksComponent`, que proporciona entradas, salidas y un proveedor con ámbito.

Todos los controles opcionales renderizan plantillas nativas del framework. Los anfitriones pueden omitirlos y llamar a las acciones planas de la barra de herramientas desde su propia interfaz. Los callbacks de la barra de herramientas conservan las comprobaciones de permiso, de carga y de formato de origen del controlador. Las pruebas de regresión del navegador cubren las seis composiciones nativas, incluidas la edición, deshacer/rehacer, la revocación del permiso, la serialización y recarga, la recuperación de errores y el desmontaje.

Para un anfitrión que ya usa signals de Angular, `createViewerBuildingBlocks(() => ({
content: bytes(), canEdit: allowed() }))` inyecta el servicio `ViewerBuildingBlocks` con ámbito y conecta el getter de opciones con un efecto de Angular. Llámelo en el contexto de inyección del componente. Los emisores de eventos del servicio están activos incluso antes de la primera llamada explícita a `update`.

Cambiar el prop `mount` de un lienzo independiente libera su propietario anterior antes de conectar el siguiente al mismo host. Cambiar el controlador de un inspector sustituye de forma parecida su suscripción. Esto permite alternar entre sesiones de editor independientes sin manejadores de entrada ni suscripciones de estado huérfanos.

## Tema Office compartido {#shared-office-theme}

Cada barra de herramientas, selector de páginas e inspector opcional nativo sigue las mismas variables CSS `--office-*` que el lienzo del dibujo. Los bloques instalan su hoja de estilos compartida automáticamente; no hay ningún objeto de tema específico de un framework ni un segundo almacén de estado del documento. Dé tema a los ámbitos en su propio elemento host:

```html
<section
	data-office-theme="dark"
	style="--office-accent: #a78bfa; --office-font: Inter, sans-serif"
>
	<!-- DiagramCanvas, Toolbar, PageNavigation e Inspector -->
</section>
```

Use `data-office-theme="light"`, `"dark"` o `"auto"` en la raíz del documento o en una sección contenedora. `auto` sigue la preferencia del sistema, incluidos los cambios en tiempo de ejecución. Los anfitriones con ámbito claro u oscuro pueden convivir en una misma página. Sin atributo de ámbito, los bloques heredan el tema de la raíz y las variables del anfitrión a través del límite de sombra del lienzo. Cambiar el tema no recarga el lienzo, no restablece la selección ni modifica los colores del documento ni sus bytes serializados.

Para una paleta específica del anfitrión, sobrescriba `--office-background`, `--office-surface`, `--office-foreground`, `--office-muted-foreground`, `--office-border`, `--office-accent`, `--office-ring` y `--office-font` en la sección contenedora. Las sobrescrituras heredadas de Visio `--vv-surface`, `--vv-ink`, `--vv-border`, `--vv-accent`, `--vv-focus` y `--vv-font` siguen admitidas, con prioridad sobre sus equivalentes canónicos. El lienzo mantiene además `--vv-background`, `--vv-secondary` y las sobrescrituras existentes de la barra de estado. La página del diagrama conserva su propio aspecto de documento mientras los controles que la rodean siguen el tema de la interfaz.
