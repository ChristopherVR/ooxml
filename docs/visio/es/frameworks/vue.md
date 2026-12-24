# Vue 3

`visio-vue-viewer` le ofrece el `<visio-viewer>` compartido como componente nativo de Vue 3 con props, eventos emitidos, un handle expuesto y composables.

## Instalación

```bash
npm install visio-vue-viewer vue
```

## Uso

```vue
<script setup lang="ts">
import { ref, shallowRef } from 'vue';
import { VisioViewer, useVisioViewerState, type ViewerHandle } from 'visio-vue-viewer';

const viewer = shallowRef<ViewerHandle | null>(null);
const state = useVisioViewerState(viewer);
const dirty = ref(false);
async function open(event: Event) {
	const file = (event.target as HTMLInputElement).files?.[0];
	if (file) await viewer.value?.load(file);
}
</script>

<template>
	<input type="file" accept=".vsdx,.vsd" @change="open" />
	<span>Page {{ (state?.pageIndex ?? 0) + 1 }}{{ dirty ? ' (unsaved)' : '' }}</span>
	<VisioViewer
		ref="viewer"
		theme="auto"
		style="height: 600px"
		@dirty-change="dirty = $event"
		@mode-change="(mode) => console.log('now', mode)"
		@document-error="console.error"
	/>
</template>
```

La ref de plantilla es el handle (`expose`). Los atributos como `class` y `style` pasan al host, que necesita una altura. Para documentos grandes e inmutables use `shallowRef` o `markRaw`: envolver un documento en un nuevo proxy reactivo cambia su identidad y solicita una sustitución.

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

## Eventos

Cada evento se emite con su nombre en kebab-case (`@dirty-change`), después de ejecutar el callback correspondiente de `events`. Para cancelar un comando de Archivo, devuelva `false` desde `events['file-command']`; el `file-command` emitido solo lo informa.

| Emisión                 | Carga útil                                                                                                                              |
| ----------------------- | --------------------------------------------------------------------------------------------------------------------------------------- |
| `@document-load`        | El `VisioDocument` cargado.                                                                                                             |
| `@document-change`      | `{ document, dirty, kind }`, donde `kind` es `edit`, `undo`, `redo`, `remote` o `save`.                                                 |
| `@document-error`       | Un `Error`, con su mensaje en el idioma del visor.                                                                                      |
| `@dirty-change`         | `true` cuando aparecen cambios sin guardar, `false` cuando se guardan (o se deshacen hasta el punto guardado). Una vez por transición.  |
| `@mode-change`          | `'edit'` o `'view'`: el dibujo pasó a ser editable o de solo lectura (permiso, rol `viewer`, archivo de solo lectura, dibujo heredado). |
| `@page-change`          | El nuevo índice de página.                                                                                                              |
| `@zoom-change`          | El nuevo zoom, una vez por gesto de zoom.                                                                                               |
| `@shape-select`         | La forma seleccionada principal, o `null`.                                                                                              |
| `@selection-change`     | Todas las formas seleccionadas, en orden.                                                                                               |
| `@office-ribbon-add-in` | Se eligió un comando de una de sus pestañas de `ribbonAddIns`.                                                                          |
| `@collaboration-change` | Empezó o terminó el uso compartido, o cambiaron su estado, su sincronización o las personas.                                            |
| `@live-status`          | Qué hace Autoguardado con un dibujo cuyo almacenamiento ofrece cambios en directo.                                                      |
| `@file-command`         | Nuevo, Abrir, Guardar o Compartir está a punto de ejecutarse; se puede cancelar a través de `events`.                                   |

## Callbacks del ciclo de vida

Los callbacks estándar del ciclo de vida que ofrece cada enlace de visor OOXML son aquí listeners de Vue: `@document-load`, `@document-error`, `@dirty-change`, `@mode-change`, `@zoom-change` y `@selection-change` de arriba (Vue ya asocia `onDirtyChange` a `@dirty-change`, así que cada uno se dispara una vez), más `@ready`, que se emite una vez por montaje con el handle:

```vue
<VisioViewer ref="viewer" @ready="(handle) => handle.fit()" @dirty-change="dirty = $event" />
```

## Handle imperativo

La ref del componente expone el `ViewerHandle`. Todos los miembros lanzan una excepción (o rechazan) antes del montaje y después del desmontaje.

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

`useVisioViewerState(templateRef)` devuelve un `shallowRef` de solo lectura con el estado del controlador (página, zoom, selección, búsqueda, estado de edición y deshacer), que es `null` hasta que el visor se monta. Sigue a la ref cuando el componente se vuelve a montar y se detiene con el ámbito que lo llamó.

```ts
const state = useVisioViewerState(viewer);
const zoom = computed(() => Math.round((state.value?.zoom ?? 1) * 100));
```

## Bloques de construcción

`useViewerBuildingBlocks(options)` acepta un valor, una ref o un getter y devuelve el controlador y las refs `state`, `toolbarProps`, `loading`, `error` y `mode`, además de `canvasProps`, `inspectorProps`, `shapesProps`, `markClean()` y `commitTextEdit()`. Los componentes son `DiagramCanvas`, `Toolbar`, `PageNavigation`, `Inspector` y `ShapesPane`.

```ts
const blocks = useViewerBuildingBlocks(() => ({
	content: bytes.value,
	canEdit: allowed.value,
	onModeChange,
}));
```

`toolbarProps` contiene la lista de páginas, el zoom, la selección, la búsqueda, las `labels` localizadas, los indicadores `can...`, todos los callbacks de acción y `actions`, es decir, la disponibilidad de cada acción con un código de fallo (`not-ready`, `read-only`, `no-selection` y otros; véase [disponibilidad de acciones](/es/building-blocks#action-availability)). Los bloques son de solo lectura hasta que pase `canEdit: true`. `onDirtyChange` y `onModeChange` se emiten una vez por transición, y `markClean()` confirma un guardado.

## Limpieza

Al desmontar el componente se destruye el visor; los composables se detienen con su ámbito de efecto (`onScopeDispose`), y los bloques de construcción destruyen su controlador.

## Colaboración

Defina la prop `collaboration` para compartir el dibujo abierto en una sala; `null` lo deja. El estado del uso compartido llega como el evento `collaboration-change`, y el `element` del handle tiene `collaborationState`, `reconnectCollaboration()` y `stopCollaboration()`. Véase [colaboración](/es/collaboration).

## Temas

`theme` elige el modo claro u oscuro solo para este visor y `themeColors` sobrescribe sus colores `--vv-*`; ninguno de los dos recarga el dibujo ni cambia sus colores. Sin ellos, el visor sigue los tokens compartidos `--office-*` de la página (y `data-office-theme` en la raíz del documento). Véase [temas](/es/theming).

## Colaboración, valores predeterminados y asistente

`visio-vue-viewer` exporta `useVisioCollaboration(viewer)`, `useVisioAssistant(viewer, options)`, `OfficeDefaultsProvider`, `provideOfficeDefaults(defaults)`, `useOfficeDefaults()` y `useAssistantBridge(bridge)`. Los composables reciben la ref de la plantilla y devuelven una ref `state` de solo lectura con los comandos. El asistente no hace ninguna petición de red y el paquete no incluye panel de chat.

```vue
<script setup lang="ts">
import { ref } from 'vue';
import { VisioViewer, useVisioCollaboration, type ViewerHandle } from 'visio-vue-viewer';

const viewer = ref<ViewerHandle | null>(null);
const { state, join } = useVisioCollaboration(viewer);
</script>

<template>
	<button @click="join({ roomId: 'plan' })">Compartir ({{ state.status }})</button>
	<VisioViewer ref="viewer" style="height: 600px" />
</template>
```

Lea las reglas y los límites en [colaboración, valores predeterminados y asistente](/es/host-features).

Véanse también: el [contrato de enlaces](/es/bindings), la [API del visor](/es/api) y los [bloques de construcción](/es/building-blocks). [Pruebe la demostración de Vue 3](/demo-vue/){target="_self"}.
