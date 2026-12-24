# Vue

`WordEditor` es un componente de Vue 3 generado a partir del contrato compartido: una prop por propiedad del editor, un emit en kebab-case por evento, `v-model:readOnly` y el manejador en la ref de plantilla.

[Pruebe la demo](/demo-vue/) · [Contrato de los adaptadores](/es/bindings) · [API del elemento](/es/api)

## Instalación

```bash
npm install docx-vue-viewer
```

Dependencia de pares: `vue` 3. El paquete incorpora `docx-core`, `ooxml-core` y `ooxml-ui`, y reexporta la API del modelo de Word (`createDocument`, `loadDocument`, `loadDocx`, `saveDocx` y los tipos), así que basta una instalación. Use un solo paquete de editor de Word por aplicación: cada uno registra el mismo elemento `<docx-editor>`. El editor se da estilo en su propio shadow root; dé a su host una altura.

## Uso

```vue
<script setup lang="ts">
import { ref, shallowRef } from 'vue';
import { createDocument, WordEditor, type EditorHandle } from 'docx-vue-viewer';
const editor = ref<EditorHandle>();
const model = shallowRef(createDocument());
const readOnly = ref(false);
const zoom = ref(100);
</script>

<template>
	<button @click="editor?.zoomIn()">Acercar ({{ zoom }}%)</button>
	<WordEditor
		ref="editor"
		class="editor"
		:document-model="model"
		v-model:readOnly="readOnly"
		@document-change="model = $event"
		@zoom-change="zoom = $event"
	/>
</template>
```

Mantenga el modelo en un `shallowRef`: un `ref` profundo lo envolvería en un proxy, y el editor compara los modelos por identidad.

## Propiedades

Todas las propiedades son opcionales.

| Prop de Vue                      | Tipo                                         | Predeterminado                | Qué hace                                                                                                                                                                                                |
| -------------------------------- | -------------------------------------------- | ----------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `document-model`                 | `DocumentModel`                              | ninguno (documento en blanco) | El documento que se muestra. Un objeto distinto reemplaza el documento; el modelo que emitió el editor nunca se vuelve a asignar.                                                                       |
| `read-only`                      | `boolean`                                    | `false`                       | El interruptor de solo lectura del host. Un rol `viewer`, `capabilities.edit` desactivado, un documento firmado o un archivo en la nube que no se puede editar también hacen el editor de solo lectura. |
| `file-name`                      | `string`                                     | `Document1.docx`              | Nombre en la barra de título, usado por Guardar y Descargar. Se reenvía al establecerse o cambiar.                                                                                                      |
| `review-author`                  | `string`                                     | `Author`                      | Autor de los cambios con seguimiento y de los comentarios.                                                                                                                                              |
| `review-display`                 | `'all' \| 'simple' \| 'final' \| 'original'` | `'all'`                       | Cómo se muestran los cambios con seguimiento.                                                                                                                                                           |
| `locale`                         | `string`                                     | `'en'`                        | Idioma de la interfaz: `en`, `fr`, `de`, `es`, `zh-CN`, `ja`, `ko` o una etiqueta que se asigna a uno de ellos.                                                                                         |
| `theme`                          | `'light' \| 'dark' \| 'auto'`                | `'auto'`                      | Esquema de color del marco; consulte [Temas](/es/theming).                                                                                                                                              |
| `theme-colors`                   | `Partial<EditorTheme>`                       | ninguno                       | Sustituciones que se aplican como propiedades personalizadas `--dve-*`.                                                                                                                                 |
| `show-toolbar`                   | `boolean`                                    | `true`                        | Muestra la cinta.                                                                                                                                                                                       |
| `show-thumbnails`                | `boolean`                                    | `false`                       | Panel de miniaturas de página (Diseño de impresión).                                                                                                                                                    |
| `hidden-actions`                 | `RibbonActionInput[]`                        | `[]`                          | Controles de la cinta que se ocultan por id (`RIBBON_ACTION_IDS`).                                                                                                                                      |
| `ribbon-add-ins`                 | `RibbonAddInTab[]`                           | ninguno                       | Pestañas de la cinta del host, después de las de Word.                                                                                                                                                  |
| `customization`                  | `WordCustomization \| null`                  | `null`                        | Capacidades, pestañas ocultas, páginas de backstage y comandos del menú contextual. Mantenga estable el objeto.                                                                                         |
| `atomic-fields`                  | `boolean`                                    | `false`                       | Cada campo del cuerpo es una unidad.                                                                                                                                                                    |
| `highlight-editable-controls`    | `boolean`                                    | `false`                       | Sombrea los controles de contenido editables en el Diseño de impresión.                                                                                                                                 |
| `content-lock-allows-formatting` | `boolean`                                    | `false`                       | Formato de carácter dentro de los controles de contenido bloqueados.                                                                                                                                    |
| `field-shading`                  | `'never' \| 'always' \| 'selected'`          | `'never'`                     | Sombreado de campos de Word (solo visualización).                                                                                                                                                       |
| `decorations`                    | `DocxDecoration[]`                           | `[]`                          | Recuadros del host sobre los destinos en el Diseño de impresión (solo visualización).                                                                                                                   |
| `read-aloud`                     | `ReadAloudOptions \| null`                   | `null`                        | Opciones de Leer en voz alta (`stopOnEdit`).                                                                                                                                                            |
| `collaboration`                  | `DocxCollaborationOptions \| null`           | `null`                        | Comparte el documento en una sala mientras está definido; `null` sale. Mantenga estable el objeto.                                                                                                      |
| `storage`                        | `DocumentStorage \| null`                    | `null`                        | Almacenamiento del host para Archivo > Guardar y Abrir.                                                                                                                                                 |
| `file-providers`                 | `CloudFileProvider[] \| null`                | `null`                        | Ubicaciones en la nube en Archivo > Abrir.                                                                                                                                                              |
| `online-video-hosts`             | `string[] \| null`                           | `null`                        | Sitios que puede incrustar Insertar > Vídeo en línea.                                                                                                                                                   |
| `online-video-search`            | `OnlineVideoSearchProvider \| null`          | `null`                        | Búsqueda de vídeos del host.                                                                                                                                                                            |
| `building-blocks-store`          | `WordBuildingBlocksStore \| null`            | `null`                        | Bloques de construcción compartidos por todos los documentos.                                                                                                                                           |
| `field-file-source`              | `WordFieldFileSource \| null`                | `null`                        | Abre los archivos que nombran INCLUDETEXT e INCLUDEPICTURE al actualizar campos.                                                                                                                        |
| `document-signer`                | `PackageSigner \| null`                      | `null`                        | Clave de firma para Firmar.                                                                                                                                                                             |
| `fonts`                          | `HostFontsOption`                            | ninguno                       | Archivos de fuente registrados antes del diseño e incrustados en la exportación a PDF.                                                                                                                  |
| `limits`                         | `DocxLoadLimits`                             | predeterminados del núcleo    | Límites del paquete para las cargas posteriores.                                                                                                                                                        |

`collaboration`, `customization`, `storage`, `fileProviders` y los demás objetos se reenvían cuando cambia el objeto, así que manténgalos estables en lugar de crear un literal nuevo en cada actualización. Un `documentModel` distinto reemplaza el documento; nunca cambie un modelo in situ.

## Eventos

| Evento de Vue           | Carga                                            | Cuándo                                                                      |
| ----------------------- | ------------------------------------------------ | --------------------------------------------------------------------------- |
| `@document-change`      | `DocumentModel`                                  | Se editó el documento.                                                      |
| `@document-error`       | `Error`                                          | Falló una carga, un guardado, una impresión o una edición.                  |
| `@document-warning`     | `string`                                         | Un aviso no fatal.                                                          |
| `@document-load`        | `{ model, fileName, source }`                    | Se muestra un documento y está listo (`source`: `file`, `cloud` o `model`). |
| `@live-status`          | `{ state, connection, received }`                | Han empezado los cambios en vivo, o ha cambiado su estado.                  |
| `@dirty-change`         | `boolean`                                        | Aparecieron o se borraron los cambios sin guardar.                          |
| `@page-change`          | `{ page, pageCount }`                            | Cambió la página o el número de páginas del Diseño de impresión.            |
| `@zoom-change`          | `number`                                         | Cambió el zoom, en porcentaje.                                              |
| `@mode-change`          | `{ mode, view }`                                 | Cambió el modo de edición o la vista del documento.                         |
| `@readonly-change`      | `(readOnly, { readOnly, locked, hostReadOnly })` | Cambió Edición / Visualización; refleje `hostReadOnly`.                     |
| `@selection-change`     | `DocxSelectionRange \| null`                     | La selección del cuerpo se movió.                                           |
| `@field-select`         | `FieldSelection`                                 | La selección llegó a otro campo del cuerpo.                                 |
| `@file-command`         | `CustomEvent<FileCommandDetail>`                 | Cancelable: `preventDefault()` asume un comando de Archivo.                 |
| `@ribbon-action`        | `RibbonAction`                                   | Se usó un control de la cinta.                                              |
| `@ribbon-customize`     | `string[]`                                       | Cambiaron los comandos de la cinta mostrados; guarde los ids.               |
| `@office-ribbon-add-in` | `{ tab, command }`                               | Se eligió un comando de una pestaña del host.                               |
| `@collaboration-change` | `DocxCollaborationState`                         | Empezó o se detuvo la compartición, se reconectó o cambiaron las personas.  |
| `@ready`                | `EditorHandle`                                   | Una vez, justo después de montar el editor (antes de cargar un documento).  |
| `@load`                 | `{ model, fileName, source }`                    | El nombre compartido de `@document-load`.                                   |
| `@error`                | `Error`                                          | El nombre compartido de `@document-error`.                                  |

El gestor de `file-command` recibe el propio evento cancelable; los demás reciben el detalle. Cuando refleje `readOnly`, guarde `hostReadOnly`, para que un rol `viewer` en una sala compartida nunca se convierta en su propia configuración.

Las últimas filas son los callbacks de ciclo de vida estándar que comparten los adaptadores de todos los productos; cada uno se dispara una vez por evento, junto a su nombre de Word.

## El manejador imperativo

La ref de plantilla es el manejador (`EditorHandle`), expuesto con `defineExpose`. Antes del montaje, `element` vale `undefined` y los métodos lanzan un error.

```ts
const editor = ref<EditorHandle>();
onMounted(() => editor.value?.setView('print'));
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

`useWordEditorState(templateRef)` es un composable sobre la misma ref de plantilla que usa el manejador. Devuelve un `shallowRef` de solo lectura que contiene una instantánea `WordEditorState` (`loading`, `dirty`, `mode`, `view`, `zoom`, `page`, `pageCount`, `canUndo`, `canRedo`, `selection`, `collaboration` y `fileName`); vale `null` antes del montaje y después del desmontaje, y sigue a la ref cuando el componente se reemplaza.

```vue
<script setup lang="ts">
import { ref } from 'vue';
import { WordEditor, useWordEditorState, type EditorHandle } from 'docx-vue-viewer';
const editor = ref<EditorHandle>();
const state = useWordEditorState(editor);
</script>
<template>
	<WordEditor ref="editor" @ready="(handle) => handle.setZoom(120)" />
	<span
		>{{ state?.dirty ? 'Sin guardar' : 'Guardado' }}, página {{ state?.page }} de
		{{ state?.pageCount }}</span
	>
</template>
```

Los eventos (`@dirty-change`, `@zoom-change`, `@mode-change`...) siguen funcionando cuando solo necesita un valor.

## Bloques de construcción

`useViewerBuildingBlocks(options)` recibe una ref, una ref computada o un getter, y devuelve `canvasProps`, `handle` y las refs computadas de solo lectura `toolbarProps`, `navigationProps`, `statusProps`, `loading`, `error`, `mode`, `dirty`, `selection`, `collaboration` y `actions`. Destruye el motor junto con su ámbito de efecto.

```vue
<script setup lang="ts">
const { canvasProps, actions } = useViewerBuildingBlocks(() => ({
	documentModel: model.value,
	canEdit: true,
}));
</script>
<template>
	<button :disabled="!actions.availability.undo" @click="actions.undo()">Deshacer</button>
	<DocumentCanvas v-bind="canvasProps" class="page" />
</template>
```

Consulte [Bloques de construcción](/es/building-blocks) para cada campo y el modelo de `actions`.

## Limpieza

El editor se destruye en `onBeforeUnmount`: se eliminan los escuchadores, se abandona una sala a la que se unió el adaptador y se elimina el elemento.

## Colaboración

Defina `collaboration` para compartir el documento cargado en una sala, y `null` para salir; `collaboration-change` informa del estado (`{ active, roomId, status, synced, people }`) y los bloques de construcción lo conservan como `collaboration`. Un rol `viewer` bloquea la edición (`getMode()` devuelve `view`). Consulte [Colaboración](/es/collaboration).

## Temas

`theme` es `light`, `dark` o `auto` (sigue el ámbito `data-office-theme` más cercano y, después, el sistema). El marco lee los tokens compartidos `--office-*`, así que un ancestro `data-office-theme` da al editor el mismo tema que al resto de la página; `themeColors` aplica encima las sustituciones `--dve-*` de Word. El tema nunca cambia el documento. Consulte [Temas](/es/theming).

## Colaboración, valores predeterminados y asistente

Importe desde `docx-vue-viewer`: `useWordCollaboration`, `useWordAssistant`, `useAssistantBridge`, `provideOfficeDefaults`, `OfficeDefaultsProvider` y `useOfficeDefaults`. Los composables reciben la template ref de `WordEditor`; `state` es una ref de solo lectura.

```vue
<script setup lang="ts">
import { ref } from 'vue';
import {
	useWordCollaboration,
	useWordAssistant,
	WordEditor,
	type EditorHandle,
} from 'docx-vue-viewer';
const editor = ref<EditorHandle>();
const { state, join } = useWordCollaboration(editor);
const assistant = useWordAssistant(editor, { mode: 'review' });
</script>
<template>
	<WordEditor ref="editor" />
	<button @click="join({ roomId: 'report-1' })">Compartir</button>
</template>
```

Las reglas, los modos y los límites están en [Colaboración, valores predeterminados y asistente](/es/host-features).
