# Svelte

La raíz del paquete es un componente de Svelte 5 (exportación por defecto) con las props compartidas, props de callback en minúsculas y el handle como exports del componente. Los auxiliares en JavaScript plano (`mountEditor`, `createWorkbook`, `loadWorkbook`, los bloques de construcción y los tipos compartidos) están en `xlsx-svelte-viewer/runtime`.

## Instalación

```sh
npm install xlsx-svelte-viewer
```

Svelte 5 es una dependencia de pares.

## Uso del componente

```svelte
<script lang="ts">
	import XlsxEditor from 'xlsx-svelte-viewer';
	import { createWorkbook } from 'xlsx-svelte-viewer/runtime';

	let workbook = $state.raw(createWorkbook());
	let zoom = $state(100);
	let editor: XlsxEditor;
</script>

<button onclick={() => editor.undo()}>Undo</button>
<button onclick={() => editor.setZoom(zoom + 10)}>Zoom in ({zoom}%)</button>
<button disabled={!editor?.dirty} onclick={() => editor.download('Budget.xlsx')}>Download</button>
<XlsxEditor
	bind:this={editor}
	{workbook}
	onworkbookchange={(next) => (workbook = next)}
	onzoomchange={(percent) => (zoom = percent)}
	onload={({ fileName }) => console.log('opened', fileName)}
	class="sheet"
/>
```

## Props

`class` y `style` se aplican al `<div>` host.

| Prop              | Tipo                               | Notas                                                                                                         |
| ----------------- | ---------------------------------- | ------------------------------------------------------------------------------------------------------------- |
| `workbook`        | `Workbook`                         | Un modelo que mostrar; se asigna solo cuando se pasa un objeto nuevo, nunca se devuelve.                      |
| `bytes`           | `Uint8Array \| ArrayBuffer`        | Bytes del archivo (.xlsx, .xlsm, .xltx, .xls, .csv); se vuelve a cargar por cada array nuevo.                 |
| `src`             | `string`                           | URL que se descarga y abre cuando cambia; el nombre por defecto es el último segmento de la URL.              |
| `fileName`        | `string`                           | Nombre en la barra de título y al Guardar (por defecto `Book1.xlsx`); se reenvía solo cuando lo cambia usted. |
| `readOnly`        | `boolean`                          | El interruptor de solo lectura del host (por defecto `false`).                                                |
| `locale`          | `string`                           | `en`, `fr`, `de`, `es`, `zh-CN`, `ja`, `ko` o una etiqueta que se asigne a una de ellas (por defecto `en`).   |
| `theme`           | `'light' \| 'dark' \| 'auto'`      | Por defecto `auto` (sigue al sistema operativo).                                                              |
| `authorName`      | `string`                           | Se registra en los comentarios nuevos (por defecto `Author`).                                                 |
| `validateReplace` | `boolean`                          | Reemplazar comprueba la validación de datos (por defecto `false`, como Excel).                                |
| `showToolbar`     | `boolean`                          | La cinta de opciones (por defecto `true`).                                                                    |
| `showFormulaBar`  | `boolean`                          | El cuadro de nombres y la barra de fórmulas (por defecto `true`).                                             |
| `hiddenActions`   | `string[]`                         | Comandos de la cinta, la barra de título y los menús que se ocultan, por id estable.                          |
| `ribbonAddIns`    | `RibbonAddInTab[]`                 | Pestañas del host después de las de Excel ([pestañas de complementos](/es/bindings#ribbon-add-in-tabs)).      |
| `themeColors`     | `XlsxThemeColors`                  | Sustituciones de tokens ([temas](/es/theming)).                                                               |
| `collaboration`   | `XlsxCollaborationOptions \| null` | Comparte el libro en una sala mientras está definido ([colaboración](/es/collaboration)).                     |
| `storage`         | `DocumentStorage \| null`          | Guardar, Guardar como y Abrir gestionados por el host.                                                        |
| `fileProviders`   | `CloudFileProvider[]`              | Ubicaciones en la nube en Archivo > Abrir ([OneDrive](/es/onedrive)); mantenga estable el array.              |
| `imageProvider`   | `ImageProvider`                    | Opción para las fórmulas `IMAGE`.                                                                             |
| `googleFonts`     | `false \| { baseUrl }`             | Respaldo de webfonts; si no se define, lo decide el Centro de confianza (desactivado).                        |
| `fonts`           | `HostFont[]`                       | Archivos de fuente que proporciona el host, registrados antes del maquetado y la impresión.                   |
| `limits`          | `XlsxLoadLimits`                   | Límites del paquete para las cargas siguientes (`maxInputBytes`, ...).                                        |
| `customization`   | `ExcelCustomization \| null`       | Capacidades, pestañas ocultas, páginas de Archivo y comandos de menú; mantenga estable el objeto.             |

## Props de callback

Los callbacks son los nombres de las opciones en minúsculas.

| Prop de callback        | Evento del elemento    | Argumentos                                      | Cuándo                                                                                                                                 |
| ----------------------- | ---------------------- | ----------------------------------------------- | -------------------------------------------------------------------------------------------------------------------------------------- |
| `onready`               | (binding)              | el elemento `<xlsx-editor>`                     | Una vez, después de adjuntar el elemento.                                                                                              |
| `onload`                | `workbook-load`        | `{ workbook, fileName, sheetCount }`            | Un archivo terminó de abrirse (no `newWorkbook()` ni un modelo).                                                                       |
| `onworkbookchange`      | `workbook-change`      | `Workbook`                                      | Tras una edición, una carga o un libro nuevo.                                                                                          |
| `onworkbookerror`       | `workbook-error`       | `Error`                                         | Falló una carga, una descarga, un guardado o un comando.                                                                               |
| `onerror`               | `workbook-error`       | `Error`                                         | El nombre estándar del mismo callback: el mismo `Error`, una vez por fallo.                                                            |
| `onworkbookwarning`     | `workbook-warning`     | `string[]`                                      | Contenido que el cargador leyó pero no pudo modelar.                                                                                   |
| `ondirtychange`         | `dirty-change`         | `boolean`                                       | Cambió el estado de cambios sin guardar.                                                                                               |
| `onreadonlychange`      | `readonly-change`      | `boolean`, `{ readOnly, locked, hostReadOnly }` | Refleje `hostReadOnly`, nunca `readOnly`.                                                                                              |
| `onmodechange`          | `mode-change`          | `'edit' \| 'view'`, `{ mode, locked }`          | Cambió el modo efectivo.                                                                                                               |
| `onzoomchange`          | `zoom-change`          | porcentaje, `{ zoom, sheet }`                   | Cambió el zoom de la hoja mostrada.                                                                                                    |
| `onselectionchange`     | `selection-change`     | `{ sheet, ref, active }`                        | Texto A1 de la selección y de la celda activa.                                                                                         |
| `onsheetchange`         | `sheet-change`         | `{ index, name }`                               | Cambió la hoja activa.                                                                                                                 |
| `onfilecommand`         | `file-command`         | `CustomEvent<FileCommandDetail>`                | Cancelable: `preventDefault()` toma el control del comando.                                                                            |
| `onribbonaction`        | `ribbon-action`        | `{ id }`                                        | Se ejecutó un comando.                                                                                                                 |
| `onribboncustomize`     | `ribbon-customize`     | `string[]`                                      | Personalizar la cinta cambió los comandos ocultos.                                                                                     |
| `onribbonaddin`         | `office-ribbon-add-in` | `{ tab, command }`                              | Se eligió un comando de una pestaña del host.                                                                                          |
| `oncollaborationchange` | `collaboration-change` | `XlsxCollaborationState`                        | Cambió el uso compartido, la conexión o las personas.                                                                                  |
| `onlivestatus`          | `live-status`          | `LiveStatus`                                    | Cambios en vivo (Autoguardado): cambió el estado, por ejemplo guardado, guardando, a la espera de un archivo bloqueado o en conflicto. |

## Handle {#handle}

`bind:this` da el componente, cuyos exports son el handle. `element`, `dirty` y `editorState` son propiedades en vivo (reactivas en el marcado); `isDirty()` y `getElement()` siguen disponibles como alias obsoletos.
Los métodos lanzan `Editor is not mounted` antes del montaje.

| Miembro                     | Efecto                                                                                                                                     |
| --------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------ |
| `element`                   | el elemento `<xlsx-editor>`                                                                                                                |
| `load(bytes, fileName?)`    | Abre bytes `.xlsx`, `.xlsm`, `.xls`, `.csv`; rechaza si falla.                                                                             |
| `newWorkbook()`             | Un `Book1.xlsx` en blanco.                                                                                                                 |
| `save()`                    | Se resuelve con un Blob `.xlsx`; no borra `dirty`.                                                                                         |
| `saveBytes(format?)`        | Bytes `'xlsx'` (por defecto), `'csv'` (hoja activa) u `'ods'`.                                                                             |
| `download(fileName?)`       | Guarda, descarga y marca como limpio.                                                                                                      |
| `markClean()`               | Borra `dirty` después de que usted haya guardado los bytes.                                                                                |
| `openCloudFile(file)`       | Abre un archivo de `CloudFileProvider` con su nombre, su estado de solo lectura y su almacenamiento.                                       |
| `select(ref)`               | Selecciona `'B2:D8'` o `'Sheet2!A1'` y se desplaza hasta él.                                                                               |
| `getSelection()`            | La selección como texto A1.                                                                                                                |
| `setActiveSheet(index)`     | Cambia de hoja.                                                                                                                            |
| `getActiveSheet()`          | El índice de la hoja mostrada.                                                                                                             |
| `share()`                   | Abre el diálogo Compartir (o el `onOpenShareDialog` de la superficie).                                                                     |
| `undo()`                    | Deshace la última edición; mientras está compartido, solo las de esta ventana.                                                             |
| `redo()`                    | Rehace la última edición deshecha.                                                                                                         |
| `canUndo()`                 | Indica si `undo()` haría algo ahora.                                                                                                       |
| `canRedo()`                 | Indica si `redo()` haría algo ahora.                                                                                                       |
| `setLiveEnabled(isEnabled)` | Activa o desactiva los cambios en vivo del libro abierto, como el interruptor Autoguardado. No hace nada con un almacenamiento sin `live`. |
| `getZoom()`                 | El zoom de la hoja mostrada en porcentaje.                                                                                                 |
| `setZoom(percent)`          | Lo establece, limitado a 10 y 400; se guarda con la hoja y no es un paso de deshacer.                                                      |
| `getMode()`                 | `'edit'` o `'view'`.                                                                                                                       |
| `setMode(mode)`             | Establece el interruptor de solo lectura del host; se notifica a través del callback de solo lectura.                                      |
| `dirty`                     | Ediciones sin guardar (`false` antes del montaje).                                                                                         |
| `editorState`               | El estado del editor (vea [Estado reactivo](#reactive-state)); `null` antes del montaje.                                                   |

## Estado reactivo {#reactive-state}

`editor.editorState` es el estado del editor, reactivo como `editor.dirty` (léalo en el marcado o en
`$derived`). Para el código que mantiene el elemento o el binding de JavaScript puro, `createSpreadsheetEditorState`
devuelve un store de Svelte.

```svelte
<script lang="ts">
	import XlsxEditor from 'xlsx-svelte-viewer';
	let editor: XlsxEditor;
	const current = $derived(editor?.editorState);
</script>

<p>{current?.dirty ? 'Unsaved changes' : 'Saved'} - {current?.zoom ?? 100}%</p>
<button disabled={!current?.canUndo} onclick={() => editor.undo()}>Undo</button>
<XlsxEditor bind:this={editor} {bytes} />
```

El estado tiene estos campos:

| Campo         | Tipo               | Significado                                                                            |
| ------------- | ------------------ | -------------------------------------------------------------------------------------- |
| `dirty`       | `boolean`          | Cambios sin guardar desde la última carga, el último guardado o `markClean()`.         |
| `readOnly`    | `boolean`          | El estado efectivo de solo lectura (interruptor del host, rol `viewer` o capacidades). |
| `mode`        | `'edit' \| 'view'` | Edición o Visualización.                                                               |
| `zoom`        | `number`           | El zoom de la hoja mostrada, en porcentaje.                                            |
| `activeSheet` | `number`           | Índice de la hoja mostrada.                                                            |
| `selection`   | `string`           | La selección como texto A1.                                                            |
| `loading`     | `boolean`          | Se está abriendo un archivo.                                                           |
| `canUndo`     | `boolean`          | Deshacer tiene algo que deshacer.                                                      |
| `canRedo`     | `boolean`          | Rehacer tiene algo que rehacer.                                                        |
| `fileName`    | `string`           | El nombre del archivo actual.                                                          |

La instantánea es un objeto nuevo solo cuando cambia algún valor, así que es seguro compararla por identidad. Es `null` antes de que el editor se monte y después de que se desmonte.

## Bloques de construcción

`createViewerBuildingBlocks(options)` desde `xlsx-svelte-viewer/runtime` (llámelo durante la inicialización del componente) devuelve un store: `$blocks` contiene `toolbarProps`, `loading`, `error`, `mode`,
`dirty`, `selection`, `collaboration`, `editError` y `availability`; reenvíe las opciones reactivas con
`$effect(() => blocks.update(options))`. `SpreadsheetCanvas.svelte`, `Toolbar.svelte`,
`FormulaBar.svelte` y `SheetTabs.svelte` son subrutas publicadas. Vea
[Bloques de construcción](/es/building-blocks#svelte-5).

## Limpieza

Al destruir el componente se elimina el elemento y sus listeners y se abandona una sala compartida; el store de
bloques de construcción se destruye con el componente que lo creó.

## Colaboración

Defina la prop `collaboration` con una sala (`roomId`, `serverUrl` o `provider`, `user`); un objeto nuevo vuelve a unirse y `null` sale. `oncollaborationchange` informa de `{ active, roomId, status, synced, people }`.
Un rol `viewer` hace el editor de solo lectura: `onmodechange` informa de `'view'` con `locked: true`, y el callback de solo lectura mantiene `hostReadOnly` sin cambios, así que un padre controlado nunca guarda el bloqueo.
Al desmontar se abandona la sala. Vea [Colaboración](/es/collaboration).

## Hooks, valores por defecto y asistente

Los hooks son TypeScript plano, exportados desde `/runtime`. `useExcelCollaboration(() => editor?.element)` devuelve `{ state, join, leave, reconnect }`, y `useExcelAssistant(() => editor?.element, () => options)` sirve las herramientas del libro a su propio modelo. Llámelos mientras el componente se inicializa. Los valores por defecto son `setOfficeDefaults(source)` en un componente de diseño y `getOfficeDefaults()` debajo de él, ambos exportados desde la entrada principal.

```svelte
<script>
	import XlsxEditor, { setOfficeDefaults } from 'xlsx-svelte-viewer';
	import { useExcelCollaboration } from 'xlsx-svelte-viewer/runtime';

	let theme = $state('dark');
	setOfficeDefaults(() => ({ theme }));
	let editor = $state();
	const sharing = useExcelCollaboration(() => editor?.element); // sharing.state.active, sharing.join(...)
</script>

<XlsxEditor bind:this={editor} src="/files/budget.xlsx" />
```

Las reglas, los campos de estado y los límites están en [Colaboración, valores por defecto y asistente](/es/host-features).

## Temas

`theme` (`'light'`, `'dark'` o `'auto'`) y `themeColors` (sustituciones de tokens, aplicadas como propiedades personalizadas `--xve-*`) son props; el editor también hereda el `data-office-theme` y los tokens `--office-*` del host. Cambiar cualquiera de ellos conserva el libro abierto, la selección y el historial de deshacer. Vea [Temas](/es/theming).

Vea el [contrato completo de los bindings](/es/bindings), la [API del elemento](/es/api) o [pruebe la demo de Svelte](/demo-svelte/).
