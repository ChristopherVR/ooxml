# Solid

`SpreadsheetEditor` es un componente de Solid con las props y callbacks compartidos. Las opciones se vuelven a aplicar de forma reactiva, y `editorRef` recibe el handle.

## Instalación

```sh
npm install xlsx-solid-viewer
```

`solid-js` 1.9 es una dependencia de pares. El paquete reexporta la API del modelo de libro.

## Uso del componente

```tsx
import { createSignal } from 'solid-js';
import { createWorkbook, SpreadsheetEditor, type EditorHandle } from 'xlsx-solid-viewer';

export function Editor() {
	const [workbook, setWorkbook] = createSignal(createWorkbook());
	const [mode, setMode] = createSignal<'edit' | 'view'>('edit');
	let editor: EditorHandle | undefined;
	return (
		<>
			<button onClick={() => editor?.setMode(mode() === 'edit' ? 'view' : 'edit')}>{mode()}</button>
			<SpreadsheetEditor
				workbook={workbook()}
				onWorkbookChange={setWorkbook}
				onModeChange={setMode}
				onLoad={({ sheetCount }) => console.log(sheetCount, 'sheets')}
				editorRef={(handle) => (editor = handle)}
				class="sheet"
			/>
		</>
	);
}
```

## Props

`class` define la clase del `<div>` host.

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

## Callbacks

| Prop de callback        | Evento del elemento    | Argumentos                                      | Cuándo                                                                                                                                 |
| ----------------------- | ---------------------- | ----------------------------------------------- | -------------------------------------------------------------------------------------------------------------------------------------- |
| `onReady`               | (binding)              | el elemento `<xlsx-editor>`                     | Una vez, después de adjuntar el elemento.                                                                                              |
| `onLoad`                | `workbook-load`        | `{ workbook, fileName, sheetCount }`            | Un archivo terminó de abrirse (no `newWorkbook()` ni un modelo).                                                                       |
| `onWorkbookChange`      | `workbook-change`      | `Workbook`                                      | Tras una edición, una carga o un libro nuevo.                                                                                          |
| `onWorkbookError`       | `workbook-error`       | `Error`                                         | Falló una carga, una descarga, un guardado o un comando.                                                                               |
| `onError`               | `workbook-error`       | `Error`                                         | El nombre estándar del mismo callback: el mismo `Error`, una vez por fallo.                                                            |
| `onWorkbookWarning`     | `workbook-warning`     | `string[]`                                      | Contenido que el cargador leyó pero no pudo modelar.                                                                                   |
| `onDirtyChange`         | `dirty-change`         | `boolean`                                       | Cambió el estado de cambios sin guardar.                                                                                               |
| `onReadOnlyChange`      | `readonly-change`      | `boolean`, `{ readOnly, locked, hostReadOnly }` | Refleje `hostReadOnly`, nunca `readOnly`.                                                                                              |
| `onModeChange`          | `mode-change`          | `'edit' \| 'view'`, `{ mode, locked }`          | Cambió el modo efectivo.                                                                                                               |
| `onZoomChange`          | `zoom-change`          | porcentaje, `{ zoom, sheet }`                   | Cambió el zoom de la hoja mostrada.                                                                                                    |
| `onSelectionChange`     | `selection-change`     | `{ sheet, ref, active }`                        | Texto A1 de la selección y de la celda activa.                                                                                         |
| `onSheetChange`         | `sheet-change`         | `{ index, name }`                               | Cambió la hoja activa.                                                                                                                 |
| `onFileCommand`         | `file-command`         | `CustomEvent<FileCommandDetail>`                | Cancelable: `preventDefault()` toma el control del comando.                                                                            |
| `onRibbonAction`        | `ribbon-action`        | `{ id }`                                        | Se ejecutó un comando.                                                                                                                 |
| `onRibbonCustomize`     | `ribbon-customize`     | `string[]`                                      | Personalizar la cinta cambió los comandos ocultos.                                                                                     |
| `onRibbonAddIn`         | `office-ribbon-add-in` | `{ tab, command }`                              | Se eligió un comando de una pestaña del host.                                                                                          |
| `onCollaborationChange` | `collaboration-change` | `XlsxCollaborationState`                        | Cambió el uso compartido, la conexión o las personas.                                                                                  |
| `onLiveStatus`          | `live-status`          | `LiveStatus`                                    | Cambios en vivo (Autoguardado): cambió el estado, por ejemplo guardado, guardando, a la espera de un archivo bloqueado o en conflicto. |

## Handle {#handle}

`editorRef` se llama una vez con el `EditorHandle`. Los métodos lanzan `Editor is not mounted` antes del montaje.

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

## Estado reactivo

`createSpreadsheetEditorState(handle)` convierte el handle de `editorRef` en un accesor del estado del editor; llámelo dentro de un componente o de una raíz, y la suscripción termina con ellos.

```tsx
import { createSignal } from 'solid-js';
import {
	SpreadsheetEditor,
	createSpreadsheetEditorState,
	type EditorHandle,
} from 'xlsx-solid-viewer';

export function Workbook(props: { bytes: Uint8Array }) {
	const [editor, setEditor] = createSignal<EditorHandle>();
	const state = createSpreadsheetEditorState(editor);
	return (
		<>
			<p>
				{state()?.dirty ? 'Unsaved changes' : 'Saved'} - {state()?.zoom ?? 100}%
			</p>
			<button disabled={!state()?.canUndo} onClick={() => editor()?.undo()}>
				Undo
			</button>
			<SpreadsheetEditor bytes={props.bytes} editorRef={setEditor} />
		</>
	);
}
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

`createViewerBuildingBlocks(() => options)` (dentro de un owner de Solid) monta solo la cuadrícula y devuelve accesores: `toolbarProps()`, `loading()`, `error()`, `mode()`, `dirty()`, `selection()`, `collaboration()`, `editError()` y `availability()`, además de `canvasProps` y `handle`. Los componentes `SpreadsheetCanvas`, `Toolbar`, `FormulaBar` y `SheetTabs` reciben `toolbarProps`. Vea [Bloques de construcción](/es/building-blocks#solid).

## Limpieza

El owner de Solid libera el editor, sus listeners y cualquier descarga en curso cuando el componente se desmonta, y abandona una sala compartida.

## Colaboración

Defina la prop `collaboration` con una sala (`roomId`, `serverUrl` o `provider`, `user`); un objeto nuevo vuelve a unirse y `null` sale. `onCollaborationChange` informa de `{ active, roomId, status, synced, people }`. Un rol `viewer` hace el editor de solo lectura: `onModeChange` informa de `'view'` con `locked: true`, y el callback de solo lectura mantiene `hostReadOnly` sin cambios, así que un padre controlado nunca guarda el bloqueo. Al desmontar se abandona la sala. Vea [Colaboración](/es/collaboration).

## Hooks, valores por defecto y asistente

Importe los helpers y el proveedor desde el paquete. `createExcelCollaboration(handle)` toma el accesor del handle desde `editorRef` y devuelve `{ state, join, leave, reconnect }`, donde `state` es un accesor. `createExcelAssistant(handle, options)` sirve las herramientas del libro a su propio modelo, y `OfficeDefaultsProvider` define `theme`, `themeColors` y `locale` para los editores que tiene debajo.

```tsx
import { createSignal } from 'solid-js';
import {
	createExcelAssistant,
	createExcelCollaboration,
	OfficeDefaultsProvider,
	type EditorHandle,
} from 'xlsx-solid-viewer';

const [handle, setHandle] = createSignal<EditorHandle>();
const sharing = createExcelCollaboration(handle); // sharing.state().active, sharing.join({ roomId })
const assistant = createExcelAssistant(handle, () => ({ mode: 'review' })); // assistant.state().pending
// <OfficeDefaultsProvider theme="dark"><SpreadsheetEditor editorRef={setHandle} /></OfficeDefaultsProvider>
```

Las reglas, los campos de estado y los límites están en [Colaboración, valores por defecto y asistente](/es/host-features).

## Temas

`theme` (`'light'`, `'dark'` o `'auto'`) y `themeColors` (sustituciones de tokens, aplicadas como propiedades personalizadas `--xve-*`) son props; el editor también hereda el `data-office-theme` y los tokens `--office-*` del host. Cambiar cualquiera de ellos conserva el libro abierto, la selección y el historial de deshacer. Vea [Temas](/es/theming).

Vea el [contrato completo de los bindings](/es/bindings), la [API del elemento](/es/api) o [pruebe la demo de Solid](/demo-solid/).
