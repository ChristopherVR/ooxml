# Angular

`SpreadsheetEditorComponent` (`<spreadsheet-editor>`) es un componente standalone con una input por prop, salidas en camelCase, enlace bidireccional `[(readOnly)]` y el handle en la propia instancia del componente. Funciona con la detección de cambios sin zone.

## Instalación

```sh
npm install xlsx-angular-viewer
```

Angular 19 o posterior es una dependencia de pares. El paquete reexporta la API del modelo de libro.

## Uso del componente

```ts
import { Component, viewChild } from '@angular/core';
import { createWorkbook, SpreadsheetEditorComponent } from 'xlsx-angular-viewer';

@Component({
	selector: 'app-editor',
	standalone: true,
	imports: [SpreadsheetEditorComponent],
	template: `
		<button (click)="editor().undo()">Undo</button>
		<button (click)="editor().setZoom(zoom + 10)">Zoom in ({{ zoom }}%)</button>
		<spreadsheet-editor
			#editor
			[workbook]="workbook"
			[(readOnly)]="readOnly"
			(workbookChange)="workbook = $event"
			(dirtyChange)="dirty = $event"
			(zoomChange)="zoom = $event"
			(workbookLoad)="opened($event.fileName)"
		/>
	`,
})
export class EditorComponent {
	readonly editor = viewChild.required<SpreadsheetEditorComponent>('editor');
	workbook = createWorkbook();
	readOnly = false;
	dirty = false;
	zoom = 100;
	opened(name: string) {
		console.log('opened', name);
	}
}
```

## Inputs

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

## Outputs

Cada salida emite el primer argumento del callback correspondiente.

| Salida                  | Evento del elemento    | Argumentos                                      | Cuándo                                                                                                                                 |
| ----------------------- | ---------------------- | ----------------------------------------------- | -------------------------------------------------------------------------------------------------------------------------------------- |
| `(ready)`               | (binding)              | el elemento `<xlsx-editor>`                     | Una vez, después de adjuntar el elemento.                                                                                              |
| `(workbookLoad)`        | `workbook-load`        | `{ workbook, fileName, sheetCount }`            | Un archivo terminó de abrirse (no `newWorkbook()` ni un modelo).                                                                       |
| `(workbookChange)`      | `workbook-change`      | `Workbook`                                      | Tras una edición, una carga o un libro nuevo.                                                                                          |
| `(workbookError)`       | `workbook-error`       | `Error`                                         | Falló una carga, una descarga, un guardado o un comando.                                                                               |
| `(error)`               | `workbook-error`       | `Error`                                         | El nombre estándar del mismo callback: el mismo `Error`, una vez por fallo.                                                            |
| `(workbookWarning)`     | `workbook-warning`     | `string[]`                                      | Contenido que el cargador leyó pero no pudo modelar.                                                                                   |
| `(dirtyChange)`         | `dirty-change`         | `boolean`                                       | Cambió el estado de cambios sin guardar.                                                                                               |
| `(readOnlyChange)`      | `readonly-change`      | `boolean`, `{ readOnly, locked, hostReadOnly }` | Refleje `hostReadOnly`, nunca `readOnly`.                                                                                              |
| `(modeChange)`          | `mode-change`          | `'edit' \| 'view'`, `{ mode, locked }`          | Cambió el modo efectivo.                                                                                                               |
| `(zoomChange)`          | `zoom-change`          | porcentaje, `{ zoom, sheet }`                   | Cambió el zoom de la hoja mostrada.                                                                                                    |
| `(selectionChange)`     | `selection-change`     | `{ sheet, ref, active }`                        | Texto A1 de la selección y de la celda activa.                                                                                         |
| `(sheetChange)`         | `sheet-change`         | `{ index, name }`                               | Cambió la hoja activa.                                                                                                                 |
| `(fileCommand)`         | `file-command`         | `CustomEvent<FileCommandDetail>`                | Cancelable: `preventDefault()` toma el control del comando.                                                                            |
| `(ribbonAction)`        | `ribbon-action`        | `{ id }`                                        | Se ejecutó un comando.                                                                                                                 |
| `(ribbonCustomize)`     | `ribbon-customize`     | `string[]`                                      | Personalizar la cinta cambió los comandos ocultos.                                                                                     |
| `(ribbonAddIn)`         | `office-ribbon-add-in` | `{ tab, command }`                              | Se eligió un comando de una pestaña del host.                                                                                          |
| `(collaborationChange)` | `collaboration-change` | `XlsxCollaborationState`                        | Cambió el uso compartido, la conexión o las personas.                                                                                  |
| `(liveStatus)`          | `live-status`          | `LiveStatus`                                    | Cambios en vivo (Autoguardado): cambió el estado, por ejemplo guardado, guardando, a la espera de un archivo bloqueado o en conflicto. |

`(readOnlyChange)` se empareja con `[readOnly]` para `[(readOnly)]`: lleva el interruptor propio del host y se dispara solo cuando difiere de la input, así que un bloqueo del rol `viewer` nunca se escribe de vuelta.
`(fileCommand)` emite el propio evento cancelable. `(workbookLoad)` es el callback `onLoad` de los demás bindings: `load` es el método del handle en esta clase.

## Handle {#handle}

La instancia del componente es el handle: obténgala con `viewChild` (o una referencia de plantilla) y llame a sus miembros. `element` es `undefined` antes de que se inicialice la vista; los métodos lanzan `Editor is not mounted` hasta entonces.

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
| `state`                     | Una signal con el estado del editor (vea [Estado reactivo](#reactive-state)); `null` antes de que se inicialice la vista.                  |

## Estado reactivo {#reactive-state}

Ambos componentes exponen el estado del editor como una signal, `state()`:

```ts
@Component({
	selector: 'app-workbook',
	standalone: true,
	imports: [SpreadsheetEditorComponent],
	template: `
		<p>
			{{ editor().state()?.dirty ? 'Unsaved changes' : 'Saved' }} - {{ editor().state()?.zoom }}%
		</p>
		<spreadsheet-editor #editor [bytes]="bytes" />
	`,
})
export class WorkbookComponent {
	readonly editor = viewChild.required<SpreadsheetEditorComponent>('editor');
	readonly canUndo = computed(() => this.editor().state()?.canUndo ?? false);
	bytes?: Uint8Array;
}
```

### Componente con signals {#signal-component}

`SpreadsheetEditorSignalsComponent` (`<spreadsheet-editor-signals>`) es el mismo editor escrito
con signals: cada input es un `input()`, `readOnly` es un `model()` (así que `[(readOnly)]` funciona),
cada salida es un `output()`, y el handle es su campo `handle` en lugar de métodos de la
clase. Sus salidas son las de la tabla anterior, salvo que `onLoad` es `(load)` (no hay un método `load`
en esta clase con el que chocar). `SpreadsheetEditorComponent` no cambia, así que las
plantillas existentes siguen funcionando; elija uno de los dos.

```ts
@Component({
	standalone: true,
	imports: [SpreadsheetEditorSignalsComponent],
	template: `
		<spreadsheet-editor-signals
			#editor
			[bytes]="bytes()"
			[(readOnly)]="locked"
			(load)="opened($event)"
		/>
		<button (click)="editor.handle.undo()" [disabled]="!editor.state()?.canUndo">Undo</button>
	`,
})
export class WorkbookComponent {
	readonly bytes = input<Uint8Array>();
	readonly locked = signal(false);
	opened(detail: WorkbookLoadDetail) {
		console.log(detail.fileName, detail.sheetCount);
	}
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

Proporcione `ViewerBuildingBlocks` (también exportado como `SpreadsheetBuildingBlocks`) en cada host e inyéctelo.
`options` es una signal escribible; `toolbarProps`, `loading`, `error`, `mode`, `dirty`,
`selection`, `collaboration`, `editError` y `availability` son signals computadas; `handle` es el
handle habitual. `<spreadsheet-canvas>`, `<spreadsheet-toolbar>`, `<spreadsheet-formula-bar>` y
`<spreadsheet-sheet-tabs>` reciben `[toolbarProps]`. Vea [Bloques de construcción](/es/building-blocks#angular).

## Limpieza

`ngOnDestroy` elimina el elemento y sus listeners y abandona una sala compartida; el servicio de
bloques de construcción sigue al `DestroyRef` de su inyector.

## Colaboración

Defina la input `collaboration` con una sala (`roomId`, `serverUrl` o `provider`, `user`); un objeto nuevo vuelve a unirse y `null` sale. `(collaborationChange)` informa de `{ active, roomId, status, synced, people }`.
Un rol `viewer` hace el editor de solo lectura: `(modeChange)` informa de `'view'` con `locked: true`, y el callback de solo lectura mantiene `hostReadOnly` sin cambios, así que un padre controlado nunca guarda el bloqueo.
Al desmontar se abandona la sala. Vea [Colaboración](/es/collaboration).

## Hooks, valores por defecto y asistente

Importe los helpers de inyección y el proveedor desde el paquete, y llámelos en un contexto de inyección, como un inicializador de campo. `injectExcelCollaboration(editor)` devuelve `{ state, join, leave, reconnect }`, siendo `state` una signal. `injectExcelAssistant(editor, options)` sirve las herramientas del libro a su propio modelo. `provideOfficeDefaults(source)` en `providers` define `theme`, `themeColors` y `locale`, y `injectOfficeDefaults()` los lee. Ambos helpers funcionan con `SpreadsheetEditorComponent` y `SpreadsheetEditorSignalsComponent`.

```ts
import { viewChild } from '@angular/core';
import { injectExcelCollaboration, SpreadsheetEditorComponent } from 'xlsx-angular-viewer';

export class BudgetComponent {
	private readonly editor = viewChild(SpreadsheetEditorComponent);
	readonly sharing = injectExcelCollaboration(this.editor); // sharing.state().active, sharing.join({ roomId })
}
```

Las reglas, los campos de estado y los límites están en [Colaboración, valores por defecto y asistente](/es/host-features).

## Temas

`theme` (`'light'`, `'dark'` o `'auto'`) y `themeColors` (sustituciones de tokens, aplicadas como propiedades personalizadas `--xve-*`) son inputs; el editor también hereda el `data-office-theme` y los tokens `--office-*` del host. Cambiar cualquiera de ellos conserva el libro abierto, la selección y el historial de deshacer. Vea [Temas](/es/theming).

Vea el [contrato completo de los bindings](/es/bindings), la [API del elemento](/es/api) o [pruebe la demo de Angular](/demo-angular/).
