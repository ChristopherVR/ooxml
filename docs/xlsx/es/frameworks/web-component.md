# Web component

`<xlsx-editor>` es el propio editor: cada binding de framework envuelve este único elemento. Úselo directamente desde HTML simple o desde cualquier framework que renderice elementos personalizados.

## Instalación y registro

```sh
npm install xlsx-vanilla-viewer
```

```ts
import { defineXlsxEditor } from 'xlsx-vanilla-viewer';

defineXlsxEditor(); // registra <xlsx-editor> una sola vez; no hace nada sin DOM
```

El elemento también se distribuye en `ooxml-ui/xlsx`, que `xlsx-vanilla-viewer` reexporta.

## Uso del elemento

```html
<xlsx-editor id="sheet" locale="de" theme="auto" style="display:block;height:600px"></xlsx-editor>
```

```ts
const sheet = document.querySelector('xlsx-editor')!;
sheet.addEventListener('workbook-load', (event) => console.log(event.detail.sheetCount));
sheet.addEventListener('zoom-change', (event) => (label.textContent = `${event.detail.zoom}%`));
sheet.addEventListener('mode-change', (event) => console.log(event.detail.mode));
await sheet.load(bytes, 'Budget.xlsx');
sheet.zoom = 125;
sheet.mode = 'view';
```

## Atributos y propiedades {#attributes-and-properties}

Atributos: `locale`, `read-only`, `file-name`, `author-name`, `theme`, `show-toolbar`,
`show-formula-bar`. Cada opción de los bindings es una propiedad del mismo nombre (`workbook`,
`hiddenActions`, `themeColors`, `collaboration`, `storage`, `fileProviders`, `imageProvider`,
`googleFonts`, `fonts`, `limits`, `customization`, ...), además de `zoom`, `mode`, `activeSheet`,
`dirty`, `loading` y `collaborationState`. La [API del elemento](/es/api#attributes-and-properties) las enumera
todas.

## Eventos

Todos los eventos son `CustomEvent` que se propagan (bubble) y son `composed`.

| Evento                 | `detail`                                        | Cuándo                                                                                                                                 |
| ---------------------- | ----------------------------------------------- | -------------------------------------------------------------------------------------------------------------------------------------- |
| `workbook-load`        | `{ workbook, fileName, sheetCount }`            | Un archivo terminó de abrirse (no `newWorkbook()` ni un modelo).                                                                       |
| `workbook-change`      | `Workbook`                                      | Tras una edición, una carga o un libro nuevo.                                                                                          |
| `workbook-error`       | `Error`                                         | Falló una carga, una descarga, un guardado o un comando.                                                                               |
| `workbook-warning`     | `string[]`                                      | Contenido que el cargador leyó pero no pudo modelar.                                                                                   |
| `dirty-change`         | `boolean`                                       | Cambió el estado de cambios sin guardar.                                                                                               |
| `readonly-change`      | `boolean`, `{ readOnly, locked, hostReadOnly }` | Refleje `hostReadOnly`, nunca `readOnly`.                                                                                              |
| `mode-change`          | `'edit' \| 'view'`, `{ mode, locked }`          | Cambió el modo efectivo.                                                                                                               |
| `zoom-change`          | porcentaje, `{ zoom, sheet }`                   | Cambió el zoom de la hoja mostrada.                                                                                                    |
| `selection-change`     | `{ sheet, ref, active }`                        | Texto A1 de la selección y de la celda activa.                                                                                         |
| `sheet-change`         | `{ index, name }`                               | Cambió la hoja activa.                                                                                                                 |
| `file-command`         | `CustomEvent<FileCommandDetail>`                | Cancelable: `preventDefault()` toma el control del comando.                                                                            |
| `ribbon-action`        | `{ id }`                                        | Se ejecutó un comando.                                                                                                                 |
| `ribbon-customize`     | `string[]`                                      | Personalizar la cinta cambió los comandos ocultos.                                                                                     |
| `office-ribbon-add-in` | `{ tab, command }`                              | Se eligió un comando de una pestaña del host.                                                                                          |
| `collaboration-change` | `XlsxCollaborationState`                        | Cambió el uso compartido, la conexión o las personas.                                                                                  |
| `live-status`          | `LiveStatus`                                    | Cambios en vivo (Autoguardado): cambió el estado, por ejemplo guardado, guardando, a la espera de un archivo bloqueado o en conflicto. |
| `validation-error`     | `{ message, title?, ref, style? }`              | Una edición de celda en curso no superó la validación.                                                                                 |

## Métodos {#methods}

`load`, `newWorkbook`, `save`, `saveBytes`, `download`, `markClean`, `openCloudFile`, `select`,
`getSelection`, `setActiveSheet`, `share`, `undo`, `redo`, `canUndo`, `canRedo`, `focusGrid`,
`commitEdit`, `calculateNow`, `startCollaboration`, `stopCollaboration`, `reconnectCollaboration`,
`getToolbarProps` y `subscribeEditorState`. Los `getZoom()` / `setZoom()` y
`getMode()` / `setMode()` de los bindings son aquí las propiedades `zoom` y `mode`, y `getActiveSheet()` es
`activeSheet`. Vea la [API del elemento](/es/api#methods).

## Estado reactivo

Escuche los eventos, o llame a `subscribeEditorState(listener)`, que se dispara en cada cambio de estado
(selección, formato, historial, carga) y devuelve la función para cancelar la suscripción; lea dentro de ella las propiedades (`dirty`, `readOnly`, `mode`, `zoom`, `activeSheet`, `loading`, `fileName`),
`getSelection()`, `canUndo()`, `canRedo()` y `getToolbarProps()`. Los paquetes de framework leen exactamente estos
valores en una sola instantánea (`createSpreadsheetEditorState` en
`xlsx-vanilla-viewer`).

## Bloques de construcción

Defina `surfaceOnly = true` antes de conectar para montar solo la cuadrícula, pase `surfaceActions` para
los diálogos y construya los controles a partir de `getToolbarProps()` (sus `enabled` y `availability` indican
qué puede ejecutarse ahora). Vea [Bloques de construcción](/es/building-blocks).

## Limpieza

Quitar el elemento de la página cierra sus popups y páginas de Archivo, desactiva las fuentes del host y
abandona una sala compartida; moverlo a otro padre en la misma tarea conserva la sala. Elimine sus propios
listeners de eventos como de costumbre.

## Colaboración

Defina `collaboration` (o llame a `startCollaboration(options)`); `collaboration-change` informa del
estado, y un rol `viewer` dispara `mode-change` con `locked: true`. Vea [Colaboración](/es/collaboration).

## Hooks, valores por defecto y asistente

El elemento `<xlsx-editor>` no tiene helpers propios. Su propiedad `collaboration`, sus métodos `startCollaboration`, `stopCollaboration` y `reconnectCollaboration`, y su método `share()` cubren la compartición. Para el botón Compartir o el asistente de un host, use los controladores de JavaScript puro `createExcelCollaboration()` y `createExcelAssistant()` de `xlsx-vanilla-viewer`, y apúntelos al elemento con `follow(element)`. Los paquetes de framework tienen sus propios hooks, descritos en [Colaboración, valores por defecto y asistente](/es/host-features).

## Temas

El atributo `theme` y la propiedad `themeColors`, además de los tokens `data-office-theme` y
`--office-*` heredados. Vea [Temas](/es/theming).
