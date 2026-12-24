# Web-Komponente

`<xlsx-editor>` ist der Editor selbst: Jedes Framework-Binding umhüllt dieses eine Element. Verwenden Sie es direkt aus einfachem HTML oder aus jedem Framework, das benutzerdefinierte Elemente rendert.

## Installation und Registrierung

```sh
npm install xlsx-vanilla-viewer
```

```ts
import { defineXlsxEditor } from 'xlsx-vanilla-viewer';

defineXlsxEditor(); // registriert <xlsx-editor> einmal; ohne DOM geschieht nichts
```

Das Element wird außerdem in `ooxml-ui/xlsx` ausgeliefert, das `xlsx-vanilla-viewer` erneut exportiert.

## Das Element verwenden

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

## Attribute und Eigenschaften

Attribute: `locale`, `read-only`, `file-name`, `author-name`, `theme`, `show-toolbar`, `show-formula-bar`. Jede Option der Bindings ist eine Eigenschaft mit demselben Namen (`workbook`, `hiddenActions`, `themeColors`, `collaboration`, `storage`, `fileProviders`, `imageProvider`, `googleFonts`, `fonts`, `limits`, `customization`, ...), dazu `zoom`, `mode`, `activeSheet`, `dirty`, `loading` und `collaborationState`. Die [Element-API](/de/api#attribute-und-eigenschaften) listet sie alle auf.

## Ereignisse

Alle Ereignisse sind `CustomEvent`s, die aufsteigen (bubbling) und zusammengesetzt sind (`composed`).

| Ereignis               | `detail`                                        | Wann                                                                                                                                                            |
| ---------------------- | ----------------------------------------------- | --------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `workbook-load`        | `{ workbook, fileName, sheetCount }`            | Eine Datei ist fertig geöffnet (nicht bei `newWorkbook()` oder einem Modell).                                                                                   |
| `workbook-change`      | `Workbook`                                      | Nach einer Bearbeitung, einem Laden oder einer neuen Arbeitsmappe.                                                                                              |
| `workbook-error`       | `Error`                                         | Ein Laden, Abrufen, Speichern oder ein Befehl ist fehlgeschlagen.                                                                                               |
| `workbook-warning`     | `string[]`                                      | Inhalt, den der Loader gelesen, aber nicht abbilden konnte.                                                                                                     |
| `dirty-change`         | `boolean`                                       | Ungespeicherte Änderungen haben gewechselt.                                                                                                                     |
| `readonly-change`      | `boolean`, `{ readOnly, locked, hostReadOnly }` | Spiegelt `hostReadOnly`, nie `readOnly`.                                                                                                                        |
| `mode-change`          | `'edit' \| 'view'`, `{ mode, locked }`          | Der wirksame Modus hat gewechselt.                                                                                                                              |
| `zoom-change`          | Prozentwert, `{ zoom, sheet }`                  | Der Zoom des sichtbaren Blatts hat sich geändert.                                                                                                               |
| `selection-change`     | `{ sheet, ref, active }`                        | A1-Text der Auswahl und der aktiven Zelle.                                                                                                                      |
| `sheet-change`         | `{ index, name }`                               | Das aktive Blatt hat sich geändert.                                                                                                                             |
| `file-command`         | `CustomEvent<FileCommandDetail>`                | Abbrechbar: `preventDefault()` übernimmt den Befehl.                                                                                                            |
| `ribbon-action`        | `{ id }`                                        | Ein Befehl wurde ausgeführt.                                                                                                                                    |
| `ribbon-customize`     | `string[]`                                      | Menüband anpassen hat die ausgeblendeten Befehle geändert.                                                                                                      |
| `office-ribbon-add-in` | `{ tab, command }`                              | Ein Befehl einer Host-Registerkarte wurde gewählt.                                                                                                              |
| `collaboration-change` | `XlsxCollaborationState`                        | Freigabe, Verbindung oder Personen haben sich geändert.                                                                                                         |
| `live-status`          | `LiveStatus`                                    | Live-Änderungen (Automatisches Speichern): Der Zustand hat sich geändert, etwa gespeichert, wird gespeichert, wartet auf eine gesperrte Datei oder in Konflikt. |
| `validation-error`     | `{ message, title?, ref, style? }`              | Eine laufende Zellbearbeitung ist an der Prüfung gescheitert.                                                                                                   |

## Methoden

`load`, `newWorkbook`, `save`, `saveBytes`, `download`, `markClean`, `openCloudFile`, `select`, `getSelection`, `setActiveSheet`, `share`, `undo`, `redo`, `canUndo`, `canRedo`, `focusGrid`, `commitEdit`, `calculateNow`, `startCollaboration`, `stopCollaboration`, `reconnectCollaboration`, `getToolbarProps` und `subscribeEditorState`. Die Methoden `getZoom()` / `setZoom()` und `getMode()` / `setMode()` der Bindings sind hier die Eigenschaften `zoom` und `mode`, und `getActiveSheet()` ist `activeSheet`. Siehe die [Element-API](/de/api#methoden).

## Reaktiver Zustand

Hören Sie auf die Ereignisse oder rufen Sie `subscribeEditorState(listener)` auf. Diese Funktion wird bei jeder Zustandsänderung ausgelöst (Auswahl, Formatierung, Verlauf, Laden) und gibt die Funktion zum Abbestellen zurück. Lesen Sie darin die Eigenschaften (`dirty`, `readOnly`, `mode`, `zoom`, `activeSheet`, `loading`, `fileName`), `getSelection()`, `canUndo()`, `canRedo()` und `getToolbarProps()`. Die Framework-Pakete lesen genau diese Werte in einen Schnappschuss ein (`createSpreadsheetEditorState` in `xlsx-vanilla-viewer`).

## Bausteine

Setzen Sie `surfaceOnly = true`, bevor das Element verbunden wird, um nur das Raster einzubinden, übergeben Sie `surfaceActions` für die Dialoge und bauen Sie Steuerelemente aus `getToolbarProps()` (dessen `enabled` und `availability` sagen, was jetzt ausgeführt werden kann). Siehe [Bausteine](/de/building-blocks).

## Aufräumen

Das Entfernen des Elements von der Seite schließt seine Popups und Seiten von Datei, gibt die Host-Schriften frei und verlässt einen freigegebenen Raum; wird es im selben Vorgang in ein anderes übergeordnetes Element verschoben, bleibt der Raum bestehen. Entfernen Sie Ihre eigenen Ereignis-Listener wie üblich.

## Zusammenarbeit

Setzen Sie `collaboration` (oder rufen Sie `startCollaboration(options)` auf); `collaboration-change` meldet den Zustand, und eine Rolle `viewer` löst `mode-change` mit `locked: true` aus. Siehe [Zusammenarbeit](/de/collaboration).

## Hooks, Standardwerte und Assistent

Das Element `<xlsx-editor>` hat keine eigenen Helfer. Seine Eigenschaft `collaboration`, seine Methoden `startCollaboration`, `stopCollaboration` und `reconnectCollaboration` sowie seine Methode `share()` decken die Freigabe ab. Für eine eigene Schaltfläche „Freigeben“ oder einen Assistenten des Hosts verwenden Sie die Vanilla-Controller `createExcelCollaboration()` und `createExcelAssistant()` aus `xlsx-vanilla-viewer` und verbinden sie mit `follow(element)` mit dem Element. Die Framework-Pakete haben eigene Hooks, beschrieben in [Zusammenarbeit, Standardwerte und Assistent](/de/host-features).

## Themes

Das Attribut `theme` und die Eigenschaft `themeColors` sowie die übernommenen Token `data-office-theme` und `--office-*`. Siehe [Themes](/de/theming).
