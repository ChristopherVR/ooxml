# Solid

`SpreadsheetEditor` ist eine Solid-Komponente mit den gemeinsamen Props und Callbacks. Optionen werden reaktiv erneut angewendet, und `editorRef` erhält das Handle.

## Installation

```sh
npm install xlsx-solid-viewer
```

`solid-js` 1.9 ist eine Peer-Abhängigkeit. Das Paket exportiert die API des Arbeitsmappenmodells erneut.

## Die Komponente verwenden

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

`class` setzt die Klasse des Host-`<div>`.

| Prop              | Typ                                | Hinweise                                                                                                                |
| ----------------- | ---------------------------------- | ----------------------------------------------------------------------------------------------------------------------- |
| `workbook`        | `Workbook`                         | Ein anzuzeigendes Modell; wird nur übernommen, wenn ein neues Objekt übergeben wird, und nie zurückgegeben.             |
| `bytes`           | `Uint8Array \| ArrayBuffer`        | Dateibytes (.xlsx, .xlsm, .xltx, .xls, .csv); wird für jedes neue Array erneut geladen.                                 |
| `src`             | `string`                           | URL, die abgerufen und geöffnet wird, sobald sie sich ändert; der Name ist standardmäßig das letzte URL-Segment.        |
| `fileName`        | `string`                           | Titelleiste und Name beim Speichern (Standard `Book1.xlsx`); wird nur weitergegeben, wenn Sie ihn ändern.               |
| `readOnly`        | `boolean`                          | Der Schreibschutz-Schalter des Hosts (Standard `false`).                                                                |
| `locale`          | `string`                           | `en`, `fr`, `de`, `es`, `zh-CN`, `ja`, `ko` oder ein Tag, das auf eine dieser Sprachen abgebildet wird (Standard `en`). |
| `theme`           | `'light' \| 'dark' \| 'auto'`      | Standard `auto` (folgt dem Betriebssystem).                                                                             |
| `authorName`      | `string`                           | Wird bei neuen Kommentaren erfasst (Standard `Author`).                                                                 |
| `validateReplace` | `boolean`                          | Ersetzen prüft die Datenüberprüfung (Standard `false`, wie in Excel).                                                   |
| `showToolbar`     | `boolean`                          | Das Menüband (Standard `true`).                                                                                         |
| `showFormulaBar`  | `boolean`                          | Namensfeld und Bearbeitungsleiste (Standard `true`).                                                                    |
| `hiddenActions`   | `string[]`                         | Befehle des Menübands, der Titelleiste und der Menüs, die über ihre stabile ID ausgeblendet werden.                     |
| `ribbonAddIns`    | `RibbonAddInTab[]`                 | Registerkarten des Hosts nach denen von Excel ([Add-in-Registerkarten](/de/bindings#ribbon-add-in-tabs)).               |
| `themeColors`     | `XlsxThemeColors`                  | Überschreibungen von Token ([Themes](/de/theming)).                                                                     |
| `collaboration`   | `XlsxCollaborationOptions \| null` | Teilt die Arbeitsmappe in einem Raum, solange der Wert gesetzt ist ([Zusammenarbeit](/de/collaboration)).               |
| `storage`         | `DocumentStorage \| null`          | Vom Host verwaltetes Speichern, Speichern unter und Öffnen.                                                             |
| `fileProviders`   | `CloudFileProvider[]`              | Cloud-Speicherorte in Datei > Öffnen ([OneDrive](/de/onedrive)); halten Sie das Array stabil.                           |
| `imageProvider`   | `ImageProvider`                    | Opt-in für `IMAGE`-Formeln.                                                                                             |
| `googleFonts`     | `false \| { baseUrl }`             | Webfont-Ersatz; ohne Angabe entscheidet das Trust Center (aus).                                                         |
| `fonts`           | `HostFont[]`                       | Schriftdateien, die der Host liefert; werden vor dem Layout und dem Drucken registriert.                                |
| `limits`          | `XlsxLoadLimits`                   | Paketgrenzen für spätere Ladevorgänge (`maxInputBytes`, ...).                                                           |
| `customization`   | `ExcelCustomization \| null`       | Funktionen, ausgeblendete Registerkarten, Seiten von Datei und Menübefehle; halten Sie sie stabil.                      |

## Callbacks

| Callback-Prop           | Element-Ereignis       | Argumente                                       | Wann                                                                                                                                                            |
| ----------------------- | ---------------------- | ----------------------------------------------- | --------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `onReady`               | (Binding)              | das Element `<xlsx-editor>`                     | Einmal, nachdem das Element angehängt wurde.                                                                                                                    |
| `onLoad`                | `workbook-load`        | `{ workbook, fileName, sheetCount }`            | Eine Datei ist fertig geöffnet (nicht bei `newWorkbook()` oder einem Modell).                                                                                   |
| `onWorkbookChange`      | `workbook-change`      | `Workbook`                                      | Nach einer Bearbeitung, einem Laden oder einer neuen Arbeitsmappe.                                                                                              |
| `onWorkbookError`       | `workbook-error`       | `Error`                                         | Ein Laden, Abrufen, Speichern oder ein Befehl ist fehlgeschlagen.                                                                                               |
| `onError`               | `workbook-error`       | `Error`                                         | Der Standardname für denselben Callback: derselbe `Error`, einmal pro Fehler.                                                                                   |
| `onWorkbookWarning`     | `workbook-warning`     | `string[]`                                      | Inhalt, den der Loader gelesen, aber nicht abbilden konnte.                                                                                                     |
| `onDirtyChange`         | `dirty-change`         | `boolean`                                       | Ungespeicherte Änderungen haben gewechselt.                                                                                                                     |
| `onReadOnlyChange`      | `readonly-change`      | `boolean`, `{ readOnly, locked, hostReadOnly }` | Spiegelt `hostReadOnly`, nie `readOnly`.                                                                                                                        |
| `onModeChange`          | `mode-change`          | `'edit' \| 'view'`, `{ mode, locked }`          | Der wirksame Modus hat gewechselt.                                                                                                                              |
| `onZoomChange`          | `zoom-change`          | Prozentwert, `{ zoom, sheet }`                  | Der Zoom des sichtbaren Blatts hat sich geändert.                                                                                                               |
| `onSelectionChange`     | `selection-change`     | `{ sheet, ref, active }`                        | A1-Text der Auswahl und der aktiven Zelle.                                                                                                                      |
| `onSheetChange`         | `sheet-change`         | `{ index, name }`                               | Das aktive Blatt hat sich geändert.                                                                                                                             |
| `onFileCommand`         | `file-command`         | `CustomEvent<FileCommandDetail>`                | Abbrechbar: `preventDefault()` übernimmt den Befehl.                                                                                                            |
| `onRibbonAction`        | `ribbon-action`        | `{ id }`                                        | Ein Befehl wurde ausgeführt.                                                                                                                                    |
| `onRibbonCustomize`     | `ribbon-customize`     | `string[]`                                      | Menüband anpassen hat die ausgeblendeten Befehle geändert.                                                                                                      |
| `onRibbonAddIn`         | `office-ribbon-add-in` | `{ tab, command }`                              | Ein Befehl einer Host-Registerkarte wurde gewählt.                                                                                                              |
| `onCollaborationChange` | `collaboration-change` | `XlsxCollaborationState`                        | Freigabe, Verbindung oder Personen haben sich geändert.                                                                                                         |
| `onLiveStatus`          | `live-status`          | `LiveStatus`                                    | Live-Änderungen (Automatisches Speichern): Der Zustand hat sich geändert, etwa gespeichert, wird gespeichert, wartet auf eine gesperrte Datei oder in Konflikt. |

## Handle {#handle}

`editorRef` wird einmal mit dem `EditorHandle` aufgerufen. Methoden lösen vor dem Einbinden `Editor is not mounted` aus.

| Mitglied                    | Wirkung                                                                                                                                                      |
| --------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| `element`                   | das Element `<xlsx-editor>`                                                                                                                                  |
| `load(bytes, fileName?)`    | Öffnet `.xlsx`-, `.xlsm`-, `.xls`- und `.csv`-Bytes; lehnt bei einem Fehler ab.                                                                              |
| `newWorkbook()`             | Eine leere `Book1.xlsx`.                                                                                                                                     |
| `save()`                    | Liefert einen `.xlsx`-Blob; setzt `dirty` nicht zurück.                                                                                                      |
| `saveBytes(format?)`        | Bytes als `'xlsx'` (Standard), `'csv'` (aktives Blatt) oder `'ods'`.                                                                                         |
| `download(fileName?)`       | Speichert, lädt herunter und markiert als unverändert.                                                                                                       |
| `markClean()`               | Setzt `dirty` zurück, nachdem Sie die Bytes gespeichert haben.                                                                                               |
| `openCloudFile(file)`       | Öffnet eine Datei aus einem `CloudFileProvider` mit ihrem Namen, Schreibschutz und Speicher.                                                                 |
| `select(ref)`               | Wählt `'B2:D8'` oder `'Sheet2!A1'` aus und scrollt dorthin.                                                                                                  |
| `getSelection()`            | Die Auswahl als A1-Text.                                                                                                                                     |
| `setActiveSheet(index)`     | Wechselt das Blatt.                                                                                                                                          |
| `getActiveSheet()`          | Der Index des angezeigten Blatts.                                                                                                                            |
| `share()`                   | Öffnet den Dialog Freigeben (oder `onOpenShareDialog` der Oberfläche).                                                                                       |
| `undo()`                    | Macht die letzte Änderung rückgängig; bei Freigabe nur die dieses Fensters.                                                                                  |
| `redo()`                    | Stellt die zuletzt rückgängig gemachte Änderung wieder her.                                                                                                  |
| `canUndo()`                 | Ob `undo()` jetzt etwas bewirken würde.                                                                                                                      |
| `canRedo()`                 | Ob `redo()` jetzt etwas bewirken würde.                                                                                                                      |
| `setLiveEnabled(isEnabled)` | Schaltet Live-Änderungen für die geöffnete Arbeitsmappe ein oder aus, wie der Schalter Automatisches Speichern. Ohne Wirkung bei einem Speicher ohne `live`. |
| `getZoom()`                 | Der Zoom des angezeigten Blatts in Prozent.                                                                                                                  |
| `setZoom(percent)`          | Setzt ihn, begrenzt auf 10 bis 400; wird mit dem Blatt gespeichert und ist kein Rückgängig-Schritt.                                                          |
| `getMode()`                 | `'edit'` oder `'view'`.                                                                                                                                      |
| `setMode(mode)`             | Setzt den Schreibschutz-Schalter des Hosts; wird über den Schreibschutz-Callback gemeldet.                                                                   |
| `dirty`                     | Ungespeicherte Änderungen (`false` vor dem Einbinden).                                                                                                       |

## Reaktiver Zustand

`createSpreadsheetEditorState(handle)` macht das Handle aus `editorRef` zu einem Accessor des Zustands des Editors. Rufen Sie die Funktion innerhalb einer Komponente oder eines Roots auf; die Abonnierung endet mit ihr.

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

Der Zustand hat diese Felder:

| Feld          | Typ                | Bedeutung                                                                               |
| ------------- | ------------------ | --------------------------------------------------------------------------------------- |
| `dirty`       | `boolean`          | Ungespeicherte Änderungen seit dem letzten Laden, Speichern oder `markClean()`.         |
| `readOnly`    | `boolean`          | Der wirksame Schreibschutzzustand (Schalter des Hosts, Rolle `viewer` oder Funktionen). |
| `mode`        | `'edit' \| 'view'` | Bearbeiten oder Anzeigen.                                                               |
| `zoom`        | `number`           | Der Zoom des angezeigten Blatts in Prozent.                                             |
| `activeSheet` | `number`           | Index des angezeigten Blatts.                                                           |
| `selection`   | `string`           | Die Auswahl als A1-Text.                                                                |
| `loading`     | `boolean`          | Eine Datei wird geöffnet.                                                               |
| `canUndo`     | `boolean`          | Rückgängig hat etwas, das rückgängig gemacht werden kann.                               |
| `canRedo`     | `boolean`          | Wiederholen hat etwas, das wiederhergestellt werden kann.                               |
| `fileName`    | `string`           | Der aktuelle Dateiname.                                                                 |

Der Schnappschuss ist nur dann ein neues Objekt, wenn sich ein Wert geändert hat, daher ist ein Vergleich über die Identität sicher. Vor dem Einbinden des Editors und nach dem Entfernen ist er `null`.

## Bausteine

`createViewerBuildingBlocks(() => options)` (innerhalb eines Solid-Owners) bindet nur das Raster ein und liefert Accessoren: `toolbarProps()`, `loading()`, `error()`, `mode()`, `dirty()`, `selection()`, `collaboration()`, `editError()` und `availability()`, außerdem `canvasProps` und `handle`. Die Komponenten `SpreadsheetCanvas`, `Toolbar`, `FormulaBar` und `SheetTabs` erhalten `toolbarProps`. Siehe [Bausteine](/de/building-blocks#solid).

## Aufräumen

Der Solid-Owner entsorgt den Editor, seine Listener und einen laufenden Abruf, wenn die Komponente entfernt wird, und verlässt einen freigegebenen Raum.

## Zusammenarbeit

Setzen Sie die Prop `collaboration` auf einen Raum (`roomId`, `serverUrl` oder `provider`, `user`); ein neues Objekt tritt erneut bei, und `null` verlässt den Raum. `onCollaborationChange` meldet `{ active, roomId, status, synced, people }`. Eine Rolle `viewer` macht den Editor schreibgeschützt: `onModeChange` meldet `'view'` mit `locked: true`, und der Schreibschutz-Callback lässt `hostReadOnly` unverändert, sodass ein gesteuertes übergeordnetes Element die Sperre nie speichert. Das Entfernen verlässt den Raum. Siehe [Zusammenarbeit](/de/collaboration).

## Hooks, Standardwerte und Assistent

Importieren Sie die Helfer und den Provider aus dem Paket. `createExcelCollaboration(handle)` nimmt den Handle-Accessor aus `editorRef` entgegen und gibt `{ state, join, leave, reconnect }` zurück, wobei `state` ein Accessor ist. `createExcelAssistant(handle, options)` stellt die Arbeitsmappen-Werkzeuge Ihrem eigenen Modell bereit, und `OfficeDefaultsProvider` setzt `theme`, `themeColors` und `locale` für die Editoren darunter.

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

Die Regeln, die Felder des Zustands und die Grenzen stehen auf [Zusammenarbeit, Standardwerte und Assistent](/de/host-features).

## Themes

`theme` (`'light'`, `'dark'` oder `'auto'`) und `themeColors` (Überschreibungen von Token, angewendet als benutzerdefinierte Eigenschaften `--xve-*`) sind Props; der Editor übernimmt außerdem das `data-office-theme` und die Token `--office-*` des Hosts. Eine Änderung von beidem behält die geöffnete Arbeitsmappe, die Auswahl und den Rückgängig-Verlauf. Siehe [Themes](/de/theming).

Siehe den [vollständigen Binding-Vertrag](/de/bindings), die [Element-API](/de/api) oder [probieren Sie die Solid-Demo aus](/demo-solid/).
