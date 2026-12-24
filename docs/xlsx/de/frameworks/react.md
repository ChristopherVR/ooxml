# React

`SpreadsheetEditor` ist eine `forwardRef`-Komponente über dem gemeinsamen Element `<xlsx-editor>`. Sie wird einmal eingebunden, gibt die Props jedes Renderings weiter, leitet die Ereignisse des Elements als Callback-Props erneut aus und stellt das imperative Handle über ihre `ref` bereit.

## Installation

```sh
npm install @christophervr/xlsx-react-viewer
```

React 18 oder 19 ist eine Peer-Abhängigkeit; `ooxml-core` und `ooxml-ui` werden mit dem Paket installiert. Das Paket exportiert außerdem die API des Arbeitsmappenmodells neu (`createWorkbook`, `loadWorkbook`, `saveWorkbook`, ...), sodass eine Installation genügt.

## Die Komponente verwenden

```tsx
import { useRef, useState } from 'react';
import {
	createWorkbook,
	SpreadsheetEditor,
	type EditorHandle,
} from '@christophervr/xlsx-react-viewer';

export function Editor() {
	const [workbook, setWorkbook] = useState(() => createWorkbook());
	const [dirty, setDirty] = useState(false);
	const [zoom, setZoom] = useState(100);
	const editor = useRef<EditorHandle>(null);
	return (
		<>
			<button disabled={!dirty} onClick={() => void editor.current?.download('Budget.xlsx')}>
				Download
			</button>
			<button onClick={() => editor.current?.setZoom(zoom + 10)}>Zoom in ({zoom}%)</button>
			<SpreadsheetEditor
				ref={editor}
				workbook={workbook}
				onWorkbookChange={setWorkbook}
				onDirtyChange={setDirty}
				onZoomChange={setZoom}
				onLoad={({ fileName, sheetCount }) => console.log(fileName, sheetCount)}
				className="sheet"
			/>
		</>
	);
}
```

Geben Sie dem Container des Editors eine Höhe. Übergeben Sie `bytes` (mit `fileName`) oder `src`, um eine Datei zu öffnen, oder ein `workbook`-Modell.

## Props

Jede Prop wird nur weitergegeben, wenn sich ihr Wert ändert, sodass ein erneutes Rendern nie rückgängig macht, was der Nutzer im Editor geändert hat. `className` setzt die Klasse des Host-`<div>`.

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

Jeder Callback wird gelesen, wenn das Ereignis ausgelöst wird. Daher ist es günstig, bei jedem Rendern eine neue Funktion zu übergeben, und das Element wird nie neu verbunden.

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

`onReady` bedeutet, dass das Element angehängt wurde; `onLoad` bedeutet, dass eine Datei zum Lesen bereit ist. Ein gesteuerter `readOnly`-Wert übernimmt `detail.hostReadOnly` aus `onReadOnlyChange`.

## Handle {#handle}

`ref` erhält ein `EditorHandle`. Jedes Mitglied liest den aktuellen Editor, sodass ein einziges Handle für die gesamte Lebensdauer der Komponente genügt. Der Aufruf einer Methode vor dem Einbinden löst `Editor is not mounted` aus.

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

```tsx
const editor = useRef<EditorHandle>(null);
const persist = async () => {
	const bytes = await editor.current!.saveBytes();
	await upload(bytes);
	editor.current!.markClean();
};
```

## Reaktiver Zustand

`useSpreadsheetEditorState(ref)` liefert den Zustand des Editors und rendert die Komponente neu, wenn er sich ändert. Die Funktion verwendet `useSyncExternalStore`, daher ist sie beim nebenläufigen Rendern und im StrictMode sicher:

```tsx
import { useRef } from 'react';
import {
	SpreadsheetEditor,
	useSpreadsheetEditorState,
	type EditorHandle,
} from '@christophervr/xlsx-react-viewer';

export function Workbook({ bytes }: { bytes: Uint8Array }) {
	const editor = useRef<EditorHandle>(null);
	const state = useSpreadsheetEditorState(editor);
	return (
		<>
			<p>
				{state?.dirty ? 'Unsaved changes' : 'Saved'} - {state?.zoom ?? 100}% - {state?.selection}
			</p>
			<button disabled={!state?.canUndo} onClick={() => editor.current?.undo()}>
				Undo
			</button>
			<SpreadsheetEditor ref={editor} bytes={bytes} />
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

`useViewerBuildingBlocks(options)` bindet nur das Raster ohne Menüband ein und liefert `canvasProps`, `toolbarProps` sowie die reaktiven Werte `loading`, `error`, `mode`, `dirty`, `selection`, `collaboration`, `editError` und `availability` (warum jede Aktion jetzt nicht ausgeführt werden kann). Die optionalen Komponenten `Toolbar`, `FormulaBar` und `SheetTabs` sowie Ihre eigenen Steuerelemente erhalten `toolbarProps`. Übergeben Sie `handle` (eine Ref), um dasselbe `EditorHandle` zu erhalten. Siehe [Bausteine](/de/building-blocks).

```tsx
const { canvasProps, toolbarProps, availability } = useViewerBuildingBlocks({
	workbook,
	canEdit: true,
});
return (
	<>
		{toolbarProps && <Toolbar {...toolbarProps} />}
		<button disabled={!availability?.bold.available} title={availability?.bold.reason}>
			Bold
		</button>
		<SpreadsheetCanvas {...canvasProps} className="sheet" />
	</>
);
```

## Aufräumen

Das Entfernen der Komponente entfernt das Element, seine Listener und einen laufenden `src`-Abruf und verlässt einen freigegebenen Raum. Das doppelte Einbinden im StrictMode erzeugt einen einzigen Editor.

## Zusammenarbeit

Setzen Sie die Prop `collaboration` auf einen Raum (`roomId`, `serverUrl` oder `provider`, `user`); ein neues Objekt tritt erneut bei, und `null` verlässt den Raum. `onCollaborationChange` meldet `{ active, roomId, status, synced, people }`. Eine Rolle `viewer` macht den Editor schreibgeschützt: `onModeChange` meldet `'view'` mit `locked: true`, und der Schreibschutz-Callback lässt `hostReadOnly` unverändert, sodass ein gesteuertes übergeordnetes Element die Sperre nie speichert. Das Entfernen verlässt den Raum. Siehe [Zusammenarbeit](/de/collaboration).

## Hooks, Standardwerte und Assistent

Importieren Sie die Hooks und den Provider aus dem Paket. `useExcelCollaboration(ref)` meldet den Raum und tritt ihm bei oder verlässt ihn, `useExcelAssistant(ref, options)` stellt die Arbeitsmappen-Werkzeuge Ihrem eigenen Modell bereit, und `OfficeDefaultsProvider` setzt `theme`, `themeColors` und `locale` für die Editoren darunter.

```tsx
import { useRef } from 'react';
import {
	OfficeDefaultsProvider,
	useExcelAssistant,
	useExcelCollaboration,
	type EditorHandle,
} from '@christophervr/xlsx-react-viewer';

const editor = useRef<EditorHandle>(null);
const sharing = useExcelCollaboration(editor); // sharing.active, sharing.join({ roomId: 'budget-2026' })
const assistant = useExcelAssistant(editor, { mode: 'review' }); // assistant.pending, assistant.approve(id)

<OfficeDefaultsProvider theme="dark">{/* Editoren */}</OfficeDefaultsProvider>;
```

Die Regeln, die Felder des Zustands und die Grenzen stehen auf [Zusammenarbeit, Standardwerte und Assistent](/de/host-features).

## Themes

`theme` (`'light'`, `'dark'` oder `'auto'`) und `themeColors` (Überschreibungen von Token, angewendet als benutzerdefinierte Eigenschaften `--xve-*`) sind Props; der Editor übernimmt außerdem das `data-office-theme` und die Token `--office-*` des Hosts. Eine Änderung von beidem behält die geöffnete Arbeitsmappe, die Auswahl und den Rückgängig-Verlauf. Siehe [Themes](/de/theming).

Siehe den [vollständigen Binding-Vertrag](/de/bindings), die [Element-API](/de/api) oder [probieren Sie die React-Demo aus](/demo/).
