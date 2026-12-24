# Svelte

Das Paket-Root ist eine Svelte-5-Komponente (Standardexport) mit den gemeinsamen Props, Callback-Props in Kleinschreibung und dem Handle als Komponenten-Exporte. Die reinen JavaScript-Hilfsfunktionen (`mountEditor`, `createWorkbook`, `loadWorkbook`, die Bausteine und die gemeinsamen Typen) liegen unter `xlsx-svelte-viewer/runtime`.

## Installation

```sh
npm install xlsx-svelte-viewer
```

Svelte 5 ist eine Peer-Abhängigkeit.

## Die Komponente verwenden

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

`class` und `style` gelten für das Host-`<div>`.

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

## Callback-Props

Callbacks sind die Optionsnamen in Kleinschreibung.

| Callback-Prop           | Element-Ereignis       | Argumente                                       | Wann                                                                                                                                                            |
| ----------------------- | ---------------------- | ----------------------------------------------- | --------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `onready`               | (Binding)              | das Element `<xlsx-editor>`                     | Einmal, nachdem das Element angehängt wurde.                                                                                                                    |
| `onload`                | `workbook-load`        | `{ workbook, fileName, sheetCount }`            | Eine Datei ist fertig geöffnet (nicht bei `newWorkbook()` oder einem Modell).                                                                                   |
| `onworkbookchange`      | `workbook-change`      | `Workbook`                                      | Nach einer Bearbeitung, einem Laden oder einer neuen Arbeitsmappe.                                                                                              |
| `onworkbookerror`       | `workbook-error`       | `Error`                                         | Ein Laden, Abrufen, Speichern oder ein Befehl ist fehlgeschlagen.                                                                                               |
| `onerror`               | `workbook-error`       | `Error`                                         | Der Standardname für denselben Callback: derselbe `Error`, einmal pro Fehler.                                                                                   |
| `onworkbookwarning`     | `workbook-warning`     | `string[]`                                      | Inhalt, den der Loader gelesen, aber nicht abbilden konnte.                                                                                                     |
| `ondirtychange`         | `dirty-change`         | `boolean`                                       | Ungespeicherte Änderungen haben gewechselt.                                                                                                                     |
| `onreadonlychange`      | `readonly-change`      | `boolean`, `{ readOnly, locked, hostReadOnly }` | Spiegelt `hostReadOnly`, nie `readOnly`.                                                                                                                        |
| `onmodechange`          | `mode-change`          | `'edit' \| 'view'`, `{ mode, locked }`          | Der wirksame Modus hat gewechselt.                                                                                                                              |
| `onzoomchange`          | `zoom-change`          | Prozentwert, `{ zoom, sheet }`                  | Der Zoom des sichtbaren Blatts hat sich geändert.                                                                                                               |
| `onselectionchange`     | `selection-change`     | `{ sheet, ref, active }`                        | A1-Text der Auswahl und der aktiven Zelle.                                                                                                                      |
| `onsheetchange`         | `sheet-change`         | `{ index, name }`                               | Das aktive Blatt hat sich geändert.                                                                                                                             |
| `onfilecommand`         | `file-command`         | `CustomEvent<FileCommandDetail>`                | Abbrechbar: `preventDefault()` übernimmt den Befehl.                                                                                                            |
| `onribbonaction`        | `ribbon-action`        | `{ id }`                                        | Ein Befehl wurde ausgeführt.                                                                                                                                    |
| `onribboncustomize`     | `ribbon-customize`     | `string[]`                                      | Menüband anpassen hat die ausgeblendeten Befehle geändert.                                                                                                      |
| `onribbonaddin`         | `office-ribbon-add-in` | `{ tab, command }`                              | Ein Befehl einer Host-Registerkarte wurde gewählt.                                                                                                              |
| `oncollaborationchange` | `collaboration-change` | `XlsxCollaborationState`                        | Freigabe, Verbindung oder Personen haben sich geändert.                                                                                                         |
| `onlivestatus`          | `live-status`          | `LiveStatus`                                    | Live-Änderungen (Automatisches Speichern): Der Zustand hat sich geändert, etwa gespeichert, wird gespeichert, wartet auf eine gesperrte Datei oder in Konflikt. |

## Handle {#handle}

`bind:this` liefert die Komponente, deren Exporte das Handle sind. `element`, `dirty` und `editorState` sind Live-Eigenschaften (in Vorlagen reaktiv); `isDirty()` und `getElement()` bleiben als veraltete Aliasse erhalten. Methoden lösen vor dem Einbinden `Editor is not mounted` aus.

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
| `editorState`               | Der Zustand des Editors (siehe [Reaktiver Zustand](#reactive-state)); `null` vor dem Einbinden.                                                              |

## Reaktiver Zustand {#reactive-state}

`editor.editorState` ist der Zustand des Editors und reaktiv wie `editor.dirty` (lesen Sie ihn im Markup oder in `$derived`). Für Code, der das Element oder das Vanilla-Binding hält, liefert `createSpreadsheetEditorState` einen Svelte-Store.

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

`createViewerBuildingBlocks(options)` aus `xlsx-svelte-viewer/runtime` (während der Initialisierung der Komponente aufrufen) liefert einen Store: `$blocks` enthält `toolbarProps`, `loading`, `error`, `mode`, `dirty`, `selection`, `collaboration`, `editError` und `availability`. Reaktive Optionen geben Sie mit `$effect(() => blocks.update(options))` weiter. `SpreadsheetCanvas.svelte`, `Toolbar.svelte`, `FormulaBar.svelte` und `SheetTabs.svelte` sind veröffentlichte Unterpfade. Siehe [Bausteine](/de/building-blocks#svelte-5).

## Aufräumen

Das Zerstören der Komponente entfernt das Element und seine Listener und verlässt einen freigegebenen Raum; der Baustein-Store wird zusammen mit der Komponente zerstört, die ihn erzeugt hat.

## Zusammenarbeit

Setzen Sie die Prop `collaboration` auf einen Raum (`roomId`, `serverUrl` oder `provider`, `user`); ein neues Objekt tritt erneut bei, und `null` verlässt den Raum. `oncollaborationchange` meldet `{ active, roomId, status, synced, people }`. Eine Rolle `viewer` macht den Editor schreibgeschützt: `onmodechange` meldet `'view'` mit `locked: true`, und der Schreibschutz-Callback lässt `hostReadOnly` unverändert, sodass ein gesteuertes übergeordnetes Element die Sperre nie speichert. Das Entfernen verlässt den Raum. Siehe [Zusammenarbeit](/de/collaboration).

## Hooks, Standardwerte und Assistent

Die Hooks sind einfaches TypeScript und werden aus `/runtime` exportiert. `useExcelCollaboration(() => editor?.element)` gibt `{ state, join, leave, reconnect }` zurück, und `useExcelAssistant(() => editor?.element, () => options)` stellt die Arbeitsmappen-Werkzeuge Ihrem eigenen Modell bereit. Rufen Sie sie auf, während die Komponente initialisiert wird. Die Standardwerte sind `setOfficeDefaults(source)` in einer Layout-Komponente und `getOfficeDefaults()` darunter; beide werden aus dem Haupteinstieg exportiert.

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

Die Regeln, die Felder des Zustands und die Grenzen stehen auf [Zusammenarbeit, Standardwerte und Assistent](/de/host-features).

## Themes

`theme` (`'light'`, `'dark'` oder `'auto'`) und `themeColors` (Überschreibungen von Token, angewendet als benutzerdefinierte Eigenschaften `--xve-*`) sind Props; der Editor übernimmt außerdem das `data-office-theme` und die Token `--office-*` des Hosts. Eine Änderung von beidem behält die geöffnete Arbeitsmappe, die Auswahl und den Rückgängig-Verlauf. Siehe [Themes](/de/theming).

Siehe den [vollständigen Binding-Vertrag](/de/bindings), die [Element-API](/de/api) oder [probieren Sie die Svelte-Demo aus](/demo-svelte/).
