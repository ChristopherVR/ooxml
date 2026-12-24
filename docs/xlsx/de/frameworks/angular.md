# Angular

`SpreadsheetEditorComponent` (`<spreadsheet-editor>`) ist eine eigenständige Komponente mit einem Input pro Prop, Outputs in camelCase, der Zwei-Wege-Bindung `[(readOnly)]` und dem Handle auf der Komponenteninstanz. Sie arbeitet mit zonenloser Change Detection.

## Installation

```sh
npm install xlsx-angular-viewer
```

Angular 19 oder neuer ist eine Peer-Abhängigkeit. Das Paket exportiert die API des Arbeitsmappenmodells erneut.

## Die Komponente verwenden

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

## Eingaben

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

## Ausgaben

Jeder Output gibt das erste Argument des passenden Callbacks aus.

| Output                  | Element-Ereignis       | Argumente                                       | Wann                                                                                                                                                            |
| ----------------------- | ---------------------- | ----------------------------------------------- | --------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `(ready)`               | (Binding)              | das Element `<xlsx-editor>`                     | Einmal, nachdem das Element angehängt wurde.                                                                                                                    |
| `(workbookLoad)`        | `workbook-load`        | `{ workbook, fileName, sheetCount }`            | Eine Datei ist fertig geöffnet (nicht bei `newWorkbook()` oder einem Modell).                                                                                   |
| `(workbookChange)`      | `workbook-change`      | `Workbook`                                      | Nach einer Bearbeitung, einem Laden oder einer neuen Arbeitsmappe.                                                                                              |
| `(workbookError)`       | `workbook-error`       | `Error`                                         | Ein Laden, Abrufen, Speichern oder ein Befehl ist fehlgeschlagen.                                                                                               |
| `(error)`               | `workbook-error`       | `Error`                                         | Der Standardname für denselben Callback: derselbe `Error`, einmal pro Fehler.                                                                                   |
| `(workbookWarning)`     | `workbook-warning`     | `string[]`                                      | Inhalt, den der Loader gelesen, aber nicht abbilden konnte.                                                                                                     |
| `(dirtyChange)`         | `dirty-change`         | `boolean`                                       | Ungespeicherte Änderungen haben gewechselt.                                                                                                                     |
| `(readOnlyChange)`      | `readonly-change`      | `boolean`, `{ readOnly, locked, hostReadOnly }` | Spiegelt `hostReadOnly`, nie `readOnly`.                                                                                                                        |
| `(modeChange)`          | `mode-change`          | `'edit' \| 'view'`, `{ mode, locked }`          | Der wirksame Modus hat gewechselt.                                                                                                                              |
| `(zoomChange)`          | `zoom-change`          | Prozentwert, `{ zoom, sheet }`                  | Der Zoom des sichtbaren Blatts hat sich geändert.                                                                                                               |
| `(selectionChange)`     | `selection-change`     | `{ sheet, ref, active }`                        | A1-Text der Auswahl und der aktiven Zelle.                                                                                                                      |
| `(sheetChange)`         | `sheet-change`         | `{ index, name }`                               | Das aktive Blatt hat sich geändert.                                                                                                                             |
| `(fileCommand)`         | `file-command`         | `CustomEvent<FileCommandDetail>`                | Abbrechbar: `preventDefault()` übernimmt den Befehl.                                                                                                            |
| `(ribbonAction)`        | `ribbon-action`        | `{ id }`                                        | Ein Befehl wurde ausgeführt.                                                                                                                                    |
| `(ribbonCustomize)`     | `ribbon-customize`     | `string[]`                                      | Menüband anpassen hat die ausgeblendeten Befehle geändert.                                                                                                      |
| `(ribbonAddIn)`         | `office-ribbon-add-in` | `{ tab, command }`                              | Ein Befehl einer Host-Registerkarte wurde gewählt.                                                                                                              |
| `(collaborationChange)` | `collaboration-change` | `XlsxCollaborationState`                        | Freigabe, Verbindung oder Personen haben sich geändert.                                                                                                         |
| `(liveStatus)`          | `live-status`          | `LiveStatus`                                    | Live-Änderungen (Automatisches Speichern): Der Zustand hat sich geändert, etwa gespeichert, wird gespeichert, wartet auf eine gesperrte Datei oder in Konflikt. |

`(readOnlyChange)` ergänzt `[readOnly]` zu `[(readOnly)]`: Er trägt den eigenen Schalter des Hosts und feuert nur, wenn sich dieser vom Input unterscheidet, sodass eine Sperre durch die Rolle `viewer` nie zurückgeschrieben wird. `(fileCommand)` gibt das abbrechbare Ereignis selbst aus. `(workbookLoad)` ist der Callback `onLoad` der übrigen Bindings: `load` ist in dieser Klasse eine Methode des Handles.

## Handle {#handle}

Die Komponenteninstanz ist das Handle: Holen Sie es sich über `viewChild` (oder eine Template-Referenz) und rufen Sie seine Mitglieder auf. `element` ist vor der Initialisierung der View `undefined`; Methoden lösen bis dahin `Editor is not mounted` aus.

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
| `state`                     | Ein Signal des Zustands des Editors (siehe [Reaktiver Zustand](#reactive-state)); `null` vor der Initialisierung der View.                                   |

## Reaktiver Zustand {#reactive-state}

Beide Komponenten stellen den Zustand des Editors als Signal bereit, `state()`:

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

### Signal-Komponente {#signal-component}

`SpreadsheetEditorSignalsComponent` (`<spreadsheet-editor-signals>`) ist derselbe Editor, geschrieben mit Signalen: Jeder Input ist ein `input()`, `readOnly` ist ein `model()` (damit `[(readOnly)]` funktioniert), jeder Output ist ein `output()`, und das Handle ist sein Feld `handle` statt Methoden auf der Klasse. Seine Outputs sind die in der Tabelle oben, mit einer Ausnahme: `onLoad` heißt `(load)` (auf dieser Klasse gibt es keine Methode `load`, mit der es kollidieren könnte). `SpreadsheetEditorComponent` bleibt unverändert, sodass bestehende Templates weiter funktionieren; wählen Sie eine der beiden Varianten.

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

Stellen Sie `ViewerBuildingBlocks` (auch als `SpreadsheetBuildingBlocks` exportiert) pro Host bereit und injizieren Sie es. `options` ist ein beschreibbares Signal; `toolbarProps`, `loading`, `error`, `mode`, `dirty`, `selection`, `collaboration`, `editError` und `availability` sind berechnete Signale; `handle` ist das übliche Handle. `<spreadsheet-canvas>`, `<spreadsheet-toolbar>`, `<spreadsheet-formula-bar>` und `<spreadsheet-sheet-tabs>` erhalten `[toolbarProps]`. Siehe [Bausteine](/de/building-blocks#angular).

## Aufräumen

`ngOnDestroy` entfernt das Element und seine Listener und verlässt einen freigegebenen Raum; der Dienst für die Bausteine folgt dem `DestroyRef` seines Injectors.

## Zusammenarbeit

Setzen Sie den Input `collaboration` auf einen Raum (`roomId`, `serverUrl` oder `provider`, `user`); ein neues Objekt tritt erneut bei, und `null` verlässt den Raum. `(collaborationChange)` meldet `{ active, roomId, status, synced, people }`. Eine Rolle `viewer` macht den Editor schreibgeschützt: `(modeChange)` meldet `'view'` mit `locked: true`, und der Schreibschutz-Callback lässt `hostReadOnly` unverändert, sodass ein gesteuertes übergeordnetes Element die Sperre nie speichert. Das Entfernen verlässt den Raum. Siehe [Zusammenarbeit](/de/collaboration).

## Hooks, Standardwerte und Assistent

Importieren Sie die Injection-Helfer und den Provider aus dem Paket und rufen Sie sie in einem Injection-Kontext auf, etwa in einem Feldinitialisierer. `injectExcelCollaboration(editor)` gibt `{ state, join, leave, reconnect }` zurück, wobei `state` ein Signal ist. `injectExcelAssistant(editor, options)` stellt die Arbeitsmappen-Werkzeuge Ihrem eigenen Modell bereit. `provideOfficeDefaults(source)` in `providers` setzt `theme`, `themeColors` und `locale`, und `injectOfficeDefaults()` liest sie. Beide Helfer funktionieren mit `SpreadsheetEditorComponent` und `SpreadsheetEditorSignalsComponent`.

```ts
import { viewChild } from '@angular/core';
import { injectExcelCollaboration, SpreadsheetEditorComponent } from 'xlsx-angular-viewer';

export class BudgetComponent {
	private readonly editor = viewChild(SpreadsheetEditorComponent);
	readonly sharing = injectExcelCollaboration(this.editor); // sharing.state().active, sharing.join({ roomId })
}
```

Die Regeln, die Felder des Zustands und die Grenzen stehen auf [Zusammenarbeit, Standardwerte und Assistent](/de/host-features).

## Themes

`theme` (`'light'`, `'dark'` oder `'auto'`) und `themeColors` (Überschreibungen von Token, angewendet als benutzerdefinierte Eigenschaften `--xve-*`) sind Inputs; der Editor übernimmt außerdem das `data-office-theme` und die Token `--office-*` des Hosts. Eine Änderung von beidem behält die geöffnete Arbeitsmappe, die Auswahl und den Rückgängig-Verlauf. Siehe [Themes](/de/theming).

Siehe den [vollständigen Binding-Vertrag](/de/bindings), die [Element-API](/de/api) oder [probieren Sie die Angular-Demo aus](/demo-angular/).
