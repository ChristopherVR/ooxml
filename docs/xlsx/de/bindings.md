# Framework-Bindings

Alle Bindings binden `<xlsx-editor>` über dieselbe Funktion `mountEditor` in `packages/bindings/src/index.ts` ein, sodass jedes Framework dieselbe Semantik erhält.

Alle Bindings, einschließlich `mountEditorSurface`, akzeptieren `limits?: XlsxLoadLimits`. Zum Beispiel erhöht `limits: { maxInputBytes: 100 * 1024 * 1024 }` die Eingabegröße für XLSX-Pakete von 50 MiB auf 100 MiB. Nicht angegebene Felder behalten ihre Standardwerte. Änderungen gelten für nachfolgende Ladevorgänge, einschließlich `bytes`, `src`, `load(bytes)` und Datei > Öffnen. Setzen Sie `<xlsx-editor>.limits`, wenn Sie das Element direkt verwenden.

## Props {#props}

| Prop              | Typ                           | Standard     | Hinweise                                                                                                                                                                                                                                                                                                                                 |
| ----------------- | ----------------------------- | ------------ | ---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `workbook`        | `Workbook`                    | keiner       | Wird angezeigt, wenn ein **neues Objekt** übergeben wird. Die Arbeitsmappe, die der Editor ausgibt, wird nie zurückgeschrieben (keine Schleife).                                                                                                                                                                                         |
| `bytes`           | `Uint8Array \| ArrayBuffer`   | keiner       | Dateibytes; wird neu geladen, sobald ein neues Array übergeben wird.                                                                                                                                                                                                                                                                     |
| `src`             | `string`                      | keiner       | URL, die geladen wird, sobald sich die Zeichenkette ändert; der Dateiname ist standardmäßig das letzte Segment der URL.                                                                                                                                                                                                                  |
| `fileName`        | `string`                      | `Book1.xlsx` | Wird nur weitergegeben, wenn das übergeordnete Element ihn ändert, damit Datei > Öffnen im Editor die Arbeitsmappe umbenennen kann.                                                                                                                                                                                                      |
| `readOnly`        | `boolean`                     | `false`      |                                                                                                                                                                                                                                                                                                                                          |
| `locale`          | `string`                      | `en`         | `en`, `fr`, `de`, `es`, `zh-CN`, `ja`, `ko` oder ein Tag, das auf eine dieser Sprachen abgebildet wird (`de-DE`).                                                                                                                                                                                                                        |
| `theme`           | `'light' \| 'dark' \| 'auto'` | `auto`       | `auto` folgt dem Betriebssystem.                                                                                                                                                                                                                                                                                                         |
| `authorName`      | `string`                      | `Author`     | Wird bei neuen Kommentaren erfasst.                                                                                                                                                                                                                                                                                                      |
| `validateReplace` | `boolean`                     | `false`      | Prüft jeden Ersatzwert in Ersetzen und Alle ersetzen gegen die Datenüberprüfung der Zelle und lässt abgelehnte Zellen unverändert. Excel tut das nicht.                                                                                                                                                                                  |
| `showToolbar`     | `boolean`                     | `true`       | Das Menüband.                                                                                                                                                                                                                                                                                                                            |
| `showFormulaBar`  | `boolean`                     | `true`       | Das Namensfeld und die Bearbeitungsleiste.                                                                                                                                                                                                                                                                                               |
| `hiddenActions`   | `string[]`                    | `[]`         | Menübandsteuerelemente, Elemente der Titelleiste und Einträge des Kontextmenüs, die über ihre stabile ID ausgeblendet werden. `file.encrypt` entfernt die Karte „Arbeitsmappe schützen“ unter Datei > Informationen und ihren Befehl „Arbeitsmappe verschlüsseln“ in Tell me (eine schreibgeschützte Arbeitsmappe bietet beides nie an). |
| `ribbonAddIns`    | `RibbonAddInTab[]`            | keiner       | Registerkarten, die der Host nach den integrierten hinzufügt; siehe [Add-in-Registerkarten für das Menüband](#ribbon-add-in-tabs).                                                                                                                                                                                                       |
| `themeColors`     | `Partial<Record<...>>`        | `{}`         | Überschreibungen von Token, siehe [Themes](/de/theming).                                                                                                                                                                                                                                                                                 |
| `collaboration`   | `XlsxCollaborationOptions`    | keiner       | Teilt die geöffnete Arbeitsmappe in einem Raum, solange der Wert gesetzt ist; ein neues Objekt tritt erneut bei, `null` verlässt den Raum. Siehe [Zusammenarbeit](/de/collaboration).                                                                                                                                                    |
| `storage`         | `DocumentStorage`             | keiner       | Vom Host verwalteter Speicher: Speichern und Speichern unter gehen an `storage.save()`, Datei > Öffnen an `storage.open()`, sofern vorhanden.                                                                                                                                                                                            |
| `fileProviders`   | `CloudFileProvider[]`         | keiner       | Cloud-Speicherorte, die Datei > Öffnen neben „Dieses Gerät“ anbietet; eine Arbeitsmappe, die von dort geöffnet wurde, wird in diese Datei zurückgespeichert. Halten Sie das Array stabil.                                                                                                                                                |
| `customization`   | `ExcelCustomization`          | keiner       | `capabilities`, `ribbon.hiddenTabs`, `backstage.extraPages` und `contextMenu.extraCommands`; halten Sie das Objekt stabil (`null` stellt die Standardwerte wieder her).                                                                                                                                                                  |
| `imageProvider`   | `ImageProvider`               | keiner       | Opt-in des Hosts für `IMAGE`-Formeln. Ohne ihn liefert die Funktion `#NAME?`.                                                                                                                                                                                                                                                            |
| `googleFonts`     | `false \| { baseUrl }`        | Trust Center | Webfont-Ersatz für Schriften, die der Leser weder installiert noch eingebettet hat. Ohne Angabe gilt die Wahl im Trust Center (standardmäßig aus).                                                                                                                                                                                       |
| `fonts`           | `HostFont[]`                  | keiner       | Schriftdateien, die der Host liefert (Bytes, `FontFace`-Objekte oder `{ family, src }`-URLs), vor dem Layout einer Arbeitsmappe registriert und beim Drucken verwendet.                                                                                                                                                                  |

## Callbacks und Ereignisse {#callbacks-and-events}

| Callback (React, Solid, Vanilla) | Vue-Ereignis           | Angular-Ausgabe       | Svelte-Prop             | Nutzlast                                         |
| -------------------------------- | ---------------------- | --------------------- | ----------------------- | ------------------------------------------------ |
| `onWorkbookChange`               | `workbook-change`      | `workbookChange`      | `onworkbookchange`      | `Workbook`                                       |
| `onLoad`                         | `workbook-load`        | `workbookLoad`        | `onload`                | `{ workbook, fileName, sheetCount }`             |
| `onWorkbookError`                | `workbook-error`       | `workbookError`       | `onworkbookerror`       | `Error`                                          |
| `onSelectionChange`              | `selection-change`     | `selectionChange`     | `onselectionchange`     | `{ sheet, ref, active }`                         |
| `onDirtyChange`                  | `dirty-change`         | `dirtyChange`         | `ondirtychange`         | `boolean`                                        |
| `onReadOnlyChange`               | `readonly-change`      | `readOnlyChange`      | `onreadonlychange`      | `boolean`                                        |
| `onModeChange`                   | `mode-change`          | `modeChange`          | `onmodechange`          | `'edit' \| 'view'`, dann `{ mode, locked }`      |
| `onZoomChange`                   | `zoom-change`          | `zoomChange`          | `onzoomchange`          | Prozentwert, dann `{ zoom, sheet }`              |
| `onFileCommand`                  | `file-command`         | `fileCommand`         | `onfilecommand`         | `CustomEvent<FileCommandDetail>`, abbrechbar     |
| `onWorkbookWarning`              | `workbook-warning`     | `workbookWarning`     | `onworkbookwarning`     | `string[]`                                       |
| `onRibbonAction`                 | `ribbon-action`        | `ribbonAction`        | `onribbonaction`        | `{ id }`                                         |
| `onRibbonCustomize`              | `ribbon-customize`     | `ribbonCustomize`     | `onribboncustomize`     | `string[]` (ausgeblendete Aktionen)              |
| `onSheetChange`                  | `sheet-change`         | `sheetChange`         | `onsheetchange`         | `{ index, name }`                                |
| `onRibbonAddIn`                  | `office-ribbon-add-in` | `ribbonAddIn`         | `onribbonaddin`         | `{ tab, command }`                               |
| `onCollaborationChange`          | `collaboration-change` | `collaborationChange` | `oncollaborationchange` | `XlsxCollaborationState`                         |
| `onLiveStatus`                   | `live-status`          | `liveStatus`          | `onlivestatus`          | `LiveStatus`                                     |
| `onError`                        | `error`                | `error`               | `onerror`               | `Error` (der Standardname für `onWorkbookError`) |
| `onReady`                        | `ready`                | `ready`               | `onready`               | das Element `<xlsx-editor>`                      |

`onReady` wird einmal ausgelöst, sobald das Element erzeugt und angehängt ist. `onLoad` wird jedes Mal ausgelöst, wenn eine Datei fertig geöffnet ist (`bytes`, `src`, `load()`, `openCloudFile()` oder Datei > Öffnen), nachdem das Laden abgeschlossen ist. Damit ist es der richtige Ort, um die Arbeitsmappe zu lesen oder eine Auswahl wiederherzustellen. `onModeChange` meldet den wirksamen Modus (eine Rolle `viewer` oder `capabilities.edit` kann `view` erzwingen), während `onReadOnlyChange` außerdem den eigenen Schalter des Hosts für eine gesteuerte `readOnly`-Prop meldet.

Ladefehler (beschädigte, verschlüsselte oder nicht unterstützte Dateien) erreichen `onWorkbookError` und dessen Standardalias `onError` (jeweils einmal pro Fehler aufgerufen); ein fehlgeschlagener `src`-Abruf ebenso. Ein `src`-Abruf, der noch läuft, wird verworfen, sobald neue `bytes` oder eine neue `workbook` ankommen oder `src` geleert oder geändert wird.

`onFileCommand` erhält das abbrechbare Ereignis `file-command` selbst und nicht dessen Detail: Rufen Sie `event.preventDefault()` auf, um einen Befehl aus dem Menü Datei (Neu, Öffnen, Speichern, Speichern unter, Exportieren, CSV exportieren, Drucken, Freigeben) zu übernehmen, und lesen Sie `event.detail.command`, um festzustellen, welcher Befehl es ist. Vue, Angular und Svelte geben dasselbe Ereignisobjekt aus bzw. übergeben es an den Callback. Jeder andere Callback erhält seine Nutzlast direkt. Siehe [Element-API](/de/api).

Jede Prop wird nur weitergegeben, wenn sich ihr Wert ändert (`hiddenActions` und `themeColors` werden nach Wert verglichen). So macht ein erneutes Rendern des übergeordneten Elements nie rückgängig, was der Nutzer im Editor geändert hat: Bearbeiten / Anzeigen, Datei > Optionen für Design oder Sprache oder Menüband anpassen. Ein kontrolliertes übergeordnetes Element hält seinen Zustand über `onReadOnlyChange` und `onRibbonCustomize` synchron (in Angular über `[(readOnly)]`).

## Add-in-Registerkarten für das Menüband {#ribbon-add-in-tabs}

Ein Host kann, wie ein Office-Add-in, eigene Registerkarten des Menübands nach denen von Excel hinzufügen.
`ribbonAddIns` nimmt einfache Daten entgegen und ist eine Prop jedes Bindings. Ein gewählter Befehl
führt seinen Callback `run` aus und wird über `onRibbonAddIn` (Vue
`office-ribbon-add-in`, Angular `ribbonAddIn`, Svelte `onribbonaddin`) mit
`{ tab, command }` gemeldet.

```tsx
const tabs = [
	{
		id: 'reports',
		label: 'Reports',
		groups: [
			{
				label: 'Export',
				commands: [
					{ id: 'export', label: 'Export', icon: 'save', run: () => exportReport() },
					{ id: 'options', label: 'Options', size: 'small' },
					{ id: 'send', label: 'Send', items: [{ id: 'send-mail', label: 'By mail' }] },
				],
			},
		],
	},
];

<SpreadsheetEditor ribbonAddIns={tabs} onRibbonAddIn={({ tab, command }) => track(tab, command)} />;
```

Befehle mit `size: 'small'` füllen Spalten zu dritt, und `items` erzeugt eine Dropdown-Liste.
Wird ein gleichwertiger Beschreibungseintrag erneut übergeben, wie ein Framework es bei jedem Rendern tut, bleiben die Bereiche erhalten und nur die Callbacks werden ersetzt; lassen Sie die Prop weg, entfernen sich die Registerkarten. Eine Registerkarte darf die ID einer integrierten Registerkarte nicht übernehmen, und ihre Befehle erreichen nie die eigene Befehlsbehandlung des Editors. Derselbe Beschreibungseintrag (`RibbonAddInTab`, aus `ooxml-core/ribbon`, von jedem Framework-Paket erneut exportiert) funktioniert in den Editoren für Word, Excel, PowerPoint und Visio. Der Editor liefert keine Add-in-Registerkarte mit.

## Handle {#handle}

Jeder Adapter stellt dasselbe Handle bereit: React über `ref`, Vue über die Template-Referenz, Angular über die Komponenteninstanz, Solid über `editorRef`, Svelte über die Exporte der Komponente und Vanilla als Rückgabewert von `mountEditor`.

| Member                          | Wirkung                                                                                                                                                          |
| ------------------------------- | ---------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `element`                       | Das eingebundene `<xlsx-editor>`.                                                                                                                                |
| `load(bytes, fileName?)`        | Öffnet `.xlsx`-, `.xlsm`-, `.xls`- oder `.csv`-Bytes; lehnt bei einem Fehler ab.                                                                                 |
| `newWorkbook()`                 | Ersetzt die Arbeitsmappe durch eine leere.                                                                                                                       |
| `save()`                        | Liefert einen `.xlsx`-Blob. Setzt `dirty` nicht zurück.                                                                                                          |
| `saveBytes(format?)`            | Bytes als `'xlsx'` (Standard), `'csv'` (aktives Blatt) oder `'ods'`.                                                                                             |
| `download(fileName?)`           | Speichert, lädt im Browser herunter und markiert die Arbeitsmappe als unverändert.                                                                               |
| `markClean()`                   | Setzt `dirty` zurück, nachdem Sie einen gespeicherten Blob selbst abgelegt haben.                                                                                |
| `select(ref)`, `getSelection()` | Auswahl als A1-Referenz (`'B2:D8'`).                                                                                                                             |
| `setActiveSheet(index)`         | Wechselt das Blatt.                                                                                                                                              |
| `getActiveSheet()`              | Der Index des angezeigten Blatts.                                                                                                                                |
| `undo()`, `redo()`              | Macht die letzte Änderung rückgängig bzw. stellt sie wieder her; bei gemeinsamer Bearbeitung nur die Änderungen dieses Fensters.                                 |
| `canUndo()`, `canRedo()`        | Ob Rückgängig bzw. Wiederherstellen jetzt etwas bewirken würde.                                                                                                  |
| `setLiveEnabled(isEnabled)`     | Schaltet Live-Änderungen für die geöffnete Arbeitsmappe ein oder aus, wie der Schalter Automatisches Speichern. Ohne Wirkung bei einem Speicher ohne `live`.     |
| `getZoom()`, `setZoom(percent)` | Zoom des angezeigten Blatts in Prozent; `setZoom` begrenzt auf 10 bis 400 und ist kein Rückgängig-Schritt.                                                       |
| `getMode()`, `setMode(mode)`    | `'edit'` oder `'view'`. `setMode` setzt den Schreibschutz-Schalter des Hosts und meldet ihn über `onReadOnlyChange`.                                             |
| `share()`                       | Öffnet den Dialog Freigeben. Das Entfernen des Editors verlässt jeden freigegebenen Raum.                                                                        |
| `openCloudFile(file)`           | Öffnet eine Datei aus einem `CloudFileProvider`, so wie Datei > Öffnen > OneDrive es tut: mit ihrem Namen, ihrem Schreibschutz und ihrem Speicher für Speichern. |
| `dirty`                         | Ungespeicherte Änderungen. Svelte-`isDirty()` ist veraltet; lesen Sie `dirty`.                                                                                   |

Der Aufruf einer Handle-Methode, bevor der Editor eingebunden ist, löst `Editor is not mounted` aus. Die Framework-Seiten zeigen das Handle für jedes Framework: [React](/de/frameworks/react#handle), [Vue](/de/frameworks/vue#handle), [Angular](/de/frameworks/angular#handle), [Svelte](/de/frameworks/svelte#handle), [Solid](/de/frameworks/solid#handle), [Vanilla](/de/frameworks/vanilla#handle) und die [Web-Komponente](/de/frameworks/web-component).

## Reaktiver Zustand {#reactive-state}

Jedes Framework liest denselben Snapshot des Editors, `SpreadsheetEditorState`: `dirty`, `readOnly`, `mode`, `zoom`, `activeSheet`, `selection`, `loading`, `canUndo`, `canRedo` und `fileName`. Er ist nur dann ein neues Objekt, wenn sich ein Wert geändert hat, und `null` vor dem Einbinden und nach dem Entfernen.

| Framework      | Zugriff                                                                                        |
| -------------- | ---------------------------------------------------------------------------------------------- |
| React          | `useSpreadsheetEditorState(ref)`                                                               |
| Vue            | `useSpreadsheetEditorState(templateRef)`, ein schreibgeschütztes `shallowRef`                  |
| Angular        | `state()`, ein Signal auf `SpreadsheetEditorComponent` und `SpreadsheetEditorSignalsComponent` |
| Svelte         | `editorState`, ein reaktiver Export der Komponente                                             |
| Solid          | `createSpreadsheetEditorState(handleAccessor)`                                                 |
| Vanilla        | `createSpreadsheetEditorState(binding)`: `current`, `subscribe(run)`, `dispose()`              |
| Web-Komponente | `subscribeEditorState(listener)` und die Eigenschaften des Elements                            |

Angular hat außerdem `SpreadsheetEditorSignalsComponent` (`<spreadsheet-editor-signals>`), das mit Signal-`input()`s, einem `model()` für `[(readOnly)]`, `output()`s und einem Feld `handle` geschrieben ist; siehe die [Angular-Seite](/de/frameworks/angular#signal-component).

## Zusammenarbeit, Standardwerte und Assistent

Jedes Framework-Paket exportiert eine Hilfsfunktion für die Zusammenarbeit, eine Hilfsfunktion für den Assistenten und, für die Standardwerte von Design und Sprache, einen Provider. React: `useExcelCollaboration`, `useExcelAssistant`, `OfficeDefaultsProvider`. Vue: dieselben Namen, dazu `provideOfficeDefaults`. Solid: `createExcelCollaboration`, `createExcelAssistant`, `OfficeDefaultsProvider`. Angular: `injectExcelCollaboration`, `injectExcelAssistant`, `provideOfficeDefaults`. Svelte (`/runtime`): `useExcelCollaboration`, `useExcelAssistant` und `setOfficeDefaults` aus dem Haupteinstieg. Vanilla: `createExcelCollaboration`, `createExcelAssistant`. Die Verwendung, die Regeln und die Grenzen stehen auf [Zusammenarbeit, Standardwerte und Assistent](/de/host-features).

## Serverseitiges Rendern {#server-rendering}

Jedes Paket lässt sich ohne DOM importieren. Die Registrierung (`defineXlsxEditor`) und das Einbinden sind Vorgänge auf dem Client.
