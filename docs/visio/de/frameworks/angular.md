# Angular

`visio-angular-viewer` stellt den gemeinsamen `<visio-viewer>` als zwei eigenständige Angular-Komponenten bereit. Beide haben dieselben Inputs, Outputs, den schreibgeschützten Signal-Zustand `state` und dieselben Handle-Member an der Instanz:

- `VisioViewerComponent` (Selector `visio-viewer-host`) verwendet Decorators: `@Input()`-Felder, die Sie auch im Code zuweisen können, `EventEmitter`-Outputs, die Sie mit RxJS über `pipe()` verarbeiten können, und `ngOnChanges`.
- `VisioViewerSignalsComponent` (Selector `visio-viewer-signals`) ist mit Signalen geschrieben: Signal-`input()`s (im Code lesen Sie einen Wert, indem Sie ihn aufrufen, etwa `viewer.zoom()`; der Code kann ihn nicht zuweisen) und `output()`s (`subscribe` oder `outputToObservable` für RxJS). Ein einziges `effect()` leitet Änderungen der Inputs weiter.

Template-Bindings (`[zoom]`, `(dirtyChange)`) und `ComponentRef.setInput` funktionieren bei beiden gleich, sodass Sie durch Austausch des Imports und des Selectors wechseln können.

## Installation {#install}

```bash
npm install visio-angular-viewer @angular/core
```

## Verwendung {#usage}

```ts
import { Component, signal, viewChild } from '@angular/core';
import { VisioViewerComponent, type VisioViewerMode } from 'visio-angular-viewer';

@Component({
	selector: 'app-diagram',
	imports: [VisioViewerComponent],
	template: `
		<input type="file" accept=".vsdx,.vsd" (change)="open($event)" />
		<span>Page {{ (viewer().state()?.pageIndex ?? 0) + 1 }}</span>
		<visio-viewer-host
			theme="auto"
			(dirtyChange)="dirty.set($event)"
			(modeChange)="mode.set($event)"
			(documentError)="onError($event)"
		/>
	`,
	styles: ['visio-viewer-host { display: block; height: 600px }'],
})
export class Diagram {
	readonly viewer = viewChild.required(VisioViewerComponent);
	readonly dirty = signal(false);
	readonly mode = signal<VisioViewerMode>('view');
	async open(event: Event) {
		const file = (event.target as HTMLInputElement).files?.[0];
		if (file) await this.viewer().load(file);
	}
	onError(error: Error) {
		console.error(error);
	}
}
```

Der Selector ist `visio-viewer-host` (`visio-viewer-signals` für die Signal-Komponente). Geben Sie ihm `display: block` und eine Höhe. Mit Signalen funktionieren `viewChild.required(VisioViewerSignalsComponent)` und dasselbe Template unverändert.

## Inputs {#inputs}

| Input           | Typ                                 | Wirkung                                                                                                                                                                                    |
| --------------- | ----------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| `document`      | `VisioDocument \| null`             | Eine geparste Zeichnung zur Anzeige, oder `null`, um sie zu leeren. Verwenden Sie `load()` für Bytes, ein `Blob` oder eine `File`.                                                         |
| `pageIndex`     | `number`                            | Die anzuzeigende Seite, nullbasiert.                                                                                                                                                       |
| `zoom`          | `number`                            | Der Zoom, wobei `1` für 100 % steht (10 % bis 800 %).                                                                                                                                      |
| `showToolbar`   | `boolean`                           | Blendet die Multifunktionsleiste ein oder aus.                                                                                                                                             |
| `canEdit`       | `boolean`                           | Bearbeitungsberechtigung. Der Viewer ist bearbeitbar, sofern Sie nicht `false` übergeben.                                                                                                  |
| `readOnly`      | `boolean`                           | `true` macht die Zeichnung schreibgeschützt und hat Vorrang vor `canEdit`; wenn Sie sie weglassen, hebt dies nur diese Einschränkung auf.                                                  |
| `locale`        | `string`                            | Sprache der Oberfläche, etwa `fr` oder `zh-CN`. Ein leerer Wert folgt „Datei > Optionen“, `lang`, der Seite und dem Browser.                                                               |
| `theme`         | `'light' \| 'dark' \| 'auto'`       | Beschränkt das Office-Design auf diesen Viewer; `auto` (der Standard, auch wenn Sie die Prop entfernen) folgt der Seite. Siehe [Design](/de/theming#the-theme-and-themecolors-properties). |
| `themeColors`   | `VisioThemeColors \| null`          | Überschreibungen der Farben `--vv-*`, etwa `{ accent: '#0f6cbd' }`; das Entfernen der Prop hebt sie auf.                                                                                   |
| `ribbonAddIns`  | `RibbonAddInTab[]`                  | Tabs, die Ihre Anwendung nach „Hilfe“ hinzufügt, wie ein Office-Add-in es tut.                                                                                                             |
| `collaboration` | `VisioCollaborationOptions \| null` | Teilt die geöffnete Zeichnung, solange der Wert gesetzt ist, in einem Raum; `null` beendet die Freigabe.                                                                                   |
| `storage`       | `DocumentStorage \| null`           | Vom Host verwaltetes Speichern, Öffnen und automatische Wiederherstellung anstelle von Downloads und IndexedDB.                                                                            |
| `fileProviders` | `CloudFileProvider[]`               | Cloud-Speicherorte für Datei > Öffnen, etwa OneDrive.                                                                                                                                      |
| `customization` | `VisioCustomization \| null`        | Berechtigungen, ausgeblendete Multifunktions-Registerkarten, Seiten des Datei-Reiters des Hosts und Befehle des Kontextmenüs.                                                              |
| `fonts`         | `HostFontsOption`                   | Schriftdateien, die Ihre Anwendung bereitstellt: gezeichnet, gedruckt und in PDF eingebettet.                                                                                              |
| `limits`        | `Partial<VisioPackageLimits>`       | Paketlimits für später geöffnete Zeichnungen; das Entfernen der Prop stellt die Standardwerte wieder her.                                                                                  |
| `events`        | `ViewerCallbacks`                   | Die Callback-Map der Ereignisse, nach Ereignisname geordnet. Geben Sie aus `file-command` `false` zurück, um den Befehl abzubrechen.                                                       |

## Outputs {#outputs}

Jeder Output wird nach dem passenden Callback aus `events` ausgelöst. `fileCommand` meldet nur einen Datei-Befehl: Um ihn abzubrechen, geben Sie `false` aus dem Callback `events['file-command']` zurück.

| Output                | Nutzlast                                                                                                                                                                       |
| --------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| `documentLoad`        | Das geladene `VisioDocument`.                                                                                                                                                  |
| `documentChange`      | `{ document, dirty, kind }`, wobei `kind` `edit`, `undo`, `redo`, `remote` oder `save` ist.                                                                                    |
| `documentError`       | Ein `Error`, dessen Meldung in der Sprache des Viewers vorliegt.                                                                                                               |
| `dirtyChange`         | `true`, wenn ungespeicherte Änderungen entstehen, `false`, sobald gespeichert wurde (oder bis zum gespeicherten Stand zurückgenommen wurde). Einmal pro Übergang.              |
| `modeChange`          | `'edit'` oder `'view'`: Die Zeichnung ist bearbeitbar oder schreibgeschützt geworden (Berechtigung, eine Rolle `viewer`, eine schreibgeschützte Datei, eine ältere Zeichnung). |
| `pageChange`          | Der neue Seitenindex.                                                                                                                                                          |
| `zoomChange`          | Der neue Zoom, einmal pro Zoomgeste.                                                                                                                                           |
| `shapeSelect`         | Die primäre ausgewählte Form oder `null`.                                                                                                                                      |
| `selectionChange`     | Jede ausgewählte Form, in Reihenfolge.                                                                                                                                         |
| `ribbonAddIn`         | Ein Befehl einer Ihrer `ribbonAddIns`-Registerkarten wurde gewählt.                                                                                                            |
| `collaborationChange` | Die Freigabe wurde gestartet oder beendet, oder ihr Status, ihre Synchronisierung oder ihre Teilnehmer haben sich geändert.                                                    |
| `liveStatus`          | Was das automatische Speichern mit einer Zeichnung tut, deren Speicher Live-Änderungen anbietet.                                                                               |
| `fileCommand`         | Neu, Öffnen, Speichern oder Freigeben steht bevor; über `events` abbrechbar.                                                                                                   |

## Lebenszyklus-Callbacks {#lifecycle-callbacks}

Die oben genannten Outputs sind die Standard-Lebenszyklus-Callbacks, die jedes OOXML-Viewer-Binding anbietet (`documentLoad`, `documentError`, `dirtyChange`, `modeChange`, `zoomChange`, `selectionChange`), jeweils einmal pro Ereignis ausgelöst. `(ready)` ergänzt den letzten: Es sendet das Handle, sobald die Ansicht initialisiert ist und die Member funktionieren. Das Handle ist das Argument von `onReady` bei Visio (und Word); Excel übergibt sein Editor-Element und Teams das Detail `teams-ready`.

```html
<visio-viewer-host (ready)="$event.fit()" (dirtyChange)="dirty.set($event)" />
```

## Imperatives Handle {#imperative-handle}

Die Handle-Member liegen an der Komponenteninstanz (`viewChild(VisioViewerComponent)` oder der Signal-Komponente), und `viewer.handle` ist dasselbe Handle als ein einziges Objekt. Vor `ngAfterViewInit` und nach `ngOnDestroy` werfen sie einen Fehler (oder weisen zurück).

| Member                                         | Wirkung                                                                                                                                                        |
| ---------------------------------------------- | -------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `element`                                      | Das Element `<visio-viewer>` (nur am Element verfügbare Member wie `googleFonts`, `collaborationState`, `reconnectCollaboration()` und `stopCollaboration()`). |
| `controller`                                   | Der Zustands-Controller: `state`, `subscribe(listener)`, `markClean()`, `commitTextEdit()`.                                                                    |
| `load(source, fileName?)`                      | Öffnet eine `File`, ein `Blob`, ein `Uint8Array` oder ein `ArrayBuffer`.                                                                                       |
| `createBlankDrawing(options?)`                 | Beginnt eine leere Zeichnung.                                                                                                                                  |
| `openCloudFile(file)`                          | Öffnet eine Datei aus einem `CloudFileProvider`, so wie Datei > Öffnen es tut.                                                                                 |
| `applyEdits(edits)`                            | Vom Core geprüfte Änderungen, ein Schritt im Verlauf.                                                                                                          |
| `replacePlainText(pageId, shapeId, text)`      | Ersetzt den Klartext einer Form.                                                                                                                               |
| `selectShapes(shapes)`                         | Wählt Formen über eine auf die Seite bezogene Identität aus.                                                                                                   |
| `selectAll()`                                  | Wählt jede Form der Seite aus.                                                                                                                                 |
| `clearSelection()`                             | Hebt die Auswahl auf.                                                                                                                                          |
| `duplicateSelection()`                         | Dupliziert die Auswahl.                                                                                                                                        |
| `copySelection()`                              | Kopiert die Auswahl (benötigt eine Benutzergeste).                                                                                                             |
| `cutSelection()`                               | Schneidet die Auswahl aus (benötigt eine Benutzergeste).                                                                                                       |
| `pasteSelection()`                             | Fügt Formen ein (benötigt eine Benutzergeste).                                                                                                                 |
| `undo()`                                       | Macht einen Schritt rückgängig.                                                                                                                                |
| `redo()`                                       | Stellt einen Schritt wieder her.                                                                                                                               |
| `cancelEdit()`                                 | Bricht eine laufende Bearbeitung ab.                                                                                                                           |
| `exportVsdx()`                                 | Liefert `{ bytes, dirty, diagnostics }`; ändert nie `dirty`.                                                                                                   |
| `saveDrawing()`                                | Wie `exportVsdx()`, schreibt zusätzlich ausstehende Änderungen am VBA-Projekt.                                                                                 |
| `fit()`                                        | Passt die Seite an das Fenster an.                                                                                                                             |
| `setLayerVisibility(pageId, layerId, visible)` | Blendet eine Ebene nur in dieser Ansicht ein oder aus.                                                                                                         |
| `resetLayerVisibility(pageId?)`                | Stellt die gespeicherte Sichtbarkeit der Ebenen wieder her.                                                                                                    |
| `exportSvg(options?)`                          | Statisches SVG der aktuellen Seite.                                                                                                                            |
| `createPrintSnapshot(options?)`                | Eingefrorene, druckfertige Seiten.                                                                                                                             |

## Reaktiver Zustand {#reactive-state}

`viewer.state` ist ein schreibgeschütztes Signal des Zustands des Controllers (Seite, Zoom, Auswahl, Suche, Bearbeitungs- und Rückgängig-Zustand). Es ist `null`, bis die Ansicht initialisiert ist, und wieder nach dem Zerstören.

```ts
readonly canUndo = computed(() => this.viewer().state()?.edit.canUndo ?? false);
```

## Bausteine {#building-blocks}

Stellen Sie `ViewerBuildingBlocks` am Editor-Host bereit und verwenden Sie `DiagramCanvasComponent`, `ToolbarComponent`, `PageNavigationComponent`, `InspectorComponent` und `ShapesPaneComponent`, oder umschließen Sie sie mit `<visio-building-blocks>` (`ViewerBuildingBlocksComponent`, mit den Inputs `content`, `canEdit`, `locale` und `onOpen...` und den Outputs `documentChange`, `dirtyChange`, `modeChange` und `documentError`). `createViewerBuildingBlocks(() => ({ content: bytes(), canEdit: allowed() }))` verbindet Signale in einem Injektionskontext. Der Dienst stellt die Signale `state`, `toolbarProps`, `loading`, `error` und `mode` bereit.

`toolbarProps` enthält die Seitenliste, Zoom, Auswahl, Suche, die lokalisierten `labels`, die Flags `can...`, jeden Aktions-Callback und `actions`, also die Verfügbarkeit jeder Aktion mit einem Fehlercode (`not-ready`, `read-only`, `no-selection` und so weiter; siehe [Verfügbarkeit von Aktionen](/de/building-blocks#action-availability)). Die Bausteine sind schreibgeschützt, bis Sie `canEdit: true` übergeben. `onDirtyChange` und `onModeChange` werden einmal pro Übergang ausgelöst, und `markClean()` bestätigt ein Speichern.

## Aufräumen {#cleanup}

`ngOnDestroy` zerstört den Viewer und setzt `state` auf `null`. Der Dienst der Bausteine wird mit dem Injector zerstört, der ihn bereitstellt; stellen Sie ihn deshalb pro Editor-Host bereit.

## Zusammenarbeit {#collaboration}

Setzen Sie die Eingabe `collaboration`, um die geöffnete Zeichnung in einem Raum zu teilen; `null` beendet die Freigabe. Der Freigabestatus kommt als Ereignis `collaboration-change` an, und das `element` des Handles hat `collaborationState`, `reconnectCollaboration()` und `stopCollaboration()`. Siehe [Zusammenarbeit](/de/collaboration).

## Design {#theming}

`theme` wählt helles oder dunkles Design nur für diesen Viewer, und `themeColors` überschreibt seine Farben `--vv-*`; keines von beiden lädt die Zeichnung neu oder ändert ihre Farben. Ohne sie folgt der Viewer den gemeinsamen Tokens `--office-*` der Seite (und `data-office-theme` am Dokumentstamm). Siehe [Design](/de/theming).

## Zusammenarbeit, Standardwerte und Assistent {#collaboration-defaults-and-the-assistant}

`visio-angular-viewer` exportiert `injectVisioCollaboration(viewer)`, `injectVisioAssistant(viewer, options)`, `provideOfficeDefaults(source)` und `injectOfficeDefaults()`. Rufen Sie die inject-Funktionen in einem Injektionskontext auf, etwa in einem Feldinitialisierer. Sie nehmen eine Funktion, die den Viewer liefert (etwa ein `viewChild`-Signal), und geben ein `state`-Signal mit den Befehlen zurück. Der Assistent stellt keine Netzwerkanfrage, und das Paket enthält kein Chatfenster.

```ts
import { Component, viewChild } from '@angular/core';
import { VisioViewerComponent, injectVisioCollaboration } from 'visio-angular-viewer';

@Component({
	selector: 'app-sharing',
	imports: [VisioViewerComponent],
	template: `
		<button (click)="sharing.join({ roomId: 'plan' })">
			Freigeben ({{ sharing.state().status }})
		</button>
		<visio-viewer-host style="display: block; height: 600px" />
	`,
})
export class SharingComponent {
	readonly viewer = viewChild.required(VisioViewerComponent);
	readonly sharing = injectVisioCollaboration(this.viewer);
}
```

Die Regeln und Grenzen lesen Sie unter [Zusammenarbeit, Standardwerte und Assistent](/de/host-features).

Siehe auch: der [Binding-Vertrag](/de/bindings), die [Viewer-API](/de/api), die [Bausteine](/de/building-blocks). [Die Angular-Demo ausprobieren](/demo-angular/){target="_self"}.
