# Svelte 5

`visio-svelte-viewer` stellt den gemeinsamen `<visio-viewer>` als native Svelte-5-Komponente bereit, mit Props, exportierten Methoden und einem Zustandsspeicher.

## Installation {#install}

```bash
npm install visio-svelte-viewer svelte
```

## Verwendung {#usage}

```svelte
<script lang="ts">
	import VisioViewer from 'visio-svelte-viewer';
	let viewer = $state<VisioViewer>();
	let dirty = $state(false);
	let page = $state(1);
	// Der Zustandsspeicher; der Rückgabewert des Effekts meldet das Abonnement ab.
	$effect(() => viewer?.getState().subscribe((state) => (page = (state?.pageIndex ?? 0) + 1)));

	async function open(event: Event) {
		const file = (event.currentTarget as HTMLInputElement).files?.[0];
		if (file) await viewer?.load(file);
	}
</script>

<input type="file" accept=".vsdx,.vsd" onchange={open} />
<span>Page {page}{dirty ? ' (unsaved)' : ''}</span>
<VisioViewer
	bind:this={viewer}
	theme="auto"
	style="height: 600px"
	events={{
		'dirty-change': (value) => (dirty = value),
		'mode-change': (mode) => console.log('now', mode),
		'document-error': console.error,
	}}
/>
```

`class`, `style` und `aria-label` gehen an den Host, der eine Höhe braucht. Verwenden Sie `$state.raw` für große, unveränderliche Dokumente.

## Props {#props}

| Prop            | Typ                                 | Wirkung                                                                                                                                                                                    |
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
| `class`         | `string`                            | Klasse des Host-Elements.                                                                                                                                                                  |
| `style`         | `string`                            | Stil des Host-Elements; er braucht eine Höhe.                                                                                                                                              |
| `aria-label`    | `string`                            | Barrierefreier Name des Hosts.                                                                                                                                                             |

## Ereignisse {#events}

Ereignisse kommen über die Prop `events` an, nach Ereignisname geordnet. Geben Sie aus `file-command` `false` zurück, um den Befehl abzubrechen.

| Ereignis               | Nutzlast                                                                                                                                                                       |
| ---------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| `document-load`        | Das geladene `VisioDocument`.                                                                                                                                                  |
| `document-change`      | `{ document, dirty, kind }`, wobei `kind` `edit`, `undo`, `redo`, `remote` oder `save` ist.                                                                                    |
| `document-error`       | Ein `Error`, dessen Meldung in der Sprache des Viewers vorliegt.                                                                                                               |
| `dirty-change`         | `true`, wenn ungespeicherte Änderungen entstehen, `false`, sobald gespeichert wurde (oder bis zum gespeicherten Stand zurückgenommen wurde). Einmal pro Übergang.              |
| `mode-change`          | `'edit'` oder `'view'`: Die Zeichnung ist bearbeitbar oder schreibgeschützt geworden (Berechtigung, eine Rolle `viewer`, eine schreibgeschützte Datei, eine ältere Zeichnung). |
| `page-change`          | Der neue Seitenindex.                                                                                                                                                          |
| `zoom-change`          | Der neue Zoom, einmal pro Zoomgeste.                                                                                                                                           |
| `shape-select`         | Die primäre ausgewählte Form oder `null`.                                                                                                                                      |
| `selection-change`     | Jede ausgewählte Form, in Reihenfolge.                                                                                                                                         |
| `office-ribbon-add-in` | Ein Befehl einer Ihrer `ribbonAddIns`-Registerkarten wurde gewählt.                                                                                                            |
| `collaboration-change` | Die Freigabe wurde gestartet oder beendet, oder ihr Status, ihre Synchronisierung oder ihre Teilnehmer haben sich geändert.                                                    |
| `live-status`          | Was das automatische Speichern mit einer Zeichnung tut, deren Speicher Live-Änderungen anbietet.                                                                               |
| `file-command`         | Neu, Öffnen, Speichern oder Freigeben steht bevor; über `events` abbrechbar.                                                                                                   |

## Lebenszyklus-Callbacks {#lifecycle-callbacks}

Die Standard-Lebenszyklus-Callbacks, die jedes OOXML-Viewer-Binding unter denselben Namen anbietet (Word, Excel, PowerPoint und Visio). Jeder wird einmal pro Ereignis aufgerufen, nach dem passenden Callback aus `events`, und nie an das Element weitergeleitet.

| Callback            | Aufgerufen mit                                                   |
| ------------------- | ---------------------------------------------------------------- |
| `onReady`           | Dem Handle, einmal pro Mount, sobald seine Member funktionieren. |
| `onLoad`            | Dem geladenen `VisioDocument` (`document-load`).                 |
| `onError`           | Einem `Error` (`document-error`).                                |
| `onDirtyChange`     | `true` oder `false` (`dirty-change`).                            |
| `onModeChange`      | `'edit'` oder `'view'` (`mode-change`).                          |
| `onZoomChange`      | Dem neuen Zoom (`zoom-change`).                                  |
| `onSelectionChange` | Jeder ausgewählten Form (`selection-change`).                    |

```svelte
<VisioViewer onReady={(handle) => handle.fit()} onDirtyChange={(value) => (dirty = value)} />
```

## Imperatives Handle {#imperative-handle}

`bind:this` liefert die Komponente, die jeden Member des folgenden Handles exportiert, dazu `getHandle()` (das vollständige `ViewerHandle` einschließlich `element` und `controller`) und `getState()`. Aufrufe werfen einen Fehler (oder weisen zurück), bevor gemountet wird und nachdem ausgehängt wurde.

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

Mit Runes liefert `useVisioViewerState(() => viewer)` aus `visio-svelte-viewer/runes` ein Objekt, dessen `current` der Zustand des Controllers ist (Seite, Zoom, Auswahl, Suche, Bearbeitungs- und Rückgängig-Zustand). Er ist `null`, bis der Viewer gemountet ist, und nach dem Aushängen. Rufen Sie ihn während der Initialisierung der Komponente auf; er folgt dem gebundenen Viewer. Er ist ein eigener Subpfad, weil nur der Svelte-Compiler ihn ausführen kann (die Export-Bedingung `svelte`).

```svelte
<script lang="ts">
	import { VisioViewer } from 'visio-svelte-viewer';
	import { useVisioViewerState } from 'visio-svelte-viewer/runes';
	let viewer = $state<ReturnType<typeof VisioViewer>>();
	const viewerState = useVisioViewerState(() => viewer);
</script>

<VisioViewer bind:this={viewer} />
<p>Page {(viewerState.current?.pageIndex ?? 0) + 1}</p>
```

Nennen Sie das Ergebnis nicht `state`: Svelte würde `$state` dann als diesen Speicher statt als Rune lesen. `viewer.getState()` liefert weiterhin denselben Zustand als lesbaren Speicher (`$store` im Markup, `get()` im Code); er ist vor dem Mounten und nach dem Aushängen `null`, und Abonnenten, die vor dem Mounten angelegt wurden, erhalten weiterhin Aktualisierungen.

## Bausteine {#building-blocks}

`createViewerBuildingBlocks(options)` (rufen Sie es während der Initialisierung der Komponente auf; übergeben Sie einen Wert oder einen lesbaren Speicher) liefert den Controller, die Speicher `state`, `toolbarProps`, `loading`, `error`, `mode` und `shapesProps` sowie `canvasProps`, `inspectorProps`, `markClean()`, `commitTextEdit()` und `update(options)`. Die Komponenten sind `DiagramCanvas`, `Toolbar`, `PageNavigation`, `Inspector` und `ShapesPane`.

`toolbarProps` enthält die Seitenliste, Zoom, Auswahl, Suche, die lokalisierten `labels`, die Flags `can...`, jeden Aktions-Callback und `actions`, also die Verfügbarkeit jeder Aktion mit einem Fehlercode (`not-ready`, `read-only`, `no-selection` und so weiter; siehe [Verfügbarkeit von Aktionen](/de/building-blocks#action-availability)). Die Bausteine sind schreibgeschützt, bis Sie `canEdit: true` übergeben. `onDirtyChange` und `onModeChange` werden einmal pro Übergang ausgelöst, und `markClean()` bestätigt ein Speichern.

## Aufräumen {#cleanup}

Das Aushängen zerstört den Viewer und setzt den Zustandsspeicher auf `null`; die Bausteine zerstören ihren Controller in `onDestroy`.

## Zusammenarbeit {#collaboration}

Setzen Sie die Prop `collaboration`, um die geöffnete Zeichnung in einem Raum zu teilen; `null` beendet die Freigabe. Der Freigabestatus kommt als Ereignis `collaboration-change` an, und das `element` des Handles hat `collaborationState`, `reconnectCollaboration()` und `stopCollaboration()`. Siehe [Zusammenarbeit](/de/collaboration).

## Design {#theming}

`theme` wählt helles oder dunkles Design nur für diesen Viewer, und `themeColors` überschreibt seine Farben `--vv-*`; keines von beiden lädt die Zeichnung neu oder ändert ihre Farben. Ohne sie folgt der Viewer den gemeinsamen Tokens `--office-*` der Seite (und `data-office-theme` am Dokumentstamm). Siehe [Design](/de/theming).

## Zusammenarbeit, Standardwerte und Assistent {#collaboration-defaults-and-the-assistant}

Der Haupteintrag exportiert `setOfficeDefaults(source)` und `getOfficeDefaults()`. Der Eintrag `visio-svelte-viewer/runes` exportiert `useVisioCollaboration(viewer)` und `useVisioAssistant(viewer, options)`. Übergeben Sie einen Getter für die gebundene Komponente, etwa `() => viewer`. Die Hooks liefern einen reaktiven `state` mit den Befehlen. Der Assistent stellt keine Netzwerkanfrage, und das Paket enthält kein Chatfenster.

```svelte
<script lang="ts">
	import VisioViewer from 'visio-svelte-viewer';
	import { useVisioCollaboration } from 'visio-svelte-viewer/runes';

	let viewer = $state<VisioViewer>();
	const sharing = useVisioCollaboration(() => viewer);
</script>

<button onclick={() => sharing.join({ roomId: 'plan' })}>Freigeben ({sharing.state.status})</button>
<VisioViewer bind:this={viewer} style="height: 600px" />
```

Die Regeln und Grenzen lesen Sie unter [Zusammenarbeit, Standardwerte und Assistent](/de/host-features).

Siehe auch: der [Binding-Vertrag](/de/bindings), die [Viewer-API](/de/api), die [Bausteine](/de/building-blocks). [Die Svelte-5-Demo ausprobieren](/demo-svelte/){target="_self"}.
