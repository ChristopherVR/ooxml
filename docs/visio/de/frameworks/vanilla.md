# Vanilla JavaScript

`visio-vanilla-viewer` stellt den gemeinsamen `<visio-viewer>` ohne Framework bereit: ein Controller-Objekt mit Handle, Zustand, Ereignissen, Setzern und `destroy()`, sowie Mount-Funktionen für Bausteine, die jeweils eine Abmeldefunktion zurückgeben.

## Installation {#install}

```bash
npm install visio-vanilla-viewer
```

## Verwendung {#usage}

```ts
import { createVisioViewer } from 'visio-vanilla-viewer';

const viewer = createVisioViewer(document.getElementById('diagram')!, {
	theme: 'auto',
	onReady: () => console.log('mounted'),
	onDirtyChange: (dirty) => (saveButton.disabled = !dirty),
	onModeChange: (mode) => console.log('now', mode),
	onError: console.error,
});
fileInput.addEventListener('change', () => {
	const file = fileInput.files?.[0];
	if (file) void viewer.load(file);
});
const stop = viewer.subscribe((state) => (pageLabel.textContent = `Page ${state.pageIndex + 1}`));
// Später:
stop();
viewer.destroy(); // idempotent
```

Das Host-Element braucht eine Höhe. Sie können auch das Element direkt verwenden (`<visio-viewer>`, registriert von `registerVisioViewer()`) oder `mountViewer(host, options)`, das untergeordnete Binding, das sich die Frameworks teilen (nur `update()` und `destroy()`).

## Optionen {#options}

`createVisioViewer(host, options)` nimmt jede der folgenden Eigenschaften, die Ereignis-Map `events` und die benannten Callback-Slots entgegen. `update(patch)` ändert sie später; weggelassene behalten ihren Wert.

| Option          | Typ                                 | Wirkung                                                                                                                                                                                    |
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

| Callback-Slot       | Aufgerufen mit                                                                 |
| ------------------- | ------------------------------------------------------------------------------ |
| `onReady`           | Der Instanz, sobald sie gemountet ist (bevor `createVisioViewer` zurückkehrt). |
| `onLoad`            | Dem geladenen `VisioDocument`.                                                 |
| `onError`           | Einem `Error`.                                                                 |
| `onDirtyChange`     | `true` oder `false`, einmal pro Übergang.                                      |
| `onModeChange`      | `'edit'` oder `'view'`.                                                        |
| `onPageChange`      | Dem Seitenindex.                                                               |
| `onZoomChange`      | Dem Zoom.                                                                      |
| `onSelectionChange` | Den ausgewählten Formen.                                                       |

## Ereignisse {#events}

Jedes Ereignis erreicht in dieser Reihenfolge die Map `events`, den oben genannten Slot und jeden Listener aus `on(name, listener)`. Geben Sie aus `events['file-command']` `false` zurück, um einen Datei-Befehl abzubrechen.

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

## Controller {#controller}

Die Instanz hat jeden Member des Handles, der nach dem Zerstören einen Fehler wirft (oder zurückweist):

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

und diese eigenen:

| Member                                                               | Wirkung                                                                                 |
| -------------------------------------------------------------------- | --------------------------------------------------------------------------------------- |
| `getState()`                                                         | Der Zustand des Controllers, nach dem Zerstören `null`.                                 |
| `subscribe(listener)`                                                | Ruft `listener` sofort und bei jeder Zustandsänderung auf; liefert die Abmeldefunktion. |
| `on(event, listener)`                                                | Hört auf ein Ereignis; liefert die Abmeldefunktion.                                     |
| `update(patch)`                                                      | Ändert Eigenschaften und Callbacks; weggelassene behalten ihren Wert.                   |
| `setTheme(theme, colors?)`                                           | Setzt `theme` und, wenn angegeben, `themeColors`.                                       |
| `setLocale(locale)`, `setEditable(canEdit)`, `setReadOnly(readOnly)` | Kurzformen für `update`.                                                                |
| `destroyed`                                                          | Ob `destroy()` ausgeführt wurde.                                                        |
| `destroy()`                                                          | Hängt den Viewer aus und entfernt jeden Listener; zweimaliger Aufruf ist sicher.        |

## Bausteine {#building-blocks}

`createViewerBuildingBlocks(options)` liefert den Controller, `toolbarProps`, `state`, `loading`, `error`, `mode`, `update(options)`, `subscribe(listener)`, `markClean()`, `commitTextEdit()` sowie Mount-Funktionen, die jeweils ihre Abmeldefunktion zurückgeben: `mountCanvas(host)`, `mountToolbar(host, include?)`, `mountPageNavigation(select)`, `mountInspector(host)` und `mountShapes(host)`. `destroy()` entsorgt alles, was noch gemountet ist.

```ts
const blocks = createViewerBuildingBlocks({ content: bytes, canEdit: true, onDirtyChange });
const disposeCanvas = blocks.mountCanvas(canvasHost);
blocks.mountToolbar(toolbarHost, ['history', 'zoom']);
const paste = blocks.toolbarProps.actions.paste; // { available, reason?, needsHostUi }
```

`toolbarProps` enthält die Seitenliste, Zoom, Auswahl, Suche, die lokalisierten `labels`, die Flags `can...`, jeden Aktions-Callback und `actions`, also die Verfügbarkeit jeder Aktion mit einem Fehlercode (`not-ready`, `read-only`, `no-selection` und so weiter; siehe [Verfügbarkeit von Aktionen](/de/building-blocks#action-availability)). Die Bausteine sind schreibgeschützt, bis Sie `canEdit: true` übergeben. `onDirtyChange` und `onModeChange` werden einmal pro Übergang ausgelöst, und `markClean()` bestätigt ein Speichern.

## Aufräumen {#cleanup}

Rufen Sie `destroy()` am Viewer und an den Bausteinen auf, wenn der Host entfällt; beide sind idempotent. Die Abmeldefunktion jeder Mount-Funktion entfernt nur ihren eigenen Teil.

## Zusammenarbeit {#collaboration}

Setzen Sie die Option `collaboration` (oder `update({ collaboration })`), um die geöffnete Zeichnung in einem Raum zu teilen; `null` beendet die Freigabe. Der Freigabestatus kommt als Ereignis `collaboration-change` an, und das `element` des Handles hat `collaborationState`, `reconnectCollaboration()` und `stopCollaboration()`. Siehe [Zusammenarbeit](/de/collaboration).

## Design {#theming}

`theme` wählt helles oder dunkles Design nur für diesen Viewer, und `themeColors` überschreibt seine Farben `--vv-*`; keines von beiden lädt die Zeichnung neu oder ändert ihre Farben. Ohne sie folgt der Viewer den gemeinsamen Tokens `--office-*` der Seite (und `data-office-theme` am Dokumentstamm). Siehe [Design](/de/theming).

## Zusammenarbeit, Standardwerte und Assistent {#collaboration-defaults-and-the-assistant}

`visio-vanilla-viewer` exportiert `createVisioCollaboration()` und `createVisioAssistant(options?)`. Jede Funktion gibt einen Controller zurück: `follow(target)` nimmt ein Ergebnis von `createVisioViewer` oder ein `<visio-viewer>`-Element, `subscribe` und `getSnapshot` lesen den Zustand, und `release` beendet das Folgen. Hier gibt es keinen Provider für Standardwerte: Setzen Sie `theme`, `themeColors` und `locale` an jedem Viewer. Der Assistent stellt keine Netzwerkanfrage, und das Paket enthält kein Chatfenster.

```js
import { createVisioCollaboration, createVisioViewer } from 'visio-vanilla-viewer';

const viewer = createVisioViewer(document.querySelector('#diagram'));
const sharing = createVisioCollaboration();
sharing.follow(viewer);
sharing.subscribe(() => console.log(sharing.getSnapshot().status));
sharing.join({ roomId: 'plan' });
```

Die Regeln und Grenzen lesen Sie unter [Zusammenarbeit, Standardwerte und Assistent](/de/host-features).

Siehe auch: der [Binding-Vertrag](/de/bindings), die [Viewer-API](/de/api), die [Bausteine](/de/building-blocks). [Die Demo für Vanilla JavaScript ausprobieren](/demo/){target="_self"}.
