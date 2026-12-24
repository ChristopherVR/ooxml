# React

`visio-react-viewer` stellt den gemeinsamen `<visio-viewer>` als native React-Komponente bereit, mit einem imperativen Handle, Hooks und einem Hook für Bausteine für Ihre eigene Oberfläche.

## Installation {#install}

```bash
npm install visio-react-viewer react
```

React 18 oder neuer. Das Paket bündelt das Element, seine Worker und Stile; Sie müssen kein Stylesheet importieren.

## Verwendung {#usage}

```tsx
import { useRef, useState } from 'react';
import { VisioViewer, useVisioViewerState, type ViewerHandle } from 'visio-react-viewer';

export function Diagram() {
	const viewer = useRef<ViewerHandle>(null);
	const state = useVisioViewerState(viewer);
	const [dirty, setDirty] = useState(false);
	return (
		<>
			<input
				type="file"
				accept=".vsdx,.vsd"
				onChange={(event) => {
					const file = event.currentTarget.files?.[0];
					if (file) void viewer.current?.load(file);
				}}
			/>
			<span>
				Page {(state?.pageIndex ?? 0) + 1}
				{dirty ? ' (unsaved)' : ''}
			</span>
			<VisioViewer
				ref={viewer}
				theme="auto"
				style={{ height: 600 }}
				events={{
					'dirty-change': setDirty,
					'mode-change': (mode) => console.log('now', mode),
					'document-error': console.error,
				}}
			/>
		</>
	);
}
```

`<VisioViewer>` ist eine `forwardRef`-Komponente. Geben Sie ihr eine Höhe über `className` oder `style`; `aria-label` geht ebenfalls an den Host. Ausgelassene Props behalten den aktuellen Zustand des Viewers, sodass ein nicht zusammenhängendes Neurendern nie ein Laden oder den Zoom des Benutzers rückgängig macht.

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
| `className`     | `string`                            | Klasse des Host-Elements.                                                                                                                                                                  |
| `style`         | `CSSProperties`                     | Stil des Host-Elements; er braucht eine Höhe.                                                                                                                                              |
| `aria-label`    | `string`                            | Barrierefreier Name des Hosts.                                                                                                                                                             |

## Ereignisse {#events}

Ereignisse kommen über die Prop `events` an, nach Ereignisname geordnet. Geben Sie aus `file-command` `false` zurück, um den Befehl abzubrechen und selbst zu behandeln.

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

```tsx
<VisioViewer
	ref={viewer}
	onReady={(handle) => handle.fit()}
	onDirtyChange={setDirty}
	onModeChange={setMode}
/>
```

## Imperatives Handle {#imperative-handle}

Die `ref` erhält das `ViewerHandle`. Jeder Member wirft einen Fehler (oder weist zurück), bevor der Viewer gemountet ist und nachdem er ausgehängt wurde.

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

`useVisioViewerState(ref)` liefert den Zustand des Controllers (Seite, Zoom, Auswahl, Suche, Bearbeitungs- und Rückgängig-Zustand, `canEdit`, Laden und Fehler) über `useSyncExternalStore`. Er ist `null`, bis der Viewer gemountet ist, folgt einem erneuten Mounten und liefert auf dem Server `null`.

```tsx
const state = useVisioViewerState(viewer);
const canUndo = state?.edit.canUndo ?? false;
```

## Bausteine {#building-blocks}

`useViewerBuildingBlocks(options)` liefert `canvasProps`, `toolbarProps`, `inspectorProps`, `shapesProps`, `loading`, `error`, `mode`, `markClean()` und `commitTextEdit()` für die Komponenten `DiagramCanvas`, `Toolbar`, `PageNavigation`, `Inspector` und `ShapesPane`. Übergeben Sie `handle` (eine Ref), um den Controller zu erhalten.

```tsx
const blocks = useViewerBuildingBlocks({ content, canEdit, onDirtyChange: setDirty });
<DiagramCanvas {...blocks.canvasProps} />;
<Toolbar {...blocks.toolbarProps} include={['history', 'zoom']} />;
```

`toolbarProps` enthält die Seitenliste, Zoom, Auswahl, Suche, die lokalisierten `labels`, die Flags `can...`, jeden Aktions-Callback und `actions`, also die Verfügbarkeit jeder Aktion mit einem Fehlercode (`not-ready`, `read-only`, `no-selection` und so weiter; siehe [Verfügbarkeit von Aktionen](/de/building-blocks#action-availability)). Die Bausteine sind schreibgeschützt, bis Sie `canEdit: true` übergeben. `onDirtyChange` und `onModeChange` werden einmal pro Übergang ausgelöst, und `markClean()` bestätigt ein Speichern.

## Aufräumen {#cleanup}

Das Aushängen der Komponente zerstört den Viewer, seine Worker und Listener; das Handle wirft danach einen Fehler. Ein zurückgehaltener `controller` oder `element` wird mit ihm entsorgt. Der Hook der Bausteine zerstört seinen Controller, wenn die Komponente ausgehängt wird (das doppelte Mounten im StrictMode ist sicher).

## Zusammenarbeit {#collaboration}

Setzen Sie die Prop `collaboration`, um die geöffnete Zeichnung in einem Raum zu teilen; `null` beendet die Freigabe. Der Freigabestatus kommt als Ereignis `collaboration-change` an, und das `element` des Handles hat `collaborationState`, `reconnectCollaboration()` und `stopCollaboration()`. Siehe [Zusammenarbeit](/de/collaboration).

## Design {#theming}

`theme` wählt helles oder dunkles Design nur für diesen Viewer, und `themeColors` überschreibt seine Farben `--vv-*`; keines von beiden lädt die Zeichnung neu oder ändert ihre Farben. Ohne sie folgt der Viewer den gemeinsamen Tokens `--office-*` der Seite (und `data-office-theme` am Dokumentstamm). Siehe [Design](/de/theming).

## Zusammenarbeit, Standardwerte und Assistent {#collaboration-defaults-and-the-assistant}

`visio-react-viewer` exportiert `useVisioCollaboration(ref)`, `useVisioAssistant(ref, options)`, `OfficeDefaultsProvider`, `useOfficeDefaults()` und `useAssistantBridge(bridge)`. Die Hooks nehmen die Referenz des Viewers (nicht `ref.current`) und liefern dessen Zustand mit den Befehlen. Der Assistent stellt keine Netzwerkanfrage, und das Paket enthält kein Chatfenster.

```tsx
import { useRef } from 'react';
import {
	OfficeDefaultsProvider,
	VisioViewer,
	useVisioCollaboration,
	type ViewerHandle,
} from 'visio-react-viewer';

export function Sharing() {
	const ref = useRef<ViewerHandle>(null);
	const sharing = useVisioCollaboration(ref);
	return (
		<OfficeDefaultsProvider locale="de">
			<button onClick={() => void sharing.join({ roomId: 'plan' })}>
				Freigeben ({sharing.status})
			</button>
			<VisioViewer ref={ref} style={{ height: 600 }} />
		</OfficeDefaultsProvider>
	);
}
```

Die Regeln und Grenzen lesen Sie unter [Zusammenarbeit, Standardwerte und Assistent](/de/host-features).

Siehe auch: der [Binding-Vertrag](/de/bindings), die [Viewer-API](/de/api), die [Bausteine](/de/building-blocks). [Die React-Demo ausprobieren](/demo-react/){target="_self"}.
