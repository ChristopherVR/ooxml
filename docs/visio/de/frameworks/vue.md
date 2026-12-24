# Vue 3

`visio-vue-viewer` stellt den gemeinsamen `<visio-viewer>` als native Vue-3-Komponente bereit, mit Props, Emits, einem freigegebenen Handle und Composables.

## Installation {#install}

```bash
npm install visio-vue-viewer vue
```

## Verwendung {#usage}

```vue
<script setup lang="ts">
import { ref, shallowRef } from 'vue';
import { VisioViewer, useVisioViewerState, type ViewerHandle } from 'visio-vue-viewer';

const viewer = shallowRef<ViewerHandle | null>(null);
const state = useVisioViewerState(viewer);
const dirty = ref(false);
async function open(event: Event) {
	const file = (event.target as HTMLInputElement).files?.[0];
	if (file) await viewer.value?.load(file);
}
</script>

<template>
	<input type="file" accept=".vsdx,.vsd" @change="open" />
	<span>Page {{ (state?.pageIndex ?? 0) + 1 }}{{ dirty ? ' (unsaved)' : '' }}</span>
	<VisioViewer
		ref="viewer"
		theme="auto"
		style="height: 600px"
		@dirty-change="dirty = $event"
		@mode-change="(mode) => console.log('now', mode)"
		@document-error="console.error"
	/>
</template>
```

Die Template-Ref ist das Handle (`expose`). Attribute wie `class` und `style` werden an den Host weitergereicht, der eine Höhe braucht. Verwenden Sie bei großen, unveränderlichen Dokumenten `shallowRef` oder `markRaw`: Ein Dokument in einen neuen reaktiven Proxy einzuwickeln ändert seine Identität und fordert ein Ersetzen an.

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

## Ereignisse {#events}

Jedes Ereignis wird unter seinem Namen in kebab-case ausgesendet (`@dirty-change`), nachdem der passende Callback aus `events` läuft. Um einen Datei-Befehl abzubrechen, geben Sie aus `events['file-command']` `false` zurück; das ausgesendete `file-command` meldet ihn nur.

| Emission                | Nutzlast                                                                                                                                                                       |
| ----------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| `@document-load`        | Das geladene `VisioDocument`.                                                                                                                                                  |
| `@document-change`      | `{ document, dirty, kind }`, wobei `kind` `edit`, `undo`, `redo`, `remote` oder `save` ist.                                                                                    |
| `@document-error`       | Ein `Error`, dessen Meldung in der Sprache des Viewers vorliegt.                                                                                                               |
| `@dirty-change`         | `true`, wenn ungespeicherte Änderungen entstehen, `false`, sobald gespeichert wurde (oder bis zum gespeicherten Stand zurückgenommen wurde). Einmal pro Übergang.              |
| `@mode-change`          | `'edit'` oder `'view'`: Die Zeichnung ist bearbeitbar oder schreibgeschützt geworden (Berechtigung, eine Rolle `viewer`, eine schreibgeschützte Datei, eine ältere Zeichnung). |
| `@page-change`          | Der neue Seitenindex.                                                                                                                                                          |
| `@zoom-change`          | Der neue Zoom, einmal pro Zoomgeste.                                                                                                                                           |
| `@shape-select`         | Die primäre ausgewählte Form oder `null`.                                                                                                                                      |
| `@selection-change`     | Jede ausgewählte Form, in Reihenfolge.                                                                                                                                         |
| `@office-ribbon-add-in` | Ein Befehl einer Ihrer `ribbonAddIns`-Registerkarten wurde gewählt.                                                                                                            |
| `@collaboration-change` | Die Freigabe wurde gestartet oder beendet, oder ihr Status, ihre Synchronisierung oder ihre Teilnehmer haben sich geändert.                                                    |
| `@live-status`          | Was das automatische Speichern mit einer Zeichnung tut, deren Speicher Live-Änderungen anbietet.                                                                               |
| `@file-command`         | Neu, Öffnen, Speichern oder Freigeben steht bevor; über `events` abbrechbar.                                                                                                   |

## Lebenszyklus-Callbacks {#lifecycle-callbacks}

Die Standard-Lebenszyklus-Callbacks, die jedes OOXML-Viewer-Binding anbietet, sind hier Vue-Listener: `@document-load`, `@document-error`, `@dirty-change`, `@mode-change`, `@zoom-change` und `@selection-change` (oben beschrieben; Vue ordnet `onDirtyChange` bereits `@dirty-change` zu, sodass jeder einmal ausgelöst wird), dazu `@ready`, das einmal pro Mount mit dem Handle ausgesendet wird:

```vue
<VisioViewer ref="viewer" @ready="(handle) => handle.fit()" @dirty-change="dirty = $event" />
```

## Imperatives Handle {#imperative-handle}

Die Komponenten-Ref stellt das `ViewerHandle` bereit. Jeder Member wirft einen Fehler (oder weist zurück), bevor gemountet wird und nachdem ausgehängt wurde.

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

`useVisioViewerState(templateRef)` liefert eine schreibgeschützte `shallowRef` des Zustands des Controllers (Seite, Zoom, Auswahl, Suche, Bearbeitungs- und Rückgängig-Zustand), die bis zum Mounten des Viewers `null` ist. Sie folgt der Ref, wenn die Komponente erneut gemountet wird, und endet mit dem aufrufenden Scope.

```ts
const state = useVisioViewerState(viewer);
const zoom = computed(() => Math.round((state.value?.zoom ?? 1) * 100));
```

## Bausteine {#building-blocks}

`useViewerBuildingBlocks(options)` nimmt einen Wert, eine Ref oder einen Getter entgegen und liefert den Controller sowie Refs: `state`, `toolbarProps`, `loading`, `error`, `mode`, dazu `canvasProps`, `inspectorProps`, `shapesProps`, `markClean()` und `commitTextEdit()`. Die Komponenten sind `DiagramCanvas`, `Toolbar`, `PageNavigation`, `Inspector` und `ShapesPane`.

```ts
const blocks = useViewerBuildingBlocks(() => ({
	content: bytes.value,
	canEdit: allowed.value,
	onModeChange,
}));
```

`toolbarProps` enthält die Seitenliste, Zoom, Auswahl, Suche, die lokalisierten `labels`, die Flags `can...`, jeden Aktions-Callback und `actions`, also die Verfügbarkeit jeder Aktion mit einem Fehlercode (`not-ready`, `read-only`, `no-selection` und so weiter; siehe [Verfügbarkeit von Aktionen](/de/building-blocks#action-availability)). Die Bausteine sind schreibgeschützt, bis Sie `canEdit: true` übergeben. `onDirtyChange` und `onModeChange` werden einmal pro Übergang ausgelöst, und `markClean()` bestätigt ein Speichern.

## Aufräumen {#cleanup}

Das Aushängen der Komponente zerstört den Viewer; die Composables enden mit ihrem Effect-Scope (`onScopeDispose`), und die Bausteine zerstören ihren Controller.

## Zusammenarbeit {#collaboration}

Setzen Sie die Prop `collaboration`, um die geöffnete Zeichnung in einem Raum zu teilen; `null` beendet die Freigabe. Der Freigabestatus kommt als Ereignis `collaboration-change` an, und das `element` des Handles hat `collaborationState`, `reconnectCollaboration()` und `stopCollaboration()`. Siehe [Zusammenarbeit](/de/collaboration).

## Design {#theming}

`theme` wählt helles oder dunkles Design nur für diesen Viewer, und `themeColors` überschreibt seine Farben `--vv-*`; keines von beiden lädt die Zeichnung neu oder ändert ihre Farben. Ohne sie folgt der Viewer den gemeinsamen Tokens `--office-*` der Seite (und `data-office-theme` am Dokumentstamm). Siehe [Design](/de/theming).

## Zusammenarbeit, Standardwerte und Assistent {#collaboration-defaults-and-the-assistant}

`visio-vue-viewer` exportiert `useVisioCollaboration(viewer)`, `useVisioAssistant(viewer, options)`, `OfficeDefaultsProvider`, `provideOfficeDefaults(defaults)`, `useOfficeDefaults()` und `useAssistantBridge(bridge)`. Die Composables nehmen die Template-Ref und liefern einen schreibgeschützten `state`-Ref mit den Befehlen. Der Assistent stellt keine Netzwerkanfrage, und das Paket enthält kein Chatfenster.

```vue
<script setup lang="ts">
import { ref } from 'vue';
import { VisioViewer, useVisioCollaboration, type ViewerHandle } from 'visio-vue-viewer';

const viewer = ref<ViewerHandle | null>(null);
const { state, join } = useVisioCollaboration(viewer);
</script>

<template>
	<button @click="join({ roomId: 'plan' })">Freigeben ({{ state.status }})</button>
	<VisioViewer ref="viewer" style="height: 600px" />
</template>
```

Die Regeln und Grenzen lesen Sie unter [Zusammenarbeit, Standardwerte und Assistent](/de/host-features).

Siehe auch: der [Binding-Vertrag](/de/bindings), die [Viewer-API](/de/api), die [Bausteine](/de/building-blocks). [Die Vue-3-Demo ausprobieren](/demo-vue/){target="_self"}.
