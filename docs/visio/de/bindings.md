# Framework-Bindings {#framework-bindings}

Sechs schlanke native Integrationen verwenden ein gemeinsames Browser-Element und eine einzige `mountViewer`-Implementierung. Jede wird als eigenes, in sich geschlossenes Paket veröffentlicht; keines parst Dokumente, zeichnet Diagramme oder besitzt einen eigenen Renderer.

Jedes native Handle stellt `createBlankDrawing(options?: CreateVsdxOptions)` bereit.
Der gemeinsame Controller erstellt die neue Quelle und übernimmt sie über seinen vorhandenen Ladevorgang; Zustands-Hooks und Dokumentereignisse aktualisieren sich wie gewohnt. Zeigerbewegung und Rahmenauswahl laufen für alle Bindings im selben gemeinsamen Web Component.

| Framework | Paket                  | Export                                                                                                                    |
| --------- | ---------------------- | ------------------------------------------------------------------------------------------------------------------------- |
| Vanilla   | `visio-vanilla-viewer` | `createVisioViewer`, `mountViewer`                                                                                        |
| React     | `visio-react-viewer`   | `VisioViewer`                                                                                                             |
| Vue 3     | `visio-vue-viewer`     | `VisioViewer`                                                                                                             |
| Angular   | `visio-angular-viewer` | `VisioViewerComponent` (`visio-viewer-host`, Decorators), `VisioViewerSignalsComponent` (`visio-viewer-signals`, Signale) |
| Svelte 5  | `visio-svelte-viewer`  | Standard-Export `VisioViewer`                                                                                             |
| Solid     | `visio-solid-viewer`   | `VisioViewer`                                                                                                             |

Importieren Sie nur das Paket des benötigten Frameworks, um nicht unbeteiligte Framework-Laufzeiten zu laden. Die Quelle der Adapter ist `packages/bindings` im Repository; dessen README nennt die Prüfungen, die sie absichern.

Die Verdrahtung ist gemeinsam. Der Vertrag (`VIEWER_CONTRACT`, die Schlüssel für Eigenschaften und Ereignisse sowie die Member des Handles) liegt in `packages/bindings/src/contract.ts`, die revisionsbewusste Weiterleitung von Patches in `mountFrameworkViewer` in `packages/bindings/src/common.ts`. Die generische Binding-Maschinerie (das verzögerte Handle, die Auswahl der Props sowie die React- und Vue-Komponentenfabriken) ist das `ooxml-ui/bindings`-Kit. `VIEWER_CONTRACT` deklariert außerdem den reaktiven `state` (den Snapshot des Controllers und dessen `subscribe`) und die Standard-Lebenszyklus-Slots (`onReady`, `onLoad`, `onError`, `onDirtyChange`, `onModeChange`, `onZoomChange`, `onSelectionChange`). React, Vue und Solid entstehen aus den Fabriken des Kits (`createReactBinding`, `defineVueBinding`, `createSolidBinding`); Angular und Svelte laufen auf dessen `createBindingController`, und Angular installiert seine Handle-Member aus `VIEWER_CONTRACT`. `packages/bindings/tests/contract-parity.test.ts` prüft jeden Adapter gegen den Vertrag: dieselben Eigenschaften, jedes Ereignis über die Callback-Map und die native Ausgabe sowie jeden Member des Handles.

## Gemeinsamer Vertrag {#shared-contract}

Alle Adapter akzeptieren dieselben Eigenschaften:

- `document`: ein `VisioDocument` oder `null`, um es zu leeren
- `limits`: `Partial<VisioPackageLimits>` für danach geöffnete Zeichnungen. Zum Beispiel hebt `{ maxInputBytes: 64 * 1024 * 1024 }` das Limit der komprimierten Eingabe von 32 MiB auf 64 MiB. Nicht angegebene Felder behalten die Parser-Standardwerte. Bearbeitung und Rendering haben weiterhin eigene Limits. Setzen Sie `<visio-viewer>.limits`, wenn Sie das Element direkt verwenden.
- `pageIndex`: nullbasierter Seitenindex
- `zoom`: Skalierung, wobei `1` für 100 % steht
- `showToolbar`: Sichtbarkeit der Symbolleiste
- `canEdit`: Bearbeitungsberechtigung. Der vollständige Viewer ist standardmäßig bearbeitbar; `false` macht ihn schreibgeschützt (Auswahl, Suche, Zoom und Export funktionieren weiterhin). Die Bausteine sind dagegen standardmäßig schreibgeschützt, siehe [Bausteine](/de/building-blocks)
- `readOnly`: eine eigene Einschränkung. `true` macht die Zeichnung schreibgeschützt und hat Vorrang vor `canEdit`; `false` oder ausgelassen hebt nur diese Einschränkung auf
- `locale`: Sprache der Oberfläche, zum Beispiel `fr` oder `zh-CN`. Ohne Angabe verwendet der Viewer die unter „Datei > Optionen“ gewählte Sprache, dann `lang`, die Sprache der Seite und die des Browsers
- `ribbonAddIns`: Tabs, die der Host nach „Hilfe“ hinzufügt (siehe [Add-in-Registerkarten im Menüband](/de/api#ribbon-add-in-tabs))
- `collaboration`: teilt die geöffnete Zeichnung, solange der Wert gesetzt ist, in einem Raum; `null` beendet die Freigabe (siehe [Zusammenarbeit](/de/collaboration))
- `storage` und `customization`: vom Host verwaltetes Speichern und Öffnen sowie das gemeinsame Anpassungsobjekt (siehe [Anpassung](/de/api#customization) und [Vom Host verwalteter Speicher und Dateibefehle](/de/api#host-owned-storage-and-file-commands))
- `fileProviders`: Cloud-Speicherorte für Datei > Öffnen, etwa OneDrive (siehe [OneDrive](/de/onedrive))
- `fonts`: vom Host bereitgestellte Schriftdateien, gezeichnet, gedruckt und in PDF eingebettet; ein neues Array mit denselben Dateien wird nicht erneut weitergegeben (siehe [Viewer-API](/de/api#properties-and-events))
- `theme`: `'light'`, `'dark'` oder `'auto'` (Standard). Beschränkt das gemeinsame Office-Design auf diesen Viewer; das Entfernen der Prop kehrt zu `auto` zurück (siehe [Design](/de/theming#the-theme-and-themecolors-properties))
- `themeColors`: Überschreibungen der Farben `--vv-*` als Objekt (`{ accent: '#0f6cbd' }`); das Entfernen der Prop hebt sie auf
- `events`: typisierte Callback-Map mit wörtlichen Ereignisnamen

Die Ereignis-Map enthält derzeit `document-load`, `document-change`, `document-error`, `dirty-change`, `mode-change`, `page-change`, `zoom-change`, `shape-select`, `selection-change`, `office-ribbon-add-in`, `collaboration-change`, `live-status` und `file-command`. Sie wird aus dem kanonischen Vertrag abgeleitet. Alle Adapter leiten jedes Ereignis weiter; keiner parst Dokumente oder besitzt einen eigenen Renderer.

Aktualisierungen von Eigenschaften sind partiell. Native Framework-Snapshots werden verglichen, damit nicht zusammenhängende Neurenderings ein imperatives Laden oder einen vom Benutzer geänderten Ausschnitt nicht rückgängig machen. Ausgelassene oder `undefined`-Eigenschaften behalten den aktuellen Viewer-Zustand bei; eine Ausnahme ist das Entfernen der Prop `limits` in einem Framework-Binding (oder das Setzen auf `undefined` bei einem Vanilla-Update), das die Standard-Paketlimits wiederherstellt. `null` leert das Dokument ausdrücklich. Das Entfernen der Prop `events` löscht die Handler der Callback-Map. Für ein externes Ersetzen geben Sie ein neues Dokumentobjekt an; direkte Mutation ist kein unterstützter Mechanismus für Reaktivität. Seiten- und Zoom-Interaktionen können den internen Viewer-Zustand ändern; die Props fordern Änderungen erst an, wenn ihr Framework sie aktualisiert.

`document-change` liefert `{ document, dirty, kind }`, wobei `kind` `edit`, `undo`, `redo`, `remote` (die Änderung eines Mitbearbeiters) oder `save` (nach `markClean()`) ist. `dirty-change` (ein Boolescher Wert) wird nur ausgelöst, wenn die Zeichnung geändert oder wieder unverändert wird (eine Bearbeitung nach einem Speichern, `markClean()`, ein Rückgängigmachen bis zum gespeicherten Stand), nicht bei jeder Bearbeitung. `mode-change` (`'edit'` oder `'view'`) wird ausgelöst, wenn die Zeichnung bearbeitbar oder schreibgeschützt wird: `canEdit`, `readOnly`, `customization.capabilities.edit`, eine Rolle `viewer` bei der Zusammenarbeit, eine schreibgeschützte Cloud-Datei oder das Öffnen einer Zeichnung ohne bearbeitbare Quelle (älteres `.vsd`). Das imperative `ViewerHandle` stellt `element`, `controller`, `load(bytesOrBlob)` und `fit()` bereit. Zu den Bearbeitungsmethoden gehören `applyEdits(edits)`, `replacePlainText(pageId, shapeId, text)`, `duplicateSelection()`, `copySelection()`, `cutSelection()`, `pasteSelection()`, `undo()`, `redo()`, `cancelEdit()` und `exportVsdx()`. Nachdem der Host die exportierten Bytes gespeichert hat, ruft er `controller.markClean()` auf. Die Zusammenarbeit wird über die Eigenschaft gesteuert; `element.collaborationState`, `element.reconnectCollaboration()` und `element.stopCollaboration()` sind über das `element` des Handles erreichbar. Der Zustand der Zwischenablage ist über jedes native reaktive Abonnement unter `controller.state.clipboard` verfügbar; Zwischenablage-Methoden benötigen eine Benutzergeste im Browser und unterstützen das begrenzte Format für Formen des Viewers. Sie leiten an dieselbe quellgestützte, im Worker isolierte Implementierung weiter. `ViewerEditState` und `VsdxExportResult` sind gemeinsam exportierte Typen; der Zustand ist unter `controller.state.edit` verfügbar. Angular stellt den nativen Output `documentChange` bereit; jeder Adapter unterstützt das Callback-Map-Ereignis `document-change`. Lesezugriffe und Operationen über ein Framework-Handle schlagen vor dem Mounten oder nach dem Unmounten mit einer klaren Fehlermeldung fehl. Ein zurückgehaltener Controller oder ein Element wird ebenfalls entsorgt, wenn sein Besitzer ausgehängt wird. Vanilla gibt das vollständige gemeinsame Binding mit `update()` und einem idempotenten `destroy()` zurück.

Der Editor selbst wird auf dem Client gemountet. Separate Node-Tests prüfen, dass alle sechs Einstiegspunkte ohne Browser-Globals importiert werden; React, Vue, Svelte und Solid rendern auf dem Server außerdem leere native Hosts. React und Vue haben Tests, die ihr tatsächliches Server-Markup hydratisieren, bevor das gemeinsame Element gemountet wird. Server-Rendering für Angular sowie Hydration für Solid und Svelte sind nicht verifiziert, ebenso das dokumentübergreifende Mounten. Diese Prüfungen verwenden die installierten Versionen und bedeuten keine vollständige Integrationsabdeckung für SSR-Frameworks.

## Native Verwendung {#native-usage}

React verwendet eine weitergeleitete Ref und gewöhnliche Props:

```tsx
const ref = useRef<ViewerHandle>(null);
<VisioViewer ref={ref} document={diagram} events={{ 'document-error': reportError }} />;
```

Vue stellt dasselbe Handle an der Komponenten-Ref bereit und sendet außerdem die nativen Ereignisse in kebab-case:

```vue
<VisioViewer ref="viewer" :document="diagram" @document-error="reportError" />
```

Angular stellt native Inputs und Outputs bereit. Fügen Sie die eigenständige Komponente den Imports der Anwendung hinzu:

```html
<visio-viewer-host [document]="diagram" (documentError)="reportError($event)" />
```

Die Angular-Outputs sind `documentLoad`, `documentChange`, `documentError`, `dirtyChange`, `modeChange`, `pageChange`, `zoomChange`, `shapeSelect`, `selectionChange`, `ribbonAddIn`, `collaborationChange`, `liveStatus` und `fileCommand`. `fileCommand` meldet nur den Befehl; um ihn abzubrechen, gibt ein Angular-Host `false` aus dem Callback `events['file-command']` zurück. Die vollständige Callback-Map `events` wird ebenfalls als Input akzeptiert. Vue und Angular rufen den Handler der Callback-Map auf und senden danach ihren nativen Output; verwenden Sie eine der beiden APIs, es sei denn, beide Benachrichtigungen sind gewünscht.

Verwenden Sie bei großen, unveränderlichen Dokumentmodellen Vue `shallowRef`/`markRaw` und Svelte `$state.raw`, statt ein neu erzeugtes Optionsobjekt bei jeder Aktualisierung tief zu proxyen. Ein Dokument in einen neuen reaktiven Proxy einzuwickeln ändert seine Identität und fordert ein externes Ersetzen an. Direkte Mutation wird nicht unterstützt.

Svelte verwendet native Callback-Props über `events`. Seine Komponente exportiert `load`, `fit` und `getHandle`, damit das vollständig typisierte Handle zugänglich ist, ohne das private DOM offenzulegen:

```svelte
<VisioViewer bind:this={viewer} document={diagram}
  events={{ 'document-error': reportError }} />
```

Solid liefert beim Mounten einen Ref-Callback mit dem Handle; beim Aushängen oder beim Ersetzen der Ref ist der Wert `undefined`:

```tsx
<VisioViewer
	document={diagram()}
	viewerRef={setViewer}
	events={{ 'document-error': reportError }}
/>
```

Vanilla bietet ein Controller-Objekt. `createVisioViewer` gibt jeden Member des Handles zurück, dazu `getState()`, `subscribe(listener)`, `on(event, listener)` (jede Methode liefert ihre Abmeldefunktion), `update(patch)`, `setTheme`, `setLocale`, `setEditable`, `setReadOnly`, `destroyed` und ein idempotentes `destroy()`. Neben den Eigenschaften nimmt es die benannten Callback-Slots `onReady`, `onLoad`, `onError`, `onDirtyChange`, `onModeChange`, `onPageChange`, `onZoomChange` und `onSelectionChange` entgegen:

```ts
const viewer = createVisioViewer(host, {
	document: diagram,
	theme: 'dark',
	onDirtyChange: (dirty) => setSaveEnabled(dirty),
	onError: reportError,
});
const off = viewer.on('page-change', (index) => console.log(index));
viewer.setReadOnly(true);
// Später:
off();
viewer.destroy();
```

`mountViewer` (das untergeordnete gemeinsame Binding mit `update()` und `destroy()`) wird weiterhin exportiert.

## Reaktiver Viewer-Zustand {#reactive-viewer-state}

Jedes Binding stellt den Zustand des Controllers (Seite, Zoom, Auswahl, Suche, Bearbeitungs- und Rückgängig-Zustand, `canEdit`, Laden und Fehler) über seine eigene Reaktivität bereit. Grundlage ist der Vertrags-`state` (das `subscribe` des Controllers) über den Zustandsspeicher des `ooxml-ui/bindings`-Kits, den jedes Handle mitführt. Er ist `null`, bevor der Viewer gemountet ist, und nach dem Aushängen, und er folgt einem erneuten Mounten.

| Framework | Zugriff                                                                                                           |
| --------- | ----------------------------------------------------------------------------------------------------------------- |
| React     | `useVisioViewerState(ref)`, über `useSyncExternalStore`                                                           |
| Vue       | `useVisioViewerState(templateRef)`, ein schreibgeschütztes `shallowRef`                                           |
| Angular   | `viewer.state`, ein schreibgeschütztes Signal an der Komponente (`viewer.state()?.zoom`)                          |
| Svelte    | `useVisioViewerState(() => viewer)` aus `/runes` (Runes, `.current`) oder `viewer.getState()`, ein lesbarer Store |
| Solid     | `createVisioViewerState(handle)`, ein Accessor für einen Handle-Accessor (etwa ein Signal, das `viewerRef` setzt) |
| Vanilla   | `viewer.getState()` und `viewer.subscribe(listener)`                                                              |

## Lebenszyklus-Callbacks {#lifecycle-callbacks}

Jedes Binding bietet die Standard-Lebenszyklus-Callbacks unter den Namen, die auch die Word-, Excel- und PowerPoint-Bindings verwenden. Jeder wird einmal pro Ereignis aufgerufen, nach dem passenden Callback aus `events`, und nie an das Element weitergeleitet.

| Slot                | Ereignis           | React, Svelte, Solid, Vanilla | Vue                 | Angular             |
| ------------------- | ------------------ | ----------------------------- | ------------------- | ------------------- |
| `onReady`           | gemountet (Handle) | Prop `onReady`                | `@ready`            | `(ready)`           |
| `onLoad`            | `document-load`    | Prop `onLoad`                 | `@document-load`    | `(documentLoad)`    |
| `onError`           | `document-error`   | Prop `onError`                | `@document-error`   | `(documentError)`   |
| `onDirtyChange`     | `dirty-change`     | Prop `onDirtyChange`          | `@dirty-change`     | `(dirtyChange)`     |
| `onModeChange`      | `mode-change`      | Prop `onModeChange`           | `@mode-change`      | `(modeChange)`      |
| `onZoomChange`      | `zoom-change`      | Prop `onZoomChange`           | `@zoom-change`      | `(zoomChange)`      |
| `onSelectionChange` | `selection-change` | Prop `onSelectionChange`      | `@selection-change` | `(selectionChange)` |

Vue ordnet `onDirtyChange` bereits `@dirty-change` zu, und die Angular-Outputs sind die Ereignisse selbst; deshalb ergänzen diese beiden nur `ready`. Angular liefert zwei Komponenten mit derselben Template-API: `VisioViewerComponent` behält `@Input()`-Felder, `EventEmitter`-Outputs und `ngOnChanges`, und `VisioViewerSignalsComponent` verwendet Signal-`input()`s und `output()`s.

`onReady` erhält hier das Handle des Bindings, einmal pro Mount, wie in Word. Das Argument ist nicht in jedem Produkt dasselbe: Das `onReady` von Excel übergibt das Editor-Element, und das von Teams übergibt das Detail des Ereignisses `teams-ready`, `{ user }`. Code, der über Produkte hinweg geteilt wird, sollte keine feste Form voraussetzen.

Style-Hooks sind in jedem Framework nativ: React `className`/`style`, Vue vererbte Attribute, Angular Host-Attribute, Svelte `class`/`style` und Solid `class`/`style`. Die Anwendung muss dem Host eine nutzbare Höhe geben. Die gemeinsame Gestaltung des Viewers und die Barrierefreiheit liegen im Custom Element.

## Zusammenarbeit, Standardwerte und Assistent {#collaboration-defaults-and-the-assistant}

Jedes Framework-Paket exportiert neben dem Viewer dieselben Funktionen. Die Namen unterscheiden sich je Framework. Die vollständige Anleitung steht unter [Zusammenarbeit, Standardwerte und Assistent](/de/host-features).

| Framework | Zusammenarbeit                               | Assistent                                         | Standardwerte                                             |
| --------- | -------------------------------------------- | ------------------------------------------------- | --------------------------------------------------------- |
| React     | `useVisioCollaboration(ref)`                 | `useVisioAssistant(ref, options)`                 | `OfficeDefaultsProvider`, `useOfficeDefaults()`           |
| Vue       | `useVisioCollaboration(viewer)`              | `useVisioAssistant(viewer, options)`              | `OfficeDefaultsProvider`, `provideOfficeDefaults()`       |
| Solid     | `createVisioCollaboration(handle)`           | `createVisioAssistant(handle, options)`           | `OfficeDefaultsProvider`, `useOfficeDefaults()`           |
| Angular   | `injectVisioCollaboration(viewer)`           | `injectVisioAssistant(viewer, options)`           | `provideOfficeDefaults(source)`, `injectOfficeDefaults()` |
| Svelte    | `useVisioCollaboration(viewer)` aus `/runes` | `useVisioAssistant(viewer, options)` aus `/runes` | `setOfficeDefaults(source)`, `getOfficeDefaults()`        |
| Vanilla   | `createVisioCollaboration()`                 | `createVisioAssistant(options)`                   | keine: die Viewer-Optionen an jedem Viewer setzen         |

Jedes Paket exportiert außerdem `createAssistantBridge(options?)`, das einen Assistenten über mehrere Editoren hinweg teilt, sowie die Typen `EditorCollaborationState`, `CollaborationOwner`, `EditorAssistantOptions`, `AssistantState`, `PendingEdit`, `AssistantBridge` und `OfficeDefaults`.
