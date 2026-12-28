# Svelte

Das Paketstammverzeichnis ist eine Svelte-5-Komponente (Standardexport). Callback-Props sind die kleingeschriebenen Ereignisnamen (`ondocumentchange`); die Exporte der Komponente sind das Handle. Einfache JavaScript-Hilfen (`mountEditor`, `loadDocument`, die Building Blocks und Typen) liegen unter `docx-svelte-viewer/runtime`.

[Demo ausprobieren](/demo-svelte/) · [Binding-Vertrag](/de/bindings) · [Element-API](/de/api)

## Installation

```bash
npm install docx-svelte-viewer
```

Peer-Abhängigkeit: `svelte` 5. Das Paket bringt `docx-core`, `ooxml-core` und `ooxml-ui` mit und reicht die Word-Modell-API (`createDocument`, `loadDocument`, `loadDocx`, `saveDocx` sowie die Typen) weiter, sodass eine Installation genügt. Verwenden Sie pro Anwendung ein Word-Editor-Paket: Jedes registriert dasselbe Element `<docx-editor>`. Der Editor gestaltet sich in seinem eigenen Shadow Root selbst; geben Sie seinem Host eine Höhe.

## Verwendung

```svelte
<script lang="ts">
	import WordEditor from 'docx-svelte-viewer';
	import { createDocument } from 'docx-svelte-viewer/runtime';
	let editor: WordEditor;
	let model = $state(createDocument());
	let zoom = $state(100);
	let dirty = $state(false);
</script>

<button disabled={!dirty} onclick={() => editor.download()}>Speichern</button>
<button onclick={() => editor.zoomIn()}>Vergrößern ({zoom}%)</button>
<WordEditor
	bind:this={editor}
	documentModel={model}
	ondocumentchange={(next) => (model = next)}
	ondirtychange={(next) => (dirty = next)}
	onzoomchange={(percent) => (zoom = percent)}
/>
```

## Props

Jede Prop ist optional.

| Prop                          | Typ                                          | Standard                     | Wirkung                                                                                                                                                                                                          |
| ----------------------------- | -------------------------------------------- | ---------------------------- | ---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `documentModel`               | `DocumentModel`                              | keiner (ein leeres Dokument) | Das anzuzeigende Dokument. Ein anderes Objekt ersetzt das Dokument; das vom Editor ausgegebene Modell wird nie zurückzugewiesen.                                                                                 |
| `readOnly`                    | `boolean`                                    | `false`                      | Der Schreibschutzschalter des Hosts. Eine Rolle `viewer`, `capabilities.edit` aus, ein signiertes Dokument oder eine Cloud-Datei, die sich nicht bearbeiten lässt, machen den Editor ebenfalls schreibgeschützt. |
| `fileName`                    | `string`                                     | `Document1.docx`             | Name in der Titelleiste, für Speichern und Herunterladen verwendet. Wird weitergeleitet, wenn er gesetzt oder geändert wird.                                                                                     |
| `reviewAuthor`                | `string`                                     | `Author`                     | Autor von Änderungsverfolgung und Kommentaren.                                                                                                                                                                   |
| `reviewDisplay`               | `'all' \| 'simple' \| 'final' \| 'original'` | `'all'`                      | Wie verfolgte Änderungen angezeigt werden.                                                                                                                                                                       |
| `locale`                      | `string`                                     | `'en'`                       | Oberflächensprache: `en`, `fr`, `de`, `es`, `zh-CN`, `ja`, `ko` oder eine Kennung, die auf eine davon abgebildet wird.                                                                                           |
| `theme`                       | `'light' \| 'dark' \| 'auto'`                | `'auto'`                     | Farbschema der Oberfläche; siehe [Theming](/de/theming).                                                                                                                                                         |
| `themeColors`                 | `Partial<EditorTheme>`                       | keine                        | Überschreibungen, die als benutzerdefinierte Eigenschaften `--dve-*` angewendet werden.                                                                                                                          |
| `showToolbar`                 | `boolean`                                    | `true`                       | Blendet die Multifunktionsleiste ein.                                                                                                                                                                            |
| `showThumbnails`              | `boolean`                                    | `false`                      | Leiste mit Seitenminiaturen (Drucklayout).                                                                                                                                                                       |
| `hiddenActions`               | `RibbonActionInput[]`                        | `[]`                         | Steuerelemente der Multifunktionsleiste, die über ihre Kennung ausgeblendet werden (`RIBBON_ACTION_IDS`).                                                                                                        |
| `ribbonAddIns`                | `RibbonAddInTab[]`                           | keine                        | Reiter des Hosts in der Multifunktionsleiste, nach denen von Word.                                                                                                                                               |
| `customization`               | `WordCustomization \| null`                  | `null`                       | Funktionen, ausgeblendete Reiter, Backstage-Seiten und Befehle des Kontextmenüs. Halten Sie das Objekt stabil.                                                                                                   |
| `atomicFields`                | `boolean`                                    | `false`                      | Jedes Feld im Textkörper ist eine Einheit.                                                                                                                                                                       |
| `highlightEditableControls`   | `boolean`                                    | `false`                      | Schattiert bearbeitbare Inhaltssteuerelemente im Drucklayout.                                                                                                                                                    |
| `contentLockAllowsFormatting` | `boolean`                                    | `false`                      | Zeichenformatierung innerhalb von inhaltsgesperrten Steuerelementen.                                                                                                                                             |
| `fieldShading`                | `'never' \| 'always' \| 'selected'`          | `'never'`                    | Feldschattierung von Word (nur Anzeige).                                                                                                                                                                         |
| `decorations`                 | `DocxDecoration[]`                           | `[]`                         | Rahmen des Hosts über Zielen im Drucklayout (nur Anzeige).                                                                                                                                                       |
| `readAloud`                   | `ReadAloudOptions \| null`                   | `null`                       | Optionen für Vorlesen (`stopOnEdit`).                                                                                                                                                                            |
| `collaboration`               | `DocxCollaborationOptions \| null`           | `null`                       | Teilt das Dokument, solange er gesetzt ist, in einem Raum; `null` verlässt ihn. Halten Sie das Objekt stabil.                                                                                                    |
| `storage`                     | `DocumentStorage \| null`                    | `null`                       | Speicher des Hosts für Datei > Speichern und Öffnen.                                                                                                                                                             |
| `fileProviders`               | `CloudFileProvider[] \| null`                | `null`                       | Cloud-Orte in Datei > Öffnen.                                                                                                                                                                                    |
| `onlineVideoHosts`            | `string[] \| null`                           | `null`                       | Websites, die Einfügen > Online-Video einbetten darf.                                                                                                                                                            |
| `onlineVideoSearch`           | `OnlineVideoSearchProvider \| null`          | `null`                       | Videosuche des Hosts.                                                                                                                                                                                            |
| `buildingBlocksStore`         | `WordBuildingBlocksStore \| null`            | `null`                       | Bausteine, die alle Dokumente gemeinsam nutzen.                                                                                                                                                                  |
| `fieldFileSource`             | `WordFieldFileSource \| null`                | `null`                       | Öffnet für „Feld aktualisieren“ die in INCLUDETEXT und INCLUDEPICTURE genannten Dateien.                                                                                                                         |
| `documentSigner`              | `PackageSigner \| null`                      | `null`                       | Signaturschlüssel für Signieren.                                                                                                                                                                                 |
| `fonts`                       | `HostFontsOption`                            | keine                        | Schriftdateien, die vor dem Layout registriert und im PDF-Export eingebettet werden.                                                                                                                             |
| `limits`                      | `DocxLoadLimits`                             | Standardwerte des Kerns      | Paketgrenzen für spätere Ladevorgänge.                                                                                                                                                                           |

`collaboration`, `customization`, `storage`, `fileProviders` und die anderen Objekte werden weitergeleitet, wenn sich das Objekt ändert. Halten Sie sie daher stabil, statt bei jeder Aktualisierung ein neues Literal zu erzeugen. Ein anderes Objekt `documentModel` ersetzt das Dokument; ändern Sie ein Modell nie an Ort und Stelle.

## Ereignisse

| Callback-Prop           | Payload                                          | Wann                                                                                               |
| ----------------------- | ------------------------------------------------ | -------------------------------------------------------------------------------------------------- |
| `ondocumentchange`      | `DocumentModel`                                  | Das Dokument wurde bearbeitet.                                                                     |
| `ondocumenterror`       | `Error`                                          | Laden, Speichern, Drucken oder eine Bearbeitung ist fehlgeschlagen.                                |
| `ondocumentwarning`     | `string`                                         | Ein nicht schwerwiegender Hinweis.                                                                 |
| `ondocumentload`        | `{ model, fileName, source }`                    | Ein Dokument wird angezeigt und ist bereit (`source`: `file`, `cloud` oder `model`).               |
| `onlivestatus`          | `{ state, connection, received }`                | Live-Änderungen haben begonnen oder ihr Zustand hat sich geändert.                                 |
| `ondirtychange`         | `boolean`                                        | Nicht gespeicherte Änderungen sind entstanden oder wurden gelöscht.                                |
| `onpagechange`          | `{ page, pageCount }`                            | Seite oder Seitenanzahl im Drucklayout hat sich geändert.                                          |
| `onzoomchange`          | `number`                                         | Der Zoom hat sich geändert, in Prozent.                                                            |
| `onmodechange`          | `{ mode, view }`                                 | Der Bearbeitungsmodus oder die Dokumentansicht hat sich geändert.                                  |
| `onreadonlychange`      | `(readOnly, { readOnly, locked, hostReadOnly })` | Bearbeiten / Anzeigen hat sich geändert; spiegeln Sie `hostReadOnly`.                              |
| `onselectionchange`     | `DocxSelectionRange \| null`                     | Die Auswahl im Textkörper hat sich bewegt.                                                         |
| `onfieldselect`         | `FieldSelection`                                 | Die Auswahl ist auf ein anderes Feld im Textkörper gewechselt.                                     |
| `onfilecommand`         | `CustomEvent<FileCommandDetail>`                 | Abbrechbar: `preventDefault()` übernimmt einen Dateibefehl.                                        |
| `onribbonaction`        | `RibbonAction`                                   | Ein Steuerelement der Multifunktionsleiste wurde verwendet.                                        |
| `onribboncustomize`     | `string[]`                                       | Die angezeigten Befehle der Multifunktionsleiste haben sich geändert; speichern Sie die Kennungen. |
| `onribbonaddin`         | `{ tab, command }`                               | Ein Befehl eines Reiters des Hosts wurde gewählt.                                                  |
| `oncollaborationchange` | `DocxCollaborationState`                         | Die Zusammenarbeit wurde gestartet, beendet, neu verbunden oder die Personen haben sich geändert.  |
| `onready`               | `EditorHandle`                                   | Einmal, direkt nachdem der Editor eingebunden wurde (bevor ein Dokument geladen wird).             |
| `onload`                | `{ model, fileName, source }`                    | Der gemeinsame Name von `ondocumentload`.                                                          |
| `onerror`               | `Error`                                          | Der gemeinsame Name von `ondocumenterror`.                                                         |

Der Handler von `file-command` erhält das abbrechbare Ereignis selbst, die anderen erhalten das Detail. Wenn Sie `readOnly` spiegeln, speichern Sie `hostReadOnly`, damit eine Rolle `viewer` in einem geteilten Raum nie zu Ihrer eigenen Einstellung wird.

Die letzten Zeilen sind die Standard-Lebenszyklus-Callbacks, die alle Bindings der Produkte teilen; jeder feuert einmal pro Ereignis, zusammen mit seinem Word-Namen.

## Das imperative Handle

`bind:this` liefert die Exporte der Komponente: jede Methode des Handles sowie `element` und `dirty`, die live (`$derived`) Werte sind.

```ts
editor.goToPage(2);
const mode = editor.getMode();
```

| Mitglied                                                 | Rückgabe                     | Was es tut                                                                     |
| -------------------------------------------------------- | ---------------------------- | ------------------------------------------------------------------------------ |
| `element`                                                | `DocxEditorElement`          | Das `<docx-editor>`, für die [Element-API](/de/api).                           |
| `load(bytes)`                                            | `Promise<void>`              | Öffnet `.docx`-, `.doc`- oder PDF-Bytes.                                       |
| `save()`                                                 | `Promise<Blob>`              | Die gespeicherte `.docx`; `dirty` bleibt bis `markClean()` bestehen.           |
| `download(fileName?)`                                    | `Promise<void>`              | Speichert, lädt herunter und markiert als unverändert.                         |
| `markClean()`                                            | `void`                       | Erklärt den Inhalt für gespeichert.                                            |
| `openCloudFile(file)`                                    | `Promise<void>`              | Öffnet eine Datei aus einem `CloudFileProvider`.                               |
| `setLiveEnabled(isEnabled)`                              | `void`                       | Schaltet automatisches Speichern und Live-Änderungen um.                       |
| `dirty`                                                  | `boolean`                    | Nicht gespeicherte Änderungen (lesen Sie den Wert bei `dirty-change` erneut).  |
| `getPage()`, `getPageCount()`                            | `number`                     | Seite und Seitenanzahl im Drucklayout; `1` ohne Seiten.                        |
| `goToPage(page)`, `nextPage()`, `previousPage()`         | `boolean`                    | Seitennavigation; `false`, wenn es nirgendwohin geht.                          |
| `getZoom()`, `setZoom(percent)`, `zoomIn()`, `zoomOut()` | `number` / `boolean`         | Zoom in Prozent (25 bis 200, in Schritten von 10).                             |
| `undo()`, `redo()`, `canUndo()`, `canRedo()`             | `boolean`                    | Verlauf; `false` bei Schreibschutz, während des Ladens oder ohne etwas zu tun. |
| `getSelection()`                                         | `DocxSelectionRange \| null` | Die Auswahl im Textkörper in Automatisierungspositionen.                       |
| `getMode()`, `setMode(mode)`                             | `'edit' \| 'view'`           | Der wirksame Bearbeitungsmodus; `setMode` setzt den Schalter des Hosts.        |
| `getView()`, `setView(view)`                             | `DocumentView` / `boolean`   | `print`, `draft`, `web`, `read`, `outline` oder `focus`.                       |

Vor dem Einbinden und nach dem Entfernen werfen die Methoden `Editor is not mounted` (die asynchronen lehnen ab), `markClean()` tut nichts und `dirty` liefert `false`. Führen Sie Code, der ein Dokument braucht, aus dem Ereignis document-load aus: Seitenanzahl, Zoom und Auswahl beschreiben es dann.

## Reaktiver Zustand

Die Komponente exportiert `getState()`, einen Svelte-Store mit Snapshots `WordEditorState` (`loading`, `dirty`, `mode`, `view`, `zoom`, `page`, `pageCount`, `canUndo`, `canRedo`, `selection`, `collaboration` und `fileName`), der `null` ist, solange kein Editor eingebunden ist. Das Modul `docx-svelte-viewer/runes` enthält die Runes-Versionen: `useWordEditorState(() => element)` liefert ein Objekt, dessen `current` reaktiv ist, und `useViewerBuildingBlocks(() => options)` liefert die Building Blocks, wobei jedes Feld ein live lesbarer Getter ist.

```svelte
<script lang="ts">
	import WordEditor from 'docx-svelte-viewer';
	import { useWordEditorState } from 'docx-svelte-viewer/runes';
	let editor: ReturnType<typeof WordEditor> | undefined = $state();
	const state = useWordEditorState(() => editor?.element);
</script>

<WordEditor bind:this={editor} onready={(handle) => handle.setZoom(120)} />
<span>{state.current?.dirty ? 'Unsaved' : 'Saved'}</span>
```

Im Markup liefert `fromStore(editor.getState())` aus `svelte/store` denselben Wert.

## Building Blocks

`createViewerBuildingBlocks(options)` aus `docx-svelte-viewer/runtime` wird bei der Initialisierung der Komponente aufgerufen, nimmt ein Optionsobjekt oder einen lesbaren Store entgegen und liefert `canvasProps`, `handle`, `update`, `destroy` sowie die lesbaren Stores `toolbarProps`, `navigationProps`, `statusProps`, `loading`, `error`, `mode`, `dirty`, `selection`, `collaboration` und `actions`. `docx-svelte-viewer/DocumentCanvas`, `/Toolbar`, `/PageNavigation` und `/StatusBar` sind die optionalen Komponenten; `documentCanvas` ist eine Action für Ihr eigenes Markup.

```svelte
<script lang="ts">
	const blocks = createViewerBuildingBlocks({ documentModel, canEdit: true });
	const { actions } = blocks;
</script>

<button disabled={!$actions.availability.undo} onclick={() => $actions.undo()}>Rückgängig</button>
<DocumentCanvas {...blocks.canvasProps} />
```

Jedes Feld und das Modell von `actions` finden Sie unter [Building Blocks](/de/building-blocks).

## Aufräumen

Das Zerstören der Komponente zerstört den Editor (das `destroy` der einbindenden Action): Listener werden entfernt, ein Raum, dem das Binding beigetreten ist, wird verlassen und das Element entfernt.

## Zusammenarbeit

Setzen Sie `collaboration`, um das geladene Dokument in einem Raum zu teilen, und `null`, um ihn zu verlassen; `collaboration-change` meldet den Zustand (`{ active, roomId, status, synced, people }`), und die Building Blocks halten ihn als `collaboration`. Eine Rolle `viewer` sperrt das Bearbeiten (`getMode()` liefert `view`). Siehe [Zusammenarbeit](/de/collaboration).

## Theming

`theme` ist `light`, `dark` oder `auto` (folgt dem nächsten Bereich `data-office-theme` und danach dem System). Die Oberfläche liest die gemeinsamen Tokens `--office-*`, sodass ein Vorfahre mit `data-office-theme` den Editor zusammen mit der übrigen Seite gestaltet; `themeColors` wendet die Überschreibungen `--dve-*` von Word darüber an. Theming ändert nie das Dokument. Siehe [Theming](/de/theming).

## Zusammenarbeit, Standardwerte und Assistent

Das Hauptmodul (`docx-svelte-viewer`) exportiert `setOfficeDefaults` und `getOfficeDefaults`. Rufen Sie `setOfficeDefaults` in der übergeordneten Komponente auf, während sie initialisiert wird; es nimmt einen Wert oder einen Getter entgegen. Die Hooks stammen aus `docx-svelte-viewer/runes`: `useWordCollaboration` und `useWordAssistant`, die einen Getter für das Element entgegennehmen. `state` ist ein Getter.

```svelte
<script lang="ts">
	import WordEditor, { setOfficeDefaults } from 'docx-svelte-viewer';
	import { useWordCollaboration, useWordAssistant } from 'docx-svelte-viewer/runes';
	setOfficeDefaults({ theme: 'dark', locale: 'de' });
	let editor: ReturnType<typeof WordEditor>;
	const sharing = useWordCollaboration(() => editor?.element);
	const assistant = useWordAssistant(
		() => editor?.element,
		() => ({ mode: 'review' }),
	);
</script>

<WordEditor bind:this={editor} />
```

Die Regeln, die Modi und die Grenzen stehen auf [Zusammenarbeit, Standardwerte und der Assistent](/de/host-features).
