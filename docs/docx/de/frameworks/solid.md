# SolidJS

`WordEditor` erzeugt sein Host-`<div>`, wendet die Props reaktiv erneut an und übergibt das Handle an die Callback-Prop `editorRef`.

[Demo ausprobieren](/demo-solid/) · [Binding-Vertrag](/de/bindings) · [Element-API](/de/api)

## Installation

```bash
npm install docx-solid-viewer
```

Peer-Abhängigkeit: `solid-js` 1.9. Das Paket bringt `docx-core`, `ooxml-core` und `ooxml-ui` mit und reicht die Word-Modell-API (`createDocument`, `loadDocument`, `loadDocx`, `saveDocx` sowie die Typen) weiter, sodass eine Installation genügt. Verwenden Sie pro Anwendung ein Word-Editor-Paket: Jedes registriert dasselbe Element `<docx-editor>`. Der Editor gestaltet sich in seinem eigenen Shadow Root selbst; geben Sie seinem Host eine Höhe.

## Verwendung

```tsx
import { createSignal } from 'solid-js';
import { createDocument, WordEditor, type EditorHandle } from 'docx-solid-viewer';

export function Editor() {
	const [model, setModel] = createSignal(createDocument());
	const [zoom, setZoom] = createSignal(100);
	let editor: EditorHandle | undefined;
	return (
		<>
			<button onClick={() => editor?.zoomIn()}>Vergrößern ({zoom()}%)</button>
			<WordEditor
				class="editor"
				documentModel={model()}
				onDocumentChange={setModel}
				onZoomChange={setZoom}
				editorRef={(handle) => (editor = handle)}
			/>
		</>
	);
}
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
| `onDocumentChange`      | `DocumentModel`                                  | Das Dokument wurde bearbeitet.                                                                     |
| `onDocumentError`       | `Error`                                          | Laden, Speichern, Drucken oder eine Bearbeitung ist fehlgeschlagen.                                |
| `onDocumentWarning`     | `string`                                         | Ein nicht schwerwiegender Hinweis.                                                                 |
| `onDocumentLoad`        | `{ model, fileName, source }`                    | Ein Dokument wird angezeigt und ist bereit (`source`: `file`, `cloud` oder `model`).               |
| `onLiveStatus`          | `{ state, connection, received }`                | Live-Änderungen haben begonnen oder ihr Zustand hat sich geändert.                                 |
| `onDirtyChange`         | `boolean`                                        | Nicht gespeicherte Änderungen sind entstanden oder wurden gelöscht.                                |
| `onPageChange`          | `{ page, pageCount }`                            | Seite oder Seitenanzahl im Drucklayout hat sich geändert.                                          |
| `onZoomChange`          | `number`                                         | Der Zoom hat sich geändert, in Prozent.                                                            |
| `onModeChange`          | `{ mode, view }`                                 | Der Bearbeitungsmodus oder die Dokumentansicht hat sich geändert.                                  |
| `onReadOnlyChange`      | `(readOnly, { readOnly, locked, hostReadOnly })` | Bearbeiten / Anzeigen hat sich geändert; spiegeln Sie `hostReadOnly`.                              |
| `onSelectionChange`     | `DocxSelectionRange \| null`                     | Die Auswahl im Textkörper hat sich bewegt.                                                         |
| `onFieldSelect`         | `FieldSelection`                                 | Die Auswahl ist auf ein anderes Feld im Textkörper gewechselt.                                     |
| `onFileCommand`         | `CustomEvent<FileCommandDetail>`                 | Abbrechbar: `preventDefault()` übernimmt einen Dateibefehl.                                        |
| `onRibbonAction`        | `RibbonAction`                                   | Ein Steuerelement der Multifunktionsleiste wurde verwendet.                                        |
| `onRibbonCustomize`     | `string[]`                                       | Die angezeigten Befehle der Multifunktionsleiste haben sich geändert; speichern Sie die Kennungen. |
| `onRibbonAddIn`         | `{ tab, command }`                               | Ein Befehl eines Reiters des Hosts wurde gewählt.                                                  |
| `onCollaborationChange` | `DocxCollaborationState`                         | Die Zusammenarbeit wurde gestartet, beendet, neu verbunden oder die Personen haben sich geändert.  |
| `onReady`               | `EditorHandle`                                   | Einmal, direkt nachdem der Editor eingebunden wurde (bevor ein Dokument geladen wird).             |
| `onLoad`                | `{ model, fileName, source }`                    | Der gemeinsame Name von `onDocumentLoad`.                                                          |
| `onError`               | `Error`                                          | Der gemeinsame Name von `onDocumentError`.                                                         |

Der Handler von `file-command` erhält das abbrechbare Ereignis selbst, die anderen erhalten das Detail. Wenn Sie `readOnly` spiegeln, speichern Sie `hostReadOnly`, damit eine Rolle `viewer` in einem geteilten Raum nie zu Ihrer eigenen Einstellung wird.

Die letzten Zeilen sind die Standard-Lebenszyklus-Callbacks, die alle Bindings der Produkte teilen; jeder feuert einmal pro Ereignis, zusammen mit seinem Word-Namen.

## Das imperative Handle

`editorRef` wird aufgerufen, sobald der Editor eingebunden ist, mit dem Handle. Nach dem Aufräumen werfen seine Methoden `Editor is not mounted`.

```ts
editor?.setView('draft');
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

`createWordEditorState(handle)` nimmt einen Accessor für das Handle entgegen, das `editorRef` geliefert hat (ein Signal funktioniert), und liefert einen Accessor für einen Snapshot `WordEditorState` (`loading`, `dirty`, `mode`, `view`, `zoom`, `page`, `pageCount`, `canUndo`, `canRedo`, `selection`, `collaboration` und `fileName`): `null`, bis das Handle ankommt, und nach dem Aufräumen.

```tsx
import { createSignal } from 'solid-js';
import { WordEditor, createWordEditorState, type EditorHandle } from 'docx-solid-viewer';

const [editor, setEditor] = createSignal<EditorHandle>();
const state = createWordEditorState(editor);
<WordEditor editorRef={setEditor} />;
<span>{state()?.dirty ? 'Unsaved' : 'Saved'}</span>;
```

Das Handle liest das laufende Binding: Nach dem Aufräumen werfen seine Mitglieder `not mounted` (Getter liefern ihre Standardwerte).

## Building Blocks

`createViewerBuildingBlocks(() => options)` beobachtet seinen Options-Accessor und liefert `canvasProps`, `handle` sowie die Accessoren `toolbarProps()`, `navigationProps()`, `statusProps()`, `loading()`, `error()`, `mode()`, `dirty()`, `selection()`, `collaboration()` und `actions()`.

```tsx
const blocks = createViewerBuildingBlocks(() => ({ documentModel: model(), canEdit: true }));
<button disabled={!blocks.actions().availability.undo} onClick={() => blocks.actions().undo()}>Rückgängig</button>
<DocumentCanvas {...blocks.canvasProps} />
```

Jedes Feld und das Modell von `actions` finden Sie unter [Building Blocks](/de/building-blocks).

## Aufräumen

Das `onCleanup` des Besitzers zerstört den Editor: Listener werden entfernt, ein Raum, dem das Binding beigetreten ist, wird verlassen und das Element entfernt.

## Zusammenarbeit

Setzen Sie `collaboration`, um das geladene Dokument in einem Raum zu teilen, und `null`, um ihn zu verlassen; `collaboration-change` meldet den Zustand (`{ active, roomId, status, synced, people }`), und die Building Blocks halten ihn als `collaboration`. Eine Rolle `viewer` sperrt das Bearbeiten (`getMode()` liefert `view`). Siehe [Zusammenarbeit](/de/collaboration).

## Theming

`theme` ist `light`, `dark` oder `auto` (folgt dem nächsten Bereich `data-office-theme` und danach dem System). Die Oberfläche liest die gemeinsamen Tokens `--office-*`, sodass ein Vorfahre mit `data-office-theme` den Editor zusammen mit der übrigen Seite gestaltet; `themeColors` wendet die Überschreibungen `--dve-*` von Word darüber an. Theming ändert nie das Dokument. Siehe [Theming](/de/theming).

## Zusammenarbeit, Standardwerte und Assistent

Importieren Sie aus `docx-solid-viewer`: `createWordCollaboration`, `createWordAssistant`, `createAssistantBridgeState`, `OfficeDefaultsProvider` und `useOfficeDefaults`. Übergeben Sie das Signal, das `editorRef` füllt; `state` ist ein Accessor.

```tsx
const [editor, setEditor] = createSignal<EditorHandle>();
const sharing = createWordCollaboration(editor);
const assistant = createWordAssistant(editor, () => ({ mode: 'review' }));
<OfficeDefaultsProvider theme="dark" locale="de">
	<WordEditor editorRef={setEditor} />
</OfficeDefaultsProvider>;
```

Die Regeln, die Modi und die Grenzen stehen auf [Zusammenarbeit, Standardwerte und der Assistent](/de/host-features).
