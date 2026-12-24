# Vue

`WordEditor` ist eine Vue-3-Komponente, die aus dem gemeinsamen Vertrag erzeugt wird: eine Prop pro Editor-Prop, ein Ereignis in kebab-case pro Ereignis, `v-model:readOnly` und das Handle an der Template-Ref.

[Demo ausprobieren](/demo-vue/) · [Binding-Vertrag](/de/bindings) · [Element-API](/de/api)

## Installation

```bash
npm install docx-vue-viewer
```

Peer-Abhängigkeit: `vue` 3. Das Paket bringt `docx-core`, `ooxml-core` und `ooxml-ui` mit und reicht die Word-Modell-API (`createDocument`, `loadDocument`, `loadDocx`, `saveDocx` sowie die Typen) weiter, sodass eine Installation genügt. Verwenden Sie pro Anwendung ein Word-Editor-Paket: Jedes registriert dasselbe Element `<docx-editor>`. Der Editor gestaltet sich in seinem eigenen Shadow Root selbst; geben Sie seinem Host eine Höhe.

## Verwendung

```vue
<script setup lang="ts">
import { ref, shallowRef } from 'vue';
import { createDocument, WordEditor, type EditorHandle } from 'docx-vue-viewer';
const editor = ref<EditorHandle>();
const model = shallowRef(createDocument());
const readOnly = ref(false);
const zoom = ref(100);
</script>

<template>
	<button @click="editor?.zoomIn()">Vergrößern ({{ zoom }}%)</button>
	<WordEditor
		ref="editor"
		class="editor"
		:document-model="model"
		v-model:readOnly="readOnly"
		@document-change="model = $event"
		@zoom-change="zoom = $event"
	/>
</template>
```

Halten Sie das Modell in einem `shallowRef`: Ein tiefes `ref` würde es in einen Proxy hüllen, und der Editor vergleicht Modelle über ihre Identität.

## Props

Jede Prop ist optional.

| Vue-Prop                         | Typ                                          | Standard                     | Wirkung                                                                                                                                                                                                          |
| -------------------------------- | -------------------------------------------- | ---------------------------- | ---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `document-model`                 | `DocumentModel`                              | keiner (ein leeres Dokument) | Das anzuzeigende Dokument. Ein anderes Objekt ersetzt das Dokument; das vom Editor ausgegebene Modell wird nie zurückzugewiesen.                                                                                 |
| `read-only`                      | `boolean`                                    | `false`                      | Der Schreibschutzschalter des Hosts. Eine Rolle `viewer`, `capabilities.edit` aus, ein signiertes Dokument oder eine Cloud-Datei, die sich nicht bearbeiten lässt, machen den Editor ebenfalls schreibgeschützt. |
| `file-name`                      | `string`                                     | `Document1.docx`             | Name in der Titelleiste, für Speichern und Herunterladen verwendet. Wird weitergeleitet, wenn er gesetzt oder geändert wird.                                                                                     |
| `review-author`                  | `string`                                     | `Author`                     | Autor von Änderungsverfolgung und Kommentaren.                                                                                                                                                                   |
| `review-display`                 | `'all' \| 'simple' \| 'final' \| 'original'` | `'all'`                      | Wie verfolgte Änderungen angezeigt werden.                                                                                                                                                                       |
| `locale`                         | `string`                                     | `'en'`                       | Oberflächensprache: `en`, `fr`, `de`, `es`, `zh-CN`, `ja`, `ko` oder eine Kennung, die auf eine davon abgebildet wird.                                                                                           |
| `theme`                          | `'light' \| 'dark' \| 'auto'`                | `'auto'`                     | Farbschema der Oberfläche; siehe [Theming](/de/theming).                                                                                                                                                         |
| `theme-colors`                   | `Partial<EditorTheme>`                       | keine                        | Überschreibungen, die als benutzerdefinierte Eigenschaften `--dve-*` angewendet werden.                                                                                                                          |
| `show-toolbar`                   | `boolean`                                    | `true`                       | Blendet die Multifunktionsleiste ein.                                                                                                                                                                            |
| `show-thumbnails`                | `boolean`                                    | `false`                      | Leiste mit Seitenminiaturen (Drucklayout).                                                                                                                                                                       |
| `hidden-actions`                 | `RibbonActionInput[]`                        | `[]`                         | Steuerelemente der Multifunktionsleiste, die über ihre Kennung ausgeblendet werden (`RIBBON_ACTION_IDS`).                                                                                                        |
| `ribbon-add-ins`                 | `RibbonAddInTab[]`                           | keine                        | Reiter des Hosts in der Multifunktionsleiste, nach denen von Word.                                                                                                                                               |
| `customization`                  | `WordCustomization \| null`                  | `null`                       | Funktionen, ausgeblendete Reiter, Backstage-Seiten und Befehle des Kontextmenüs. Halten Sie das Objekt stabil.                                                                                                   |
| `atomic-fields`                  | `boolean`                                    | `false`                      | Jedes Feld im Textkörper ist eine Einheit.                                                                                                                                                                       |
| `highlight-editable-controls`    | `boolean`                                    | `false`                      | Schattiert bearbeitbare Inhaltssteuerelemente im Drucklayout.                                                                                                                                                    |
| `content-lock-allows-formatting` | `boolean`                                    | `false`                      | Zeichenformatierung innerhalb von inhaltsgesperrten Steuerelementen.                                                                                                                                             |
| `field-shading`                  | `'never' \| 'always' \| 'selected'`          | `'never'`                    | Feldschattierung von Word (nur Anzeige).                                                                                                                                                                         |
| `decorations`                    | `DocxDecoration[]`                           | `[]`                         | Rahmen des Hosts über Zielen im Drucklayout (nur Anzeige).                                                                                                                                                       |
| `read-aloud`                     | `ReadAloudOptions \| null`                   | `null`                       | Optionen für Vorlesen (`stopOnEdit`).                                                                                                                                                                            |
| `collaboration`                  | `DocxCollaborationOptions \| null`           | `null`                       | Teilt das Dokument, solange er gesetzt ist, in einem Raum; `null` verlässt ihn. Halten Sie das Objekt stabil.                                                                                                    |
| `storage`                        | `DocumentStorage \| null`                    | `null`                       | Speicher des Hosts für Datei > Speichern und Öffnen.                                                                                                                                                             |
| `file-providers`                 | `CloudFileProvider[] \| null`                | `null`                       | Cloud-Orte in Datei > Öffnen.                                                                                                                                                                                    |
| `online-video-hosts`             | `string[] \| null`                           | `null`                       | Websites, die Einfügen > Online-Video einbetten darf.                                                                                                                                                            |
| `online-video-search`            | `OnlineVideoSearchProvider \| null`          | `null`                       | Videosuche des Hosts.                                                                                                                                                                                            |
| `building-blocks-store`          | `WordBuildingBlocksStore \| null`            | `null`                       | Bausteine, die alle Dokumente gemeinsam nutzen.                                                                                                                                                                  |
| `field-file-source`              | `WordFieldFileSource \| null`                | `null`                       | Öffnet für „Feld aktualisieren“ die in INCLUDETEXT und INCLUDEPICTURE genannten Dateien.                                                                                                                         |
| `document-signer`                | `PackageSigner \| null`                      | `null`                       | Signaturschlüssel für Signieren.                                                                                                                                                                                 |
| `fonts`                          | `HostFontsOption`                            | keine                        | Schriftdateien, die vor dem Layout registriert und im PDF-Export eingebettet werden.                                                                                                                             |
| `limits`                         | `DocxLoadLimits`                             | Standardwerte des Kerns      | Paketgrenzen für spätere Ladevorgänge.                                                                                                                                                                           |

`collaboration`, `customization`, `storage`, `fileProviders` und die anderen Objekte werden weitergeleitet, wenn sich das Objekt ändert. Halten Sie sie daher stabil, statt bei jeder Aktualisierung ein neues Literal zu erzeugen. Ein anderes Objekt `documentModel` ersetzt das Dokument; ändern Sie ein Modell nie an Ort und Stelle.

## Ereignisse

| Vue-Ereignis            | Payload                                          | Wann                                                                                               |
| ----------------------- | ------------------------------------------------ | -------------------------------------------------------------------------------------------------- |
| `@document-change`      | `DocumentModel`                                  | Das Dokument wurde bearbeitet.                                                                     |
| `@document-error`       | `Error`                                          | Laden, Speichern, Drucken oder eine Bearbeitung ist fehlgeschlagen.                                |
| `@document-warning`     | `string`                                         | Ein nicht schwerwiegender Hinweis.                                                                 |
| `@document-load`        | `{ model, fileName, source }`                    | Ein Dokument wird angezeigt und ist bereit (`source`: `file`, `cloud` oder `model`).               |
| `@live-status`          | `{ state, connection, received }`                | Live-Änderungen haben begonnen oder ihr Zustand hat sich geändert.                                 |
| `@dirty-change`         | `boolean`                                        | Nicht gespeicherte Änderungen sind entstanden oder wurden gelöscht.                                |
| `@page-change`          | `{ page, pageCount }`                            | Seite oder Seitenanzahl im Drucklayout hat sich geändert.                                          |
| `@zoom-change`          | `number`                                         | Der Zoom hat sich geändert, in Prozent.                                                            |
| `@mode-change`          | `{ mode, view }`                                 | Der Bearbeitungsmodus oder die Dokumentansicht hat sich geändert.                                  |
| `@readonly-change`      | `(readOnly, { readOnly, locked, hostReadOnly })` | Bearbeiten / Anzeigen hat sich geändert; spiegeln Sie `hostReadOnly`.                              |
| `@selection-change`     | `DocxSelectionRange \| null`                     | Die Auswahl im Textkörper hat sich bewegt.                                                         |
| `@field-select`         | `FieldSelection`                                 | Die Auswahl ist auf ein anderes Feld im Textkörper gewechselt.                                     |
| `@file-command`         | `CustomEvent<FileCommandDetail>`                 | Abbrechbar: `preventDefault()` übernimmt einen Dateibefehl.                                        |
| `@ribbon-action`        | `RibbonAction`                                   | Ein Steuerelement der Multifunktionsleiste wurde verwendet.                                        |
| `@ribbon-customize`     | `string[]`                                       | Die angezeigten Befehle der Multifunktionsleiste haben sich geändert; speichern Sie die Kennungen. |
| `@office-ribbon-add-in` | `{ tab, command }`                               | Ein Befehl eines Reiters des Hosts wurde gewählt.                                                  |
| `@collaboration-change` | `DocxCollaborationState`                         | Die Zusammenarbeit wurde gestartet, beendet, neu verbunden oder die Personen haben sich geändert.  |
| `@ready`                | `EditorHandle`                                   | Einmal, direkt nachdem der Editor eingebunden wurde (bevor ein Dokument geladen wird).             |
| `@load`                 | `{ model, fileName, source }`                    | Der gemeinsame Name von `@document-load`.                                                          |
| `@error`                | `Error`                                          | Der gemeinsame Name von `@document-error`.                                                         |

Der Handler von `file-command` erhält das abbrechbare Ereignis selbst, die anderen erhalten das Detail. Wenn Sie `readOnly` spiegeln, speichern Sie `hostReadOnly`, damit eine Rolle `viewer` in einem geteilten Raum nie zu Ihrer eigenen Einstellung wird.

Die letzten Zeilen sind die Standard-Lebenszyklus-Callbacks, die alle Bindings der Produkte teilen; jeder feuert einmal pro Ereignis, zusammen mit seinem Word-Namen.

## Das imperative Handle

Die Template-Ref ist das Handle (`EditorHandle`), das mit `defineExpose` bereitgestellt wird. Vor dem Einbinden liest `element` als `undefined`, und Methoden werfen einen Fehler.

```ts
const editor = ref<EditorHandle>();
onMounted(() => editor.value?.setView('print'));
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

`useWordEditorState(templateRef)` ist ein Composable über dieselbe Template-Ref, die auch das Handle nutzt. Es liefert ein schreibgeschütztes `shallowRef` mit einem Snapshot `WordEditorState` (`loading`, `dirty`, `mode`, `view`, `zoom`, `page`, `pageCount`, `canUndo`, `canRedo`, `selection`, `collaboration` und `fileName`); er ist `null` vor dem Einbinden und nach dem Entfernen und folgt der Ref, wenn die Komponente ersetzt wird.

```vue
<script setup lang="ts">
import { ref } from 'vue';
import { WordEditor, useWordEditorState, type EditorHandle } from 'docx-vue-viewer';
const editor = ref<EditorHandle>();
const state = useWordEditorState(editor);
</script>
<template>
	<WordEditor ref="editor" @ready="(handle) => handle.setZoom(120)" />
	<span
		>{{ state?.dirty ? 'Unsaved' : 'Saved' }}, page {{ state?.page }} of
		{{ state?.pageCount }}</span
	>
</template>
```

Die Ereignisse (`@dirty-change`, `@zoom-change`, `@mode-change` ...) funktionieren weiter, wenn Sie nur einen Wert brauchen.

## Building Blocks

`useViewerBuildingBlocks(options)` nimmt eine Ref, eine berechnete Ref oder einen Getter entgegen und liefert `canvasProps`, `handle` sowie die schreibgeschützten berechneten Refs `toolbarProps`, `navigationProps`, `statusProps`, `loading`, `error`, `mode`, `dirty`, `selection`, `collaboration` und `actions`. Es gibt die Engine mit seinem Effect-Scope frei.

```vue
<script setup lang="ts">
const { canvasProps, actions } = useViewerBuildingBlocks(() => ({
	documentModel: model.value,
	canEdit: true,
}));
</script>
<template>
	<button :disabled="!actions.availability.undo" @click="actions.undo()">Rückgängig</button>
	<DocumentCanvas v-bind="canvasProps" class="page" />
</template>
```

Jedes Feld und das Modell von `actions` finden Sie unter [Building Blocks](/de/building-blocks).

## Aufräumen

Der Editor wird in `onBeforeUnmount` zerstört: Listener werden entfernt, ein Raum, dem das Binding beigetreten ist, wird verlassen und das Element entfernt.

## Zusammenarbeit

Setzen Sie `collaboration`, um das geladene Dokument in einem Raum zu teilen, und `null`, um ihn zu verlassen; `collaboration-change` meldet den Zustand (`{ active, roomId, status, synced, people }`), und die Building Blocks halten ihn als `collaboration`. Eine Rolle `viewer` sperrt das Bearbeiten (`getMode()` liefert `view`). Siehe [Zusammenarbeit](/de/collaboration).

## Theming

`theme` ist `light`, `dark` oder `auto` (folgt dem nächsten Bereich `data-office-theme` und danach dem System). Die Oberfläche liest die gemeinsamen Tokens `--office-*`, sodass ein Vorfahre mit `data-office-theme` den Editor zusammen mit der übrigen Seite gestaltet; `themeColors` wendet die Überschreibungen `--dve-*` von Word darüber an. Theming ändert nie das Dokument. Siehe [Theming](/de/theming).

## Zusammenarbeit, Standardwerte und Assistent

Importieren Sie aus `docx-vue-viewer`: `useWordCollaboration`, `useWordAssistant`, `useAssistantBridge`, `provideOfficeDefaults`, `OfficeDefaultsProvider` und `useOfficeDefaults`. Die Composables nehmen die Template-Ref von `WordEditor` entgegen; `state` ist eine schreibgeschützte Ref.

```vue
<script setup lang="ts">
import { ref } from 'vue';
import {
	useWordCollaboration,
	useWordAssistant,
	WordEditor,
	type EditorHandle,
} from 'docx-vue-viewer';
const editor = ref<EditorHandle>();
const { state, join } = useWordCollaboration(editor);
const assistant = useWordAssistant(editor, { mode: 'review' });
</script>
<template>
	<WordEditor ref="editor" />
	<button @click="join({ roomId: 'report-1' })">Teilen</button>
</template>
```

Die Regeln, die Modi und die Grenzen stehen auf [Zusammenarbeit, Standardwerte und der Assistent](/de/host-features).
