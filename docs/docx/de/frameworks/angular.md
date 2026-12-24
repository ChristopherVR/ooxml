# Angular

`WordEditorComponent` (`<word-editor>`) ist eine eigenständige Komponente: ein `@Input` pro Editor-Prop, ein `@Output` pro Ereignis, und die Mitglieder des Handles an der Komponenteninstanz.

[Demo ausprobieren](/demo-angular/) · [Binding-Vertrag](/de/bindings) · [Element-API](/de/api)

## Installation

```bash
npm install docx-angular-viewer
```

Peer-Abhängigkeit: `@angular/core` ab Version 19. Das Paket bringt `docx-core`, `ooxml-core` und `ooxml-ui` mit und reicht die Word-Modell-API (`createDocument`, `loadDocument`, `loadDocx`, `saveDocx` sowie die Typen) weiter, sodass eine Installation genügt. Verwenden Sie pro Anwendung ein Word-Editor-Paket: Jedes registriert dasselbe Element `<docx-editor>`. Der Editor gestaltet sich in seinem eigenen Shadow Root selbst; geben Sie seinem Host eine Höhe.

## Verwendung

```ts
import { Component, viewChild } from '@angular/core';
import { createDocument, WordEditorComponent } from 'docx-angular-viewer';

@Component({
	standalone: true,
	imports: [WordEditorComponent],
	template: `
		<button (click)="editor().zoomIn()">Vergrößern ({{ zoom }}%)</button>
		<word-editor
			class="editor"
			[documentModel]="model"
			[(readOnly)]="readOnly"
			(documentChange)="model = $event"
			(zoomChange)="zoom = $event"
			(documentLoad)="onLoad()"
		/>
	`,
})
export class EditorComponent {
	readonly editor = viewChild.required(WordEditorComponent);
	model = createDocument();
	readOnly = false;
	zoom = 100;
	onLoad() {
		console.log(this.editor().getPageCount());
	}
}
```

## Props

Jede Prop ist optional.

| Input                           | Typ                                          | Standard                     | Wirkung                                                                                                                                                                                                          |
| ------------------------------- | -------------------------------------------- | ---------------------------- | ---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `[documentModel]`               | `DocumentModel`                              | keiner (ein leeres Dokument) | Das anzuzeigende Dokument. Ein anderes Objekt ersetzt das Dokument; das vom Editor ausgegebene Modell wird nie zurückzugewiesen.                                                                                 |
| `[readOnly]`                    | `boolean`                                    | `false`                      | Der Schreibschutzschalter des Hosts. Eine Rolle `viewer`, `capabilities.edit` aus, ein signiertes Dokument oder eine Cloud-Datei, die sich nicht bearbeiten lässt, machen den Editor ebenfalls schreibgeschützt. |
| `[fileName]`                    | `string`                                     | `Document1.docx`             | Name in der Titelleiste, für Speichern und Herunterladen verwendet. Wird weitergeleitet, wenn er gesetzt oder geändert wird.                                                                                     |
| `[reviewAuthor]`                | `string`                                     | `Author`                     | Autor von Änderungsverfolgung und Kommentaren.                                                                                                                                                                   |
| `[reviewDisplay]`               | `'all' \| 'simple' \| 'final' \| 'original'` | `'all'`                      | Wie verfolgte Änderungen angezeigt werden.                                                                                                                                                                       |
| `[locale]`                      | `string`                                     | `'en'`                       | Oberflächensprache: `en`, `fr`, `de`, `es`, `zh-CN`, `ja`, `ko` oder eine Kennung, die auf eine davon abgebildet wird.                                                                                           |
| `[theme]`                       | `'light' \| 'dark' \| 'auto'`                | `'auto'`                     | Farbschema der Oberfläche; siehe [Theming](/de/theming).                                                                                                                                                         |
| `[themeColors]`                 | `Partial<EditorTheme>`                       | keine                        | Überschreibungen, die als benutzerdefinierte Eigenschaften `--dve-*` angewendet werden.                                                                                                                          |
| `[showToolbar]`                 | `boolean`                                    | `true`                       | Blendet die Multifunktionsleiste ein.                                                                                                                                                                            |
| `[showThumbnails]`              | `boolean`                                    | `false`                      | Leiste mit Seitenminiaturen (Drucklayout).                                                                                                                                                                       |
| `[hiddenActions]`               | `RibbonActionInput[]`                        | `[]`                         | Steuerelemente der Multifunktionsleiste, die über ihre Kennung ausgeblendet werden (`RIBBON_ACTION_IDS`).                                                                                                        |
| `[ribbonAddIns]`                | `RibbonAddInTab[]`                           | keine                        | Reiter des Hosts in der Multifunktionsleiste, nach denen von Word.                                                                                                                                               |
| `[customization]`               | `WordCustomization \| null`                  | `null`                       | Funktionen, ausgeblendete Reiter, Backstage-Seiten und Befehle des Kontextmenüs. Halten Sie das Objekt stabil.                                                                                                   |
| `[atomicFields]`                | `boolean`                                    | `false`                      | Jedes Feld im Textkörper ist eine Einheit.                                                                                                                                                                       |
| `[highlightEditableControls]`   | `boolean`                                    | `false`                      | Schattiert bearbeitbare Inhaltssteuerelemente im Drucklayout.                                                                                                                                                    |
| `[contentLockAllowsFormatting]` | `boolean`                                    | `false`                      | Zeichenformatierung innerhalb von inhaltsgesperrten Steuerelementen.                                                                                                                                             |
| `[fieldShading]`                | `'never' \| 'always' \| 'selected'`          | `'never'`                    | Feldschattierung von Word (nur Anzeige).                                                                                                                                                                         |
| `[decorations]`                 | `DocxDecoration[]`                           | `[]`                         | Rahmen des Hosts über Zielen im Drucklayout (nur Anzeige).                                                                                                                                                       |
| `[readAloud]`                   | `ReadAloudOptions \| null`                   | `null`                       | Optionen für Vorlesen (`stopOnEdit`).                                                                                                                                                                            |
| `[collaboration]`               | `DocxCollaborationOptions \| null`           | `null`                       | Teilt das Dokument, solange er gesetzt ist, in einem Raum; `null` verlässt ihn. Halten Sie das Objekt stabil.                                                                                                    |
| `[storage]`                     | `DocumentStorage \| null`                    | `null`                       | Speicher des Hosts für Datei > Speichern und Öffnen.                                                                                                                                                             |
| `[fileProviders]`               | `CloudFileProvider[] \| null`                | `null`                       | Cloud-Orte in Datei > Öffnen.                                                                                                                                                                                    |
| `[onlineVideoHosts]`            | `string[] \| null`                           | `null`                       | Websites, die Einfügen > Online-Video einbetten darf.                                                                                                                                                            |
| `[onlineVideoSearch]`           | `OnlineVideoSearchProvider \| null`          | `null`                       | Videosuche des Hosts.                                                                                                                                                                                            |
| `[buildingBlocksStore]`         | `WordBuildingBlocksStore \| null`            | `null`                       | Bausteine, die alle Dokumente gemeinsam nutzen.                                                                                                                                                                  |
| `[fieldFileSource]`             | `WordFieldFileSource \| null`                | `null`                       | Öffnet für „Feld aktualisieren“ die in INCLUDETEXT und INCLUDEPICTURE genannten Dateien.                                                                                                                         |
| `[documentSigner]`              | `PackageSigner \| null`                      | `null`                       | Signaturschlüssel für Signieren.                                                                                                                                                                                 |
| `[fonts]`                       | `HostFontsOption`                            | keine                        | Schriftdateien, die vor dem Layout registriert und im PDF-Export eingebettet werden.                                                                                                                             |
| `[limits]`                      | `DocxLoadLimits`                             | Standardwerte des Kerns      | Paketgrenzen für spätere Ladevorgänge.                                                                                                                                                                           |

`collaboration`, `customization`, `storage`, `fileProviders` und die anderen Objekte werden weitergeleitet, wenn sich das Objekt ändert. Halten Sie sie daher stabil, statt bei jeder Aktualisierung ein neues Literal zu erzeugen. Ein anderes Objekt `documentModel` ersetzt das Dokument; ändern Sie ein Modell nie an Ort und Stelle.

## Ereignisse

| Output                  | Payload                                          | Wann                                                                                               |
| ----------------------- | ------------------------------------------------ | -------------------------------------------------------------------------------------------------- |
| `(documentChange)`      | `DocumentModel`                                  | Das Dokument wurde bearbeitet.                                                                     |
| `(documentError)`       | `Error`                                          | Laden, Speichern, Drucken oder eine Bearbeitung ist fehlgeschlagen.                                |
| `(documentWarning)`     | `string`                                         | Ein nicht schwerwiegender Hinweis.                                                                 |
| `(documentLoad)`        | `{ model, fileName, source }`                    | Ein Dokument wird angezeigt und ist bereit (`source`: `file`, `cloud` oder `model`).               |
| `(liveStatus)`          | `{ state, connection, received }`                | Live-Änderungen haben begonnen oder ihr Zustand hat sich geändert.                                 |
| `(dirtyChange)`         | `boolean`                                        | Nicht gespeicherte Änderungen sind entstanden oder wurden gelöscht.                                |
| `(pageChange)`          | `{ page, pageCount }`                            | Seite oder Seitenanzahl im Drucklayout hat sich geändert.                                          |
| `(zoomChange)`          | `number`                                         | Der Zoom hat sich geändert, in Prozent.                                                            |
| `(modeChange)`          | `{ mode, view }`                                 | Der Bearbeitungsmodus oder die Dokumentansicht hat sich geändert.                                  |
| `(readOnlyChange)`      | `(readOnly, { readOnly, locked, hostReadOnly })` | Bearbeiten / Anzeigen hat sich geändert; spiegeln Sie `hostReadOnly`.                              |
| `(selectionChange)`     | `DocxSelectionRange \| null`                     | Die Auswahl im Textkörper hat sich bewegt.                                                         |
| `(fieldSelect)`         | `FieldSelection`                                 | Die Auswahl ist auf ein anderes Feld im Textkörper gewechselt.                                     |
| `(fileCommand)`         | `CustomEvent<FileCommandDetail>`                 | Abbrechbar: `preventDefault()` übernimmt einen Dateibefehl.                                        |
| `(ribbonAction)`        | `RibbonAction`                                   | Ein Steuerelement der Multifunktionsleiste wurde verwendet.                                        |
| `(ribbonCustomize)`     | `string[]`                                       | Die angezeigten Befehle der Multifunktionsleiste haben sich geändert; speichern Sie die Kennungen. |
| `(ribbonAddIn)`         | `{ tab, command }`                               | Ein Befehl eines Reiters des Hosts wurde gewählt.                                                  |
| `(collaborationChange)` | `DocxCollaborationState`                         | Die Zusammenarbeit wurde gestartet, beendet, neu verbunden oder die Personen haben sich geändert.  |
| `(ready)`               | `EditorHandle`                                   | Einmal, direkt nachdem der Editor eingebunden wurde (bevor ein Dokument geladen wird).             |
| `(error)`               | `Error`                                          | Der gemeinsame Name von `(documentError)`.                                                         |

Der Handler von `file-command` erhält das abbrechbare Ereignis selbst, die anderen erhalten das Detail. Wenn Sie `readOnly` spiegeln, speichern Sie `hostReadOnly`, damit eine Rolle `viewer` in einem geteilten Raum nie zu Ihrer eigenen Einstellung wird.

Die letzten Zeilen sind die Standard-Lebenszyklus-Callbacks, die alle Bindings der Produkte teilen; jeder feuert einmal pro Ereignis, zusammen mit seinem Word-Namen. Es gibt keinen Output `(load)`: `load` ist die Methode des Handles, die Bytes öffnet, daher hören Sie auf `(documentLoad)`.

## Das imperative Handle

Die Komponenteninstanz ist das Handle: Sie erreichen es mit `viewChild(WordEditorComponent)` (oder `@ViewChild`). `element` ist `undefined`, bis die Ansicht initialisiert ist; Methoden werfen vorher einen Fehler.

```ts
this.editor().setMode('view');
const page = this.editor().getPage();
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

Der `state` der Komponente ist ein Signal mit einem Snapshot `WordEditorState` (`loading`, `dirty`, `mode`, `view`, `zoom`, `page`, `pageCount`, `canUndo`, `canRedo`, `selection`, `collaboration` und `fileName`); er ist `null`, bevor die Ansicht initialisiert ist und nach dem Zerstören, und behält seine Identität, solange sich nichts geändert hat. `handle` ist das Handle als ein Objekt.

```ts
readonly editor = viewChild.required(WordEditorComponent);
readonly saved = computed(() => !this.editor().state()?.dirty);
```

`state` ist schreibgeschützt (`Signal`, nicht `WritableSignal`): Der Editor schreibt es, der Host liest es.

Inputs und Outputs von `WordEditorComponent` sind Felder `@Input` / `EventEmitter`, daher kann ein Host einen Input im Code zuweisen (`editor.readOnly = true`) und einen Output mit RxJS weiterleiten. Template-Bindings, `setInput` und `[(readOnly)]` funktionieren wie bei jeder Komponente, und `toSignal(editor.zoomChange)` macht aus einem Output ein Signal.

### Signal-Komponente {#signal-component}

`WordEditorSignalsComponent` (`<word-editor-signals>`) ist derselbe Editor, mit Signalen geschrieben: Jeder Input ist ein `input()`, `readOnly` ist ein `model()` (daher funktioniert `[(readOnly)]`), jeder Output ist ein `output()`, der Zustand ist dasselbe schreibgeschützte Signal `state`, und das Handle ist sein Feld `handle` statt Methoden der Klasse. Seine Inputs und Outputs tragen dieselben Namen wie die von `WordEditorComponent`, einschließlich `documentLoad`. Binden Sie seine Inputs in einem Template oder mit `setInput` (ein Input-Signal kann nicht im Code zugewiesen werden), und abonnieren Sie einen Output mit `subscribe`, das ein `OutputRefSubscription` statt eines RxJS-Objekts liefert (`outputToObservable` wandelt es um). `WordEditorComponent` ist unverändert, bestehende Hosts funktionieren also weiter; wählen Sie eines der beiden.

```ts
@Component({
	standalone: true,
	imports: [WordEditorSignalsComponent],
	template: `
		<word-editor-signals
			#editor
			[documentModel]="model()"
			[(readOnly)]="locked"
			(documentLoad)="opened($event)"
		/>
		<button (click)="editor.handle.undo()" [disabled]="!editor.state()?.canUndo">Rückgängig</button>
	`,
})
export class DocumentComponent {
	readonly model = input<DocumentModel>();
	readonly locked = signal(false);
	opened(detail: DocxDocumentLoadDetail) {
		console.log(detail);
	}
}
```

Das Paket wird ohne den Angular-Compiler kompiliert, daher trägt jedes Signalfeld auch die Decorator-Metadaten, die der Compiler ergänzen würde (ein signalbasierter `@Input` und ein `@Output`, angewendet über Aliase, die eine Ahead-of-time-Kompilierung ignoriert); es funktioniert gleichermaßen in AOT- und JIT-Anwendungen.

## Building Blocks

Stellen Sie `ViewerBuildingBlocks` pro Host-Komponente bereit und rufen Sie `createViewerBuildingBlocks(() => options)` in einem Injection-Kontext auf. Er stellt schreibgeschützte Signale `toolbarProps`, `navigationProps`, `statusProps`, `loading`, `error`, `mode`, `dirty`, `selection`, `collaboration` und `actions` bereit, dazu die `canvasProps` für `<word-document-canvas>`, das `handle` sowie die Emitter `documentChange`, `documentError`, `dirtyChange` und `pageChange`.

```html
<button [disabled]="!blocks.actions().availability.undo" (click)="blocks.actions().undo()">
	Rückgängig
</button>
<word-document-canvas [canvasProps]="blocks.canvasProps" />
```

Jedes Feld und das Modell von `actions` finden Sie unter [Building Blocks](/de/building-blocks).

## Aufräumen

`ngOnDestroy` zerstört den Editor: Listener werden entfernt, ein Raum, dem das Binding beigetreten ist, wird verlassen und das Element entfernt. Der Building-Blocks-Dienst wird über `DestroyRef` freigegeben.

## Zusammenarbeit

Setzen Sie `collaboration`, um das geladene Dokument in einem Raum zu teilen, und `null`, um ihn zu verlassen; `collaboration-change` meldet den Zustand (`{ active, roomId, status, synced, people }`), und die Building Blocks halten ihn als `collaboration`. Eine Rolle `viewer` sperrt das Bearbeiten (`getMode()` liefert `view`). Siehe [Zusammenarbeit](/de/collaboration).

## Theming

`theme` ist `light`, `dark` oder `auto` (folgt dem nächsten Bereich `data-office-theme` und danach dem System). Die Oberfläche liest die gemeinsamen Tokens `--office-*`, sodass ein Vorfahre mit `data-office-theme` den Editor zusammen mit der übrigen Seite gestaltet; `themeColors` wendet die Überschreibungen `--dve-*` von Word darüber an. Theming ändert nie das Dokument. Siehe [Theming](/de/theming).

## Zusammenarbeit, Standardwerte und Assistent

Importieren Sie aus `docx-angular-viewer`: `injectWordCollaboration`, `injectWordAssistant`, `provideOfficeDefaults` und `injectOfficeDefaults`. Rufen Sie die Injektoren in einem Injektionskontext auf, etwa in einem Feldinitialisierer, und übergeben Sie das Signal `viewChild` des Editors. Sowohl `WordEditorComponent` als auch `WordEditorSignalsComponent` nehmen die Standardwerte an.

```ts
providers: [provideOfficeDefaults(() => ({ theme: 'dark', locale: 'de' }))];

export class HostComponent {
	private readonly editor = viewChild(WordEditorComponent);
	protected readonly sharing = injectWordCollaboration(this.editor);
	protected readonly assistant = injectWordAssistant(this.editor, () => ({ mode: 'review' }));
}
```

`state` ist auf beiden ein Signal. Die Eingaben `locale` und `theme` liefern `undefined`, bis sie gesetzt werden; der Editor startet trotzdem mit `en` und `auto`. Die Regeln, die Modi und die Grenzen stehen auf [Zusammenarbeit, Standardwerte und der Assistent](/de/host-features).
