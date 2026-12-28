# Framework-Bindings

Alle Bindings binden `<docx-editor>` über dieselbe Funktion `mountEditor` ein. Eine Zuweisung einer Eigenschaft ist ein externer Austausch des Dokuments und kein Bearbeitungsereignis. `document-change` liefert ein `DocumentModel` direkt, `document-error` liefert einen `Error`. Beide Ereignisse werden über die Shadow-Grenze hinweg weitergereicht.

Alle Bindings, einschließlich `mountEditorSurface`, akzeptieren `limits?: DocxLoadLimits`. Übergeben Sie zum Beispiel `limits: { maxInputBytes: 100 * 1024 * 1024 }`, um DOCX-Pakete bis 100 MiB statt der standardmäßigen 50 MiB zuzulassen. Ausgelassene Felder behalten ihre Standardwerte. Änderungen gelten für nachfolgende Ladevorgänge, einschließlich `load(bytes)` und Datei > Öffnen. Setzen Sie `<docx-editor>.limits`, wenn Sie das Element direkt verwenden.

React:

```tsx
import { WordEditor } from 'docx-react-viewer';
<WordEditor documentModel={model} readOnly={false} onDocumentChange={setModel} />;
```

`ref` stellt das [imperative Handle](#the-imperative-handle) bereit: `element`, `load(bytes)`, `save()`, `download()`, `markClean()`, `openCloudFile()`, `setLiveEnabled()`, `dirty` sowie die Mitglieder für Seite, Zoom, Verlauf und Modus.

Vue:

```vue
<script setup>
import { WordEditor } from 'docx-vue-viewer';
</script>
<template>
	<WordEditor :document-model="model" @document-change="model = $event" />
</template>
```

Angular:

```ts
import { WordEditorComponent } from 'docx-angular-viewer';
// Add WordEditorComponent to your standalone component imports.
```

```html
<word-editor [documentModel]="model" [readOnly]="false" (documentChange)="model = $event" />
```

Svelte 5:

```svelte
<script>
	import WordEditor from 'docx-svelte-viewer';
	let model = $state(initialDocument);
</script>

<WordEditor documentModel={model} ondocumentchange={(next) => (model = next)} />
```

SolidJS:

```tsx
import { createSignal } from 'solid-js';
import { WordEditor } from 'docx-solid-viewer';

function DocumentEditor() {
	const [model, setModel] = createSignal(initialDocument);
	return <WordEditor documentModel={model()} onDocumentChange={setModel} />;
}
```

Solid verwendet dieselben Optionen `documentModel`, `readOnly`, `locale`, `onDocumentChange` und `onDocumentError` wie der gemeinsame Adapter. Über `editorRef` erhalten Sie das [imperative Handle](#the-imperative-handle) des eingebundenen Editors. Der Besitzer der Solid-Komponente räumt den Editor und seine Listener auf, sobald die Komponente entfernt wird.

Custom Element:

```ts
import { registerDocxEditor } from 'docx-vanilla-viewer';
registerDocxEditor();
const element = document.createElement('docx-editor');
element.documentModel = model;
document.body.append(element);
```

Der Vanilla-Mount-Adapter wird aus `docx-vanilla-viewer` exportiert und liefert die Operationen update, destroy, load, save und element. Er verhindert Rücksetzungen durch Rückkopplung, wenn ein übergeordnetes Element das ausgegebene Modell zurückgibt. Für externe Modelländerungen übergeben Sie ein neues Objekt. Ein Modell direkt zu verändern wird als Reaktivitätsmechanismus nicht unterstützt.

Framework-Pakete verwenden ihre eigene native Lebenszyklus- und Ref-API. Keine Framework-Vorlage enthält eine Werkzeugleiste, einen Seitenrenderer oder eine Implementierung von Dokumentbefehlen. SSR-Importe registrieren keine Elemente; das Einbinden ist eine clientseitige Operation. Der aktuelle Browservertrag prüft die installierten Versionen, nicht jede frühere Peer-Version.

Setzen Sie die optionale Eigenschaft `locale` an jedem Framework-Editor, um die Multifunktionsleiste und die Suchsteuerelemente zu lokalisieren (`en`, `fr`, `de`, `es`, `zh-CN`, `ja` oder `ko`, zum Beispiel `locale="de"`). Das betrifft nur die Oberflächentexte und übersetzt keine Dokumentinhalte.

## Fensterrahmen und Dateibefehle {#window-chrome-and-file-commands}

Der Editor zeichnet im Shadow Root einen Fensterrahmen im Stil von Word: eine Titelleiste (Speichern, Rückgängig und Wiederholen in der Schnellzugriffsleiste, der Dateiname und der Speicherstatus sowie eine Befehlssuche mit dem Text "Tell me what you want to do"), den Wechsel zwischen Bearbeiten und Anzeigen, **Kommentare** und **Freigeben** am rechten Ende der Registerzeile der Multifunktionsleiste (wie in Word 365), einen Reiter **Datei** mit einer Backstage-Ansicht (Informationen mit Hinweisen zur Kompatibilität, Neu, Öffnen, Speichern, Kopie als DOCX speichern, Drucken) und eine Statusleiste (Seite, Wörter, Kompatibilitätshinweise, Web- bzw. Drucklayout und Zoom).

Setzen Sie `element.fileName`, um das geöffnete Dokument zu benennen. Dateibefehle werden zuerst als abbrechbares Ereignis `file-command` angekündigt, dessen `detail.command` den Wert `new`, `open`, `save`, `saveAs`, `export`, `exportText`, `exportPdf`, `print` oder `share` hat. Rufen Sie `preventDefault()` auf, um den Befehl in Ihrer Anwendung zu behandeln, zum Beispiel um in Ihren eigenen Speicher zu schreiben. Andernfalls verwendet der Editor seine nur im Browser verfügbare Standardlösung: einen Dateidialog, einen Download oder den Druckdialog. `share` (die Schaltfläche Freigeben) öffnet den Freigabedialog, den alle Office-Editoren verwenden: Sie starten eine Sitzung (Sitzungsname, Ihr Name und optional ein Server) oder treten einer Sitzung über einen Einladungslink oder den Sitzungsnamen bei. Danach können Sie den Einladungslink kopieren, sehen, wer in der Sitzung ist, und das Freigeben beenden. Dadurch wird die Eigenschaft `collaboration` gesetzt. Brechen Sie den Vorgang ab, um auf eigene Weise zu teilen. Wählen Sie **Anzeigen**, löst das `readonly-change` aus.

```ts
editor.fileName = 'Quarterly report.docx';
editor.addEventListener('file-command', (event) => {
	const { command } = (event as CustomEvent<{ command: string }>).detail;
	if (command === 'save') {
		event.preventDefault();
		void editor.save().then(uploadToMyStorage);
	}
});
```

## Speichern, Status „geändert“ und UI-Optionen {#saving-dirty-state-and-ui-options}

`save()` liefert ein `Blob` des serialisierten Dokuments (`saveBytes()` liefert das rohe `Uint8Array`). `download(fileName?)` speichert und startet einen Download im Browser. `dirty` und `dirty-change` melden nicht gespeicherte Änderungen. `dirty` wird bei `document-change` auf true gesetzt und nach Datei > Speichern, `download()`, dem Laden eines Dokuments oder `markClean()` auf false. `save()` allein hebt die Markierung nicht auf, weil nur der Host weiß, ob das Blob dauerhaft gespeichert wurde. Jeder Adapter stellt auf seinem Handle `save`, `download`, `markClean` und `dirty` bereit sowie `onDirtyChange` und `onPageChange` (oder das ereignisbasierte Gegenstück des Frameworks).

| Eigenschaft (Attribut)               | Standard | Wirkung                                                                                                                                                                                                                                                                                                                                                                                                                                         |
| ------------------------------------ | -------- | ----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `showThumbnails` (`show-thumbnails`) | `false`  | Linke Leiste mit Seitenminiaturen. Miniaturen brauchen das Drucklayout; in der Entwurfsansicht weist die Leiste darauf hin, statt Seiten aufzulisten.                                                                                                                                                                                                                                                                                           |
| `readAloud`                          | `null`   | Optionen für Vorlesen. `stopOnEdit` (Standard `false`) beendet die Wiedergabe auch bei einer Bearbeitung des Dokuments; Ersetzen, Laden oder Entfernen beendet sie immer.                                                                                                                                                                                                                                                                       |
| `showToolbar` (`show-toolbar`)       | `true`   | `show-toolbar="false"` blendet die Multifunktionsleiste aus; Titelleiste und Statusleiste bleiben.                                                                                                                                                                                                                                                                                                                                              |
| `hiddenActions`                      | `[]`     | Steuerelemente der Multifunktionsleiste, die über ihre stabile Kennung in Kebab-Case ausgeblendet werden (`RIBBON_ACTION_IDS`, zum Beispiel `'bold'`, `'insert-table'`, `'track-changes'`, `'paste'`, `'word-count'`). Leere Gruppen und Reiter werden ebenfalls ausgeblendet. Eine Farbschaltfläche und ihr Dropdown-Pfeil werden gemeinsam ausgeblendet. Unbekannte Kennungen werden ignoriert. Die Kennungen ändern sich nicht mit `locale`. |
| `ribbonAddIns`                       | keine    | Reiter, die der Host nach den integrierten Reitern hinzufügt; siehe [Reiter für Add-ins der Multifunktionsleiste](#ribbon-add-in-tabs).                                                                                                                                                                                                                                                                                                         |

**Veraltet:** Bevor es Kennungen gab, nahm `hiddenActions` die englische Beschriftung des Steuerelements entgegen (`'Bold'`, `'Insert table'`). Diese `LegacyRibbonLabel`-Zeichenketten werden noch für eine weitere Version akzeptiert: Sie werden in Kennungen umgewandelt, und das Element sendet pro Zuweisung ein `document-warning`. Das Lesen von `hiddenActions` liefert immer Kennungen. `ribbon-action`-Ereignisse haben nie Beschriftungen transportiert (ihr Detail wird über den Befehlstyp geschlüsselt), daher ändern sie sich nicht.

`page-change` (`{ page, pageCount }`) wird nur im Drucklayout ausgelöst. Die Seitenumbrüche stammen aus der eigenen Layout-Engine dieses Editors und sind eine Näherung, nicht der Seitenumbruch von Word. Die Statusleiste und die QuickInfos der Leiste weisen darauf hin.

## Reiter für Add-ins der Multifunktionsleiste {#ribbon-add-in-tabs}

Ein Host kann eigene Reiter der Multifunktionsleiste nach denen von Word hinzufügen, so wie es ein Office-Add-in tut. `ribbonAddIns` nimmt einfache Daten entgegen und ist eine Eigenschaft jedes Bindings. Ein ausgewählter Befehl führt seinen Callback `run` aus und wird über `onRibbonAddIn` gemeldet (Vue `office-ribbon-add-in`, Angular `ribbonAddIn`, Svelte `onribbonaddin`) mit `{ tab, command }`.

```tsx
const tabs = [
	{
		id: 'reports',
		label: 'Reports',
		groups: [
			{
				label: 'Export',
				commands: [
					{ id: 'export', label: 'Export', icon: 'save', run: () => exportReport() },
					{ id: 'options', label: 'Options', size: 'small' },
					{ id: 'send', label: 'Send', items: [{ id: 'send-mail', label: 'By mail' }] },
				],
			},
		],
	},
];

<WordEditor ribbonAddIns={tabs} onRibbonAddIn={({ tab, command }) => track(tab, command)} />;
```

`size: 'small'`-Befehle füllen Spalten zu dritt, und `items` erzeugt ein Dropdown-Menü. Wenn Sie einen gleichen Beschreibungsblock erneut übergeben, wie es ein Framework bei jedem Render tut, bleiben die Bereiche erhalten und nur die Callbacks werden ersetzt. Lassen Sie die Eigenschaft weg, werden die Reiter entfernt. Ein Reiter darf nicht die Kennung eines integrierten Reiters verwenden, und seine Befehle erreichen nie die eigene Befehlsbehandlung des Editors. Derselbe Beschreibungsblock (`RibbonAddInTab`, aus `ooxml-core/ribbon`, von jedem Framework-Paket wieder exportiert) funktioniert in den Editoren für Word, Excel, PowerPoint und Visio. Der Editor enthält keinen Add-in-Reiter.

## Binding-Eigenschaften und -Ereignisse {#binding-props-and-events}

Jeder Framework-Adapter leitet dieselben Elementeigenschaften weiter und sendet dieselben Ereignisse erneut aus. Deshalb bedeuten die folgenden Namen in jedem Binding dasselbe. Die Ereignisnamen sind die des Elements (`file-command`); jedes Framework schreibt sie in seiner eigenen Form.

| Elementeigenschaft | React / Solid / Vanilla | Vue-Eigenschaft | Angular-Input   | Svelte-Eigenschaft |
| ------------------ | ----------------------- | --------------- | --------------- | ------------------ |
| `fileName`         | `fileName`              | `fileName`      | `fileName`      | `fileName`         |
| `reviewAuthor`     | `reviewAuthor`          | `reviewAuthor`  | `reviewAuthor`  | `reviewAuthor`     |
| `reviewDisplay`    | `reviewDisplay`         | `reviewDisplay` | `reviewDisplay` | `reviewDisplay`    |
| `themeColors`      | `themeColors`           | `themeColors`   | `themeColors`   | `themeColors`      |

`fileName`, `reviewAuthor` und `themeColors` werden weitergeleitet, sobald die Eigenschaft gesetzt wird oder sich ändert. So wird eine über Datei > Öffnen vorgenommene Umbenennung nicht durch ein erneutes Rendern mit dem alten Namen zurückgesetzt.

Auch Änderungen an `reviewDisplay` werden weitergeleitet. Verwenden Sie `final`, um das Dokument ohne Markup zu öffnen, auch in einer schreibgeschützten Vorschau.

Die übrigen Eigenschaften werden in jedem Binding unter ihrem eigenen Namen gleich weitergeleitet: `documentModel`, `readOnly`, `locale`, `theme`, `showThumbnails`, `atomicFields`, `highlightEditableControls`, `contentLockAllowsFormatting`, `fieldShading`, `decorations`, `readAloud`, `showToolbar`, `hiddenActions`, `ribbonAddIns`, `collaboration`, `storage`, `fileProviders`, `onlineVideoHosts`, `onlineVideoSearch`, `buildingBlocksStore`, `fieldFileSource`, `documentSigner`, `fonts`, `limits` und `customization`. Ihre Bedeutung steht in [der Element-API](/de/api). Die vollständige Liste ist `EDITOR_PROP_KEYS` im gemeinsamen Vertrag (`viewers/docx/packages/bindings/src/contract.ts`).

| Elementereignis        | React / Solid / Vanilla-Option      | Vue-Ereignis           | Angular-Output        | Svelte-Callback         |
| ---------------------- | ----------------------------------- | ---------------------- | --------------------- | ----------------------- |
| `document-change`      | `onDocumentChange(model)`           | `document-change`      | `documentChange`      | `ondocumentchange`      |
| `document-error`       | `onDocumentError(error)`            | `document-error`       | `documentError`       | `ondocumenterror`       |
| `page-change`          | `onPageChange(detail)`              | `page-change`          | `pageChange`          | `onpagechange`          |
| `dirty-change`         | `onDirtyChange(dirty)`              | `dirty-change`         | `dirtyChange`         | `ondirtychange`         |
| `office-ribbon-add-in` | `onRibbonAddIn(detail)`             | `office-ribbon-add-in` | `ribbonAddIn`         | `onribbonaddin`         |
| `collaboration-change` | `onCollaborationChange(state)`      | `collaboration-change` | `collaborationChange` | `oncollaborationchange` |
| `field-select`         | `onFieldSelect(field)`              | `field-select`         | `fieldSelect`         | `onfieldselect`         |
| `selection-change`     | `onSelectionChange(range)`          | `selection-change`     | `selectionChange`     | `onselectionchange`     |
| `file-command`         | `onFileCommand(event)`              | `file-command`         | `fileCommand`         | `onfilecommand`         |
| `document-warning`     | `onDocumentWarning(message, event)` | `document-warning`     | `documentWarning`     | `ondocumentwarning`     |
| `readonly-change`      | `onReadOnlyChange(readOnly)`        | `readonly-change`      | `readOnlyChange`      | `onreadonlychange`      |
| `ribbon-action`        | `onRibbonAction(detail)`            | `ribbon-action`        | `ribbonAction`        | `onribbonaction`        |
| `ribbon-customize`     | `onRibbonCustomize(ids)`            | `ribbon-customize`     | `ribbonCustomize`     | `onribboncustomize`     |
| `document-load`        | `onDocumentLoad(detail)`            | `document-load`        | `documentLoad`        | `ondocumentload`        |
| `live-status`          | `onLiveStatus(detail)`              | `live-status`          | `liveStatus`          | `onlivestatus`          |
| `zoom-change`          | `onZoomChange(percent)`             | `zoom-change`          | `zoomChange`          | `onzoomchange`          |
| `mode-change`          | `onModeChange(detail)`              | `mode-change`          | `modeChange`          | `onmodechange`          |

`file-command` ist abbrechbar. Deshalb erhält sein Handler das Ereignis selbst und nicht dessen Detail. Rufen Sie `event.preventDefault()` auf, um einen Dateibefehl zu übernehmen (Speichern, Öffnen, Neu und so weiter). `event.detail.command` gibt an, welcher Befehl es ist. Die Handler von Vue, Angular und Svelte erhalten dasselbe `CustomEvent`-Objekt. `document-warning` übergibt `(message, event)`: Die [Hinweise eines freigegebenen Dokuments](/collaboration#notices) zeigt der Editor selbst; `event.preventDefault()` verhindert das, wenn Sie sie anzeigen (in Angular über das DOM-Ereignis, `(document-warning)="..."`). Die anderen Ereignisse übergeben ihr Detail direkt.

## Das imperative Handle {#the-imperative-handle}

Jeder Adapter stellt ein Handle (`EditorHandle`) mit denselben Mitgliedern bereit (`EDITOR_HANDLE_KEYS` im gemeinsamen Vertrag): die React-`ref`, die Vue-Template-Ref, die Angular-Komponenteninstanz (`viewChild`), der Solid-Callback `editorRef`, die Exporte der Svelte-Komponente (`bind:this`) und das Objekt, das `mountEditor` zurückgibt. Die Building Blocks liefern dasselbe Handle als `handle`.

| Mitglied                                                 | Typ                          | Was es tut                                                                                                                                |
| -------------------------------------------------------- | ---------------------------- | ----------------------------------------------------------------------------------------------------------------------------------------- |
| `element`                                                | `DocxEditorElement`          | Das eingebundene `<docx-editor>` für alles, was das Handle nicht umschließt ([Element-API](/de/api)).                                     |
| `load(bytes)`                                            | `Promise<void>`              | Öffnet DOCX-, DOC- oder PDF-Bytes; danach folgt `document-load`.                                                                          |
| `save()`                                                 | `Promise<Blob>`              | Das gespeicherte Dokument. Hebt `dirty` nicht auf; rufen Sie `markClean()` auf, sobald Sie es dauerhaft gespeichert haben.                |
| `download(fileName?)`                                    | `Promise<void>`              | Speichert, lädt herunter und markiert das Dokument als unverändert.                                                                       |
| `markClean()`                                            | `void`                       | Erklärt den Inhalt für gespeichert.                                                                                                       |
| `openCloudFile(file)`                                    | `Promise<void>`              | Öffnet eine Datei aus einem `CloudFileProvider`, so wie Datei > Öffnen es tut.                                                            |
| `setLiveEnabled(isEnabled)`                              | `void`                       | Schaltet automatisches Speichern und Live-Änderungen um.                                                                                  |
| `dirty`                                                  | `boolean`                    | Nicht gespeicherte Änderungen. Ein einfacher Getter: Reagieren Sie mit `onDirtyChange` (oder dem `dirty` der Building Blocks) darauf.     |
| `getPage()`, `getPageCount()`                            | `number`                     | Seite und Seitenanzahl im Drucklayout (näherungsweise Seitenumbruch); `1` ohne Seiten.                                                    |
| `goToPage(page)`, `nextPage()`, `previousPage()`         | `boolean`                    | Blättert durch die Seiten des Drucklayouts; `false`, wenn es nirgendwohin geht.                                                           |
| `getZoom()`, `setZoom(percent)`, `zoomIn()`, `zoomOut()` | `number` / `boolean`         | Der Zoom in Prozent, begrenzt auf 25 bis 200, in Schritten von 10.                                                                        |
| `undo()`, `redo()`, `canUndo()`, `canRedo()`             | `boolean`                    | Der Bearbeitungsverlauf; `false` bei Schreibschutz, während des Ladens oder wenn es nichts rückgängig zu machen oder zu wiederholen gibt. |
| `getSelection()`                                         | `DocxSelectionRange \| null` | Die Auswahl im Textkörper in Automatisierungspositionen (`getSelectionRange()` am Element).                                               |
| `getMode()`, `setMode(mode)`                             | `'edit' \| 'view'`           | Der wirksame Bearbeitungsmodus; `setMode` setzt den Schreibschutzschalter des Hosts (eine Rollensperre bleibt bestehen).                  |
| `getView()`, `setView(view)`                             | `DocumentView` / `boolean`   | Die Dokumentansicht (`print`, `draft`, `web`, `read`, `outline`, `focus`).                                                                |

Bevor der Editor eingebunden und nachdem er entfernt wurde, wirft jede Methode `Editor is not mounted` (die asynchronen lehnen ab), `markClean()` tut nichts und `dirty` liefert `false`. Vue und Angular liefern `element` bis dahin als `undefined`. Führen Sie Code, der ein Dokument braucht, aus `onDocumentLoad` aus (Vue `@document-load`, Angular `(documentLoad)`, Svelte `ondocumentload`): Dann beschreiben Seitenanzahl, Zoom und Auswahl das neue Dokument.

## Reaktiver Zustand {#reactive-state}

Jedes Binding hat einen Zugriff auf den Zustand des Editors, einen Snapshot `WordEditorState` mit `dirty`, `mode`, `view`, `zoom`, `page`, `pageCount`, `canUndo`, `canRedo`, `selection`, `collaboration`, `loading` und `fileName`. Er ist `null`, bevor der Editor eingebunden und nachdem er entfernt wurde, und er behält dasselbe Objekt, solange sich nichts geändert hat. Ein Host rendert also nur bei einer echten Änderung neu:

| Framework     | Zugriff                                                                                         |
| ------------- | ----------------------------------------------------------------------------------------------- |
| React         | `useWordEditorState(ref)`                                                                       |
| Vue           | `useWordEditorState(templateRef)`, ein schreibgeschütztes `shallowRef`                          |
| Solid         | `createWordEditorState(handleAccessor)`, ein Accessor                                           |
| Angular       | das schreibgeschützte `state`-Signal von `WordEditorComponent` und `WordEditorSignalsComponent` |
| Svelte        | der Store `getState()` der Komponente oder `useWordEditorState(() => element)` aus `/runes`     |
| Vanilla       | `createWordEditorState(element)`: `current`, `subscribe(run)`, `dispose()`                      |
| Web Component | die Ereignisse oder `createWordEditorState(element)` aus `docx-vanilla-viewer`                  |

Jedes Binding nimmt außerdem die Standard-Lebenszyklus-Callbacks entgegen, die alle Binding-Pakete der Produkte teilen: `onReady(handle)` einmal nach dem Einbinden sowie `onLoad` und `onError`, die gemeinsamen Namen von `onDocumentLoad` und `onDocumentError` (Angular hat keinen `load`-Output, weil `load` die Methode des Handles ist; verwenden Sie `documentLoad`). `onDirtyChange`, `onModeChange`, `onZoomChange` und `onSelectionChange` sind Word-eigene Ereignisse unter denselben Namen, sodass nichts doppelt ausgelöst wird.

Angular hat außerdem `WordEditorSignalsComponent` (`<word-editor-signals>`), geschrieben mit signalbasierten `input()`s, einem `model()` für `[(readOnly)]`, `output()`s und einem Feld `handle`; siehe die [Angular-Seite](/de/frameworks/angular#signal-component). `WordEditorComponent` behält seine Felder `@Input` / `EventEmitter`.

Die Einzelwert-Ereignisse (`onDirtyChange`, `onPageChange`, `onZoomChange`, `onModeChange`, `onSelectionChange`, `onCollaborationChange`) funktionieren weiterhin für einen Host, der nur einen Wert braucht. Die [Building Blocks](/de/building-blocks) verwalten ihren eigenen Zustand als native reaktive Werte (React-State, Vue-Computed-Refs, Angular-Signale, Svelte-Stores oder Runes, Solid-Accessors), zusammen mit einem Objekt `actions`, dessen `availability` angibt, welche Operationen jetzt ausgeführt werden können.

## Aufräumen {#cleanup}

Jeder Adapter zerstört den Editor mit seinem Besitzer: React beim Unmount, Vue in `onBeforeUnmount`, Angular in `ngOnDestroy`, Svelte beim Zerstören der Action, Solid in `onCleanup` und `mountEditor` bei `destroy()`. Das Zerstören entfernt jeden Listener, verlässt einen Raum für Zusammenarbeit, dem das Binding beigetreten ist (eine Sitzung, die der Host selbst gestartet hat, bleibt Sache des Hosts), und entfernt das Element. Das Ereignis `collaboration-change`, das das Verlassen meldet, erreicht den Host trotzdem.

## Zusammenarbeit, Standardwerte und der Assistent

Die Hooks für die Zusammenarbeit, die Provider für Theme und Sprache sowie die Assistenten-Brücke haben in jedem Paket dieselben Namen: `useWordCollaboration`, `useWordAssistant`, `OfficeDefaultsProvider` (oder `provideOfficeDefaults`, `setOfficeDefaults`) und `createAssistantBridge`. Die Imports jedes Frameworks stehen auf seiner Leitfadenseite; das Verhalten steht unter [Zusammenarbeit, Standardwerte und der Assistent](/de/host-features).
