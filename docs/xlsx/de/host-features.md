# Zusammenarbeit, Standardwerte und Assistent

Jedes Framework-Paket stellt Ihrer Anwendung neben dem Editor drei Hilfsfunktionen bereit:

- **Hooks für die Zusammenarbeit** melden, wer sich im Raum befindet, und lassen Ihre eigene Schaltfläche „Freigeben“ dem Raum beitreten oder ihn verlassen.
- **Ein Provider für Standardwerte** legt Design, Farben und Sprache für jeden Editor darunter fest.
- **Eine Assistenten-Bridge** stellt die Arbeitsmappen-Werkzeuge einem Modell bereit, das Sie selbst mitbringen, und hält jede Änderung zurück, bis eine Person sie genehmigt.

Die Hilfsfunktionen arbeiten über das Editor-Element. Das Paket liefert kein Chat-Panel, enthält keinen Modellanbieter und sendet für den Assistenten keine Netzwerkanfrage. Die Freigabe spricht nur mit dem Server, den Sie angeben, wie auf der Seite [Zusammenarbeit](/de/collaboration) beschrieben.

## Hooks für die Zusammenarbeit

Jedes Framework hat einen Aufruf für den Editor, den Sie einbinden. Er liefert den Raumzustand und drei Befehle: `join(options)`, `leave()` und `reconnect()`.

| Framework | Aufruf                                                                          |
| --------- | ------------------------------------------------------------------------------- |
| React     | `useExcelCollaboration(ref)`                                                    |
| Vue       | `useExcelCollaboration(editor)`, wobei `editor` eine Template-Ref ist           |
| Solid     | `createExcelCollaboration(handle)`, wobei `handle` der Wert von `editorRef` ist |
| Angular   | `injectExcelCollaboration(editor)`, wobei `editor` ein `viewChild`-Signal ist   |
| Svelte    | `useExcelCollaboration(() => editor?.element)` aus `/runtime`                   |
| Vanilla   | `createExcelCollaboration()`, danach `follow(editor)`                           |

Der Zustand hat diese Felder:

- `active`, `roomId`, `status` und `synced`: der Raum, wie der Editor ihn meldet. `active` ist false, wenn der Editor nicht freigegeben ist.
- `people`: alle Personen im Raum, dieses Fenster zuerst. `peers` lässt dieses Fenster aus.
- `owner`: wer den Raum hält: `prop` (die Eigenschaft `collaboration`), `join` (Ihr Aufruf), `editor` (die Person, über den Dialog „Freigeben“) oder `none`.
- `mounted` und `joining`: ob der Editor auf der Seite ist und ob ein `join` wartet.
- `error`: warum der letzte Beitritt fehlschlug oder warum die Freigabe endete. Ein fehlgeschlagenes `join` lehnt außerdem sein Promise ab.

Die Befehle:

- `join(options)` gibt das Dokument in einem Raum frei. Sein Promise wird aufgelöst, sobald der Raum geöffnet ist. Er darf aufgerufen werden, bevor der Editor eingebunden ist: Er wartet dann auf den Editor.
- `leave()` beendet einen Raum, den `join` geöffnet hat, oder einen, den die Person im Dialog „Teilen“ gestartet hat (Besitzer `editor`). Es gibt false zurück, wenn kein solcher Raum existiert oder wenn die Eigenschaft `collaboration` ihn hält.
- `reconnect()` startet die Verbindung neu und behält das Dokument. Es gibt false zurück, wenn der Editor nicht freigegeben ist.

Die Regeln:

- **Die Eigenschaft `collaboration` hat Vorrang.** Solange die Eigenschaft einen Raum hält, wird `join` abgelehnt, und die Eigenschaft bleibt unberührt. Eine Eigenschaft, die nach einem `join` gesetzt wird, übernimmt den Raum. Das Leeren der Eigenschaft holt den beigetretenen Raum nicht zurück.
- **Ein neu eingebundener Editor tritt erneut bei.** Das Neueinbinden beendet den Beitritt nicht.
- **Auch das Handle der Building Blocks funktioniert.** Übergeben Sie das Handle (`handle: ref` in den Optionen von `useViewerBuildingBlocks`), und die Hooks folgen seiner Arbeitsfläche durch Einbinden, Ausbinden und erneutes Einbinden.
- **Das Entfernen der Komponente, die den Hook aufruft, verlässt den Raum nicht.** Das Schließen eines Seitenpanels beendet die Freigabe nicht. Das Entfernen des Editors beendet sie.
- **`join` nimmt dieselben Optionen wie die Eigenschaft `collaboration`,** etwa `roomId`, `serverUrl` und `user`. Ohne `serverUrl` funktioniert die Freigabe nur zwischen Fenstern desselben Browsers.

React:

```tsx
import { useRef } from 'react';
import {
	SpreadsheetEditor,
	useExcelCollaboration,
	type EditorHandle,
} from '@christophervr/xlsx-react-viewer';

export function Budget() {
	const editor = useRef<EditorHandle>(null);
	const sharing = useExcelCollaboration(editor);
	return (
		<>
			<button onClick={() => void sharing.join({ roomId: 'budget-2026' })}>
				{sharing.active ? 'Freigegeben' : 'Freigeben'}
			</button>
			<SpreadsheetEditor ref={editor} src="/files/budget.xlsx" />
		</>
	);
}
```

Vue:

```vue
<script setup lang="ts">
import { ref } from 'vue';
import { SpreadsheetEditor, useExcelCollaboration, type EditorHandle } from 'xlsx-vue-viewer';

const editor = ref<EditorHandle>();
const sharing = useExcelCollaboration(editor);
</script>

<template>
	<button @click="sharing.join({ roomId: 'budget-2026' })">
		{{ sharing.state.value.active ? 'Freigegeben' : 'Freigeben' }}
	</button>
	<SpreadsheetEditor ref="editor" src="/files/budget.xlsx" />
</template>
```

Solid:

```tsx
import { createSignal } from 'solid-js';
import { createExcelCollaboration, SpreadsheetEditor, type EditorHandle } from 'xlsx-solid-viewer';

export function Budget() {
	const [handle, setHandle] = createSignal<EditorHandle>();
	const sharing = createExcelCollaboration(handle);
	return (
		<>
			<button onClick={() => void sharing.join({ roomId: 'budget-2026' })}>
				{sharing.state().active ? 'Freigegeben' : 'Freigeben'}
			</button>
			<SpreadsheetEditor editorRef={setHandle} src="/files/budget.xlsx" />
		</>
	);
}
```

Angular:

```ts
import { Component, viewChild } from '@angular/core';
import { injectExcelCollaboration, SpreadsheetEditorComponent } from 'xlsx-angular-viewer';

@Component({
	selector: 'app-budget',
	standalone: true,
	imports: [SpreadsheetEditorComponent],
	template: `
		<button (click)="sharing.join({ roomId: 'budget-2026' })">
			{{ sharing.state().active ? 'Freigegeben' : 'Freigeben' }}
		</button>
		<spreadsheet-editor src="/files/budget.xlsx" />
	`,
})
export class BudgetComponent {
	private readonly editor = viewChild(SpreadsheetEditorComponent);
	readonly sharing = injectExcelCollaboration(this.editor);
}
```

Svelte:

```svelte
<script>
	import XlsxEditor from 'xlsx-svelte-viewer';
	import { useExcelCollaboration } from 'xlsx-svelte-viewer/runtime';

	let editor = $state();
	const sharing = useExcelCollaboration(() => editor?.element);
</script>

<button onclick={() => sharing.join({ roomId: 'budget-2026' })}>
	{sharing.state.active ? 'Freigegeben' : 'Freigeben'}
</button>
<XlsxEditor bind:this={editor} src="/files/budget.xlsx" />
```

Vanilla:

```ts
import { createExcelCollaboration, mountEditor } from 'xlsx-vanilla-viewer';

const sharing = createExcelCollaboration();
const editor = mountEditor(document.querySelector('#editor')!, { src: '/files/budget.xlsx' });
sharing.follow(editor);
sharing.subscribe(() => render(sharing.getSnapshot()));
await sharing.join({ roomId: 'budget-2026' });
// Später: sharing.release() beendet das Folgen und lässt den Raum offen; sharing.leave() verlässt ihn.
```

## Standardwerte für Design und Sprache

Ein Provider für Standardwerte gibt `theme`, `themeColors` und `locale` an jeden Editor darunter weiter. Verwenden Sie ihn, wenn eine Einstellung eine ganze Seite abdecken soll.

- **Rangfolge.** Eine Eigenschaft am Editor hat Vorrang vor dem Provider, und der Provider hat Vorrang vor dem eigenen Standardwert des Editors (Design `auto`, Sprache `en`, keine Farbüberschreibungen).
- **Ein explizites `themeColors` ersetzt die Farben des Providers.** Beide werden nicht zusammengeführt. Verschachtelte Provider werden Farbe für Farbe zusammengeführt: Ein innerer Provider setzt, was er benennt, und übernimmt den Rest.
- **Live-Änderungen.** Eine Änderung im Provider erreicht einen eingebundenen Editor als Eigenschaftsänderung. Nichts wird neu eingebunden, daher bleiben die geöffnete Arbeitsmappe, die Auswahl und der Rückgängig-Verlauf erhalten. Ein Sprachwechsel lädt die Texte dieser Sprache, sobald sie benötigt werden.
- **Ein entfernter Wert wird zurückgesetzt.** Gibt der Provider einen Wert nicht mehr an, kehrt der Editor für diese Einstellung zu seinem eigenen Standardwert zurück.
- **Ohne Provider** gibt eine Komponente ihre Eigenschaften unverändert weiter.
- **Mehrere Produkte.** Der Provider ist nicht auf Excel beschränkt. In dieser Version lesen ihn nur die Excel-Pakete, daher ist ein Word- oder Visio-Editor darunter noch nicht betroffen.
- **Vanilla hat keinen Provider.** Setzen Sie `theme` und `locale` in den Optionen jedes Einbindens.

Provider und Leser nach Framework:

| Framework | Anbieter                                                                 | Lesefunktion                               |
| --------- | ------------------------------------------------------------------------ | ------------------------------------------ |
| React     | `OfficeDefaultsProvider` (Props `theme`, `themeColors`, `locale`)        | `useOfficeDefaults()`                      |
| Vue       | `OfficeDefaultsProvider`-Komponente oder `provideOfficeDefaults(source)` | `useOfficeDefaults()`, eine berechnete Ref |
| Solid     | `OfficeDefaultsProvider` (dieselben Props wie React)                     | `useOfficeDefaults()`, ein Accessor        |
| Angular   | `provideOfficeDefaults(source)` in `providers`                           | `injectOfficeDefaults()`, ein Signal       |
| Svelte    | `setOfficeDefaults(source)` im Script einer Komponente                   | `getOfficeDefaults()`, ein Getter          |

React:

```tsx
import { OfficeDefaultsProvider, SpreadsheetEditor } from '@christophervr/xlsx-react-viewer';

<OfficeDefaultsProvider theme="dark" locale="de">
	<SpreadsheetEditor src="/files/budget.xlsx" />
</OfficeDefaultsProvider>;
```

Vue:

```vue
<OfficeDefaultsProvider theme="dark" locale="de">
	<SpreadsheetEditor src="/files/budget.xlsx" />
</OfficeDefaultsProvider>
```

Solid:

```tsx
import { OfficeDefaultsProvider, SpreadsheetEditor } from 'xlsx-solid-viewer';

<OfficeDefaultsProvider theme="dark" locale="de">
	<SpreadsheetEditor src="/files/budget.xlsx" />
</OfficeDefaultsProvider>;
```

Angular, in den Providern der Anwendung. Die Quelle ist eine Funktion, daher bleibt ein darin gelesenes Signal live:

```ts
import { bootstrapApplication } from '@angular/platform-browser';
import { provideOfficeDefaults } from 'xlsx-angular-viewer';

bootstrapApplication(AppComponent, {
	providers: [provideOfficeDefaults(() => ({ theme: 'dark', locale: 'de' }))],
});
```

Svelte, in einer Layout-Komponente. Der Getter hält die Werte live:

```svelte
<script>
	import { setOfficeDefaults } from 'xlsx-svelte-viewer';

	let theme = $state('dark');
	setOfficeDefaults(() => ({ theme, locale: 'de' }));
</script>
```

## Ersetzen der geöffneten Arbeitsmappe {#replacing-the-open-workbook}

`replaceContent(bytes)` auf `<xlsx-editor>` übernimmt die übergebenen Bytes (ein `Uint8Array` oder `ArrayBuffer`) als Bearbeitung in die geöffnete Arbeitsmappe. Die Zusage wird aufgelöst, sobald die Bearbeitung angewendet ist. Sie wird mit einem `AbortError` abgelehnt, und die Arbeitsmappe bleibt unverändert, wenn die Bearbeitung abgelehnt wird: die Arbeitsmappe ist schreibgeschützt, zwischenzeitlich geändert oder geschlossen, oder sie wird in einem Raum geteilt (verlassen Sie zuerst den Raum).

Eine angewendete Bearbeitung öffnet keine neue Datei. Der Dateiname, der Speicherort (auch eine Datei, die aus einem Cloud-Anbieter geöffnet wurde), das Kennzeichen für Schreibschutz und die Wiederherstellungsdaten bleiben erhalten, sodass Speichern dorthin zurückschreibt, wo die Datei herkommt. Die Arbeitsmappe wird als geändert markiert, die Änderungsereignisse werden ausgelöst, und kein Ladeereignis wird ausgelöst. Das aktive Blatt, die Auswahl und die Scrollposition bleiben; der Rückgängig-Verlauf beginnt neu.

Die Assistenten-Bridge verwendet diesen Aufruf für genehmigte Bearbeitungen. Ein Editor, den ein Host ohne `replaceContent` registriert, erhält dieselbe Bearbeitung wie beim Laden eines Dokuments, sodass seine Auswahl und sein Rückgängig-Verlauf verloren gehen.

## Assistenten-Bridge

Der Assistent lässt ein Modell, das Sie betreiben, an der geöffneten Arbeitsmappe arbeiten. Sie bringen das Modell mit. Die Bridge übernimmt drei Aufgaben:

- `describe()` gibt die Werkzeuge als Function-Calling-Spezifikationen für Ihr Modell zurück.
- `call(name, { target, params })` führt einen Werkzeugaufruf aus. `target` ist die ID des Editors, Standard ist `xlsx`.
- Jede Änderung wartet in `pending`, bis eine Person `approve(id)` oder `reject(id)` aufruft. Leseoperationen laufen sofort.

Eine ausstehende Änderung hat eine `id`, das `tool` und seine `params`, den Ergebnisbericht des Werkzeugs `result` sowie die Datei als Bytes `before` und `after` für einen Vergleich.

Die Modi, gesetzt über die Option `mode`:

- `review` (Standard): Jede Änderung wartet in `pending`.
- `auto`: Änderungen werden sofort angewendet.
- `read-only`: Änderungen werden abgelehnt. Lesen funktioniert weiterhin.

Eine `policy` kann Rechte nur entziehen. Erstellen Sie sie mit `normalizeAiPolicy` aus `ooxml-core/ai`, und übergeben Sie `null` oder lassen Sie die Option weg, wenn keine Richtlinie gelten soll. Eine Richtlinie mit `enabled: false` lehnt Änderungen ab. Die Option `tools` stellt eine kürzere Werkzeugliste bereit. Sie wird einmal gelesen, wenn das erste Werkzeug beschrieben oder aufgerufen wird.

**Optionen.** Die Optionen dürfen ein reaktives Objekt sein, das Sie direkt ändern (Svelte `$state`, ein Solid-Store, ein Vue-`reactive`-Objekt): Die Änderung wirkt sofort. In reinem JavaScript wirkt ein geändertes Objekt erst, wenn Sie es erneut an `update()` oder `configure()` übergeben.

Änderungen für einen Editor laufen nacheinander. Während eine auf eine Person wartet, wartet auch der nächste Aufruf für diesen Editor. Blockieren Sie daher Ihre Chat-Oberfläche nicht mit `call` für eine Änderung.

Wechselt `mode` auf `read-only`, werden die ausstehenden Änderungen abgelehnt. Das Entfernen des Editors oder der aufrufenden Komponente sowie das Ersetzen des Editors lehnt ebenfalls die ausstehenden Änderungen ab. Der Aufruf wird dann mit `changed: false` aufgelöst.

React:

```tsx
import { useRef } from 'react';
import {
	SpreadsheetEditor,
	useExcelAssistant,
	type EditorHandle,
} from '@christophervr/xlsx-react-viewer';

const assistantOptions = { mode: 'review' } as const;

export function Budget() {
	const editor = useRef<EditorHandle>(null);
	const assistant = useExcelAssistant(editor, assistantOptions);
	return (
		<>
			{assistant.pending.map((edit) => (
				<button key={edit.id} onClick={() => assistant.approve(edit.id)}>
					Anwenden {edit.tool}
				</button>
			))}
			<SpreadsheetEditor ref={editor} src="/files/budget.xlsx" />
		</>
	);
}
// Ihr Modell: const tools = await assistant.describe(); danach für jeden Werkzeugaufruf, den es macht:
// await assistant.call('xlsx_set_cells', { target: 'xlsx', params: { sheetIndex: 0, cells: [{ address: 'B2', input: '=SUM(A1:A9)' }] } });
```

Vue:

```vue
<script setup lang="ts">
import { ref } from 'vue';
import { SpreadsheetEditor, useExcelAssistant, type EditorHandle } from 'xlsx-vue-viewer';

const editor = ref<EditorHandle>();
const assistant = useExcelAssistant(editor, { mode: 'review' });
</script>

<template>
	<button
		v-for="edit in assistant.state.value.pending"
		:key="edit.id"
		@click="assistant.approve(edit.id)"
	>
		Anwenden {{ edit.tool }}
	</button>
	<SpreadsheetEditor ref="editor" src="/files/budget.xlsx" />
</template>
```

Solid:

```tsx
import { createSignal, For } from 'solid-js';
import { createExcelAssistant, SpreadsheetEditor, type EditorHandle } from 'xlsx-solid-viewer';

export function Budget() {
	const [handle, setHandle] = createSignal<EditorHandle>();
	const assistant = createExcelAssistant(handle, () => ({ mode: 'review' }));
	return (
		<>
			<For each={assistant.state().pending}>
				{(edit) => <button onClick={() => assistant.approve(edit.id)}>Anwenden {edit.tool}</button>}
			</For>
			<SpreadsheetEditor editorRef={setHandle} src="/files/budget.xlsx" />
		</>
	);
}
```

Angular:

```ts
import { Component, viewChild } from '@angular/core';
import { injectExcelAssistant, SpreadsheetEditorComponent } from 'xlsx-angular-viewer';

@Component({
	selector: 'app-budget',
	standalone: true,
	imports: [SpreadsheetEditorComponent],
	template: `
		@for (edit of assistant.state().pending; track edit.id) {
			<button (click)="assistant.approve(edit.id)">Anwenden {{ edit.tool }}</button>
		}
		<spreadsheet-editor src="/files/budget.xlsx" />
	`,
})
export class BudgetComponent {
	private readonly editor = viewChild(SpreadsheetEditorComponent);
	readonly assistant = injectExcelAssistant(this.editor, () => ({ mode: 'review' }));
}
```

Svelte:

```svelte
<script>
	import XlsxEditor from 'xlsx-svelte-viewer';
	import { useExcelAssistant } from 'xlsx-svelte-viewer/runtime';

	let editor = $state();
	const assistant = useExcelAssistant(
		() => editor?.element,
		() => ({ mode: 'review' }),
	);
</script>

{#each assistant.state.pending as edit (edit.id)}
	<button onclick={() => assistant.approve(edit.id)}>Anwenden {edit.tool}</button>
{/each}
<XlsxEditor bind:this={editor} src="/files/budget.xlsx" />
```

Vanilla:

```ts
import { createExcelAssistant, mountEditor } from 'xlsx-vanilla-viewer';

const assistant = createExcelAssistant({ mode: 'review' });
const editor = mountEditor(document.querySelector('#editor')!, { src: '/files/budget.xlsx' });
assistant.follow(editor);
assistant.subscribe(() => render(assistant.getSnapshot().pending));
```

### Ein Chat für mehrere Editoren

Erstellen Sie mit `createAssistantBridge` eine gemeinsame Bridge und übergeben Sie sie als `bridge` an den Assistenten jedes Editors. Geben Sie jedem Editor eine eigene `id`, denn zwei Editoren desselben Formats brauchen unterschiedliche IDs. Ist eine Bridge gemeinsam, gelten ihre eigenen `mode`, `policy` und `tools`, nicht die an den einzelnen Editoren.

React:

```tsx
import {
	createAssistantBridge,
	useAssistantBridge,
	useExcelAssistant,
} from '@christophervr/xlsx-react-viewer';

const bridge = createAssistantBridge({ mode: 'review' });
// In der Komponente:
useExcelAssistant(budgetRef, { bridge, id: 'budget' });
useExcelAssistant(forecastRef, { bridge, id: 'forecast' });
const chat = useAssistantBridge(bridge); // chat.pending listet die Änderungen beider Editoren
```

### Grenzen

- **Eine genehmigte Änderung wird an Ort und Stelle angewendet** (siehe [Ersetzen der geöffneten Arbeitsmappe](#replacing-the-open-workbook)). Der Rückgängig-Verlauf beginnt neu; teilen Sie das den Personen mit, bevor sie genehmigen.
- **Freigegebene Dokumente lehnen Änderungen ab.** Solange der Editor in einem Raum freigegeben ist, wird eine Änderung des Assistenten abgelehnt, weil die Bearbeitung das Dokument des Raums ersetzen würde. Der Aufruf wird mit einer Meldung abgelehnt, die besagt, dass Sie den Raum zuerst verlassen müssen. Eine Bearbeitung wird auch abgelehnt, wenn die Arbeitsmappe schreibgeschützt, zwischenzeitlich geändert oder geschlossen ist. Lesen funktioniert weiterhin.
- **Das Paket hat kein Chat-Panel und kein Modell.** Sie bauen den Chat, wählen das Modell und senden dessen Anfragen. Die Bridge sendet keine Netzwerkanfrage.
