# Zusammenarbeit, Standardwerte und der Assistent

Drei optionale Funktionen arbeiten neben dem Word-Editor in jedem Framework-Paket: Hooks für die Zusammenarbeit für Ihre eigene Schaltfläche „Teilen“ und Ihre Personenliste, ein Provider für Theme und Sprache für eine ganze Seite sowie eine Assistenten-Brücke, die die Dokumentwerkzeuge an ein Modell liefert, das Sie mitbringen. Jede ist ein eigener Import, sodass eine Anwendung, die keine davon nutzt, sie nicht lädt. Auf der Seite [Framework-Bindings](/de/bindings) stehen die Props und Ereignisse; diese Seite behandelt die drei Funktionen.

Das Paket liefert weder ein Chat-Panel noch einen Modellanbieter. Die Assistenten-Brücke stellt selbst keine Netzwerkanfrage. Die Zusammenarbeit verbindet sich mit dem Raumserver, den Sie angeben, wie unter [Zusammenarbeit](/de/collaboration) beschrieben.

## Hooks für die Zusammenarbeit

Die Hooks zeigen den Raum, in dem sich der Editor befindet. Sie ersetzen die Prop `collaboration` nicht; sie setzen sie für Sie oder lesen sie aus.

Der Zustand hat diese Felder:

| Feld      | Bedeutung                                                                                                                         |
| --------- | --------------------------------------------------------------------------------------------------------------------------------- |
| `active`  | Das Dokument wird in einem Raum geteilt.                                                                                          |
| `roomId`  | Der Raumname, sofern vorhanden.                                                                                                   |
| `status`  | `off`, wenn nicht geteilt wird; sonst der Verbindungsstatus.                                                                      |
| `synced`  | Der erste Austausch mit dem Raum ist abgeschlossen.                                                                               |
| `role`    | Die Rolle dieses Fensters, sofern die Sitzung eine hat. `viewer` ist nur lesend.                                                  |
| `owner`   | Wer den Raum hält: `none`, `prop` (die Prop `collaboration`), `join` (Ihr Aufruf von `join`) oder `editor` (der Dialog „Teilen“). |
| `peers`   | Alle im Raum außer diesem Fenster.                                                                                                |
| `mounted` | Der Editor ist auf der Seite.                                                                                                     |
| `joining` | `join` wurde aufgerufen und der Raum ist noch nicht geöffnet.                                                                     |
| `error`   | Warum der letzte Beitritt fehlschlug oder warum die Freigabe endete. Wird von `join` und `leave` gelöscht.                        |

Die Befehle sind `join(options)`, `leave()` und `reconnect()`. `join` nimmt dieselben Optionen wie die Prop `collaboration` (`roomId`, `serverUrl`, `authToken`, `provider`, `webrtc` oder `session`). Die Zusage wird aufgelöst, sobald der Raum geöffnet ist; ein Fehler wird zusätzlich in `error` geschrieben, daher darf das Promise ignoriert werden. `leave()` beendet einen Raum, den der Hook geöffnet hat, oder einen, den die Person im Dialog „Teilen“ gestartet hat (Besitzer `editor`). Es liefert `false` und ändert nichts, wenn es keinen solchen Raum gibt oder wenn die Prop `collaboration` ihn hält. `reconnect()` startet die Verbindung neu und behält das Dokument; es liefert `false`, wenn das Dokument nicht geteilt wird.

**Die Prop `collaboration` hat Vorrang.** `join` wird abgelehnt, solange die Prop oder der Dialog „Teilen“ einen Raum hält. Eine Prop, die nach einem `join` gesetzt wird, übernimmt den Raum. Wird die Prop geleert, kehrt der per `join` aufgebaute Raum nicht zurück.

**Einbinden und Ausbinden.** `join` darf aufgerufen werden, bevor der Editor eingebunden ist; er wartet auf den Editor. Ein neu eingebundener Editor tritt seinem Raum erneut bei. Das Ausbinden der Komponente, die den Hook aufruft, verlässt den Raum nicht, sodass das Schließen eines Seitenpanels die Freigabe nicht beendet. Das Ausbinden des Editors verlässt dagegen einen Raum, den die Prop, `join` oder der Freigabedialog geöffnet hat. Eine Sitzung, die mit `startYjsCollaboration` gestartet wurde, wird nicht verlassen. Übergeben Sie das Handle der Building Blocks (`handle: ref` in den Optionen von `useViewerBuildingBlocks`), dann akzeptieren auch die Hooks für Zusammenarbeit und Assistent es: Sie folgen seiner Zeichenfläche durch Einbinden, Ausbinden und erneutes Einbinden.

Beispiele:

React, mit `useWordCollaboration` aus `docx-react-viewer`:

```tsx
const editor = useRef<EditorHandle>(null);
const { status, owner, peers, error, join, leave } = useWordCollaboration(editor);
<WordEditor ref={editor} />;
<button onClick={() => join({ roomId: 'report-1' })}>Teilen</button>;
```

Vue, mit `useWordCollaboration` aus `docx-vue-viewer`. `state` ist eine schreibgeschützte Ref:

```vue
<script setup lang="ts">
import { ref } from 'vue';
import { useWordCollaboration, WordEditor, type EditorHandle } from 'docx-vue-viewer';
const editor = ref<EditorHandle>();
const { state, join, leave } = useWordCollaboration(editor);
</script>
<template>
	<WordEditor ref="editor" />
	<button @click="join({ roomId: 'report-1' })">Teilen</button>
	<p>{{ state.status }}</p>
</template>
```

Solid, mit `createWordCollaboration` aus `docx-solid-viewer`. Das Handle kommt aus `editorRef`, und `state` ist ein Accessor:

```tsx
const [editor, setEditor] = createSignal<EditorHandle>();
const sharing = createWordCollaboration(editor);
<WordEditor editorRef={setEditor} />;
<button onClick={() => sharing.join({ roomId: 'report-1' })}>Teilen</button>;
<p>{sharing.state().status}</p>;
```

Angular, mit `injectWordCollaboration` aus `docx-angular-viewer`. Rufen Sie es in einem Injektionskontext auf, etwa in einem Feldinitialisierer. `state` ist ein Signal:

```ts
export class ShareComponent {
	private readonly editor = viewChild(WordEditorComponent);
	protected readonly sharing = injectWordCollaboration(this.editor);
	share() {
		void this.sharing.join({ roomId: 'report-1' });
	}
}
```

Svelte, mit `useWordCollaboration` aus `docx-svelte-viewer/runes`. Übergeben Sie einen Getter für das Element. `state` ist ein Getter:

```svelte
<script lang="ts">
	import WordEditor from 'docx-svelte-viewer';
	import { useWordCollaboration } from 'docx-svelte-viewer/runes';
	let editor: ReturnType<typeof WordEditor>;
	const sharing = useWordCollaboration(() => editor?.element);
</script>

<WordEditor bind:this={editor} />
<button onclick={() => sharing.join({ roomId: 'report-1' })}>Teilen</button>
<p>{sharing.state.status}</p>
```

Vanilla JavaScript, mit `createWordCollaboration` aus `docx-vanilla-viewer`. Folgen Sie dem eingebundenen Editor und abonnieren Sie danach seinen Zustand:

```js
const sharing = createWordCollaboration();
sharing.follow(editor); // das Handle von mountEditor oder das Element <docx-editor>
sharing.subscribe(() => render(sharing.getSnapshot()));
await sharing.join({ roomId: 'report-1' });
// wenn die Seite es nicht mehr braucht:
sharing.release();
```

## Standardwerte für Theme und Sprache

Ein Provider setzt `theme`, `themeColors` und `locale` für jede Komponente unterhalb von ihm. Ohne Provider verwendet jede Komponente ihre eigenen Props. Vanilla JavaScript hat keinen Provider: Übergeben Sie `theme` und `locale` in den Optionen jedes Aufrufs von `mountEditor`.

Jedes Framework hat seine eigene Form:

| Framework | Bereitstellen                                                           | Lesen                    |
| --------- | ----------------------------------------------------------------------- | ------------------------ |
| React     | `<OfficeDefaultsProvider theme locale themeColors>`                     | `useOfficeDefaults()`    |
| Vue       | `provideOfficeDefaults(source)` oder `<OfficeDefaultsProvider>`         | `useOfficeDefaults()`    |
| Solid     | `<OfficeDefaultsProvider theme locale themeColors>`                     | `useOfficeDefaults()`    |
| Angular   | `provideOfficeDefaults(source)` in `providers`                          | `injectOfficeDefaults()` |
| Svelte    | `setOfficeDefaults(source)`, während eine Komponente initialisiert wird | `getOfficeDefaults()`    |

**Rangfolge.** Eine ausdrückliche Prop an einer Komponente hat als Ganzes Vorrang: Eine Prop `themeColors` wird nicht mit der des Providers zusammengeführt. Verschachtelte Provider führen Farbe für Farbe zusammen, und jeder übernimmt die Werte, die er auslässt. Eine Komponente außerhalb jedes Providers erhält ihre Props unverändert.

**Live-Änderungen.** Eine Änderung erreicht eingebundene Editoren als Prop-Änderung, daher wird nichts neu eingebunden. Ein Wert, den der Provider entfernt, setzt den Editor auf den Standardwert der Regel zurück. Angular und Vue akzeptieren eine Funktion oder eine Ref, Svelte einen Getter; jeder wird beobachtet, sodass er Signale oder `$state` lesen darf.

**Mehrere Produkte.** Derselbe Provider bedient die Komponenten jedes Office-Produkts, das sich dafür entscheidet. Word und Excel verwenden die Standardregeln; Visio ordnet seine eigenen Farbnamen zu. Separat gebaute Produkte teilen sich einen Provider, weil der Kontext für jede Kopie des Frameworks über `globalThis` gefunden wird.

Beispiele:

React:

```tsx
<OfficeDefaultsProvider theme="dark" locale="de">
	<WordEditor />
</OfficeDefaultsProvider>
```

Vue, in der Komponentenform:

```vue
<OfficeDefaultsProvider theme="dark" locale="de">
	<WordEditor />
</OfficeDefaultsProvider>
```

Solid:

```tsx
<OfficeDefaultsProvider theme="dark" locale="de">
	<WordEditor />
</OfficeDefaultsProvider>
```

Angular, in `bootstrapApplication` oder einer Route:

```ts
providers: [provideOfficeDefaults(() => ({ theme: theme(), locale: 'de' }))];
```

Svelte, in der übergeordneten Komponente. Rufen Sie es auf, während die Komponente initialisiert wird:

```svelte
<script lang="ts">
	import { setOfficeDefaults } from 'docx-svelte-viewer';
	let theme = $state<'light' | 'dark'>('dark');
	setOfficeDefaults(() => ({ theme, locale: 'de' }));
</script>
```

Vanilla JavaScript, pro Aufruf:

```js
mountEditor(container, { theme: 'dark', locale: 'de' });
```

## Ersetzen des geöffneten Dokuments {#replacing-the-open-document}

`replaceContent(bytes)` auf `<docx-editor>` übernimmt die übergebenen Bytes (ein `Uint8Array` oder `ArrayBuffer`) als Bearbeitung in das geöffnete Dokument. Die Zusage wird aufgelöst, sobald die Bearbeitung angewendet ist. Sie wird mit einem `AbortError` abgelehnt, und das Dokument bleibt unverändert, wenn die Bearbeitung abgelehnt wird: das Dokument ist schreibgeschützt, zwischenzeitlich geändert oder geschlossen, oder es wird in einem Raum geteilt (verlassen Sie zuerst den Raum).

Eine angewendete Bearbeitung öffnet keine neue Datei. Der Dateiname, der Speicherort (auch eine Datei, die aus einem Cloud-Anbieter geöffnet wurde), das Kennzeichen für Schreibschutz und die Wiederherstellungsdaten bleiben erhalten, sodass Speichern dorthin zurückschreibt, wo die Datei herkommt. Das Dokument wird als geändert markiert, die Änderungsereignisse werden ausgelöst, und kein Ladeereignis wird ausgelöst. Auswahl und Scrollposition bleiben; der Rückgängig-Verlauf beginnt neu.

Die Assistenten-Brücke verwendet diesen Aufruf für genehmigte Bearbeitungen. Ein Editor, den ein Host ohne `replaceContent` registriert, erhält dieselbe Bearbeitung wie beim Laden eines Dokuments, sodass seine Auswahl und sein Rückgängig-Verlauf verloren gehen.

## Assistenten-Brücke

Die Assistenten-Brücke ist für einen Assistenten gedacht, den Sie mitbringen. Sie liefert die Dokumentwerkzeuge der Automatisierungsschicht für die eingebundenen Editoren. Sie senden die Werkzeugbeschreibungen an Ihr Modell, führen die Werkzeugaufrufe aus, die es macht, und zeigen die Änderungen an, die auf eine Person warten.

- `describe()` liefert die Werkzeuge als Spezifikationen für Funktionsaufrufe. Jedes erfordert ein `target`.
- `call(name, { target, params })` führt ein Werkzeug aus. Bei einer Änderung wird die Zusage aufgelöst, sobald die Änderung entschieden und angewendet ist. `changed` gibt an, ob sich das Dokument geändert hat.
- `pending` listet die Änderungen auf, die auf eine Person warten, die älteste zuerst. `approve(id)` wendet eine an; `reject(id)` verwirft sie. Beide liefern `false`, wenn die Änderung nicht mehr ausstehend ist.
- `running` zählt die Aufrufe, die noch nicht beendet sind, einschließlich jener, die auf eine Person warten. `error` enthält, warum der letzte Aufruf fehlschlug.

Das `target` ist die Kennung des Editors. Sie richtet sich standardmäßig nach dem Format, sodass ein Word-Editor `docx` ist. Übergeben Sie `id` an den Hook, um ihn anders zu benennen.

**Modi.** `mode` ist `review` (der Standard), `auto` oder `read-only`.

- `review` hält jede Änderung in `pending` zurück.
- `auto` wendet Änderungen sofort an.
- `read-only` lehnt Änderungen ab.

Eine `policy` (aus `normalizeAiPolicy` in `ooxml-core/ai`) kann dem Modus nur Rechte entziehen. Die Option `tools` liefert eine kleinere Liste als das Standardpaket. Das Paket umfasst jedes Werkzeug für Word, Excel und Visio; es wird beim ersten Aufruf von `describe()` oder `call()` geladen.

**Optionen.** Die Optionen dürfen ein reaktives Objekt sein, das Sie direkt ändern (Svelte `$state`, ein Solid-Store, ein Vue-`reactive`-Objekt): Die Änderung wirkt sofort. In reinem JavaScript wirkt ein geändertes Objekt erst, wenn Sie es erneut an `update()` oder `configure()` übergeben.

**Grenzen.**

- Aufrufe für einen Editor laufen nacheinander. Solange eine Änderung auf eine Person wartet, wartet auch der nächste Aufruf für diesen Editor.
- Eine genehmigte Änderung wird im geöffneten Dokument an Ort und Stelle angewendet (siehe [Ersetzen des geöffneten Dokuments](#replacing-the-open-document)).
- Ein Word-Editor, der in einem Raum geteilt wird, lehnt Änderungen des Assistenten ab, weil die Bearbeitung das Dokument des Raums ersetzen würde. Verlassen Sie zuerst den Raum.
- Das Ausbinden des Editors oder der Komponente, die den Hook aufruft, weist ausstehende Änderungen zurück. Das Ersetzen des Editors bewirkt dasselbe. Das Verschärfen von `mode` auf `read-only` weist ebenfalls ausstehende Änderungen zurück.

**Ein Chat über mehrere Editoren.** Erstellen Sie eine Brücke mit `createAssistantBridge()` und übergeben Sie sie jedem Hook als `bridge`, mit einer eigenen `id` für jeden Editor. Wird eine Brücke übergeben, bestimmt deren eigenes `configure` `mode`, `policy` und `tools`, nicht die Optionen des Hooks. Lesen Sie den Zustand der Brücke mit `useAssistantBridge(bridge)` in React oder Vue oder mit `createAssistantBridgeState(bridge)` in Solid.

Beispiele:

React, mit `useWordAssistant` aus `docx-react-viewer`:

```tsx
function Assistant() {
	const editor = useRef<EditorHandle>(null);
	// describe() an Ihr Modell senden; seine Aufrufe mit call(name, { target: 'docx', params }) ausführen
	const { pending, approve } = useWordAssistant(editor, { mode: 'review' });
	return (
		<>
			<WordEditor ref={editor} />
			{pending.map((edit) => (
				<button key={edit.id} onClick={() => approve(edit.id)}>
					Annehmen {edit.tool}
				</button>
			))}
		</>
	);
}
```

Vue, mit `useWordAssistant` aus `docx-vue-viewer`. `state` ist eine schreibgeschützte Ref:

```ts
const editor = ref<EditorHandle>();
const { state, describe, call, approve, reject } = useWordAssistant(editor, { mode: 'review' });
// state.value.pending listet die Änderungen auf, die auf eine Person warten
```

Solid, mit `createWordAssistant` aus `docx-solid-viewer`. `options` ist ein Accessor, und `state` ist ebenfalls einer:

```ts
const [editor, setEditor] = createSignal<EditorHandle>();
const assistant = createWordAssistant(editor, () => ({ mode: 'review' }));
// assistant.state().pending listet die Änderungen auf, die auf eine Person warten
```

Angular, mit `injectWordAssistant` aus `docx-angular-viewer`, in einem Injektionskontext. `state` ist ein Signal:

```ts
export class AssistantComponent {
	private readonly editor = viewChild(WordEditorComponent);
	protected readonly assistant = injectWordAssistant(this.editor, () => ({ mode: 'review' }));
	// this.assistant.state().pending listet die Änderungen auf, die auf eine Person warten
}
```

Svelte, mit `useWordAssistant` aus `docx-svelte-viewer/runes`. Übergeben Sie einen Getter für das Element und optional einen Getter für die Optionen:

```svelte
<script lang="ts">
	import { useWordAssistant } from 'docx-svelte-viewer/runes';
	let editor: ReturnType<typeof WordEditor>;
	const assistant = useWordAssistant(
		() => editor?.element,
		() => ({ mode: 'review' }),
	);
</script>

{#each assistant.state.pending as edit (edit.id)}
	<button onclick={() => assistant.approve(edit.id)}>Annehmen {edit.tool}</button>
{/each}
```

Vanilla JavaScript, mit `createWordAssistant` aus `docx-vanilla-viewer`. Folgen Sie dem eingebundenen Editor und lesen Sie danach seinen Snapshot:

```js
const assistant = createWordAssistant({ mode: 'review' });
assistant.follow(editor); // das Handle von mountEditor oder das Element <docx-editor>
assistant.subscribe(() => render(assistant.getSnapshot().pending));
// name und params stammen aus dem Werkzeugaufruf Ihres Modells; die Beschreibungen stammen von describe()
const result = await assistant.call(name, { target: 'docx', params });
assistant.approve(assistant.getSnapshot().pending[0].id);
// wenn die Seite es nicht mehr braucht:
assistant.release();
```

Die Vanilla-Hilfsfunktion ist auch die richtige Wahl für ein einfaches Element `<docx-editor>`, das keinen Framework-Hook hat.
