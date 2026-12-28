# Zusammenarbeit, Standardwerte und Assistent {#collaboration-defaults-and-the-assistant}

Drei Funktionen liegen in jedem Binding neben dem Viewer: Hooks, um eine Zeichnung in einem Raum zu teilen, ein Provider für Design, Farben und Sprache der Seite sowie eine Brücke für Ihren eigenen Assistenten. Jede davon ist optional. Der Viewer arbeitet ohne sie genauso.

Die Pakete enthalten weder ein Chatfenster noch einen Modellanbieter. Der Assistent stellt selbst keine Netzwerkanfrage: Ihr Code sendet seine Werkzeuge an Ihr Modell und entscheidet, was mit jedem Ergebnis geschieht. Die Freigabe verbindet sich erst, wenn Sie `join` aufrufen oder die Option `collaboration` setzen.

Die Beispiele verwenden die Pakete für React, Vue, Solid, Angular, Svelte und Vanilla JavaScript. Jede Framework-Seite zeigt dieselben Aufrufe im eigenen Stil: [React](/de/frameworks/react), [Vue](/de/frameworks/vue), [Solid](/de/frameworks/solid), [Angular](/de/frameworks/angular), [Svelte](/de/frameworks/svelte) und [Vanilla JavaScript](/de/frameworks/vanilla).

## Hooks für die Zusammenarbeit {#collaboration-hooks}

Der Hook für die Zusammenarbeit folgt einem Viewer und liefert dessen Freigabestatus mit drei Befehlen:

- `join(options)` gibt die geöffnete Zeichnung in einem Raum frei. Die Optionen sind die Optionen der Zusammenarbeit des Viewers (`roomId`, `serverUrl`, `authToken`, `provider`, `webrtc`, `session`, `user`). Das Promise wird aufgelöst, sobald der Raum geöffnet ist. Es wird abgelehnt, wenn die Eigenschaft `collaboration` bereits einen Raum enthält oder wenn der Raum nicht geöffnet werden kann. Der Fehler steht außerdem in `error`, daher dürfen Sie das Promise ignorieren.
- `leave()` beendet den Raum, den `join` geöffnet hat, oder einen Raum, den die Person im Dialog „Teilen“ gestartet hat (Besitzer `editor`), und vergisst ihn. Es gibt `false` zurück und ändert nichts, wenn es keinen solchen Raum gibt oder wenn die Eigenschaft `collaboration` den Raum hält. Leeren Sie in diesem Fall die Eigenschaft, um den Raum zu verlassen.
- `reconnect()` startet die Verbindung neu und behält das Dokument sowie die noch nicht gesendeten Änderungen. Es gibt `false` zurück, wenn die Zeichnung nicht geteilt wird.

Der Zustand enthält diese Felder: `status` (`off`, wenn nicht geteilt wird, sonst der Verbindungsstatus), `owner` (`none`, `prop`, `join` oder `editor`), `peers` (alle außer diesem Fenster), `people` (dieses Fenster zuerst), `role` (`owner`, `collaborator` oder `viewer`), `synced`, `roomId`, `active`, `error`, `mounted` und `joining`.

Regeln, die für jedes Framework gelten:

- Die Eigenschaft `collaboration` hat Vorrang vor `join`. Solange die Eigenschaft einen Raum hält, wird `join` abgelehnt, und die Eigenschaft bleibt unberührt. Eine Eigenschaft, die nach einem `join` gesetzt wird, übernimmt den Raum.
- Das Aushängen der Komponente, die den Hook aufruft, verlässt den Raum nicht. Wenn der Viewer erneut eingehängt wird, tritt der Hook demselben Raum erneut bei.
- Übergeben Sie dem Hook die Referenz des Viewers, nicht dessen aktuellen Wert. In React ist `ref.current` beim ersten Render `null`.

```tsx
// React
const ref = useRef<ViewerHandle>(null);
const sharing = useVisioCollaboration(ref);
void sharing.join({ roomId: 'plan', serverUrl: 'wss://example.com/collab' });
```

```vue
<!-- Vue -->
<script setup lang="ts">
const viewer = ref<ViewerHandle | null>(null);
const { state, join, leave, reconnect } = useVisioCollaboration(viewer);
</script>
```

```tsx
// Solid
const [handle, setHandle] = createSignal<ViewerHandle>();
const sharing = createVisioCollaboration(handle);
sharing.join({ roomId: 'plan' });
```

```ts
// Angular, in einem Feldinitialisierer (einem Injektionskontext)
readonly viewer = viewChild.required(VisioViewerComponent);
readonly sharing = injectVisioCollaboration(this.viewer);
// this.sharing.state().status, this.sharing.join({ roomId: 'plan' })
```

```svelte
<!-- Svelte, mit den Runes-Helfern -->
<script lang="ts">
	import type { VisioViewer } from 'visio-svelte-viewer';
	import { useVisioCollaboration } from 'visio-svelte-viewer/runes';
	let viewer: VisioViewer | undefined = $state();
	const sharing = useVisioCollaboration(() => viewer);
</script>
```

```js
// Vanilla JavaScript oder ein <visio-viewer>-Element
const sharing = createVisioCollaboration();
sharing.follow(viewer); // ein Ergebnis von createVisioViewer oder das Element
sharing.subscribe(() => render(sharing.getSnapshot()));
sharing.join({ roomId: 'plan' });
```

## Anbieter für Design und Sprache {#theme-and-locale-provider}

Ein Provider legt Design, Farben und Sprache für jede Office-Komponente darunter fest, egal ob Word-, Excel- oder Visio-Komponente. Der Provider nimmt drei Werte entgegen:

- `theme`: `'light'`, `'dark'` oder `'auto'`, das der Seite folgt.
- `themeColors`: Farben nach ihren gemeinsamen Namen (`background`, `card`, `primary`, `ring` und so weiter). Ein verschachtelter Provider führt sie einzeln zusammen.
- `locale`: ein BCP-47-Tag wie `de` oder `zh-CN`.

Die Rangfolge, von der stärksten an:

1. Ein Wert, der an der Komponente selbst gesetzt wird (eine explizite Eigenschaft), setzt sich immer durch.
2. Der nächstgelegene Provider liefert den Wert.
3. Ein weiter außen liegender Provider liefert den Wert, wenn der nähere ihn auslässt. Ein verschachtelter Provider übernimmt, was er nicht selbst setzt.
4. Ohne jeden Wert behält der Viewer seinen eigenen Standard. Für Visio ist das `theme` `auto`, keine Farbüberschreibungen und `locale` leer. Eine leere Sprache folgt Datei > Optionen, dann `lang`, der Seite und dem Browser. Der Provider setzt `en` nicht für Sie, daher bleibt ein Viewer auf einer deutschen Seite deutsch, wenn der Provider nur ein Design liefert.

Eine Änderung der bereitgestellten Werte erreicht den Viewer sofort. Der Viewer behält sein Element und die geöffnete Zeichnung, wird also nicht erneut eingehängt. Jedes Framework übergibt die Werte auf seine Weise: als Getter, Signal oder Ref.

Die gemeinsamen Farbnamen werden wie folgt auf die Farben von Visio abgebildet:

| Gemeinsamer Name    | Visio-Farbe  |
| ------------------- | ------------ |
| `background`        | `background` |
| `card`              | `surface`    |
| `secondary`         | `secondary`  |
| `foreground`        | `ink`        |
| `mutedForeground`   | `muted`      |
| `border`            | `border`     |
| `primary`           | `accent`     |
| `primaryForeground` | `accentInk`  |
| `primaryInk`        | `accentText` |
| `accent`            | `accentSoft` |
| `ring`              | `focus`      |
| `destructive`       | `danger`     |

Namen, die nicht in dieser Tabelle stehen, ignoriert Visio.

```tsx
// React und Solid: den Teil der Seite umschließen, der die Werte braucht
<OfficeDefaultsProvider theme="dark" locale="de">
	<VisioViewer ref={ref} />
</OfficeDefaultsProvider>
```

```vue
<!-- Vue: der Provider ist eine Komponente; provideOfficeDefaults ist das Composable -->
<OfficeDefaultsProvider :theme="theme" :locale="locale">
	<VisioViewer ref="viewer" />
</OfficeDefaultsProvider>
```

```ts
// Angular: in den Providern der Anwendung, einer Route oder einer Komponente
bootstrapApplication(AppComponent, {
	providers: [provideOfficeDefaults(() => ({ theme: theme(), locale: 'de' }))],
});
```

```svelte
<!-- Svelte: in einer Layout-Komponente, mit einem Getter, damit Änderungen sofort ankommen -->
<script lang="ts">
	import { setOfficeDefaults } from 'visio-svelte-viewer';
	let { theme, locale, children } = $props();
	setOfficeDefaults(() => ({ theme, locale }));
</script>

{@render children()}
```

```js
// Vanilla JavaScript hat keinen Provider-Baum: theme, themeColors und locale an jedem Viewer setzen
createVisioViewer(host, { theme: 'dark', locale: 'de' });
```

## Ersetzen der geöffneten Zeichnung {#replacing-the-open-drawing}

`replaceContent(bytes)` auf `<visio-viewer>` übernimmt die übergebenen Bytes (ein `Uint8Array` oder `ArrayBuffer`) als Bearbeitung in die geöffnete Zeichnung. Die Zusage wird aufgelöst, sobald die Bearbeitung angewendet ist. Sie wird mit einem `AbortError` abgelehnt, und die Zeichnung bleibt unverändert, wenn die Bearbeitung abgelehnt wird: die Zeichnung ist schreibgeschützt, zwischenzeitlich geändert oder geschlossen. Eine geteilte Zeichnung lehnt sie nicht ab; die Bearbeitung wird in den Raum zusammengeführt.

Eine angewendete Bearbeitung öffnet keine neue Datei. Der Dateiname, der Speicherort (auch eine Datei, die aus einem Cloud-Anbieter geöffnet wurde), das Kennzeichen für Schreibschutz und die Wiederherstellungsdaten bleiben erhalten, sodass Speichern dorthin zurückschreibt, wo die Datei herkommt. Die Zeichnung wird als geändert markiert, die Änderungsereignisse werden ausgelöst, und kein Ladeereignis wird ausgelöst. Seite, Zoom und Ebenensichtbarkeit bleiben; die Bearbeitung ist ein einzelner Schritt für Rückgängig, außer in einer Zeichnung mit Makros, wo der Rückgängig-Verlauf neu beginnt.

Die Brücke zum Assistenten verwendet diesen Aufruf für genehmigte Bearbeitungen. Ein Viewer, den ein Host ohne `replaceContent` registriert, erhält dieselbe Bearbeitung wie beim Laden eines Dokuments.

## Brücke zum Assistenten {#assistant-bridge}

Die Brücke zum Assistenten gibt Ihrem eigenen Assistenten die Dokumentwerkzeuge des Viewers. Das Modell bringen Sie selbst mit. Die Brücke tut drei Dinge:

- `describe()` gibt die Werkzeuge als Spezifikationen für Funktionsaufrufe zurück. Jedes braucht ein `target`. Bei einem Visio-Viewer ist das Ziel `visio`, sofern Sie keine andere `id` setzen.
- `call(name, { target, params })` führt einen Werkzeugaufruf aus. Ein Lesevorgang liefert sein Ergebnis sofort. Eine Bearbeitung wartet in `pending`, bis eine Person entscheidet.
- `approve(id)` wendet eine ausstehende Bearbeitung an, `reject(id)` verwirft sie. Eine abgelehnte Bearbeitung kommt mit `changed: false` und `result.discarded: true` zurück.

Aufrufe für denselben Viewer laufen nacheinander. Während eine Bearbeitung auf eine Entscheidung wartet, wartet auch der nächste Aufruf für diesen Viewer. Blockieren Sie Ihre Chat-Oberfläche nicht mit `call`: Zeigen Sie die ausstehende Bearbeitung an und lassen Sie die Person entscheiden.

Drei Modi bestimmen, was mit einer Bearbeitung geschieht:

- `review` (der Standard) hält jede Bearbeitung in `pending`.
- `auto` wendet Bearbeitungen sofort an.
- `read-only` lehnt Bearbeitungen ab.

Die Option `policy` nimmt eine Richtlinie, die `normalizeAiPolicy` aus `ooxml-core/ai` erstellt. Eine Richtlinie kann Rechte nur entziehen. Schaltet sie das Bearbeiten oder den Assistenten aus, wird der Modus `read-only`. Ohne Richtlinie gilt der Modus, den Sie gewählt haben.

**Optionen.** Die Optionen dürfen ein reaktives Objekt sein, das Sie direkt ändern (Svelte `$state`, ein Solid-Store, ein Vue-`reactive`-Objekt): Die Änderung wirkt sofort. In reinem JavaScript wirkt ein geändertes Objekt erst, wenn Sie es erneut an `update()` oder `configure()` übergeben.

Das Aushängen der Komponente, die den Hook des Assistenten aufruft, lehnt die für diesen Viewer ausstehenden Bearbeitungen ab.

Wenn ein Chat mehrere Editoren abdecken soll, erstellen Sie eine Brücke mit `createAssistantBridge(options?)` und übergeben Sie sie dem Hook jedes Viewers als Option `bridge`. Zwei Viewer desselben Formats auf einer Brücke brauchen verschiedene `id`-Werte, sonst kann der zweite nicht geöffnet werden.

```tsx
// React
const assistant = useVisioAssistant(ref, { mode: 'review' });
const tools = await assistant.describe(); // diese Werkzeuge an Ihr Modell geben
// Für jeden Aufruf Ihres Modells den gewählten Werkzeugnamen angeben:
const result = await assistant.call(toolName, { target: 'visio', params });
// assistant.pending listet die Bearbeitungen; approve(id) wendet eine an, reject(id) verwirft sie
```

```vue
<script setup lang="ts">
const { state, describe, call, approve, reject } = useVisioAssistant(viewer, { mode: 'review' });
// state.value.pending listet die Bearbeitungen, die auf eine Entscheidung warten
</script>
```

```tsx
// Solid
const assistant = createVisioAssistant(handle, () => ({ mode: 'review' }));
// assistant.state().pending listet die Bearbeitungen; assistant.approve(id) wendet eine an
```

```ts
// Angular, in einem Injektionskontext
readonly assistant = injectVisioAssistant(this.viewer, () => ({ mode: 'review' }));
// this.assistant.state().pending listet die Bearbeitungen
```

```svelte
<!-- Svelte, mit den Runes-Helfern -->
<script lang="ts">
	import { useVisioAssistant } from 'visio-svelte-viewer/runes';
	const assistant = useVisioAssistant(
		() => viewer,
		() => ({ mode: 'review' }),
	);
</script>

<!-- assistant.state.pending listet die Bearbeitungen -->
```

```js
// Vanilla JavaScript
const assistant = createVisioAssistant({ mode: 'review' });
assistant.follow(viewer);
const tools = await assistant.describe();
const { pending } = assistant.getSnapshot();
assistant.release(); // lehnt ausstehende Bearbeitungen ab
```

### Grenzen {#limits}

- Die Pakete enthalten weder ein Chatfenster noch einen Modellanbieter, und der Assistent stellt keine Netzwerkanfrage. Ihr Code stellt jede Anfrage.
- Eine angewendete Bearbeitung ändert die geöffnete Zeichnung an Ort und Stelle (siehe [Ersetzen der geöffneten Zeichnung](#replacing-the-open-drawing)).
- Im Modus `review` wird eine Bearbeitung erst angewendet, wenn jemand sie genehmigt. Im Modus `auto` wird sie sofort angewendet.
- Die Werkzeuge sind die Visio-Dokumentwerkzeuge aus `ooxml-core/automation`.

## Verwandte Seiten {#related}

- [Framework-Bindings](/de/bindings): der gemeinsame Vertrag und die Props jedes Bindings.
- [Zusammenarbeit](/de/collaboration): der Raum, der Server und der Freigabestatus.
- [Design](/de/theming): die Tokens `--office-*`, denen der Viewer folgt.
