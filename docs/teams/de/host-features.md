# Zusammenarbeit, Voreinstellungen und Assistent

Drei Funktionen stehen neben einer `<Teams>`-Komponente (oder `mountTeams`, oder `<teams-app>`). Sie arbeiten über
dasselbe Handle wie [So funktionieren die Bindings](/de/bindings) oder über einen rohen Client:

- **Präsenz**: wer im Arbeitsbereich ist und ob die Verbindung steht, nur lesbar.
- **Voreinstellungen**: ein Farbschema und eine Sprache, die ein Provider jeder Teams-Komponente darunter gibt.
- **Assistent**: eine Brücke, mit der Ihr eigenes Modell Kanäle auflisten, Nachrichten lesen und eine Nachricht als
  Entwurf vorschlagen kann. Eine Person genehmigt jeden Entwurf, bevor er gesendet wird.

Jede Funktion steht im Framework-Paket, unter den Namen dieses Frameworks. Das Paket liefert kein Chat-Panel, enthält
keinen Modell-Provider und stellt für diese Funktionen keine Netzwerkanfrage. Ihr Modell und Ihre Serveraufrufe
gehören zu Ihrem eigenen Code.

## Präsenz

`useTeamsCollaboration` (und seine Entsprechungen) liefert diesen Zustand. Er ist nur lesbar und folgt dem Arbeitsbereich
auf dem Bildschirm, auch nachdem das Element einen neuen Client gestartet hat:

| Feld       | Was es enthält                                                                                                   |
| ---------- | ---------------------------------------------------------------------------------------------------------------- |
| `active`   | `true`, solange ein Client läuft, sonst `false`.                                                                 |
| `status`   | Der Verbindungsstatus: `disconnected`, `connecting`, `connected` oder `error`. `off`, solange kein Client läuft. |
| `mode`     | `local` (Tabs eines Browsers) oder `server`. `undefined`, solange kein Client läuft.                             |
| `people`   | Alle im Arbeitsbereich, einschließlich dieses Fensters.                                                          |
| `peers`    | Alle außer diesem Fenster.                                                                                       |
| `role`     | `moderator` oder `member`. `undefined`, solange kein Client läuft.                                               |
| `readOnly` | `true`, wenn dieses Fenster den Arbeitsbereich nur lesen kann.                                                   |

Teams hat keinen Raum, dem man beitreten oder den man verlassen könnte: Ein Arbeitsbereich ist von Natur aus gemeinsam.
Deshalb gibt es keine Befehle `join`, `leave` oder `reconnect`, und es gibt keine Zusammenarbeits-Prop, die sie
überstimmen könnte. Verwenden Sie `connect()` und `disconnect()` am Handle, um online oder offline zu gehen. Das
Entfernen der Komponente nimmt die angezeigte Präsenz weg, und erneutes Einbinden für dieselbe `workspaceId` zeigt
die Präsenz wieder an.

::: code-group

```tsx [React]
import { useRef } from 'react';
import { Teams, useTeamsCollaboration, type TeamsHandle } from 'openteams-react-viewer';

const teams = useRef<TeamsHandle>(null);
const presence = useTeamsCollaboration(teams);
// <p>{presence.status}, {presence.peers.length} andere</p>
// <Teams ref={teams} workspaceId="acme" userName="Ada" />
```

```ts [Vue]
import { ref } from 'vue';
import { useTeamsCollaboration, type TeamsHandle } from 'openteams-vue-viewer';

const teams = ref<TeamsHandle | null>(null); // die Template-Ref von <Teams ref="teams">
const presence = useTeamsCollaboration(teams); // ComputedRef: presence.value.status
```

```ts [Angular]
import { viewChild } from '@angular/core';
import { injectTeamsCollaboration, TeamsWorkspaceComponent } from 'openteams-angular-viewer';

// Im Feldinitialisierer einer Komponente (ein Injection-Kontext)
readonly workspace = viewChild(TeamsWorkspaceComponent);
readonly presence = injectTeamsCollaboration(this.workspace); // presence().status
```

```svelte [Svelte]
<script>
	import Teams from 'openteams-svelte-viewer';
	import { useTeamsCollaboration } from 'openteams-svelte-viewer/runtime';

	let handle = $state();
	const presence = useTeamsCollaboration(() => handle);
</script>

<Teams bind:handle workspaceId="acme" userName="Ada" />
<p>{presence.state.status}</p>
```

```tsx [Solid]
import { createSignal } from 'solid-js';
import { Teams, createTeamsCollaboration, type TeamsHandle } from 'openteams-solid-viewer';

const [teams, setTeams] = createSignal<TeamsHandle>();
const presence = createTeamsCollaboration(teams); // presence().status
// <Teams ref={setTeams} workspaceId="acme" userName="Ada" />
```

```ts [Vanilla]
import { createTeamsCollaboration, mountTeams } from 'openteams-vanilla-viewer';

const mounted = mountTeams(container, { workspaceId: 'acme', userName: 'Ada' });
const presence = createTeamsCollaboration(mounted);
const stop = presence.subscribe(() => render(presence.getSnapshot()));
// Rufen Sie stop() auf, wenn Sie es nicht mehr anzeigen.
```

:::

## Voreinstellungen für Farbschema und Sprache

Ein Provider gibt `theme` und `locale` an jede Teams-Komponente darunter weiter. Derselbe Provider versorgt auch die
Word-, Excel- und Visio-Komponenten, die dieselben zwei Werte lesen (und Farben, die Teams ignoriert).

Woher jeder Wert kommt, der erste Treffer gewinnt:

1. Eine Prop an der Komponente (`theme`, `locale`). Sie hat Vorrang vor allem anderen.
2. Der nächste Provider, der den Wert setzt.
3. Bei `theme` das Farbschema, das die Person im Einstellungsdialog gespeichert hat. Bei `locale` Englisch.

Die Werte von `theme` sind:

- `light` oder `dark`: Das Element zeigt dieses Farbschema.
- `auto`: Das Element folgt der Seite. Die Tokens folgen dann dem Systemfarbschema oder dem Attribut
  `data-office-theme` der Seite (siehe [Theming](/de/theming)).
- `undefined` (oder ein Provider, der es weglässt): Das vom Benutzer gespeicherte Farbschema gilt wieder.

Solange der Host `theme` setzt, wird eine Auswahl im Einstellungsdialog weiterhin angezeigt und gespeichert. Der Wert
des Hosts gewinnt wieder, sobald der Host einen anderen setzt. Ein erneutes Rendern mit demselben Wert behält die
Auswahl der Person. Eine Änderung des Werts aktualisiert das eingebundene Element an Ort und Stelle: Es wird nicht neu
eingebunden und seine Verbindung bleibt erhalten.

Provider können verschachtelt werden. Ein verschachtelter Provider erbt, was er weglässt, und eine explizite Prop an
einer Komponente gewinnt immer. Teams hat keine Farboption, deshalb werden die `themeColors` eines Providers hier
ignoriert.

::: code-group

```tsx [React]
import { OfficeDefaultsProvider, Teams } from 'openteams-react-viewer';

<OfficeDefaultsProvider theme="dark" locale="de">
	<Teams workspaceId="acme" userName="Ada" />
</OfficeDefaultsProvider>;
```

```vue [Vue]
<script setup lang="ts">
import { computed, ref } from 'vue';
import { provideOfficeDefaults } from 'openteams-vue-viewer';

const theme = ref<'light' | 'dark' | 'auto'>('dark');
// Alles darunter erhält den aktuellen Wert; eine Änderung erreicht es an Ort und Stelle.
provideOfficeDefaults(() => ({ theme: theme.value, locale: 'de' }));
</script>
```

```ts [Angular]
import { signal } from '@angular/core';
import { bootstrapApplication } from '@angular/platform-browser';
import { provideOfficeDefaults } from 'openteams-angular-viewer';

export const theme = signal<'light' | 'dark' | 'auto'>('dark');

bootstrapApplication(App, {
	providers: [provideOfficeDefaults(() => ({ theme: theme(), locale: 'de' }))],
});
```

```svelte [Svelte]
<script>
	import { setOfficeDefaults } from 'openteams-svelte-viewer/runtime';

	let theme = $state('dark');
	// Rufen Sie es während der Initialisierung der Komponente auf. Der Getter folgt dem $state.
	setOfficeDefaults(() => ({ theme, locale: 'de' }));
</script>
```

```tsx [Solid]
import { createSignal } from 'solid-js';
import { OfficeDefaultsProvider, Teams } from 'openteams-solid-viewer';

const [theme] = createSignal<'light' | 'dark' | 'auto'>('dark');

<OfficeDefaultsProvider theme={theme()} locale="de">
	<Teams workspaceId="acme" userName="Ada" />
</OfficeDefaultsProvider>;
```

```ts [Vanilla]
import { mountTeams, type OfficeDefaults } from 'openteams-vanilla-viewer';

// Vanilla hat keinen Baum: Verteilen Sie ein Objekt in jede Einbindung.
const shared: OfficeDefaults = { theme: 'dark', locale: 'de' };
const mounted = mountTeams(container, { ...shared, workspaceId: 'acme' });
mounted.update({ ...shared, workspaceId: 'acme', theme: 'light' }); // wird an Ort und Stelle angewendet
```

:::

## Der Assistent

Der Assistent lässt ein Modell Ihrer Wahl mit einem Arbeitsbereich arbeiten. Er hat drei Werkzeuge:

| Werkzeug              | Parameter                                     | Was es tut                                                                                  |
| --------------------- | --------------------------------------------- | ------------------------------------------------------------------------------------------- |
| `teams_list_channels` | keine                                         | Listet die Kanäle und Chats auf, die die Person sehen kann: `id`, `name`, `kind`, `unread`. |
| `teams_read_messages` | `channelId`, `limit` (1 bis 100, Standard 30) | Liest die neuesten Nachrichten eines Kanals oder Chats.                                     |
| `teams_draft_message` | `channelId`, `text` (bis zu 20.000 Zeichen)   | Schlägt eine Nachricht vor. Nichts wird gesendet, bevor eine Person sie genehmigt.          |

Der Assistent ist eine Brücke. `describe()` liefert Function-Calling-Spezifikationen für Ihr Modell. Ihr Modell fordert
ein Werkzeug an, und Ihr Code ruft `call(name, { target, params })` auf. Das Ziel eines Teams-Arbeitsbereichs ist
standardmäßig `teams`; übergeben Sie `id` in den Optionen, um ein anderes zu verwenden.

```ts
const tools = await describe(); // diese dem Modell übergeben
const listed = await call('teams_list_channels', { target: 'teams', params: {} });
```

Der Zustand und die Befehle sind:

- `pending`: die Entwürfe, die auf eine Entscheidung warten, der älteste zuerst. Jeder hat `id`, `target`, `tool`,
  `params`, `format` und `result`. Bei einem Entwurf ist `result` `{ channelId, channelName, text }`. Für Teams gibt
  es keine Felder `before` oder `after`.
- `approve(id)`: sendet den Entwurf als die Person in dessen Kanal oder Chat. Der Aufruf, der den Entwurf vorgeschlagen
  hat, löst dann mit `changed: true` und der neuen `messageId` auf.
- `reject(id)`: verwirft den Entwurf. Dieser Aufruf löst mit `discarded: true` und `changed: false` auf.
- `mode`, `running`, `error` und `targets` (die offenen Arbeitsbereiche).

Modi:

- `review` (Standard): Entwürfe warten in `pending`.
- `auto`: wendet Dokumentänderungen sofort an, aber ein Teams-Entwurf wartet weiterhin auf Genehmigung. Eine Person
  muss jeden Entwurf genehmigen.
- `read-only`: Entwürfe werden abgelehnt, das Lesen funktioniert weiterhin. Das Verschärfen auf `read-only` lehnt ab,
  was ansteht.

**Optionen.** Die Optionen dürfen ein reaktives Objekt sein, das Sie direkt ändern (Svelte `$state`, ein Solid-Store, ein Vue-`reactive`-Objekt): Die Änderung wirkt sofort. In reinem JavaScript wirkt ein geändertes Objekt erst, wenn Sie es erneut an `update()` oder `configure()` übergeben.

Eine `policy` kann Rechte nur entziehen. Bauen Sie sie mit `normalizeAiPolicy` aus `ooxml-core/ai`. Die Teams-Werkzeuge
benötigen, dass das Policy-Merkmal `teamsContext` eingeschaltet ist. Ohne es wird der Arbeitsbereich dem Assistenten
nicht angeboten, und Aufrufe schlagen fehl mit `Teams content is not available to the assistant in this workspace.`

Das Entfernen des Arbeitsbereichs oder der Komponente, die den Hook aufruft, lehnt alles ab, was ansteht. Nichts wird
gesendet, und der wartende Aufruf löst mit `discarded: true` auf.

::: code-group

```tsx [React]
import { useRef } from 'react';
import { Teams, useTeamsAssistant, type TeamsHandle } from 'openteams-react-viewer';

const teams = useRef<TeamsHandle>(null);
const { pending, describe, call, approve, reject } = useTeamsAssistant(teams, { mode: 'review' });
// pending.map((draft) => <button onClick={() => approve(draft.id)}>Senden</button>)
// <Teams ref={teams} workspaceId="acme" userName="Ada" />
```

```ts [Vue]
import { ref } from 'vue';
import { useTeamsAssistant, type TeamsHandle } from 'openteams-vue-viewer';

const teams = ref<TeamsHandle | null>(null);
const { state, describe, call, approve, reject } = useTeamsAssistant(teams);
// state.value.pending: die Entwürfe, die auf eine Entscheidung warten
```

```ts [Angular]
import { viewChild } from '@angular/core';
import { injectTeamsAssistant, TeamsWorkspaceComponent } from 'openteams-angular-viewer';

readonly workspace = viewChild(TeamsWorkspaceComponent);
readonly assistant = injectTeamsAssistant(this.workspace, () => ({ mode: 'review' }));
// assistant.state().pending, assistant.approve(id)
```

```svelte [Svelte]
<script>
	import Teams from 'openteams-svelte-viewer';
	import { useTeamsAssistant } from 'openteams-svelte-viewer/runtime';

	let handle = $state();
	const assistant = useTeamsAssistant(() => handle);
</script>

<Teams bind:handle workspaceId="acme" userName="Ada" />
{#each assistant.state.pending as draft (draft.id)}
	<button onclick={() => assistant.approve(draft.id)}>Senden</button>
{/each}
```

```tsx [Solid]
import { createSignal } from 'solid-js';
import { createTeamsAssistant, type TeamsHandle } from 'openteams-solid-viewer';

const [teams, setTeams] = createSignal<TeamsHandle>();
const { state, describe, call, approve, reject } = createTeamsAssistant(teams);
// state().pending: die Entwürfe, die auf eine Entscheidung warten
```

```ts [Vanilla]
import { createTeamsAssistant, mountTeams } from 'openteams-vanilla-viewer';

const mounted = mountTeams(container, { workspaceId: 'acme', userName: 'Ada' });
const assistant = createTeamsAssistant({ mode: 'review' });
assistant.follow(mounted);
assistant.subscribe(() => render(assistant.getSnapshot().pending));
// Rufen Sie release() auf, bevor der Arbeitsbereich entfernt wird: Es lehnt ab, was ansteht.
```

:::

### Ein Chat über mehrere Editoren

Wenn eine Seite einen Teams-Arbeitsbereich und einen Word- oder Excel-Editor hat, erstellen Sie eine Brücke und übergeben
sie an jeden Hook. Die Brücke hält dann die ausstehenden Einträge aller dieser Komponenten. Die Brücke ist in jedem
Framework derselbe Wert: `createAssistantBridge(options?)`. Lesen Sie sie mit dem eigenen Hook oder der eigenen
Zustandsfunktion des Frameworks:

| Framework | Brücke erzeugen                 | Auslesen                                            |
| --------- | ------------------------------- | --------------------------------------------------- |
| React     | `createAssistantBridge` (React) | `useAssistantBridge(bridge)`                        |
| Vue       | `createAssistantBridge` (Vue)   | `useAssistantBridge(bridge)`                        |
| Angular   | `createAssistantBridge`         | die `bridge`, die `injectTeamsAssistant` zurückgibt |
| Svelte    | `createAssistantBridge`         | die `bridge`, die `useTeamsAssistant` zurückgibt    |
| Solid     | `createAssistantBridge`         | `createAssistantBridgeState(bridge)`                |
| Vanilla   | `createAssistantBridge`         | `assistant.bridge`                                  |

Geben Sie jedem Editor in seinen Optionen eine eigene `id`.

## Was die Funktionen nicht tun

- Kein Chat-Panel, kein Modell und kein Provider. Der Assistent bietet nur Werkzeuge an und hält Entwürfe.
- Keine Netzwerkanfrage für Präsenz, Voreinstellungen oder Assistent. Eine Nachricht wird nur gesendet, wenn eine Person
  sie genehmigt, und zwar über die eigene Verbindung des Arbeitsbereichs.
- Ein genehmigter Entwurf sendet eine Nachricht. Es wird kein Dokument geändert, daher wird nichts in einem geöffneten Word-, Excel- oder Visio-Dokument zurückgesetzt. (Diese Editoren wenden eine genehmigte Änderung an Ort und Stelle auf das geöffnete Dokument an; Word und Excel lehnen sie ab, solange das Dokument in einem Raum geteilt wird.)
- Der Präsenzzustand ist keine Möglichkeit, einem Arbeitsbereich beizutreten oder ihn zu verlassen. Er zeigt nur, was der
  Arbeitsbereich auf dem Bildschirm hat.

Siehe auch [die Framework-Anleitungen](/de/frameworks/react), [die Element-API](/de/api) und
[Theming](/de/theming).
