# Svelte

`openteams-svelte-viewer` (Peer: `svelte` 5) liefert `Teams.svelte` als Quelltext (der Default-Export) zusammen mit
einer gebündelten Laufzeit, `openteams-svelte-viewer/runtime`, die den Zustand und die Hilfsfunktionen für Bausteine
sowie den rohen Store enthält.

```bash
npm install openteams-svelte-viewer svelte
```

## Die Komponente {#the-component}

```svelte
<script>
	import Teams from 'openteams-svelte-viewer';

	const config = {
		mode: 'server',
		syncUrl: 'wss://teams.example.com/sync',
		signalingUrl: 'wss://teams.example.com/signal',
		iceServers: [{ urls: 'stun:stun.example.com:3478' }],
	};
</script>

<div style="height: 100vh">
	<Teams
		workspaceId="acme"
		userName="Ada"
		{config}
		onerror={({ kind, error }) => console.warn(kind, error.message)}
		onopenfile={(detail, event) => console.log(detail.url)}
	/>
</div>
```

Props: `workspaceId`, `userName`, `userId`, `locale`, `config`, `uploadFile`, `openers`, `embeds`
([Tabelle](/de/bindings#props)). `class` (oder `className`) gehört auf das Element `<teams-app>`; sein Host-
`<div>` ist `display: contents`.

Callbacks nehmen die Schreibweise von Svelte oder die gemeinsame: `onready` oder `onReady`, `onopenfile` oder
`onOpenFile` (`(detail, event)`), `onconfigchange`, `onclientchange`, `onstatuschange`, `onerror`,
`onsignedin`, `onsignedout` und `onsessionended` ([Details](/de/bindings#ereignisse)).

## Das Handle {#the-handle}

`bind:handle` liefert das `TeamsHandle`, sobald eingebunden (und `undefined` nach dem Ausbinden):

```svelte
<script lang="ts">
	import Teams from 'openteams-svelte-viewer';
	import type { TeamsHandle } from 'openteams-svelte-viewer/runtime';

	let handle: TeamsHandle | undefined = $state();
</script>

<button onclick={() => handle?.startCall()}>Call</button>
<Teams bind:handle workspaceId="acme" userName="Ada" />
```

`bind:this` funktioniert ebenfalls: Die Komponente exportiert `getHandle()`, `getStateStore()`, `getClient()`,
`getElement()`, `getState()`, `subscribe()`, `connect()`, `disconnect()`, `selectChannel()`, `send()`,
`startCall()`, `leaveCall()`, `previewContent()` und `focus()`.

## Zustand, der der Oberfläche folgt {#state-that-follows-the-ui}

`bind:state` liefert den Zustand des Arbeitsbereichs auf dem Bildschirm als einfachen Wert, den Runes verfolgen: Er
folgt jedem Client, den das Element startet, und ist vor dem Einbinden, solange kein Client läuft, und nach dem
Ausbinden `null`.

```svelte
<script lang="ts">
	import Teams from 'openteams-svelte-viewer';
	import type { TeamsState } from 'openteams-svelte-viewer/runtime';

	let state: TeamsState | null = $state(null);
	const unread = $derived(state?.channels.reduce((n, c) => n + c.unread, 0) ?? 0);
</script>

<p>{unread} unread</p>
<Teams bind:state workspaceId="acme" userName="Ada" />
```

Außerhalb der Komponente ist `teamsState(source)` ein Svelte-Store über einem Handle (dessen gemeinsamem
State-Store), einem Client oder einer beliebigen Zustandsquelle. Verwenden Sie `$store` im Markup oder `fromStore`
mit Runes:

```svelte
<script lang="ts">
	import { fromStore } from 'svelte/store';
	import { teamsState } from 'openteams-svelte-viewer/runtime';

	let handle = $state();
	const state = $derived(handle ? fromStore(teamsState(handle)) : null);
</script>

{#each state?.current?.channels ?? [] as channel}
	<span>{channel.name} ({channel.unread})</span>
{/each}
```

Mit `bind:this` liefert `getStateStore()` für diese Komponente denselben Store.

## Eigene Oberfläche: der rohe Store {#your-own-ui-the-raw-store}

```svelte
<script>
	import { teamsStore } from 'openteams-svelte-viewer/runtime';

	const teams = teamsStore({ workspaceId: 'acme', user: { id: 'u1', name: 'Ada' }, config });
</script>

{#each $teams?.channels ?? [] as channel}
	<button onclick={() => teams.client()?.select(channel.id)}># {channel.name}</button>
{/each}
```

Der Client lebt, solange der Store Abonnenten hat; seine Aktionen stehen unter `teams.client()`.

## Bausteine

```svelte
<script lang="ts">
	import { onDestroy } from 'svelte';
	import { teamsBlock, teamsBuildingBlocks } from 'openteams-svelte-viewer/runtime';

	let handle = $state();
	const blocks = teamsBuildingBlocks();
	$effect(() => blocks.setSource(handle ?? null));
	onDestroy(() => blocks.destroy());
</script>

<div use:teamsBlock={{ blocks, kind: 'channels' }}></div>
<Teams bind:handle workspaceId="acme" userName="Ada" />
```

Siehe [Bausteine](/de/building-blocks).

## Aufräumen

Das Zerstören der Komponente entfernt das Element, das seinen Client zerstört, die Verbindungen schließt und jeden
Anruf verlässt. Ein Client von `teamsStore` wird zerstört, sobald sein letzter Abonnent geht; rufen Sie `destroy()`
für Bausteine in `onDestroy` auf. Rufen Sie `disconnect()` auf, um offline zu gehen, ohne auszubinden.

## Zusammenarbeit

Alle, die über denselben Server dieselbe `workspaceId` öffnen, teilen einen Yjs-Arbeitsbereich: Kanäle,
Nachrichten, Reaktionen, Anheftungen und Dateien synchronisieren sich live, die Präsenz zeigt, wer online ist und
tippt, und Anrufe laufen Peer-to-Peer über WebRTC, mit Signalisierung über Ihren Server. Ohne `config` teilt der
lokale Modus den Arbeitsbereich zwischen Tabs eines Browsers. Siehe [Zusammenarbeit](/de/collaboration) und
[Eigenen Server mitbringen](/de/server). Es gibt keine Ende-zu-Ende-Verschlüsselung.

Die [Svelte-Demo](/demo-svelte/){target="_self"} ist `demos/teams/svelte`.

## Präsenz, Voreinstellungen und Assistent

Die Hooks und Voreinstellungen kommen aus dem Einstiegspunkt `/runtime`, `openteams-svelte-viewer/runtime`: Sie
arbeiten mit Runes-Gettern. `setOfficeDefaults` gibt `theme` und `locale` an jedes `Teams` unterhalb der aufrufenden
Komponente weiter, und eine Prop an `Teams` gewinnt. `setOfficeDefaults` und `getOfficeDefaults` heißen in jedem
Svelte-Produkt gleich.

```svelte
<script>
	import Teams from 'openteams-svelte-viewer';
	import { setOfficeDefaults, useTeamsCollaboration } from 'openteams-svelte-viewer/runtime';

	let theme = $state('dark');
	setOfficeDefaults(() => ({ theme, locale: 'de' }));

	let handle = $state();
	const presence = useTeamsCollaboration(() => handle);
</script>

<Teams bind:handle workspaceId="acme" userName="Ada" />
<p>{presence.state.status}</p>
```

Siehe [Zusammenarbeit, Voreinstellungen und Assistent](/de/host-features) für die Regeln und den Assistenten.
