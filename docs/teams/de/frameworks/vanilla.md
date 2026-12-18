# Vanilla JavaScript

`openteams-vanilla-viewer` kommt ohne Framework aus. Es exportiert `mountTeams`, das Element `<teams-app>`
(`TeamsApp`, registriert von `defineTeamsApp()`), den rohen `createTeams`, `createTeamsBlocks` für die
[Bausteine](/de/building-blocks) und `teamsStateSource`.

```bash
npm install openteams-vanilla-viewer
```

## Einbinden {#mount-it}

```ts
import { mountTeams } from 'openteams-vanilla-viewer';

const props = {
	workspaceId: 'acme',
	userName: 'Ada',
	className: 'workspace',
	config: {
		mode: 'server' as const,
		syncUrl: 'wss://teams.example.com/sync',
		signalingUrl: 'wss://teams.example.com/signal',
		iceServers: [{ urls: 'stun:stun.example.com:3478' }],
	},
	onError: ({ kind, error }) => console.warn(kind, error.message),
	onOpenFile: (detail, event) => console.log(detail.attachment.kind, detail.url),
};
const teams = mountTeams(document.getElementById('teams')!, props);

teams.update({ ...props, userName: 'Ada Lovelace' }); // nur geänderte Werte werden übernommen
teams.destroy();
```

`update` ersetzt die Props einschließlich der Handler; übergeben Sie deshalb jeden Handler erneut. Props und Ereignisse
stehen auf [So funktionieren die Bindings](/de/bindings): `onReady`, `onOpenFile(detail, event)`,
`onConfigChange`, `onClientChange`, `onStatusChange`, `onError`, `onSignedIn`, `onSignedOut` und
`onSessionEnded`. `className` gehört auf das Element `<teams-app>`.

## Das Handle {#the-handle}

Was `mountTeams` zurückgibt, ist das `TeamsHandle` plus `state`, `update` und `destroy`:

```ts
teams.element; // <teams-app>
teams.client; // der laufende Core-Client oder null
teams.getState(); // der Zustand auf dem Bildschirm
const stop = teams.subscribe(() => render(teams.getState())); // folgt Neustarts des Clients
// Der gemeinsame State-Store, den jeder Framework-Hook liest; nach destroy() null:
const off = teams.state.subscribe(() => render(teams.state.getSnapshot()));
teams.selectChannel(channelId);
await teams.send({ text: 'On my way' });
teams.startCall();
teams.leaveCall();
teams.disconnect(); // offline bis connect()
teams.connect();
teams.focus();
```

## Reines Markup {#plain-markup}

```ts
import { defineTeamsApp, teamsStateSource } from 'openteams-vanilla-viewer';

defineTeamsApp();
const app = document.querySelector('teams-app')!;
app.config = { mode: 'local', iceServers: [] };
app.addEventListener('teams-open-file', (event) => console.log(event.detail.url));
app.addEventListener('teams-error', (event) => console.warn(event.detail.error));
const state = teamsStateSource(app); // getState() und subscribe()
```

Die Attribute, Eigenschaften, Methoden und Ereignisse finden Sie in der [Element-API](/de/api). Für reine
Markup-Seiten siehe [Web-Komponente](/de/frameworks/web-component).

## Der rohe Client {#the-raw-client}

```ts
import { createTeams } from 'openteams-vanilla-viewer';

const teams = createTeams({ workspaceId: 'acme', user: { id: 'u1', name: 'Ada' }, config });
const stop = teams.subscribe(() => render(teams.getState()));
teams.send({ text: 'hello' });
// später: stop(); teams.destroy();
```

## Bausteine

```ts
import { createTeamsBlocks } from 'openteams-vanilla-viewer';

const blocks = createTeamsBlocks(teams); // ein eingebundenes Handle oder ein roher Client
blocks.mount('channels', document.querySelector<HTMLElement>('#channels')!);
blocks.mount('composer', document.querySelector<HTMLElement>('#composer')!);
// später: blocks.destroy();
```

## Aufräumen

`destroy()` beendet das Zuhören, entsorgt `state` und entfernt das Element, das seinen Client zerstört, die
Verbindungen schließt und jeden Anruf verlässt. Ein roher Client benötigt sein eigenes `destroy()`; Bausteine
benötigen `blocks.destroy()`.

## Zusammenarbeit

Alle, die über denselben Server dieselbe `workspaceId` öffnen, teilen einen Yjs-Arbeitsbereich: Kanäle,
Nachrichten, Reaktionen, Anheftungen und Dateien synchronisieren sich live, die Präsenz zeigt, wer online ist und
tippt, und Anrufe laufen Peer-to-Peer über WebRTC, mit Signalisierung über Ihren Server. Ohne `config` teilt der
lokale Modus den Arbeitsbereich zwischen Tabs eines Browsers. Siehe [Zusammenarbeit](/de/collaboration) und
[Eigenen Server mitbringen](/de/server). Es gibt keine Ende-zu-Ende-Verschlüsselung.

Die [Vanilla-Demo](/demo/){target="_self"} ist `demos/teams/vanilla` im Root des Repositorys: ein `<teams-app>`, eingebunden
mit `mountTeams` und wenigen Zeilen Einrichtung.

## Präsenz, Voreinstellungen und Assistent

`openteams-vanilla-viewer` exportiert `createTeamsCollaboration`, `createTeamsAssistant`, den Typ
`OfficeDefaults` und `createAssistantBridge`. Beide `createTeams...`-Funktionen nehmen, was `mountTeams`
zurückgibt, also ein `<teams-app>`-Element oder einen Client. Es gibt keinen Provider: Verteilen Sie ein
Objekt mit Voreinstellungen in jede Einbindung.

```ts
import {
	createTeamsCollaboration,
	mountTeams,
	type OfficeDefaults,
} from 'openteams-vanilla-viewer';

const shared: OfficeDefaults = { theme: 'dark', locale: 'de' };
const mounted = mountTeams(container, { ...shared, workspaceId: 'acme', userName: 'Ada' });
const presence = createTeamsCollaboration(mounted);
presence.subscribe(() => render(presence.getSnapshot()));
```

Siehe [Zusammenarbeit, Voreinstellungen und Assistent](/de/host-features) für die Regeln und den Assistenten.
