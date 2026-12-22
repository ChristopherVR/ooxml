# React

`openteams-react-viewer` (Peer: `react` ab Version 18) stellt Ihnen die vollständige Oberfläche als `<Teams />` bereit,
ihr imperatives Handle über eine `ref`, State-Hooks, die dem eingebundenen Arbeitsbereich folgen, den rohen Client als
Hooks sowie die [Bausteine](/de/building-blocks).

```bash
npm install openteams-react-viewer react
```

## Die Komponente {#the-component}

```tsx
import { Teams } from 'openteams-react-viewer';

export function Workspace({ config }) {
	return (
		<div style={{ height: '100vh' }}>
			<Teams
				workspaceId="acme"
				userName="Ada"
				userId="u-ada"
				config={config}
				onError={({ kind, error }) => console.warn(kind, error.message)}
				onOpenFile={(detail, event) => {
					if (detail.attachment.kind === 'docx') {
						event.preventDefault();
						openInWord(detail.url);
					}
				}}
			/>
		</div>
	);
}
```

Props werden nach jedem Rendern angewendet, und nur geänderte Werte erreichen das Element. `<teams-app>`
füllt seinen Container, daher braucht der Container eine Höhe.

### Props

| Prop          | Typ                                                   | Hinweise                                                                                 |
| ------------- | ----------------------------------------------------- | ---------------------------------------------------------------------------------------- |
| `workspaceId` | `string`                                              | Der gemeinsame Raum. Standard `demo`.                                                    |
| `userName`    | `string`                                              | Anzeigename.                                                                             |
| `userId`      | `string`                                              | Stabile ID; standardmäßig eine, die in diesem Browser gespeichert ist.                   |
| `locale`      | `string`                                              | `de`, `es`, `fr`, `zh-CN`, `ja`, `ko`; leer oder unbekannt bedeutet Englisch.            |
| `config`      | `TeamsServerConfig \| null`                           | Servereinstellungen; `null` löscht sie, lässt man die Prop weg, bleibt die Wahl der App. |
| `uploadFile`  | `(file, { workspaceId, signal }) => Promise<{ url }>` | Wohin Anhänge gehen.                                                                     |
| `openers`     | `{ docx?, xlsx?, pptx?, vsdx?, other? }`              | Einen Dateityp selbst öffnen.                                                            |
| `embeds`      | `{ docx?, xlsx?, pptx?, vsdx?, other? }`              | Viewer-Seiten-URLs für den Vorschaubereich.                                              |
| `className`   | `string`                                              | Klassen des Elements `<teams-app>` (sein Host-`<div>` ist `display: contents`).          |

### Ereignisse

| Prop             | Aufruf mit                | Wann                                                                                               |
| ---------------- | ------------------------- | -------------------------------------------------------------------------------------------------- |
| `onReady`        | `({ user })`              | Ein Client wurde gestartet und kennt den Benutzer.                                                 |
| `onOpenFile`     | `(detail, event)`         | Ein Anhang wurde geöffnet; `event.preventDefault()` übernimmt die Kontrolle.                       |
| `onConfigChange` | `({ config })`            | Neue Servereinstellungen wurden in der App gespeichert.                                            |
| `onClientChange` | `({ client })`            | Ein Client wurde gestartet oder beendet (`null`).                                                  |
| `onStatusChange` | `({ status, mode })`      | Der Verbindungsstatus hat sich geändert.                                                           |
| `onError`        | `({ kind, error })`       | Ein Client konnte nicht starten (`start`) oder seine Verbindung ist fehlgeschlagen (`connection`). |
| `onSignedIn`     | `({ userId, expiresAt })` | Jemand hat sich angemeldet (Server mit Konten).                                                    |
| `onSignedOut`    | `({ userId })`            | Die Person hat sich abgemeldet.                                                                    |
| `onSessionEnded` | `({ userId })`            | Der Server hat die Sitzung beendet.                                                                |

Der vollständige Vertrag steht unter [So funktionieren die Bindings](/de/bindings).

## Das Handle {#the-handle}

Die `ref` ist ein `TeamsHandle`:

```tsx
import { useRef } from 'react';
import { Teams, type TeamsHandle } from 'openteams-react-viewer';

function Workspace() {
	const teams = useRef<TeamsHandle>(null);
	return (
		<>
			<button onClick={() => teams.current?.startCall()}>Call</button>
			<button onClick={() => void teams.current?.send({ text: 'On my way' })}>Post</button>
			<button onClick={() => teams.current?.focus()}>Write</button>
			<Teams ref={teams} workspaceId="acme" userName="Ada" />
		</>
	);
}
```

Die Member sind: `element`, `client`, `getState()`, `subscribe(listener)`, `connect()`, `disconnect()`,
`selectChannel(id)`, `send(input)`, `startCall(channelId?)`, `leaveCall()`,
`previewContent(detail)` und `focus()`. Vor dem Einbinden ist `client` `null`, `getState()` liefert
`undefined`, `disconnect`, `leaveCall` und `focus` tun nichts, `send` lehnt ab, und alles Übrige wirft
`Teams is not mounted`.

Frühere Versionen legten das Element `<teams-app>` selbst auf die `ref`; jetzt ist es `ref.current.element`,
und `client` sowie `previewContent` liegen wie bisher auf dem Handle.

## Zustand, der der Oberfläche folgt {#state-that-follows-the-ui}

`useTeamsState(ref)` rendert mit dem Zustand des angezeigten Arbeitsbereichs neu, auch nachdem das Element einen
neuen Client gestartet hat (anderer Server, Anmeldung). Der Hook liest den gemeinsamen State-Store, den das
Handle mitführt (`useSyncExternalStore`); daher ist er vor dem Einbinden und nach dem Ausbinden `null`:

```tsx
const teams = useRef<TeamsHandle>(null);
const state = useTeamsState(teams);
const unread = state?.channels.reduce((sum, c) => sum + c.unread, 0) ?? 0;

return (
	<>
		<title>{unread ? `(${unread}) Team` : 'Team'}</title>
		<Teams ref={teams} workspaceId="acme" userName="Ada" />
	</>
);
```

Rufen Sie ihn in der Komponente auf, die `<Teams ref>` rendert. Er nimmt auch einen Client oder eine beliebige
Zustandsquelle entgegen (`getState` und `subscribe`).

## Eigene Oberfläche: die rohen Hooks {#the-hooks}

```tsx
import { useMemo } from 'react';
import { useTeams } from 'openteams-react-viewer';

function Panel({ config }) {
	const options = useMemo(
		() => ({ workspaceId: 'acme', user: { id: 'u1', name: 'Ada' }, config }),
		[config],
	);
	const { client, state } = useTeams(options);
	if (!client || !state) return <p>Connecting...</p>;
	return state.channels.map((c) => (
		<button key={c.id} onClick={() => client.select(c.id)}>
			# {c.name}
		</button>
	));
}
```

`useTeams` ist `useTeamsClient` plus `useTeamsState` (`useSyncExternalStore`). Der Client wird neu erzeugt, wenn sich
Arbeitsbereich, Benutzer oder Server ändern, und beim Aushängen zerstört; übergeben Sie `null`, um das Verbinden
zurückzuhalten. Die Aktionen stehen unter [dem rohen Client](/de/api#der-rohe-client).

## Bausteine

```tsx
const teams = useRef<TeamsHandle>(null);
const blocks = useTeamsBuildingBlocks(teams);

<TeamsBlock blocks={blocks} kind="channels" />
<div ref={blocks.ref('composer')} />
```

`useTeamsBuildingBlocks(source, options)` nimmt die `ref`, ein Handle oder einen Client entgegen und liefert
`{ blocks, ref, client, state }`. Siehe [Bausteine](/de/building-blocks).

## Aufräumen

Das Aushängen von `<Teams>` entfernt das Element, das seinen Client zerstört, die Verbindungen schließt und jeden
Anruf verlässt. `useTeamsClient` zerstört seinen Client beim Aushängen, und Bausteine hören auf, ihrer Quelle zu
folgen. Unter StrictMode läuft das Einbinden in der Entwicklung zweimal; das ist erwartet.
Rufen Sie `disconnect()` auf, um offline zu gehen, ohne auszuhängen.

## Serverseitiges Rendern

Auf dem Server rendert `<Teams>` einen leeren Host-`<div>`; das Element wird nach der Hydrierung im Browser erzeugt.
Die Hooks liefern auf dem Server `null`.

## Zusammenarbeit

Alle, die über denselben Server dieselbe `workspaceId` öffnen, teilen einen Yjs-Arbeitsbereich: Kanäle,
Nachrichten, Reaktionen, Anheftungen und Dateien synchronisieren sich live, die Präsenz zeigt, wer online ist und
tippt, und Anrufe laufen Peer-to-Peer über WebRTC, mit Signalisierung über Ihren Server. Ohne `config` teilt der
lokale Modus den Arbeitsbereich zwischen Tabs eines Browsers. Siehe [Zusammenarbeit](/de/collaboration) und
[Eigenen Server mitbringen](/de/server). OpenTeams ist nicht Microsoft Teams, und es gibt keine Ende-zu-Ende-
Verschlüsselung: Ihr Server kann Chats und Dateien lesen.

Die [React-Demo](/demo-react/){target="_self"} ist `demos/teams/react/src/App.tsx`.

## Präsenz, Voreinstellungen und Assistent

`openteams-react-viewer` exportiert `useTeamsCollaboration`, `useTeamsAssistant`,
`OfficeDefaultsProvider`, `useOfficeDefaults`, `createAssistantBridge` und `useAssistantBridge`.
Ein Provider gibt `theme` und `locale` an jedes `<Teams>` darunter weiter, und eine Prop an `<Teams>` gewinnt:

```tsx
import {
	OfficeDefaultsProvider,
	Teams,
	useTeamsCollaboration,
	type TeamsHandle,
} from 'openteams-react-viewer';

const teams = useRef<TeamsHandle>(null);
const presence = useTeamsCollaboration(teams); // presence.status, presence.peers

<OfficeDefaultsProvider theme="dark" locale="de">
	<Teams ref={teams} workspaceId="acme" userName="Ada" />
</OfficeDefaultsProvider>;
```

Siehe [Zusammenarbeit, Voreinstellungen und Assistent](/de/host-features) für die Regeln und den Assistenten.
