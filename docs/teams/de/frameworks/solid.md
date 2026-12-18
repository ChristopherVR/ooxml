# Solid

`openteams-solid-viewer` (Peer: `solid-js` 1.9) stellt Ihnen die vollständige Oberfläche als `Teams` bereit, ihr Handle
über eine `ref`-Callback-Funktion, ein State-Signal, das dem eingebundenen Arbeitsbereich folgt, den rohen Client als
Signale sowie die [Bausteine](/de/building-blocks).

```bash
npm install openteams-solid-viewer solid-js
```

## Die Komponente {#the-component}

`Teams(props)` ist eine einfache Funktion, daher braucht das Paket keinen JSX-Transform; verwenden Sie es als `<Teams />`
oder `{Teams(props)}`:

```tsx
import type { TeamsServerConfig } from 'ooxml-core/teams';
import { Teams } from 'openteams-solid-viewer';

export function Workspace(props: { config: TeamsServerConfig }) {
	return (
		<div style={{ height: '100%' }}>
			<Teams
				workspaceId="acme"
				userName="Ada"
				config={props.config}
				onError={({ kind, error }) => console.warn(kind, error.message)}
				onOpenFile={(detail) => console.log(detail.url)}
			/>
		</div>
	);
}
```

Props werden reaktiv erneut angewendet (mit `{Teams(...)}` verwenden Sie Getter für reaktive Werte), und Handler
werden gelesen, wenn das Ereignis auftritt. `class` (oder `className`) gehört auf das Element `<teams-app>`; sein
Host-`<div>` ist `display: contents`.

Props: `workspaceId`, `userName`, `userId`, `locale`, `config`, `uploadFile`, `openers`, `embeds`
([Tabelle](/de/bindings#props)). Ereignisse: `onReady`, `onOpenFile(detail, event)`, `onConfigChange`,
`onClientChange`, `onStatusChange`, `onError`, `onSignedIn`, `onSignedOut`, `onSessionEnded`
([Details](/de/bindings#ereignisse)).

## Das Handle {#the-handle}

Die `ref`-Callback-Funktion erhält ein `TeamsHandle`, sobald eingebunden:

```tsx
import { createSignal } from 'solid-js';
import { Teams, type TeamsHandle } from 'openteams-solid-viewer';

const [teams, setTeams] = createSignal<TeamsHandle>();

<>
	<button onClick={() => teams()?.startCall()}>Call</button>
	<Teams ref={setTeams} workspaceId="acme" userName="Ada" />
</>;
```

Die Member sind: `element`, `client`, `getState()`, `subscribe(listener)`, `connect()`, `disconnect()`,
`selectChannel(id)`, `send(input)`, `startCall(channelId?)`, `leaveCall()`,
`previewContent(detail)` und `focus()`. Frühere Versionen gaben das Element `<teams-app>` aus
`Teams()` zurück; jetzt ist es das Host-`<div>`, und das Element ist `handle.element`.

## Zustand, der der Oberfläche folgt {#state-that-follows-the-ui}

```tsx
import { createTeamsState } from 'openteams-solid-viewer';

const state = createTeamsState(teams); // Accessor<TeamsState | null>
// state()?.channels
```

`createTeamsState(source)` nimmt einen Accessor auf ein Handle, einen Client oder eine beliebige Zustandsquelle
entgegen. Ein Handle wird über den gemeinsamen State-Store gelesen, den es mitführt: Es folgt jedem Client, den das
Element startet, und ist vor dem Einbinden und nach dem Ausbinden `null`. Es abonniert erneut, wenn sich der
Accessor ändert.

## Eigene Oberfläche: das rohe Primitiv {#your-own-ui-the-raw-primitive}

```tsx
import { createTeamsClient } from 'openteams-solid-viewer';

const { client, state } = createTeamsClient(() => ({ workspaceId: 'acme', user, config }));
// state()?.channels, client()?.send({ text: 'hi' })
```

Der Client wird neu erzeugt, wenn sich `options()` ändert, und zusammen mit seinem Besitzer zerstört.

## Bausteine

```tsx
const blocks = createTeamsBuildingBlocks(teams);

{
	TeamsBlock({ blocks, kind: 'channels' });
}
<div ref={blocks.ref('composer')} />;
```

Siehe [Bausteine](/de/building-blocks).

## Aufräumen und serverseitiges Rendern {#cleanup-and-server-rendering}

Das Entsorgen des Besitzers entfernt das Element, das seinen Client zerstört, die Verbindungen schließt und jeden
Anruf verlässt; die Primitive räumen mit ihrem Besitzer auf. Auf dem Server rendert `Teams` den leeren Host, den der
Browser beim Hydrieren übernimmt.

## Zusammenarbeit

Alle, die über denselben Server dieselbe `workspaceId` öffnen, teilen einen Yjs-Arbeitsbereich: Kanäle,
Nachrichten, Reaktionen, Anheftungen und Dateien synchronisieren sich live, die Präsenz zeigt, wer online ist und
tippt, und Anrufe laufen Peer-to-Peer über WebRTC, mit Signalisierung über Ihren Server. Ohne `config` teilt der
lokale Modus den Arbeitsbereich zwischen Tabs eines Browsers. Siehe [Zusammenarbeit](/de/collaboration) und
[Eigenen Server mitbringen](/de/server). Es gibt keine Ende-zu-Ende-Verschlüsselung.

Die [Solid-Demo](/demo-solid/){target="_self"} ist `demos/teams/solid`.

## Präsenz, Voreinstellungen und Assistent

`openteams-solid-viewer` exportiert `createTeamsCollaboration`, `createTeamsAssistant`,
`OfficeDefaultsProvider`, `useOfficeDefaults`, `createAssistantBridge` und
`createAssistantBridgeState`. Ein Provider gibt `theme` und `locale` an jedes `Teams` darunter weiter, und
eine Prop an `Teams` gewinnt:

```tsx
import { createSignal } from 'solid-js';
import {
	createTeamsCollaboration,
	OfficeDefaultsProvider,
	Teams,
	type TeamsHandle,
} from 'openteams-solid-viewer';

const [teams, setTeams] = createSignal<TeamsHandle>();
const presence = createTeamsCollaboration(teams); // presence().status

<OfficeDefaultsProvider theme="dark" locale="de">
	<Teams ref={setTeams} workspaceId="acme" userName="Ada" />
</OfficeDefaultsProvider>;
```

Siehe [Zusammenarbeit, Voreinstellungen und Assistent](/de/host-features) für die Regeln und den Assistenten.
