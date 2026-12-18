# Solid

`openteams-solid-viewer` (peer: `solid-js` 1.9) gives you the full UI as `Teams`, its handle
through a `ref` callback, a state signal that follows the mounted workspace, the raw client as
signals and the [building blocks](/building-blocks).

```bash
npm install openteams-solid-viewer solid-js
```

## The component

`Teams(props)` is a plain function, so the package needs no JSX transform; use it as `<Teams />`
or `{Teams(props)}`:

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

Props are re-applied reactively (with `{Teams(...)}` use getters for reactive values) and
handlers are read when the event fires. `class` (or `className`) goes on the `<teams-app>`
element; its host `<div>` is `display: contents`.

Props: `workspaceId`, `userName`, `userId`, `locale`, `config`, `uploadFile`, `openers`, `embeds`
([table](/bindings#props)). Events: `onReady`, `onOpenFile(detail, event)`, `onConfigChange`,
`onClientChange`, `onStatusChange`, `onError`, `onSignedIn`, `onSignedOut`, `onSessionEnded`
([details](/bindings#events)).

## The handle

The `ref` callback receives a `TeamsHandle` once mounted:

```tsx
import { createSignal } from 'solid-js';
import { Teams, type TeamsHandle } from 'openteams-solid-viewer';

const [teams, setTeams] = createSignal<TeamsHandle>();

<>
	<button onClick={() => teams()?.startCall()}>Call</button>
	<Teams ref={setTeams} workspaceId="acme" userName="Ada" />
</>;
```

Members: `element`, `client`, `getState()`, `subscribe(listener)`, `connect()`, `disconnect()`,
`selectChannel(id)`, `send(input)`, `startCall(channelId?)`, `leaveCall()`,
`previewContent(detail)` and `focus()`. Earlier versions returned the `<teams-app>` element from
`Teams()`; it is now the host `<div>`, and the element is `handle.element`.

## State that follows the UI

```tsx
import { createTeamsState } from 'openteams-solid-viewer';

const state = createTeamsState(teams); // Accessor<TeamsState | null>
// state()?.channels
```

`createTeamsState(source)` takes an accessor of a handle, a client or any state source. A handle is
read through the shared state store it carries: it follows every client the element starts and is
`null` before mount and after unmount. It re-subscribes when the accessor changes.

## Your own UI: the raw primitive

```tsx
import { createTeamsClient } from 'openteams-solid-viewer';

const { client, state } = createTeamsClient(() => ({ workspaceId: 'acme', user, config }));
// state()?.channels, client()?.send({ text: 'hi' })
```

The client is recreated when `options()` changes and destroyed with the owner.

## Building blocks

```tsx
const blocks = createTeamsBuildingBlocks(teams);

{
	TeamsBlock({ blocks, kind: 'channels' });
}
<div ref={blocks.ref('composer')} />;
```

See [Building blocks](/building-blocks).

## Cleanup and server rendering

Disposing the owner removes the element, which destroys its client, closes the connections and
leaves any call; the primitives clean up with their owner. On the server `Teams` renders the empty
host, which the browser claims while hydrating.

## Collaboration

Everyone who opens the same `workspaceId` against the same server shares one Yjs workspace:
channels, messages, reactions, pins and files sync live, presence shows who is online and typing,
and calls are peer-to-peer WebRTC with signaling through your server. Without `config`, local mode
shares the workspace between tabs of one browser. See [Collaboration](/collaboration) and
[Bring your own server](/server). There is no end-to-end encryption.

The [Solid demo](/demo-solid/){target="_self"} is `demos/teams/solid`.

## Presence, defaults and the assistant

`openteams-solid-viewer` exports `createTeamsCollaboration`, `createTeamsAssistant`,
`OfficeDefaultsProvider`, `useOfficeDefaults`, `createAssistantBridge` and
`createAssistantBridgeState`. A provider gives `theme` and `locale` to every `Teams` below it, and
a prop on `Teams` wins:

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

See [Collaboration, defaults and the assistant](/host-features) for the rules and the assistant.
