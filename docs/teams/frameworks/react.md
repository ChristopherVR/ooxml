# React

`openteams-react-viewer` (peer: `react` 18 or later) gives you the full UI as `<Teams />`, its
imperative handle on a `ref`, state hooks that follow the mounted workspace, the raw client as
hooks and the [building blocks](/building-blocks).

```bash
npm install openteams-react-viewer react
```

## The component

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

Props are applied after every render and only changed values reach the element. `<teams-app>`
fills its container, so give the container a height.

### Props

| Prop          | Type                                                  | Notes                                                                           |
| ------------- | ----------------------------------------------------- | ------------------------------------------------------------------------------- |
| `workspaceId` | `string`                                              | The shared room. Default `demo`.                                                |
| `userName`    | `string`                                              | Display name.                                                                   |
| `userId`      | `string`                                              | Stable id; by default one remembered in this browser.                           |
| `locale`      | `string`                                              | `de`, `es`, `fr`, `zh-CN`, `ja`, `ko`; empty or unknown means English.          |
| `config`      | `TeamsServerConfig \| null`                           | Server settings; `null` clears them, leaving it out keeps the app's choice.     |
| `uploadFile`  | `(file, { workspaceId, signal }) => Promise<{ url }>` | Where attachments go.                                                           |
| `openers`     | `{ docx?, xlsx?, pptx?, vsdx?, other? }`              | Open a file kind yourself.                                                      |
| `embeds`      | `{ docx?, xlsx?, pptx?, vsdx?, other? }`              | Viewer page URLs for the preview pane.                                          |
| `className`   | `string`                                              | Classes of the `<teams-app>` element (its host `<div>` is `display: contents`). |

### Events

| Prop             | Called with               | When                                                                        |
| ---------------- | ------------------------- | --------------------------------------------------------------------------- |
| `onReady`        | `({ user })`              | A client started and knows the user.                                        |
| `onOpenFile`     | `(detail, event)`         | An attachment was opened; `event.preventDefault()` takes over.              |
| `onConfigChange` | `({ config })`            | New server settings were saved in the app.                                  |
| `onClientChange` | `({ client })`            | A client started or stopped (`null`).                                       |
| `onStatusChange` | `({ status, mode })`      | The connection status changed.                                              |
| `onError`        | `({ kind, error })`       | A client could not start (`start`) or its connection failed (`connection`). |
| `onSignedIn`     | `({ userId, expiresAt })` | Someone signed in (servers with accounts).                                  |
| `onSignedOut`    | `({ userId })`            | The person signed out.                                                      |
| `onSessionEnded` | `({ userId })`            | The server ended the session.                                               |

The full contract is on [How the bindings work](/bindings).

## The handle

The `ref` is a `TeamsHandle`:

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

Members: `element`, `client`, `getState()`, `subscribe(listener)`, `connect()`, `disconnect()`,
`selectChannel(id)`, `send(input)`, `startCall(channelId?)`, `leaveCall()`,
`previewContent(detail)` and `focus()`. Before mount, `client` is `null`, `getState()` returns
`undefined`, `disconnect`, `leaveCall` and `focus` do nothing, `send` rejects and the rest throw
`Teams is not mounted`.

Earlier versions put the `<teams-app>` element itself on the `ref`; it is `ref.current.element`
now, and `client` and `previewContent` are on the handle as before.

## State that follows the UI

`useTeamsState(ref)` re-renders with the state of the workspace on screen, including after the
element starts a new client (another server, a sign-in). It reads the shared state store the
handle carries (`useSyncExternalStore`), so it is `null` before mount and after unmount:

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

Call it in the component that renders `<Teams ref>`. It also takes a client or any state source
(`getState` and `subscribe`).

## Your own UI: the raw hooks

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

`useTeams` is `useTeamsClient` plus `useTeamsState` (`useSyncExternalStore`). The client is
recreated when the workspace, user or server change and destroyed on unmount; pass `null` to hold
off connecting. The actions are listed under [the raw client](/api#the-raw-client).

## Building blocks

```tsx
const teams = useRef<TeamsHandle>(null);
const blocks = useTeamsBuildingBlocks(teams);

<TeamsBlock blocks={blocks} kind="channels" />
<div ref={blocks.ref('composer')} />
```

`useTeamsBuildingBlocks(source, options)` takes the `ref`, a handle or a client, and returns
`{ blocks, ref, client, state }`. See [Building blocks](/building-blocks).

## Cleanup

Unmounting `<Teams>` removes the element, which destroys its client, closes the connections and
leaves any call. `useTeamsClient` destroys its client on unmount, and building blocks stop
following their source. Under StrictMode the mount runs twice in development; that is expected.
Call `disconnect()` to go offline without unmounting.

## Server rendering

On the server `<Teams>` renders an empty host `<div>`; the element is created in the browser after
hydration. The hooks return `null` on the server.

## Collaboration

Everyone who opens the same `workspaceId` against the same server shares one Yjs workspace:
channels, messages, reactions, pins and files sync live, presence shows who is online and typing,
and calls are peer-to-peer WebRTC with signaling through your server. Without `config`, local mode
shares the workspace between tabs of one browser. See [Collaboration](/collaboration) and
[Bring your own server](/server). OpenTeams is not Microsoft Teams, and there is no end-to-end
encryption: your server can read chat and files.

The [React demo](/demo-react/){target="_self"} is `demos/teams/react/src/App.tsx`.

## Presence, defaults and the assistant

`openteams-react-viewer` exports `useTeamsCollaboration`, `useTeamsAssistant`,
`OfficeDefaultsProvider`, `useOfficeDefaults`, `createAssistantBridge` and `useAssistantBridge`.
A provider gives `theme` and `locale` to every `<Teams>` below it, and a prop on `<Teams>` wins:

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

See [Collaboration, defaults and the assistant](/host-features) for the rules and the assistant.
