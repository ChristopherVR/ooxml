# Vanilla JavaScript

`openteams-vanilla-viewer` needs no framework. It exports `mountTeams`, the `<teams-app>` element
(`TeamsApp`, registered by `defineTeamsApp()`), the raw `createTeams`, `createTeamsBlocks` for the
[building blocks](/building-blocks) and `teamsStateSource`.

```bash
npm install openteams-vanilla-viewer
```

## Mount it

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

teams.update({ ...props, userName: 'Ada Lovelace' }); // only changed values are applied
teams.destroy();
```

`update` replaces the props, handlers included, so pass every handler again. Props and events are
listed on [How the bindings work](/bindings): `onReady`, `onOpenFile(detail, event)`,
`onConfigChange`, `onClientChange`, `onStatusChange`, `onError`, `onSignedIn`, `onSignedOut` and
`onSessionEnded`. `className` goes on the `<teams-app>` element.

## The handle

What `mountTeams` returns is the `TeamsHandle` plus `state`, `update` and `destroy`:

```ts
teams.element; // <teams-app>
teams.client; // the live core client, or null
teams.getState(); // the state on screen
const stop = teams.subscribe(() => render(teams.getState())); // follows client restarts
// The shared state store every framework hook reads; null after destroy():
const off = teams.state.subscribe(() => render(teams.state.getSnapshot()));
teams.selectChannel(channelId);
await teams.send({ text: 'On my way' });
teams.startCall();
teams.leaveCall();
teams.disconnect(); // offline until connect()
teams.connect();
teams.focus();
```

## Plain markup

```ts
import { defineTeamsApp, teamsStateSource } from 'openteams-vanilla-viewer';

defineTeamsApp();
const app = document.querySelector('teams-app')!;
app.config = { mode: 'local', iceServers: [] };
app.addEventListener('teams-open-file', (event) => console.log(event.detail.url));
app.addEventListener('teams-error', (event) => console.warn(event.detail.error));
const state = teamsStateSource(app); // getState() and subscribe()
```

See the [element API](/api) for every attribute, property, method and event, and
[Web component](/frameworks/web-component) for markup-only pages.

## The raw client

```ts
import { createTeams } from 'openteams-vanilla-viewer';

const teams = createTeams({ workspaceId: 'acme', user: { id: 'u1', name: 'Ada' }, config });
const stop = teams.subscribe(() => render(teams.getState()));
teams.send({ text: 'hello' });
// later: stop(); teams.destroy();
```

## Building blocks

```ts
import { createTeamsBlocks } from 'openteams-vanilla-viewer';

const blocks = createTeamsBlocks(teams); // a mounted handle or a raw client
blocks.mount('channels', document.querySelector<HTMLElement>('#channels')!);
blocks.mount('composer', document.querySelector<HTMLElement>('#composer')!);
// later: blocks.destroy();
```

## Cleanup

`destroy()` stops listening, disposes `state` and removes the element, which destroys its client, closes the
connections and leaves any call. A raw client needs `destroy()` of its own; building blocks need
`blocks.destroy()`.

## Collaboration

Everyone who opens the same `workspaceId` against the same server shares one Yjs workspace:
channels, messages, reactions, pins and files sync live, presence shows who is online and typing,
and calls are peer-to-peer WebRTC with signaling through your server. Without `config`, local mode
shares the workspace between tabs of one browser. See [Collaboration](/collaboration) and
[Bring your own server](/server). There is no end-to-end encryption.

The [vanilla demo](/demo/){target="_self"} is `demos/teams/vanilla` at the repository root: one
`<teams-app>` mounted with `mountTeams` and a few lines of setup.

## Presence, defaults and the assistant

`openteams-vanilla-viewer` exports `createTeamsCollaboration`, `createTeamsAssistant`, the
`OfficeDefaults` type and `createAssistantBridge`. Both `createTeams...` functions take what
`mountTeams` returns, a `<teams-app>` element or a client. There is no provider: spread one
defaults object into each mount.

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

See [Collaboration, defaults and the assistant](/host-features) for the rules and the assistant.
