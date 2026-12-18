# Vue 3

`openteams-vue-viewer` (peer: `vue` 3.4 or later) gives you the full UI as `<Teams>`, its
imperative handle on the template ref, a state composable that follows the mounted workspace, the
raw client as a composable and the [building blocks](/building-blocks).

```bash
npm install openteams-vue-viewer vue
```

## The component

```vue
<script setup lang="ts">
import { Teams } from 'openteams-vue-viewer';

const config = {
	mode: 'server' as const,
	syncUrl: 'wss://teams.example.com/sync',
	signalingUrl: 'wss://teams.example.com/signal',
	iceServers: [{ urls: 'stun:stun.example.com:3478' }],
};
</script>

<template>
	<div style="height: 100vh">
		<Teams
			workspace-id="acme"
			user-name="Ada"
			:config="config"
			@error="({ kind, error }) => console.warn(kind, error.message)"
			@open-file="(detail, event) => console.log(detail.url)"
		/>
	</div>
</template>
```

### Props

`workspaceId`, `userName`, `userId`, `locale`, `config` (`null` clears the server settings; leave
it out to keep the app's choice), `uploadFile`, `openers` and `embeds`; see
[the props table](/bindings#props). A `class` falls through and is mirrored onto the `<teams-app>`
element (its host `<div>` is `display: contents`).

### Events

| Emit            | Arguments               | When                                                                        |
| --------------- | ----------------------- | --------------------------------------------------------------------------- |
| `ready`         | `{ user }`              | A client started and knows the user.                                        |
| `open-file`     | `(detail, event)`       | An attachment was opened; `event.preventDefault()` takes over.              |
| `config-change` | `{ config }`            | New server settings were saved in the app.                                  |
| `client-change` | `{ client }`            | A client started or stopped (`null`).                                       |
| `status-change` | `{ status, mode }`      | The connection status changed.                                              |
| `error`         | `{ kind, error }`       | A client could not start (`start`) or its connection failed (`connection`). |
| `signed-in`     | `{ userId, expiresAt }` | Someone signed in (servers with accounts).                                  |
| `signed-out`    | `{ userId }`            | The person signed out.                                                      |
| `session-ended` | `{ userId }`            | The server ended the session.                                               |

## The handle

The template ref is a `TeamsHandle`:

```vue
<script setup lang="ts">
import { ref } from 'vue';
import { Teams, type TeamsHandle } from 'openteams-vue-viewer';

const teams = ref<TeamsHandle>();
</script>

<template>
	<button @click="teams?.startCall()">Call</button>
	<button @click="teams?.send({ text: 'On my way' })">Post</button>
	<Teams ref="teams" workspace-id="acme" user-name="Ada" />
</template>
```

Members: `element`, `client`, `getState()`, `subscribe(listener)`, `connect()`, `disconnect()`,
`selectChannel(id)`, `send(input)`, `startCall(channelId?)`, `leaveCall()`,
`previewContent(detail)` and `focus()`. Before mount `element` reads `undefined` (templates read
refs early), `client` is `null`, `send` rejects and the calls that need the element throw
`Teams is not mounted`. `element` was the only member before; it still works.

## State that follows the UI

```ts
import { computed, ref } from 'vue';
import { useTeamsState, type TeamsHandle } from 'openteams-vue-viewer';

const teams = ref<TeamsHandle>();
const state = useTeamsState(teams); // ShallowRef<TeamsState | null>
const unread = computed(() => state.value?.channels.reduce((n, c) => n + c.unread, 0) ?? 0);
```

`useTeamsState` takes the template ref, a client or any state source (a value, ref or getter). With
the template ref it reads the shared state store the handle carries: it follows every client the
element starts, is `null` before mount and after unmount, and stops with the scope.

## Your own UI: the raw composable

```ts
import { useTeams } from 'openteams-vue-viewer';

const { client, state } = useTeams(() => ({ workspaceId: 'acme', user, config }));
// state.value?.channels, client.value?.send({ text: 'hi' })
```

`options` may be a value, a ref or a getter; the client is recreated when it changes and destroyed
with the scope. `client` and `state` are shallow refs.

## Building blocks

```vue
<script setup lang="ts">
const teams = ref<TeamsHandle>();
const blocks = useTeamsBuildingBlocks(teams);
</script>

<template>
	<TeamsBlock :blocks="blocks" kind="channels" />
	<div :ref="blocks.ref('composer')" />
	<Teams ref="teams" workspace-id="acme" user-name="Ada" />
</template>
```

See [Building blocks](/building-blocks).

## Cleanup

Unmounting `<Teams>` removes the element, which destroys its client, closes the connections and
leaves any call. `useTeams`, `useTeamsState` and `useTeamsBuildingBlocks` clean up with their
effect scope. Call `disconnect()` to go offline without unmounting.

## Collaboration

Everyone who opens the same `workspaceId` against the same server shares one Yjs workspace:
channels, messages, reactions, pins and files sync live, presence shows who is online and typing,
and calls are peer-to-peer WebRTC with signaling through your server. Without `config`, local mode
shares the workspace between tabs of one browser. See [Collaboration](/collaboration) and
[Bring your own server](/server). There is no end-to-end encryption: your server can read chat
and files.

The [Vue demo](/demo-vue/){target="_self"} is `demos/teams/vue`.

## Presence, defaults and the assistant

`openteams-vue-viewer` exports `useTeamsCollaboration` (a `ComputedRef`), `useTeamsAssistant`,
`OfficeDefaultsProvider`, `provideOfficeDefaults`, `useOfficeDefaults`, `createAssistantBridge` and
`useAssistantBridge`. A provider gives `theme` and `locale` to every `<Teams>` below it, and a prop
on `<Teams>` wins:

```ts
import { ref } from 'vue';
import {
	provideOfficeDefaults,
	useTeamsCollaboration,
	type TeamsHandle,
} from 'openteams-vue-viewer';

const theme = ref<'light' | 'dark' | 'auto'>('dark');
provideOfficeDefaults(() => ({ theme: theme.value, locale: 'de' })); // in the parent's setup
const teams = ref<TeamsHandle | null>(null); // <Teams ref="teams" ... />
const presence = useTeamsCollaboration(teams); // presence.value.status
```

See [Collaboration, defaults and the assistant](/host-features) for the rules and the assistant.
