# Svelte

`openteams-svelte-viewer` (peer: `svelte` 5) ships `Teams.svelte` as source (the default export)
next to a bundled runtime, `openteams-svelte-viewer/runtime`, that holds the state and
building-block helpers and the raw store.

```bash
npm install openteams-svelte-viewer svelte
```

## The component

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
([table](/bindings#props)). `class` (or `className`) goes on the `<teams-app>` element; its host
`<div>` is `display: contents`.

Callbacks take the Svelte spelling or the shared one: `onready` or `onReady`, `onopenfile` or
`onOpenFile` (`(detail, event)`), `onconfigchange`, `onclientchange`, `onstatuschange`, `onerror`,
`onsignedin`, `onsignedout` and `onsessionended` ([details](/bindings#events)).

## The handle

`bind:handle` gives the `TeamsHandle` once mounted (and `undefined` after unmount):

```svelte
<script lang="ts">
	import Teams from 'openteams-svelte-viewer';
	import type { TeamsHandle } from 'openteams-svelte-viewer/runtime';

	let handle: TeamsHandle | undefined = $state();
</script>

<button onclick={() => handle?.startCall()}>Call</button>
<Teams bind:handle workspaceId="acme" userName="Ada" />
```

`bind:this` works too: the component exports `getHandle()`, `getStateStore()`, `getClient()`,
`getElement()`, `getState()`, `subscribe()`, `connect()`, `disconnect()`, `selectChannel()`, `send()`,
`startCall()`, `leaveCall()`, `previewContent()` and `focus()`.

## State that follows the UI

`bind:state` gives the state of the workspace on screen as a plain value that runes track: it
follows every client the element starts and is `null` before mount, while no client runs and after
unmount.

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

Outside the component, `teamsState(source)` is a Svelte store over a handle (its shared state
store), a client or any state source. Use `$store` in markup, or `fromStore` with runes:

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

With `bind:this`, `getStateStore()` returns the same store for that component.

## Your own UI: the raw store

```svelte
<script>
	import { teamsStore } from 'openteams-svelte-viewer/runtime';

	const teams = teamsStore({ workspaceId: 'acme', user: { id: 'u1', name: 'Ada' }, config });
</script>

{#each $teams?.channels ?? [] as channel}
	<button onclick={() => teams.client()?.select(channel.id)}># {channel.name}</button>
{/each}
```

The client lives as long as the store has subscribers; its actions are on `teams.client()`.

## Building blocks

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

See [Building blocks](/building-blocks).

## Cleanup

Destroying the component removes the element, which destroys its client, closes the connections
and leaves any call. A `teamsStore` client is destroyed when its last subscriber leaves; call
`destroy()` on building blocks in `onDestroy`. Call `disconnect()` to go offline without
unmounting.

## Collaboration

Everyone who opens the same `workspaceId` against the same server shares one Yjs workspace:
channels, messages, reactions, pins and files sync live, presence shows who is online and typing,
and calls are peer-to-peer WebRTC with signaling through your server. Without `config`, local mode
shares the workspace between tabs of one browser. See [Collaboration](/collaboration) and
[Bring your own server](/server). There is no end-to-end encryption.

The [Svelte demo](/demo-svelte/){target="_self"} is `demos/teams/svelte`.

## Presence, defaults and the assistant

The hooks and defaults come from the `/runtime` entry, `openteams-svelte-viewer/runtime`: they
work with runes getters. `setOfficeDefaults` gives `theme` and `locale` to every `Teams` below the
calling component, and a prop on `Teams` wins. `setOfficeDefaults` and `getOfficeDefaults` are
the same names in every Svelte product.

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

See [Collaboration, defaults and the assistant](/host-features) for the rules and the assistant.
