# Building blocks

The full workspace is one element, `<teams-app>`. When you want only some of it inside your own
layout, place its standalone pieces on their own. Each block is the same `office-ui-*` element the
app uses, wired to the client exactly as the app wires it, so nothing is re-implemented in your
framework and the look, keyboard handling and translations match the app.

| Block           | Element                   | Shows                                                             | Acts                                                                                                 |
| --------------- | ------------------------- | ----------------------------------------------------------------- | ---------------------------------------------------------------------------------------------------- |
| `channels`      | `office-ui-channel-list`  | Channels with unread counts and the selected one.                 | Select a channel; New channel (by default asks for a name and creates it).                           |
| `messages`      | `office-ui-chat-list`     | Posts of the selected channel, reply counts, pins, meeting cards. | React, pin, unpin, reply, edit, open a thread, delete (confirmed), open attachments, join a meeting. |
| `composer`      | `office-ui-chat-composer` | The message box with the draft, who is typing and @ mentions.     | Send, keep the draft, cancel a reply or edit.                                                        |
| `prejoin`       | `office-ui-prejoin`       | The pre-join screen while a call is being opened.                 | Turn camera and microphone on or off, join, cancel.                                                  |
| `call-controls` | `office-ui-call-controls` | The call bar during a call.                                       | Microphone, camera, screen sharing, raise hand, leave; Chat and People call your handler.            |
| `call`          | `office-ui-call-grid`     | The participants' video tiles during a call.                      | (display only)                                                                                       |

A block renders nothing until its source has a client, and the call blocks render nothing outside
a call (`prejoin` only before joining, the other two only after).

## The source

The blocks read from a **source**:

- a core client (`createTeams`, or the raw hook of your binding): the blocks are your whole UI;
- the handle of a mounted Teams binding (see [How the bindings work](/bindings#the-handle)): the
  blocks follow the app on screen, across every client it starts. Selecting a channel in a block
  opens it in the app too.

Hosts can be handed in before the source exists (a framework ref often runs before a sibling
`<Teams>` has mounted); they fill in once the source is set.

## Options

| Option            | Type                                  | Default                                                  |
| ----------------- | ------------------------------------- | -------------------------------------------------------- |
| `locale`          | `string`                              | English. Same tags as the `locale` prop.                 |
| `onOpenFile`      | `(detail: OpenFileDetail) => void`    | Opens the attachment's link in a new tab.                |
| `onCreateChannel` | `() => void`                          | Asks for a name in a dialog and creates the channel.     |
| `onCallPanel`     | `(panel: 'chat' \| 'people') => void` | Nothing: the Chat and People panels of a call are yours. |
| `onDeleteMessage` | `(messageId: string) => void`         | Confirms in a dialog, then deletes.                      |

## React

```tsx
import { useRef } from 'react';
import {
	Teams,
	TeamsBlock,
	useTeamsBuildingBlocks,
	type TeamsHandle,
} from 'openteams-react-viewer';

export function Layout() {
	const teams = useRef<TeamsHandle>(null);
	const blocks = useTeamsBuildingBlocks(teams, { locale: 'de' });
	return (
		<div className="layout">
			<TeamsBlock blocks={blocks} kind="channels" className="sidebar" />
			<Teams ref={teams} workspaceId="acme" userName="Ada" config={config} />
		</div>
	);
}
```

`useTeamsBuildingBlocks(source, options)` takes a client, a handle or a `ref`, and returns
`{ blocks, ref, client, state }`. Use `<TeamsBlock blocks kind className />`, or
`ref={blocks.ref('composer')}` on an element of your own. Call it in the component that renders
`<Teams ref>`.

## Vue

```vue
<script setup lang="ts">
import { ref } from 'vue';
import { Teams, TeamsBlock, useTeamsBuildingBlocks, type TeamsHandle } from 'openteams-vue-viewer';

const teams = ref<TeamsHandle>();
const blocks = useTeamsBuildingBlocks(teams, { locale: 'de' });
</script>

<template>
	<TeamsBlock :blocks="blocks" kind="channels" class="sidebar" />
	<Teams ref="teams" workspace-id="acme" user-name="Ada" :config="config" />
</template>
```

The source and the options may be values, refs or getters. The result has `blocks`, `ref`, `state`
(a shallow ref) and `client()`.

## Solid

```tsx
import { createSignal } from 'solid-js';
import {
	Teams,
	TeamsBlock,
	createTeamsBuildingBlocks,
	type TeamsHandle,
} from 'openteams-solid-viewer';

export function Layout() {
	const [teams, setTeams] = createSignal<TeamsHandle>();
	const blocks = createTeamsBuildingBlocks(teams);
	return (
		<>
			{TeamsBlock({ blocks, kind: 'channels', class: 'sidebar' })}
			<Teams ref={setTeams} workspaceId="acme" userName="Ada" config={config} />
		</>
	);
}
```

`createTeamsBuildingBlocks(source, options?)` takes accessors and returns
`{ blocks, ref, state, client }`; `ref={blocks.ref('composer')}` works on your own elements.

## Svelte

```svelte
<script lang="ts">
	import { onDestroy } from 'svelte';
	import Teams from 'openteams-svelte-viewer';
	import {
		teamsBlock,
		teamsBuildingBlocks,
		type TeamsHandle,
	} from 'openteams-svelte-viewer/runtime';

	let handle: TeamsHandle | undefined = $state();
	const blocks = teamsBuildingBlocks();
	$effect(() => blocks.setSource(handle ?? null));
	onDestroy(() => blocks.destroy());
</script>

<div class="sidebar" use:teamsBlock={{ blocks, kind: 'channels' }}></div>
<Teams bind:handle workspaceId="acme" userName="Ada" {config} />
```

## Angular

```ts
import { Component, ViewChild, type AfterViewInit, type OnDestroy } from '@angular/core';
import {
	TeamsBlockDirective,
	TeamsWorkspaceComponent,
	createTeamsBuildingBlocks,
} from 'openteams-angular-viewer';

@Component({
	standalone: true,
	imports: [TeamsWorkspaceComponent, TeamsBlockDirective],
	template: `
		<div class="sidebar" teamsBlock="channels" [teamsBlocks]="blocks"></div>
		<teams-workspace workspaceId="acme" userName="Ada" [config]="config" />
	`,
})
export class Layout implements AfterViewInit, OnDestroy {
	@ViewChild(TeamsWorkspaceComponent) teams!: TeamsWorkspaceComponent;
	readonly blocks = createTeamsBuildingBlocks();
	ngAfterViewInit() {
		this.blocks.setSource(this.teams);
	}
	ngOnDestroy() {
		this.blocks.destroy();
	}
}
```

## Vanilla JavaScript

```ts
import { createTeams, createTeamsBlocks } from 'openteams-vanilla-viewer';

const client = createTeams({ workspaceId: 'acme', user: { id: 'u1', name: 'Ada' }, config });
const blocks = createTeamsBlocks(client, { locale: 'fr' });
const stopChannels = blocks.mount('channels', document.querySelector<HTMLElement>('#channels')!);
blocks.mount('messages', document.querySelector<HTMLElement>('#messages')!);
blocks.mount('composer', document.querySelector<HTMLElement>('#composer')!);

// later
stopChannels(); // one block
blocks.destroy(); // all of them
client.destroy();
```

`createTeamsBlocks(source, options)` returns `mount(kind, host)`, `ref(kind)` (a stable callback
taking a host or `null`), `setSource(source)`, `update(options)` and `destroy()`. What
`mountTeams` returns is a source too.

## What the blocks do not cover

The blocks are the pieces that stand on their own. The thread pane, files, channel tabs, chats,
the calendar, activity, settings, sign-in and the content preview live only in the full
`<teams-app>`; mount it (it can sit beside your blocks) when you need them. The Chat and People
panels of a call are yours to show (`onCallPanel`). Deleting a message asks for confirmation in a
dialog of its own unless you pass `onDeleteMessage`.
