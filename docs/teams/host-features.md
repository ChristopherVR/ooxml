# Collaboration, defaults and the assistant

Three features sit beside a `<Teams>` component (or `mountTeams`, or `<teams-app>`). They work on
the same handle as [How the bindings work](/bindings), or on a raw client:

- **Presence**: who is in the workspace and whether the connection is up, read-only.
- **Defaults**: a theme and a locale that a provider gives to every Teams component below it.
- **Assistant**: a bridge that lets your own model list channels, read messages and draft a
  message. A person approves every draft before it is posted.

Each feature is in the framework package, under that framework's own names. The package ships no
chat panel, includes no model provider, and makes no network request for these features. Your
model and your server calls are your own code.

## Presence

`useTeamsCollaboration` (and its equivalents) returns this state. It is read-only and follows the
workspace on screen, including after the element starts a new client:

| Field      | What it holds                                                                                            |
| ---------- | -------------------------------------------------------------------------------------------------------- |
| `active`   | `true` while a client runs, `false` otherwise.                                                           |
| `status`   | The connection status: `disconnected`, `connecting`, `connected` or `error`. `off` while no client runs. |
| `mode`     | `local` (tabs of one browser) or `server`. `undefined` while no client runs.                             |
| `people`   | Everyone in the workspace, this window included.                                                         |
| `peers`    | Everyone except this window.                                                                             |
| `role`     | `moderator` or `member`. `undefined` while no client runs.                                               |
| `readOnly` | `true` when this window can only read the workspace.                                                     |

Teams has no room to join or leave: a workspace is shared by nature. So there are no `join`,
`leave` or `reconnect` commands, and there is no collaboration prop that could win over them. Use
`connect()` and `disconnect()` on the handle to go online and offline. Unmounting the component
removes the presence it showed, and mounting it again for the same `workspaceId` shows presence
again.

::: code-group

```tsx [React]
import { useRef } from 'react';
import { Teams, useTeamsCollaboration, type TeamsHandle } from 'openteams-react-viewer';

const teams = useRef<TeamsHandle>(null);
const presence = useTeamsCollaboration(teams);
// <p>{presence.status}, {presence.peers.length} others</p>
// <Teams ref={teams} workspaceId="acme" userName="Ada" />
```

```ts [Vue]
import { ref } from 'vue';
import { useTeamsCollaboration, type TeamsHandle } from 'openteams-vue-viewer';

const teams = ref<TeamsHandle | null>(null); // the template ref of <Teams ref="teams">
const presence = useTeamsCollaboration(teams); // ComputedRef: presence.value.status
```

```ts [Angular]
import { viewChild } from '@angular/core';
import { injectTeamsCollaboration, TeamsWorkspaceComponent } from 'openteams-angular-viewer';

// In a component's field initialiser (an injection context)
readonly workspace = viewChild(TeamsWorkspaceComponent);
readonly presence = injectTeamsCollaboration(this.workspace); // presence().status
```

```svelte [Svelte]
<script>
	import Teams from 'openteams-svelte-viewer';
	import { useTeamsCollaboration } from 'openteams-svelte-viewer/runtime';

	let handle = $state();
	const presence = useTeamsCollaboration(() => handle);
</script>

<Teams bind:handle workspaceId="acme" userName="Ada" />
<p>{presence.state.status}</p>
```

```tsx [Solid]
import { createSignal } from 'solid-js';
import { Teams, createTeamsCollaboration, type TeamsHandle } from 'openteams-solid-viewer';

const [teams, setTeams] = createSignal<TeamsHandle>();
const presence = createTeamsCollaboration(teams); // presence().status
// <Teams ref={setTeams} workspaceId="acme" userName="Ada" />
```

```ts [Vanilla]
import { createTeamsCollaboration, mountTeams } from 'openteams-vanilla-viewer';

const mounted = mountTeams(container, { workspaceId: 'acme', userName: 'Ada' });
const presence = createTeamsCollaboration(mounted);
const stop = presence.subscribe(() => render(presence.getSnapshot()));
// Call stop() when you no longer show it.
```

:::

## Theme and locale defaults

A provider gives `theme` and `locale` to every Teams component below it. The same provider also
serves Word, Excel and Visio components, which read the same two values (and colours, which Teams
ignores).

Where each value comes from, first match wins:

1. A prop on the component (`theme`, `locale`). It wins over everything else.
2. The nearest provider that sets the value.
3. For `theme`, the theme the person saved in the settings dialog. For `locale`, English.

The `theme` values are:

- `light` or `dark`: the element shows that theme.
- `auto`: the element follows the page. The tokens then follow the system colour scheme, or the
  `data-office-theme` attribute of the page (see [Theming](/theming)).
- `undefined` (or a provider that leaves it out): the theme the person saved applies again.

While the host sets `theme`, a choice in the settings dialog still shows and is saved. The host's
value wins again when the host sets a different one. A re-render with the same value keeps the
person's choice. Changing the value updates the mounted element in place: it is not remounted and
its connection is kept.

Providers nest. A nested provider inherits what it leaves out, and an explicit prop on a component
always wins. Teams has no colour option, so a provider's `themeColors` are ignored here.

::: code-group

```tsx [React]
import { OfficeDefaultsProvider, Teams } from 'openteams-react-viewer';

<OfficeDefaultsProvider theme="dark" locale="de">
	<Teams workspaceId="acme" userName="Ada" />
</OfficeDefaultsProvider>;
```

```vue [Vue]
<script setup lang="ts">
import { computed, ref } from 'vue';
import { provideOfficeDefaults } from 'openteams-vue-viewer';

const theme = ref<'light' | 'dark' | 'auto'>('dark');
// Anything below this component gets the current value; a change reaches it in place.
provideOfficeDefaults(() => ({ theme: theme.value, locale: 'de' }));
</script>
```

```ts [Angular]
import { signal } from '@angular/core';
import { bootstrapApplication } from '@angular/platform-browser';
import { provideOfficeDefaults } from 'openteams-angular-viewer';

export const theme = signal<'light' | 'dark' | 'auto'>('dark');

bootstrapApplication(App, {
	providers: [provideOfficeDefaults(() => ({ theme: theme(), locale: 'de' }))],
});
```

```svelte [Svelte]
<script>
	import { setOfficeDefaults } from 'openteams-svelte-viewer/runtime';

	let theme = $state('dark');
	// Call it while the component initialises. The getter follows the $state.
	setOfficeDefaults(() => ({ theme, locale: 'de' }));
</script>
```

```tsx [Solid]
import { createSignal } from 'solid-js';
import { OfficeDefaultsProvider, Teams } from 'openteams-solid-viewer';

const [theme] = createSignal<'light' | 'dark' | 'auto'>('dark');

<OfficeDefaultsProvider theme={theme()} locale="de">
	<Teams workspaceId="acme" userName="Ada" />
</OfficeDefaultsProvider>;
```

```ts [Vanilla]
import { mountTeams, type OfficeDefaults } from 'openteams-vanilla-viewer';

// Vanilla has no tree: spread one object into each mount.
const shared: OfficeDefaults = { theme: 'dark', locale: 'de' };
const mounted = mountTeams(container, { ...shared, workspaceId: 'acme' });
mounted.update({ ...shared, workspaceId: 'acme', theme: 'light' }); // applied in place
```

:::

## The assistant

The assistant lets a model of your choice work with a workspace. It has three tools:

| Tool                  | Parameters                                    | What it does                                                                     |
| --------------------- | --------------------------------------------- | -------------------------------------------------------------------------------- |
| `teams_list_channels` | none                                          | Lists the channels and chats the person can see: `id`, `name`, `kind`, `unread`. |
| `teams_read_messages` | `channelId`, `limit` (1 to 100, default 30)   | Reads the latest messages of a channel or chat.                                  |
| `teams_draft_message` | `channelId`, `text` (up to 20,000 characters) | Proposes a message. Nothing is posted until a person approves it.                |

The assistant is a bridge. `describe()` returns function-calling specs for your model. Your model
asks for a tool, and your code calls `call(name, { target, params })`. The target of a Teams
workspace is `teams` by default; pass `id` in the options to use another one.

```ts
const tools = await describe(); // give these to your model
const listed = await call('teams_list_channels', { target: 'teams', params: {} });
```

The state and commands are:

- `pending`: the drafts that wait for a decision, oldest first. Each has `id`, `target`, `tool`,
  `params`, `format` and `result`. For a draft, `result` is `{ channelId, channelName, text }`.
  There are no `before` or `after` fields for Teams.
- `approve(id)`: posts the draft to its channel or chat as the person. The call that proposed the
  draft then resolves with `changed: true` and the new `messageId`.
- `reject(id)`: discards the draft. That call resolves with `discarded: true` and `changed: false`.
- `mode`, `running`, `error` and `targets` (the open workspaces).

Modes:

- `review` (the default): drafts wait in `pending`.
- `auto`: applies document edits at once, but a Teams draft still waits for approval. A person
  must approve every draft.
- `read-only`: drafts are refused, and reading still works. Tightening to `read-only` rejects what
  is pending.

**Options.** The options may be one reactive object that you change in place (Svelte `$state`, a Solid store, a Vue `reactive` object): the change takes effect at once. In plain JavaScript a changed object takes effect only when you pass it to `update()` or `configure()` again.

A `policy` can only take rights away. Build it with `normalizeAiPolicy` from `ooxml-core/ai`. The
Teams tools need the policy feature `teamsContext` to be on. Without it the workspace is not
offered to the assistant, and calls fail with `Teams content is not available to the assistant in
this workspace.`

Unmounting the workspace, or the component that calls the hook, rejects what is pending. Nothing
is posted, and the pending call resolves with `discarded: true`.

::: code-group

```tsx [React]
import { useRef } from 'react';
import { Teams, useTeamsAssistant, type TeamsHandle } from 'openteams-react-viewer';

const teams = useRef<TeamsHandle>(null);
const { pending, describe, call, approve, reject } = useTeamsAssistant(teams, { mode: 'review' });
// pending.map((draft) => <button onClick={() => approve(draft.id)}>Post</button>)
// <Teams ref={teams} workspaceId="acme" userName="Ada" />
```

```ts [Vue]
import { ref } from 'vue';
import { useTeamsAssistant, type TeamsHandle } from 'openteams-vue-viewer';

const teams = ref<TeamsHandle | null>(null);
const { state, describe, call, approve, reject } = useTeamsAssistant(teams);
// state.value.pending: the drafts waiting for a decision
```

```ts [Angular]
import { viewChild } from '@angular/core';
import { injectTeamsAssistant, TeamsWorkspaceComponent } from 'openteams-angular-viewer';

readonly workspace = viewChild(TeamsWorkspaceComponent);
readonly assistant = injectTeamsAssistant(this.workspace, () => ({ mode: 'review' }));
// assistant.state().pending, assistant.approve(id)
```

```svelte [Svelte]
<script>
	import Teams from 'openteams-svelte-viewer';
	import { useTeamsAssistant } from 'openteams-svelte-viewer/runtime';

	let handle = $state();
	const assistant = useTeamsAssistant(() => handle);
</script>

<Teams bind:handle workspaceId="acme" userName="Ada" />
{#each assistant.state.pending as draft (draft.id)}
	<button onclick={() => assistant.approve(draft.id)}>Post</button>
{/each}
```

```tsx [Solid]
import { createSignal } from 'solid-js';
import { createTeamsAssistant, type TeamsHandle } from 'openteams-solid-viewer';

const [teams, setTeams] = createSignal<TeamsHandle>();
const { state, describe, call, approve, reject } = createTeamsAssistant(teams);
// state().pending: the drafts waiting for a decision
```

```ts [Vanilla]
import { createTeamsAssistant, mountTeams } from 'openteams-vanilla-viewer';

const mounted = mountTeams(container, { workspaceId: 'acme', userName: 'Ada' });
const assistant = createTeamsAssistant({ mode: 'review' });
assistant.follow(mounted);
assistant.subscribe(() => render(assistant.getSnapshot().pending));
// Call release() before the workspace is removed: it rejects what is pending.
```

:::

### One chat over several editors

When a page has a Teams workspace and a Word or Excel editor, create one bridge and pass it to
each hook. The bridge then holds the pending items of all of them. The bridge is the same value in
every framework: `createAssistantBridge(options?)`. Read it with the framework's own hook or
state function:

| Framework | Create the bridge               | Read it                                         |
| --------- | ------------------------------- | ----------------------------------------------- |
| React     | `createAssistantBridge` (React) | `useAssistantBridge(bridge)`                    |
| Vue       | `createAssistantBridge` (Vue)   | `useAssistantBridge(bridge)`                    |
| Angular   | `createAssistantBridge`         | the `bridge` returned by `injectTeamsAssistant` |
| Svelte    | `createAssistantBridge`         | the `bridge` returned by `useTeamsAssistant`    |
| Solid     | `createAssistantBridge`         | `createAssistantBridgeState(bridge)`            |
| Vanilla   | `createAssistantBridge`         | `assistant.bridge`                              |

Give each editor its own `id` in its options.

## What the features do not do

- No chat panel, no model and no provider. The assistant only offers tools and holds drafts.
- No network request for presence, defaults or the assistant. A message is posted only when a
  person approves it, through the workspace's own connection.
- An approved draft posts a message. No document is changed, so nothing in an open Word, Excel or Visio document is reset. (Those editors apply an approved edit to the open document in place; Word and Excel refuse one while the document is shared in a room.)
- The presence state is not a way to join or leave a workspace. It shows only what the workspace
  on screen has.

See also [the framework guides](/frameworks/react), [the element API](/api) and
[Theming](/theming).
