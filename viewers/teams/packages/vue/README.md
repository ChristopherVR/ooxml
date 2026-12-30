# openteams-vue-viewer

**Embed OpenTeams in Vue 3.** Give your team channels, chat, shared files and calls on a server you control.

[![npm](https://img.shields.io/npm/v/openteams-vue-viewer.svg)](https://www.npmjs.com/package/openteams-vue-viewer)
[![license](https://img.shields.io/npm/l/openteams-vue-viewer.svg)](https://github.com/ChristopherVR/ooxml/blob/main/viewers/teams/LICENSE)
[![types](https://img.shields.io/npm/types/openteams-vue-viewer.svg)](https://www.npmjs.com/package/openteams-vue-viewer)
[![status: beta](https://img.shields.io/badge/status-beta-orange.svg)](https://github.com/ChristopherVR/ooxml/blob/main/docs/project/stability.md)

[Live demo](https://christophervr.github.io/ooxml/teams/demo-vue/) · [Documentation](https://christophervr.github.io/ooxml/teams/) · [Vue guide](https://christophervr.github.io/ooxml/teams/frameworks/vue) · [Changelog](https://github.com/ChristopherVR/ooxml/blob/main/viewers/teams/packages/vue/CHANGELOG.md) · [Report a bug](https://github.com/ChristopherVR/ooxml/issues)

[![OpenTeams in use: posting two messages in a channel and reacting to one](https://raw.githubusercontent.com/ChristopherVR/ooxml/main/docs/teams/public/hero-workspace.gif)](https://christophervr.github.io/ooxml/apps/teams/)

OpenTeams is not Microsoft Teams and is not affiliated with Microsoft. There is no end-to-end
encryption: your server can read chat and files.

<!-- product-overview -->

[Try a local conversation](https://christophervr.github.io/ooxml/apps/teams/) or connect the [OpenTeams server](https://www.npmjs.com/package/openteams-server) for a shared workspace. People can discuss a file in a channel and open it in [OOXML Office](https://christophervr.github.io/ooxml/).

**Optional AI.** Connect your own model to read channel context and draft a message. A person reviews and approves the draft before it is sent.

<!-- /product-overview -->

## Install

```bash
npm install openteams-vue-viewer
```

Peer dependency: `vue` `^3.4.0`. [`ooxml-core`](https://www.npmjs.com/package/ooxml-core) (the
workspace logic), [`ooxml-ui`](https://www.npmjs.com/package/ooxml-ui) (the `<teams-app>`
element) and `lit` come with it. Use one OpenTeams binding per page: they register the same custom
elements.

## Quick start

```vue
<script setup lang="ts">
import { Teams, type TeamsProps } from 'openteams-vue-viewer';

const config = {
	mode: 'server' as const,
	syncUrl: 'wss://teams.example.com/sync',
	signalingUrl: 'wss://teams.example.com/signal',
	iceServers: [{ urls: 'stun:stun.example.com:3478' }],
};
const onOpen: NonNullable<TeamsProps['onOpenFile']> = (detail) =>
	console.log(detail.attachment.kind, detail.url);
</script>

<template>
	<Teams
		workspace-id="acme"
		user-name="Ada"
		:config="config"
		style="height: 100vh"
		@open-file="onOpen"
	/>
</template>
```

`<Teams>` fills the height you give it; `class` and `style` fall through to the `<teams-app>`
element. `config` points at a server that speaks the OpenTeams contracts, such as
[`openteams-server`](https://www.npmjs.com/package/openteams-server) (locally:
`npx openteams-server --insecure-dev`, then `ws://127.0.0.1:8787/sync` and
`ws://127.0.0.1:8787/signal`). When the server requires accounts, the workspace asks the person to
sign in. Leave `config` out and the app uses the settings saved in its dialog, or runs in local
mode, where tabs of one browser share the workspace over `BroadcastChannel`.

## Props

| Prop          | Type                                                  | Notes                                                                                                                      |
| ------------- | ----------------------------------------------------- | -------------------------------------------------------------------------------------------------------------------------- |
| `workspaceId` | `string`                                              | The shared room: 1 to 128 letters, digits, `-` or `_`. Default `demo`.                                                     |
| `userName`    | `string`                                              | Display name.                                                                                                              |
| `userId`      | `string`                                              | Stable id for authorship; by default one remembered in this browser.                                                       |
| `config`      | `TeamsServerConfig \| null`                           | `mode`, `syncUrl`, `signalingUrl`, `iceServers`; optional `iceTransportPolicy`, `token`, `sessionToken`. `null` clears it. |
| `locale`      | `string`                                              | BCP 47 tag such as `de` or `zh-CN`; empty or unknown means English.                                                        |
| `theme`       | `'light' \| 'dark' \| 'auto'`                         | Wins over the theme the person saved; `auto` follows the page. Leave it out to use the saved theme.                        |
| `uploadFile`  | `(file, { workspaceId, signal }) => Promise<{ url }>` | Where attachments go; by default the server's `/files` endpoint.                                                           |
| `openers`     | `{ docx?, xlsx?, pptx?, vsdx?, other? }`              | One function per file kind, called with the open-file detail.                                                              |
| `embeds`      | `{ docx?, xlsx?, pptx?, vsdx?, other? }`              | One function per file kind returning a viewer page URL for the preview pane.                                               |

Write them in kebab case in templates (`workspace-id`, `user-name`). A `class` falls through and
is mirrored onto the `<teams-app>` element. Full reference: [how the bindings work](https://christophervr.github.io/ooxml/teams/bindings)
and [element API](https://christophervr.github.io/ooxml/teams/api).

## Events

| Event            | Payload                   | When                                                                             |
| ---------------- | ------------------------- | -------------------------------------------------------------------------------- |
| `@open-file`     | `(detail, event)`         | Someone opened an attachment; call `event.preventDefault()` to open it yourself. |
| `@ready`         | `({ user })`              | The workspace is up and knows who the user is.                                   |
| `@config-change` | `({ config })`            | The person saved new server settings in the app.                                 |
| `@client-change` | `({ client })`            | A client started (workspace, user or server changed) or stopped (`null`).        |
| `@status-change` | `({ status, mode })`      | The connection status changed (`connecting`, `connected`, `error`, ...).         |
| `@error`         | `({ kind, error })`       | A client could not start (`start`) or its connection failed (`connection`).      |
| `@signed-in`     | `({ userId, expiresAt })` | Someone signed in on a server that requires accounts.                            |
| `@signed-out`    | `({ userId })`            | The person signed out.                                                           |
| `@session-ended` | `({ userId })`            | The server ended the session; the sign-in screen is back.                        |

## Your own UI

The raw composable gives you the same client without the bundled UI: state in, plain actions out.

```vue
<script setup lang="ts">
import { useTeams } from 'openteams-vue-viewer';

const { client, state } = useTeams(() => ({
	workspaceId: 'acme',
	user: { id: 'ada', name: 'Ada' },
	config,
}));
</script>

<template>
	<button v-for="c in state?.channels ?? []" :key="c.id" @click="client?.select(c.id)">
		{{ c.name }}
	</button>
</template>
```

`useTeams` takes a value, a ref or a getter and returns shallow refs: `client` is recreated when
the options change and destroyed with the scope, and `state` holds the latest snapshot. Return
`null` from the getter to hold off connecting. The actions are listed under
[the raw client](https://christophervr.github.io/ooxml/teams/api#the-raw-client).

## Handle

The template ref is a `TeamsHandle`: `element`, `client`, `getState()`, `subscribe(listener)`, `connect()`, `disconnect()`, `selectChannel(id)`, `send({ text })`, `startCall(channelId?)`, `leaveCall()`, `previewContent(detail)` and `focus()`. Templates may read it before mount
(`element` is then `undefined` and `client` `null`).

```vue
<script setup lang="ts">
const teams = ref<TeamsHandle>();
</script>
<template>
	<button @click="teams?.startCall()">Call</button>
	<Teams ref="teams" workspace-id="acme" user-name="Ada" />
</template>
```

## State that follows the UI

`useTeamsState(teams)` is a shallow ref with the state of the workspace on screen; it keeps
following it when the element starts a new client, and stops with the scope. It also takes a
client. It reads the binding's shared state store (the one on the handle), so it is `null` before mount and after unmount.

## Building blocks

Place the channel list, messages, composer, pre-join, call controls or call stage on their own,
over a mounted `<Teams>` or a raw client:

```vue
<script setup lang="ts">
const blocks = useTeamsBuildingBlocks(teams);
</script>
<template>
	<TeamsBlock :blocks="blocks" kind="channels" />
</template>
```

See [building blocks](https://christophervr.github.io/ooxml/teams/building-blocks).

## Cleanup

Unmounting `<Teams>` removes the element, which destroys its client, closes the connections and
leaves any call; `useTeams`, `useTeamsState` and `useTeamsBuildingBlocks` clean up with their
effect scope. `disconnect()` goes offline without unmounting.

## Collaboration

Everyone who opens the same `workspaceId` against the same server shares one workspace, kept in a
Yjs document: channels, messages, reactions, pins, tabs and files sync live, presence shows who is
online and who is typing, and calls are peer-to-peer WebRTC with signaling through your server. If
the connection drops, the app keeps working on its local copy and merges when it is back
(`onStatusChange` and `onError` tell you). Without `config`, local mode shares the workspace
between tabs of one browser. See [collaboration](https://christophervr.github.io/ooxml/teams/collaboration) and
[bring your own server](https://christophervr.github.io/ooxml/teams/server).

## Collaboration, defaults and assistant

`useTeamsCollaboration` returns a computed of who is in the workspace and the connection, read-only:
there is no join or leave, because a workspace is shared by nature. `provideOfficeDefaults` (or the
`OfficeDefaultsProvider` component) gives `theme` and `locale` to every `<Teams>` below it, and a
prop on `<Teams>` wins. `useTeamsAssistant` lets your own model list channels, read messages and
draft a message; a person approves each draft before it is posted. The package makes no network
request for these features itself.

```ts
import {
	provideOfficeDefaults,
	useTeamsAssistant,
	useTeamsCollaboration,
	type TeamsHandle,
} from 'openteams-vue-viewer';

provideOfficeDefaults(() => ({ theme: 'dark', locale: 'de' })); // in the parent's setup
const teams = ref<TeamsHandle | null>(null); // <Teams ref="teams" ... />
const presence = useTeamsCollaboration(teams); // presence.value.status
const { state, approve, reject } = useTeamsAssistant(teams); // state.value.pending
```

See [collaboration, defaults and the assistant](https://christophervr.github.io/ooxml/teams/host-features) for the rules, the modes and the limits.

## Theming

The element styles itself in its shadow root, so there is no stylesheet to import. Colours,
spacing and radii come from the shared `--office-*` tokens; the OpenTeams ones are prefixed
`--office-teams-` (such as `--office-teams-brand`, `--office-teams-rail` and
`--office-teams-panel`). Override them on `teams-app` or an ancestor. The app follows the system
colour scheme or `data-office-theme="light"` / `"dark"` on the page, and each person can pick
System, Light or Dark in its settings. See
[theming](https://christophervr.github.io/ooxml/teams/theming).

## Localisation

The UI ships in English, German, Spanish, French, Simplified Chinese, Japanese and Korean: set `locale` to `de`,
`es`, `fr`, `zh-CN`, `ja` or `ko`; an empty or unknown tag means English. Text people wrote is never
translated.

## Status and limits

OpenTeams is **Beta** ([stability](https://github.com/ChristopherVR/ooxml/blob/main/docs/project/stability.md)).

- No end-to-end encryption: the server stores and can read every message and file.
- Calls are full mesh with no media server, comfortable up to about a dozen people; strict
  networks need a TURN server you run.
- No SSO, password reset, recording, background blur, live captions, or push and email
  notifications (notifications work only while the app is open).
- Markdown is a safe subset, not full CommonMark or GFM.

See [limitations](https://christophervr.github.io/ooxml/teams/limitations),
[teams-parity.md](https://github.com/ChristopherVR/ooxml/blob/main/docs/teams/dev/parity.md) and
[parity-checklist.md](https://github.com/ChristopherVR/ooxml/blob/main/docs/project/parity-checklist.md).

## Privacy and network use

- **Sync and signaling** go only to the `syncUrl` and `signalingUrl` that you or the person
  configure; local mode stays in the browser. Call signaling carries each participant's network
  addresses to the others in the call.
- **Calls** use Google's public STUN server (`stun:stun.l.google.com:19302`) when no `iceServers`
  are set, which learns each participant's IP address. Set `iceServers` to your own STUN or TURN
  servers, or to `[]` for none.
- **Website tabs** load the URL a member added, for everyone who opens the tab.
- **On the device:** chat snapshots, read state, drafts and the server settings in localStorage;
  session tokens stay in memory. Nothing collects analytics or telemetry.

See [PRIVACY.md](https://github.com/ChristopherVR/ooxml/blob/main/PRIVACY.md#teams-ooxml-coreteams-ooxml-uiteams-the-openteams--packages).

## Browser support

The last two major versions of Chrome, Edge, Firefox and Safari, and Safari 16.4 at least
([browser support](https://github.com/ChristopherVR/ooxml/blob/main/docs/project/browser-support.md)).
Cameras and microphones need `localhost` or HTTPS. Vue 3.4 or later; Node.js 22.3 or newer for
builds and tests.

## Documentation and demos

- [Documentation](https://christophervr.github.io/ooxml/teams/),
  [Vue guide](https://christophervr.github.io/ooxml/teams/frameworks/vue) and
  [Vue demo](https://christophervr.github.io/ooxml/teams/demo-vue/).
- Server: [`openteams-server`](https://www.npmjs.com/package/openteams-server) and
  [bring your own server](https://christophervr.github.io/ooxml/teams/server). Use the same major
  version as this package: both speak the same Teams protocol.
- Other frameworks: [React](https://www.npmjs.com/package/openteams-react-viewer) ·
  [Angular](https://www.npmjs.com/package/openteams-angular-viewer) ·
  [Svelte](https://www.npmjs.com/package/openteams-svelte-viewer) ·
  [Solid](https://www.npmjs.com/package/openteams-solid-viewer) ·
  [vanilla](https://www.npmjs.com/package/openteams-vanilla-viewer).
- [OneDrive links](https://christophervr.github.io/ooxml/teams/onedrive) in a workspace.
- Part of [ooxml](https://github.com/ChristopherVR/ooxml#readme), next to the Word, Excel,
  PowerPoint and Visio viewers.

## License

[Apache-2.0](https://github.com/ChristopherVR/ooxml/blob/main/viewers/teams/LICENSE); see
[NOTICE](https://github.com/ChristopherVR/ooxml/blob/main/viewers/teams/NOTICE).
