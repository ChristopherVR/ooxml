# openteams-vanilla-viewer

**Embed OpenTeams in plain JavaScript.** Give your team channels, chat, shared files and calls on a server you control.

[![npm](https://img.shields.io/npm/v/openteams-vanilla-viewer.svg)](https://www.npmjs.com/package/openteams-vanilla-viewer)
[![license](https://img.shields.io/npm/l/openteams-vanilla-viewer.svg)](https://github.com/ChristopherVR/ooxml/blob/main/viewers/teams/LICENSE)
[![types](https://img.shields.io/npm/types/openteams-vanilla-viewer.svg)](https://www.npmjs.com/package/openteams-vanilla-viewer)
[![status: beta](https://img.shields.io/badge/status-beta-orange.svg)](https://github.com/ChristopherVR/ooxml/blob/main/docs/project/stability.md)

[Live demo](https://christophervr.github.io/ooxml/teams/demo/) · [Documentation](https://christophervr.github.io/ooxml/teams/) · [Vanilla JS guide](https://christophervr.github.io/ooxml/teams/frameworks/vanilla) · [Changelog](https://github.com/ChristopherVR/ooxml/blob/main/viewers/teams/packages/vanilla/CHANGELOG.md) · [Report a bug](https://github.com/ChristopherVR/ooxml/issues)

[![OpenTeams in use: posting two messages in a channel and reacting to one](https://raw.githubusercontent.com/ChristopherVR/ooxml/main/docs/teams/public/hero-workspace.gif)](https://christophervr.github.io/ooxml/apps/teams/)

OpenTeams is not Microsoft Teams and is not affiliated with Microsoft. There is no end-to-end
encryption: your server can read chat and files.

<!-- product-overview -->

[Try a local conversation](https://christophervr.github.io/ooxml/apps/teams/) or connect the [OpenTeams server](https://www.npmjs.com/package/openteams-server) for a shared workspace. People can discuss a file in a channel and open it in [OOXML Office](https://christophervr.github.io/ooxml/).

**Optional AI.** Connect your own model to read channel context and draft a message. A person reviews and approves the draft before it is sent.

<!-- /product-overview -->

## Install

```bash
npm install openteams-vanilla-viewer
```

No framework or peer dependency. [`ooxml-core`](https://www.npmjs.com/package/ooxml-core) (the
workspace logic), [`ooxml-ui`](https://www.npmjs.com/package/ooxml-ui) (the `<teams-app>`
element) and `lit` come with it, so use a bundler that resolves bare imports (Vite, esbuild,
webpack). Use one OpenTeams package per page: the bindings register the same custom elements.

## Quick start

```ts
import { mountTeams } from 'openteams-vanilla-viewer';

const teams = mountTeams(document.querySelector<HTMLElement>('#teams')!, {
	workspaceId: 'acme',
	userName: 'Ada',
	config: {
		mode: 'server',
		syncUrl: 'wss://teams.example.com/sync',
		signalingUrl: 'wss://teams.example.com/signal',
		iceServers: [{ urls: 'stun:stun.example.com:3478' }],
	},
	onOpenFile: (detail) => console.log(detail.attachment.kind, detail.url),
});
// teams.destroy();
```

`mountTeams` appends a `<teams-app>` that fills its container, so give the container a height.
`config` points at a server that speaks the OpenTeams contracts, such as
[`openteams-server`](https://www.npmjs.com/package/openteams-server) (locally:
`npx openteams-server --insecure-dev`, then `ws://127.0.0.1:8787/sync` and
`ws://127.0.0.1:8787/signal`). When the server requires accounts, the workspace asks the person to
sign in. Leave `config` out and the app uses the settings saved in its dialog, or runs in local
mode, where tabs of one browser share the workspace over `BroadcastChannel`.

Or write the element after calling `defineTeamsApp()` once. Attributes carry strings; pass the
server settings as JSON in `server-config`, or set `config`, `uploadFile`, `openers` and `embeds`
as properties:

```html
<teams-app
	workspace-id="acme"
	user-name="Ada"
	server-config='{"mode":"server","syncUrl":"wss://teams.example.com/sync","signalingUrl":"wss://teams.example.com/signal","iceServers":[{"urls":"stun:stun.example.com:3478"}]}'
	style="display: block; height: 100vh"
></teams-app>
```

## Options

`mountTeams(container, options)` and `update(options)` take:

| Option        | Type                                                  | Notes                                                                                                                      |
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
| `className`   | `string`                                              | Classes for the `<teams-app>` element.                                                                                     |

The returned object is the `TeamsHandle` (`element`, `client`, `getState()`, `subscribe(listener)`, `connect()`, `disconnect()`, `selectChannel(id)`, `send({ text })`, `startCall(channelId?)`, `leaveCall()`, `previewContent(detail)` and `focus()`) plus:

- `state`: the shared state store (`subscribe(listener)`, `getSnapshot()`) every framework's
  state hook reads: the workspace on screen, `null` while no client runs and after `destroy()`.
- `update(options)`: takes the full options again (handlers included); only changed values are
  applied.
- `destroy()`: stops listening, disposes `state` and removes the element, which destroys its client, closes the
  connections and leaves any call.

`subscribe(listener)` and `getState()` follow the workspace on screen across every client the
element starts; `disconnect()` goes offline until `connect()`.

Full reference: [element API](https://christophervr.github.io/ooxml/teams/api).

## Events

| Option           | DOM event             | Called with               | When                                                                        |
| ---------------- | --------------------- | ------------------------- | --------------------------------------------------------------------------- |
| `onOpenFile`     | `teams-open-file`     | `(detail, event)`         | Someone opened an attachment; cancel the event to open it yourself.         |
| `onReady`        | `teams-ready`         | `({ user })`              | The workspace is up and knows who the user is.                              |
| `onConfigChange` | `teams-config-change` | `({ config })`            | The person saved new server settings in the app.                            |
| `onClientChange` | `teams-client-change` | `({ client })`            | A client started (workspace, user or server changed) or stopped (`null`).   |
| `onStatusChange` | `teams-status-change` | `({ status, mode })`      | The connection status changed (`connecting`, `connected`, `error`, ...).    |
| `onError`        | `teams-error`         | `({ kind, error })`       | A client could not start (`start`) or its connection failed (`connection`). |
| `onSignedIn`     | `teams-signed-in`     | `({ userId, expiresAt })` | Someone signed in on a server that requires accounts.                       |
| `onSignedOut`    | `teams-signed-out`    | `({ userId })`            | The person signed out.                                                      |
| `onSessionEnded` | `teams-session-ended` | `({ userId })`            | The server ended the session; the sign-in screen is back.                   |

The DOM events bubble and are composed, so plain `<teams-app>` markup works with
`addEventListener('teams-open-file', ...)`; the payload is `event.detail`.

## Your own UI

`createTeams` gives you the same client without the bundled UI: state in, plain actions out.

```ts
import { createTeams } from 'openteams-vanilla-viewer';

const client = createTeams({ workspaceId: 'acme', user: { id: 'ada', name: 'Ada' }, config });
const stop = client.subscribe(() => render(client.getState()));
await client.send({ text: 'hello' });
// stop(); client.destroy();
```

The actions are listed under [the raw client](https://christophervr.github.io/ooxml/teams/api#the-raw-client).

## Building blocks

Place the channel list, messages, composer, pre-join, call controls or call stage on their own,
over a mounted workspace or a raw client:

```ts
import { createTeamsBlocks } from 'openteams-vanilla-viewer';

const blocks = createTeamsBlocks(teams); // what mountTeams returned, or createTeams(...)
blocks.mount('channels', document.querySelector('#channels'));
blocks.mount('composer', document.querySelector('#composer'));
// later: blocks.destroy();
```

See [building blocks](https://christophervr.github.io/ooxml/teams/building-blocks).

## Collaboration

Everyone who opens the same `workspaceId` against the same server shares one workspace, kept in a
Yjs document: channels, messages, reactions, pins, tabs and files sync live, presence shows who is
online and who is typing, and calls are peer-to-peer WebRTC with signaling through your server. If
the connection drops, the app keeps working on its local copy and merges when it is back
(`onStatusChange` and `onError` tell you). Without `config`, local mode shares the workspace
between tabs of one browser. See [collaboration](https://christophervr.github.io/ooxml/teams/collaboration) and
[bring your own server](https://christophervr.github.io/ooxml/teams/server).

## Collaboration, defaults and assistant

`createTeamsCollaboration` takes what `mountTeams` returns, a `<teams-app>` element or a client, and
gives who is in the workspace and the connection, read-only: there is no join or leave, because a
workspace is shared by nature. There is no provider: spread one `OfficeDefaults` object into each
mount to give `theme` and `locale`. `createTeamsAssistant` lets your own model list channels, read
messages and draft a message; a person approves each draft before it is posted. Call `release()`
before you remove the workspace. The package makes no network request for these features itself.

```ts
import {
	createTeamsAssistant,
	createTeamsCollaboration,
	mountTeams,
	type OfficeDefaults,
} from 'openteams-vanilla-viewer';

const shared: OfficeDefaults = { theme: 'dark', locale: 'de' };
const mounted = mountTeams(container, { ...shared, workspaceId: 'acme', userName: 'Ada' });
const presence = createTeamsCollaboration(mounted);
presence.subscribe(() => render(presence.getSnapshot()));
const assistant = createTeamsAssistant();
assistant.follow(mounted);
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

The UI ships in English, German, Spanish, French, Simplified Chinese, Japanese and Korean: set `locale` (or the
`locale` attribute) to `de`, `es`, `fr`, `zh-CN`, `ja` or `ko`; an empty or unknown tag means English. Text
people wrote is never translated.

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
Cameras and microphones need `localhost` or HTTPS. Node.js 22.3 or newer for builds and tests.

## Documentation and demos

- [Documentation](https://christophervr.github.io/ooxml/teams/),
  [Vanilla JS guide](https://christophervr.github.io/ooxml/teams/frameworks/vanilla) and
  [vanilla demo](https://christophervr.github.io/ooxml/teams/demo/).
- Server: [`openteams-server`](https://www.npmjs.com/package/openteams-server) and
  [bring your own server](https://christophervr.github.io/ooxml/teams/server). Use the same major
  version as this package: both speak the same Teams protocol.
- Framework packages: [React](https://www.npmjs.com/package/openteams-react-viewer) ·
  [Vue](https://www.npmjs.com/package/openteams-vue-viewer) ·
  [Angular](https://www.npmjs.com/package/openteams-angular-viewer) ·
  [Svelte](https://www.npmjs.com/package/openteams-svelte-viewer) ·
  [Solid](https://www.npmjs.com/package/openteams-solid-viewer).
- [OneDrive links](https://christophervr.github.io/ooxml/teams/onedrive) in a workspace.
- Part of [ooxml](https://github.com/ChristopherVR/ooxml#readme), next to the Word, Excel,
  PowerPoint and Visio viewers.

## License

[Apache-2.0](https://github.com/ChristopherVR/ooxml/blob/main/viewers/teams/LICENSE); see
[NOTICE](https://github.com/ChristopherVR/ooxml/blob/main/viewers/teams/NOTICE).
