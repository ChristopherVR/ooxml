# openteams-angular-viewer

**Embed OpenTeams in Angular.** Give your team channels, chat, shared files and calls on a server you control.

[![npm](https://img.shields.io/npm/v/openteams-angular-viewer.svg)](https://www.npmjs.com/package/openteams-angular-viewer)
[![license](https://img.shields.io/npm/l/openteams-angular-viewer.svg)](https://github.com/ChristopherVR/ooxml/blob/main/viewers/teams/LICENSE)
[![types](https://img.shields.io/npm/types/openteams-angular-viewer.svg)](https://www.npmjs.com/package/openteams-angular-viewer)
[![status: beta](https://img.shields.io/badge/status-beta-orange.svg)](https://github.com/ChristopherVR/ooxml/blob/main/docs/project/stability.md)

[Live demo](https://christophervr.github.io/ooxml/teams/demo-angular/) · [Documentation](https://christophervr.github.io/ooxml/teams/) · [Angular guide](https://christophervr.github.io/ooxml/teams/frameworks/angular) · [Changelog](https://github.com/ChristopherVR/ooxml/blob/main/viewers/teams/packages/angular/CHANGELOG.md) · [Report a bug](https://github.com/ChristopherVR/ooxml/issues)

[![OpenTeams in use: posting two messages in a channel and reacting to one](https://raw.githubusercontent.com/ChristopherVR/ooxml/main/docs/teams/public/hero-workspace.gif)](https://christophervr.github.io/ooxml/apps/teams/)

OpenTeams is not Microsoft Teams and is not affiliated with Microsoft. There is no end-to-end
encryption: your server can read chat and files.

<!-- product-overview -->

[Try a local conversation](https://christophervr.github.io/ooxml/apps/teams/) or connect the [OpenTeams server](https://www.npmjs.com/package/openteams-server) for a shared workspace. People can discuss a file in a channel and open it in [OOXML Office](https://christophervr.github.io/ooxml/).

**Optional AI.** Connect your own model to read channel context and draft a message. A person reviews and approves the draft before it is sent.

<!-- /product-overview -->

## Install

```bash
npm install openteams-angular-viewer
```

Peer dependency: `@angular/core` `>=17.3`. [`ooxml-core`](https://www.npmjs.com/package/ooxml-core)
(the workspace logic), [`ooxml-ui`](https://www.npmjs.com/package/ooxml-ui) (the `<teams-app>`
element) and `lit` come with it. Use one OpenTeams binding per page: they register the same custom
elements.

The package is a bundled ES module whose decorators run at runtime, not an Ivy partially compiled
library, so the app needs the Angular JIT compiler: import `@angular/compiler` once in your entry
file, before you bootstrap.

## Quick start

```ts
import '@angular/compiler';
import { Component } from '@angular/core';
import { bootstrapApplication } from '@angular/platform-browser';
import { TeamsWorkspaceComponent } from 'openteams-angular-viewer';

const config = {
	mode: 'server' as const,
	syncUrl: 'wss://teams.example.com/sync',
	signalingUrl: 'wss://teams.example.com/signal',
	iceServers: [{ urls: 'stun:stun.example.com:3478' }],
};

@Component({
	selector: 'app-root',
	standalone: true,
	imports: [TeamsWorkspaceComponent],
	template: `<teams-workspace
		workspaceId="acme"
		userName="Ada"
		[config]="config"
		(openFile)="onOpen($event.detail)"
	/>`,
	styles: [':host { display: block; height: 100vh; }'],
})
export class AppComponent {
	config = config;
	onOpen(detail: { url: string | undefined }) {
		console.log(detail.url);
	}
}

void bootstrapApplication(AppComponent);
```

`<teams-workspace>` fills the height of its host. `config` points at a server that speaks the
OpenTeams contracts, such as [`openteams-server`](https://www.npmjs.com/package/openteams-server)
(locally: `npx openteams-server --insecure-dev`, then `ws://127.0.0.1:8787/sync` and
`ws://127.0.0.1:8787/signal`). When the server requires accounts, the workspace asks the person to
sign in. Leave `config` out and the app uses the settings saved in its dialog, or runs in local
mode, where tabs of one browser share the workspace over `BroadcastChannel`.

## Props

The component's inputs:

| Input         | Type                                                  | Notes                                                                                                                      |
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
| `className`   | `string`                                              | Classes for the inner `<teams-app>` (a plain `class` attribute styles the host element).                                   |

Full reference: [element API](https://christophervr.github.io/ooxml/teams/api).

## Events

| Output           | Emits                   | When                                                                             |
| ---------------- | ----------------------- | -------------------------------------------------------------------------------- |
| `(openFile)`     | `{ detail, event }`     | Someone opened an attachment; call `event.preventDefault()` to open it yourself. |
| `(ready)`        | `{ user }`              | The workspace is up and knows who the user is.                                   |
| `(configChange)` | `{ config }`            | The person saved new server settings in the app.                                 |
| `(clientChange)` | `{ client }`            | A client started (workspace, user or server changed) or stopped (`null`).        |
| `(statusChange)` | `{ status, mode }`      | The connection status changed (`connecting`, `connected`, `error`, ...).         |
| `(error)`        | `{ kind, error }`       | A client could not start (`start`) or its connection failed (`connection`).      |
| `(signedIn)`     | `{ userId, expiresAt }` | Someone signed in on a server that requires accounts.                            |
| `(signedOut)`    | `{ userId }`            | The person signed out.                                                           |
| `(sessionEnded)` | `{ userId }`            | The server ended the session; the sign-in screen is back.                        |

Angular outputs carry one value, so `openFile` emits `{ detail, event }` where the other bindings
pass `(detail, event)`.

## Your own UI

`TeamsService` gives you the same client without the bundled UI, as Angular signals.

```ts
import { Component, inject } from '@angular/core';
import { TeamsService } from 'openteams-angular-viewer';

@Component({
	selector: 'app-channels',
	standalone: true,
	providers: [TeamsService],
	template: `@for (c of teams.state()?.channels ?? []; track c.id) {
		<button (click)="teams.client()?.select(c.id)">{{ c.name }}</button>
	}`,
})
export class ChannelsComponent {
	teams = inject(TeamsService);
	constructor() {
		this.teams.connect({ workspaceId: 'acme', user: { id: 'ada', name: 'Ada' }, config });
	}
}
```

Provide the service in the component that owns the workspace. `connect()` replaces any earlier
client, `disconnect()` ends it, and the service disconnects when it is destroyed. The actions are
listed under [the raw client](https://christophervr.github.io/ooxml/teams/api#the-raw-client).

## Handle and state signal

Inputs and outputs are Angular signal inputs and outputs (`input()`, `output()`): templates bind
them as before (`[workspaceId]`, `(openFile)`), but code cannot assign an input as a property.

The component is a `TeamsHandle` (reach it with `viewChild(TeamsWorkspaceComponent)`; its `handle`
property is the same members as one object):
`element`, `client`, `getState()`, `subscribe(listener)`, `connect()`, `disconnect()`, `selectChannel(id)`, `send({ text })`, `startCall(channelId?)`, `leaveCall()`, `previewContent(detail)` and `focus()`. Its `state` is an Angular signal with the workspace on screen, mirrored
from the binding's shared state store; it keeps following it when the element starts a new client
and is `null` before mount and after destroy.

```ts
readonly teams = viewChild.required(TeamsWorkspaceComponent);
// template: {{ teams().state()?.channels?.length }}, (click)="teams().startCall()"
```

`TeamsService.follow(component)` makes a service's read-only `state` and `client` signals follow
the workspace instead of a client of its own. It may be called before the component mounts, and it
keeps following across remounts.

## Building blocks

Place the channel list, messages, composer, pre-join, call controls or call stage on their own,
over a mounted `<teams-workspace>` or a raw client:

```ts
readonly blocks = createTeamsBuildingBlocks();
ngAfterViewInit() { this.blocks.setSource(this.teams()); }
ngOnDestroy() { this.blocks.destroy(); }
// template: <div teamsBlock="channels" [teamsBlocks]="blocks"></div>
```

Import `TeamsBlockDirective`. See [building blocks](https://christophervr.github.io/ooxml/teams/building-blocks).

## Cleanup

Destroying the component stops its listeners and the element leaves with the view, which destroys
its client, closes the connections and leaves any call. `TeamsService` disconnects on destroy.
`disconnect()` goes offline without destroying the component.

## Collaboration

Everyone who opens the same `workspaceId` against the same server shares one workspace, kept in a
Yjs document: channels, messages, reactions, pins, tabs and files sync live, presence shows who is
online and who is typing, and calls are peer-to-peer WebRTC with signaling through your server. If
the connection drops, the app keeps working on its local copy and merges when it is back
(`onStatusChange` and `onError` tell you). Without `config`, local mode shares the workspace
between tabs of one browser. See [collaboration](https://christophervr.github.io/ooxml/teams/collaboration) and
[bring your own server](https://christophervr.github.io/ooxml/teams/server).

## Collaboration, defaults and assistant

`injectTeamsCollaboration` gives a signal of who is in the workspace and the connection, read-only:
there is no join or leave, because a workspace is shared by nature. `provideOfficeDefaults` gives
`theme` and `locale` to every workspace below it, and the `theme` input on the component wins.
`injectTeamsAssistant` lets your own model list channels, read messages and draft a message; a
person approves each draft before it is posted. The package makes no network request for these
features itself.

```ts
import { viewChild } from '@angular/core';
import { injectTeamsAssistant, injectTeamsCollaboration, TeamsWorkspaceComponent } from 'openteams-angular-viewer';

// In a component's field initialiser (an injection context)
readonly workspace = viewChild(TeamsWorkspaceComponent);
readonly presence = injectTeamsCollaboration(this.workspace); // presence().status
readonly assistant = injectTeamsAssistant(this.workspace); // assistant.state().pending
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
Cameras and microphones need `localhost` or HTTPS. Angular 17.3 or later; Node.js 22.3 or newer for
builds and tests.

## Documentation and demos

- [Documentation](https://christophervr.github.io/ooxml/teams/),
  [Angular guide](https://christophervr.github.io/ooxml/teams/frameworks/angular) and
  [Angular demo](https://christophervr.github.io/ooxml/teams/demo-angular/).
- Server: [`openteams-server`](https://www.npmjs.com/package/openteams-server) and
  [bring your own server](https://christophervr.github.io/ooxml/teams/server). Use the same major
  version as this package: both speak the same Teams protocol.
- Other frameworks: [React](https://www.npmjs.com/package/openteams-react-viewer) ·
  [Vue](https://www.npmjs.com/package/openteams-vue-viewer) ·
  [Svelte](https://www.npmjs.com/package/openteams-svelte-viewer) ·
  [Solid](https://www.npmjs.com/package/openteams-solid-viewer) ·
  [vanilla](https://www.npmjs.com/package/openteams-vanilla-viewer).
- [OneDrive links](https://christophervr.github.io/ooxml/teams/onedrive) in a workspace.
- Part of [ooxml](https://github.com/ChristopherVR/ooxml#readme), next to the Word, Excel,
  PowerPoint and Visio viewers.

## License

[Apache-2.0](https://github.com/ChristopherVR/ooxml/blob/main/viewers/teams/LICENSE); see
[NOTICE](https://github.com/ChristopherVR/ooxml/blob/main/viewers/teams/NOTICE).
