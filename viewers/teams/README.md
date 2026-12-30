<div align="center">

# OpenTeams

**Add channels, chat and video calls to your app. Try a local conversation or connect a server you run.**

[![CI](https://github.com/ChristopherVR/ooxml/actions/workflows/ci.yml/badge.svg)](https://github.com/ChristopherVR/ooxml/actions/workflows/ci.yml)
[![openteams-react-viewer on npm](https://img.shields.io/npm/v/openteams-react-viewer?label=openteams-react-viewer)](https://www.npmjs.com/package/openteams-react-viewer)
[![openteams-server on npm](https://img.shields.io/npm/v/openteams-server?label=openteams-server)](https://www.npmjs.com/package/openteams-server)
[![license](https://img.shields.io/badge/license-Apache--2.0-blue.svg)](LICENSE)

[**Open the workspace**](https://christophervr.github.io/ooxml/apps/teams/) · [**Try chat**](#samples) · [**Packages**](#packages) · [**Quick start**](#quick-start) · [**Live demo**](https://christophervr.github.io/ooxml/teams/demo/) · [**Docs**](https://christophervr.github.io/ooxml/teams/) · [**Changelog**](CHANGELOG.md)

<a href="https://christophervr.github.io/ooxml/apps/teams/">
  <picture>
    <source media="(prefers-reduced-motion: reduce)" srcset="../../docs/teams/public/hero-workspace.webp">
    <img src="../../docs/teams/public/hero-workspace.gif" width="900" alt="Posting messages and reacting in an OpenTeams channel">
  </picture>
</a>

[OOXML Office](../../.github/README.md) · [Word](../docx/README.md) · [Excel](../xlsx/README.md) · [PowerPoint](../pptx/README.md) · [Visio](../visio/README.md) · **OpenTeams**

</div>

**Beta.** OpenTeams is independent of Microsoft and does not connect to Microsoft Teams. Chat and files have no end-to-end encryption. Your server can read them.

<!-- product-overview -->

[Try a local conversation](https://christophervr.github.io/ooxml/apps/teams/) or connect the [OpenTeams server](https://www.npmjs.com/package/openteams-server) for a shared workspace. People can discuss a file in a channel and open it in [OOXML Office](https://christophervr.github.io/ooxml/).

**Optional AI.** Connect your own model to read channel context and draft a message. A person reviews and approves the draft before it is sent.

<!-- /product-overview -->

## Packages

**Install one package for your framework.** Each package includes the workspace UI and a client API for building your own interface. Use one OpenTeams package per page. Local mode works across tabs of the same browser without a server.

| Framework guide                                | Install                                | Component or function     | Registry                                                      |
| ---------------------------------------------- | -------------------------------------- | ------------------------- | ------------------------------------------------------------- |
| [React 18+](packages/react/README.md)          | `npm install openteams-react-viewer`   | `Teams`                   | [npm](https://www.npmjs.com/package/openteams-react-viewer)   |
| [Vue 3.4+](packages/vue/README.md)             | `npm install openteams-vue-viewer`     | `Teams`                   | [npm](https://www.npmjs.com/package/openteams-vue-viewer)     |
| [Angular 17+](packages/angular/README.md)      | `npm install openteams-angular-viewer` | `TeamsWorkspaceComponent` | [npm](https://www.npmjs.com/package/openteams-angular-viewer) |
| [Svelte 5](packages/svelte/README.md)          | `npm install openteams-svelte-viewer`  | `Teams`                   | [npm](https://www.npmjs.com/package/openteams-svelte-viewer)  |
| [Solid 1.9](packages/solid/README.md)          | `npm install openteams-solid-viewer`   | `Teams`                   | [npm](https://www.npmjs.com/package/openteams-solid-viewer)   |
| [Plain JavaScript](packages/vanilla/README.md) | `npm install openteams-vanilla-viewer` | `mountTeams`              | [npm](https://www.npmjs.com/package/openteams-vanilla-viewer) |

For a shared deployment, run [`openteams-server`](https://www.npmjs.com/package/openteams-server) separately on Node.js 22.3 or newer. Use the same major version as the client. The [server guide](server/README.md) covers accounts, sync, call signaling and file storage.

## Quick start

In React 18 or newer, start a local workspace. Open the page in two tabs of the same browser to see messages sync between them.

```bash
npm install openteams-react-viewer
```

```tsx
import { Teams } from 'openteams-react-viewer';

const config = { mode: 'local' as const, iceServers: [] };

export function Workspace() {
	return (
		<div style={{ height: '80vh' }}>
			<Teams workspaceId="acme" userName="Ada" config={config} />
		</div>
	);
}
```

### Connect to a server

For local development, start the reference server in a second terminal. This mode runs on loopback without accounts.

```bash
npx openteams-server --insecure-dev
```

Replace the local `config` above to connect to that server.

```ts
const config = {
	mode: 'server' as const,
	syncUrl: 'ws://127.0.0.1:8787/sync',
	signalingUrl: 'ws://127.0.0.1:8787/signal',
	iceServers: [],
};
```

For other devices, follow the [deployment guide](server/README.md#deploying) to configure accounts, allowed origins and TLS. Use your server's `wss://` URLs and supply your own STUN and TURN servers for calls across networks.

## Samples

Open [Ada in Vue](https://christophervr.github.io/ooxml/teams/demo-vue/?name=Ada&room=acme) and [Bob in Svelte](https://christophervr.github.io/ooxml/teams/demo-svelte/?name=Bob&room=acme) in separate tabs of the same browser. Post a message as Ada, then reply as Bob. Both demos share the `acme` room in local mode. [Try another framework](../../docs/teams/demos.md).

## Features

- **Channels and chat:** posts with replies, 1:1 and group chats in rooms only their members can
  join, reactions, pins, author-only edit and delete, search and unread counts.
- **Presence:** who is online and typing, a status and status message, automatic away when idle.
- **Meetings:** pre-join screen, audio, video, screen share and raise hand over WebRTC, and a
  calendar with repeats, reminders and `.ics` export.
- **Files:** attachments go to your server's `/files` endpoint or your own `uploadFile`; Word,
  Excel, PowerPoint and Visio files are recognised and open in a preview or in your own opener.
- **A hardened server:** accounts and signed sessions, server-side authorship checks, moderators,
  per-room permissions (`authorizeSync`), an origin allowlist and quotas.
- **Local mode:** `mode: 'local'` needs no server; tabs of one browser share the workspace over
  `BroadcastChannel`. The live demos run this way.
- **Accessible and localised:** F6 moves between regions and dialogs keep focus (checked with
  axe-core); English, German, Spanish, French, Simplified Chinese, Japanese and Korean (`locale`).

## Status and limits

OpenTeams is **Beta** ([stability](../../docs/project/stability.md)): the 2.0 packages run on sync protocol
2, and no production deployment has been reported yet.

- No end-to-end encryption, SSO or password reset.
- Calls are full mesh with no media server, comfortable up to about a dozen people; TURN for strict
  networks is yours to run.
- No recording, background blur, live captions, or push and email notifications.
- The reference server is one process with rooms in memory; it does not scale horizontally.

See [limitations](https://christophervr.github.io/ooxml/teams/limitations),
[teams-parity.md](../../docs/teams/dev/parity.md) and
[parity-checklist.md](../../docs/project/parity-checklist.md).

## Privacy and network use

Chat, presence and signaling go only to the `syncUrl` and `signalingUrl` you configure, and local
mode stays in the browser. Calls use Google's public STUN server unless you set `iceServers` (to
your own servers, or `[]`), and a website tab loads the URL a member added. The reference server
makes no outbound requests, and nothing collects analytics or telemetry. See
[PRIVACY.md](../../PRIVACY.md#teams-ooxml-coreteams-ooxml-uiteams-the-openteams--packages).

## Documentation

[Getting started](https://christophervr.github.io/ooxml/teams/getting-started) &middot;
[Architecture](https://christophervr.github.io/ooxml/teams/architecture) &middot;
[Element API](https://christophervr.github.io/ooxml/teams/api) &middot;
[Framework guides](https://christophervr.github.io/ooxml/teams/frameworks/react) &middot;
[Theming](https://christophervr.github.io/ooxml/teams/theming) &middot;
[Bring your own server](https://christophervr.github.io/ooxml/teams/server) &middot;
[Deploying](https://christophervr.github.io/ooxml/teams/deploy) &middot;
[OneDrive links](https://christophervr.github.io/ooxml/teams/onedrive) &middot;
[Limitations](https://christophervr.github.io/ooxml/teams/limitations) &middot;
[Live demos](https://christophervr.github.io/ooxml/teams/demos)

The workspace logic is the `teams` area of the core ([teams-area.md](../../docs/teams/dev/area.md)),
and `<teams-app>` with its binding wiring lives in `src/ui/src/teams` (`ooxml-ui/teams`). This
folder holds the bindings, the reference server and the docs site; the demos are `demos/teams/`
and the browser tests `e2e/teams/` at the repository root. [AGENTS.md](AGENTS.md) explains the
layout.

## Development

Needs Node.js 22.3+ and Bun. Run `bun install` at the repository root, then from this folder:

```bash
bun run dev            # reference server :8787, vanilla demo :5173, React demo :5174
bun run typecheck      # the web component and all six bindings (.svelte files excepted)
bun run test           # vitest (jsdom), then the server's node:test suite
bun run test:browser   # Playwright, against the vanilla demo in local mode
bun run test:scripts   # this folder's script tests
bun run build:packages # dist/ for the six bindings; the server needs no build
bun run check:published && bun run pack:smoke   # what the tarballs import; install and import them
bun run docs:dev       # the docs site with hot reload
bun run build:pages    # the docs site and every demo, as deployed (bun install --cwd docs first)
```

Open `http://127.0.0.1:5173/?name=Ada` and, in another tab, `?name=Bob`: two people in one
workspace. `?local=1` runs without the server, and `TEAMS_USE_DIST=1` makes the demos use the built
packages. Cameras and microphones need `localhost` or HTTPS. Releases are automated from
Conventional Commits ([docs/teams/releasing.md](../../docs/teams/releasing.md)); contributions follow
[CONTRIBUTING.md](../../CONTRIBUTING.md).

## License

[Apache License 2.0](LICENSE); see [NOTICE](NOTICE) for attributions.
