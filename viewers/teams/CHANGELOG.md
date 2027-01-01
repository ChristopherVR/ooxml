# Changelog

> **Release notes:** read [what's new across every OOXML package](https://christophervr.github.io/ooxml/releases/latest/),
> with pictures, or [every release post](https://christophervr.github.io/ooxml/releases/).

All notable changes to this viewer's packages, newest first. Each section names the packages
released that day; the full history of each package is in its own `CHANGELOG.md`
(`packages/<name>/`, `mcp/`, `server/`).

## 2027-01-01

_Releases: openteams-react-viewer@3.1.2, openteams-vue-viewer@3.1.2, openteams-angular-viewer@3.1.2, openteams-svelte-viewer@3.1.3, openteams-solid-viewer@3.1.2, openteams-vanilla-viewer@2.3.2, openteams-server@2.1.7_

### Documentation

- Refresh the Office overview and all 42 npm package pages ([fd0481b](https://github.com/ChristopherVR/ooxml/commit/fd0481b07cafee8171c2321ef4c375595783412e))

### Dependencies

- **deps:** Bump the production-minor-and-patch group across 1 directory with 30 updates ([fdb09d8](https://github.com/ChristopherVR/ooxml/commit/fdb09d848ae0ec1172d8484e659025d318e662db))
- **deps:** Merge the production group of 30 updates ([9363c46](https://github.com/ChristopherVR/ooxml/commit/9363c465279b22f689772e85de10b35a46c87a9e))

## 2026-12-31

_Releases: openteams-react-viewer@3.1.1, openteams-vue-viewer@3.1.1, openteams-angular-viewer@3.1.1, openteams-svelte-viewer@3.1.2, openteams-solid-viewer@3.1.1, openteams-vanilla-viewer@2.3.1, openteams-server@2.1.6_

### Documentation

- Refresh the Office overview and all 42 npm package pages ([fd0481b](https://github.com/ChristopherVR/ooxml/commit/fd0481b07cafee8171c2321ef4c375595783412e))

### Dependencies

- **deps:** Bump the production-minor-and-patch group across 1 directory with 30 updates ([fdb09d8](https://github.com/ChristopherVR/ooxml/commit/fdb09d848ae0ec1172d8484e659025d318e662db))
- **deps:** Merge the production group of 30 updates ([9363c46](https://github.com/ChristopherVR/ooxml/commit/9363c465279b22f689772e85de10b35a46c87a9e))

## 2026-12-28

_Releases: openteams-svelte-viewer@3.1.1, openteams-server@2.1.5_

### Styling

- Format Svelte components with oxfmt 0.84 ([71fe811](https://github.com/ChristopherVR/ooxml/commit/71fe811861ecafdbf624e5a217b396c479554e3c))

### Dependencies

- **deps:** Bump the production-minor-and-patch group across 1 directory with 30 updates ([fdb09d8](https://github.com/ChristopherVR/ooxml/commit/fdb09d848ae0ec1172d8484e659025d318e662db))
- **deps:** Merge the production group of 30 updates ([9363c46](https://github.com/ChristopherVR/ooxml/commit/9363c465279b22f689772e85de10b35a46c87a9e))

## 2026-12-23

_Releases: openteams-react-viewer@3.1.0, openteams-vue-viewer@3.1.0, openteams-angular-viewer@3.1.0, openteams-svelte-viewer@3.1.0, openteams-solid-viewer@3.1.0, openteams-vanilla-viewer@2.3.0_

### Features

- **teams:** Add japanese and korean ([89a0396](https://github.com/ChristopherVR/ooxml/commit/89a03964bd76b2c817385e0750985941dc9d0492))

### Testing

- Load the document tools before the binding tests ([219d243](https://github.com/ChristopherVR/ooxml/commit/219d2433d9f1a6ec1b5ef944b52b30e7c4754882))

### Dependencies

- **deps:** Bump the angular group with 7 updates ([7a647e5](https://github.com/ChristopherVR/ooxml/commit/7a647e530b773ddab8e0805c275f19b9d1e79ac7))
- **deps:** Bump the production-minor-and-patch group with 27 updates ([15b64a7](https://github.com/ChristopherVR/ooxml/commit/15b64a797e8926d8f6631ecc86aa2f3ec5aae743))

### Chores

- **deps-dev:** Bump @types/react ([eb855e3](https://github.com/ChristopherVR/ooxml/commit/eb855e30bbdede7e9c66c4b2be2a1c9b8ba3a3e8))

## 2026-12-21

_Releases: openteams-server@2.1.4_

### Testing

- **teams:** Start the server on a port that is free ([b92bc35](https://github.com/ChristopherVR/ooxml/commit/b92bc35f1fc025ff0de21447b374d2f8f2a87089))

### Dependencies

- **deps:** Bump lib0 from 0.2.120 to 0.2.121 in the yjs group ([aeb1f77](https://github.com/ChristopherVR/ooxml/commit/aeb1f774e70099ce7b64de21a4c2f0b654a8313f))
- **deps:** Bump the production-minor-and-patch group with 27 updates ([15b64a7](https://github.com/ChristopherVR/ooxml/commit/15b64a797e8926d8f6631ecc86aa2f3ec5aae743))

## 2026-12-19

_Releases: openteams-react-viewer@3.0.0, openteams-vue-viewer@3.0.0, openteams-angular-viewer@3.0.0, openteams-svelte-viewer@3.0.0, openteams-solid-viewer@3.0.0_

<!-- release-notes: openteams-3.0 -->

Every binding now gives you one shared handle for driving the workspace. That changes what a React
ref and Solid's `Teams()` return, moves Angular to signal inputs, and puts `<teams-app>` inside a
wrapper, so the React, Vue, Angular, Svelte and Solid packages move to 3.0.0. The vanilla package
gains the same handle without a breaking change.

### Breaking changes

- React: a `ref` on `<Teams>` is now a `TeamsHandle`, not the `<teams-app>` element. Replace `ref.current` with `ref.current.element` wherever you use the element, and type the ref as `useRef<TeamsHandle>(null)`.
- React: `<teams-app>` now sits inside a `<div>` with `display: contents`. The div takes no space, but a CSS child selector such as `.panel > teams-app` no longer matches; use `.panel teams-app`.
- Vue: the component's root element is now a `<div>` with `display: contents` around `<teams-app>`. `$el` is that div; use the template ref's `element` for the workspace.
- Vue: a `style` on `<Teams>` lands on that div, which has no box, so it no longer sizes or decorates the workspace. Style the parent element, or use `class`, which is still applied to `<teams-app>`.
- Vue: a CSS child selector such as `.panel > teams-app` no longer matches; use `.panel teams-app`.
- Angular: needs `@angular/core` 17.3 or later (it was 17).
- Angular: the component's inputs are signals. Read `workspace.userName()` instead of `workspace.userName`, and set them from a template or with `componentRef.setInput('userName', name)`; assigning the property no longer works.
- Angular: `ready`, `openFile` and `configChange` are `output()`s, not `EventEmitter`s. `subscribe` works as before; for RxJS operators, wrap them with `outputToObservable` from `@angular/core/rxjs-interop`.
- Angular: the component's `host` is its wrapper `<div>`, not `<teams-app>`. Use `workspace.element`.
- Angular: `TeamsService.client` and `TeamsService.state` are read-only signals. Call `connect`, `follow` or `disconnect` instead of `set`.
- Angular: `<teams-app>` now sits inside a `<div>` with `display: contents`. The div takes no space, but a CSS child selector such as `.panel > teams-app` no longer matches; use `.panel teams-app`.
- Svelte: `<teams-app>` now sits inside a `<div>` with `display: contents`. The div takes no space, but a CSS child selector such as `.panel > teams-app` no longer matches; use `.panel teams-app`.
- Solid: `Teams(props)` returns the host `HTMLDivElement`, not the `<teams-app>` element. Take the element from the new `ref` prop: `<Teams ref={(teams) => use(teams.element)} />`.
- Solid: `<teams-app>` now sits inside a `<div>` with `display: contents`. The div takes no space, but a CSS child selector such as `.panel > teams-app` no longer matches; use `.panel teams-app`.

### Added

- All five: the handle every OpenTeams binding shares: `client`, `getState`, `subscribe`, `connect`, `disconnect`, `selectChannel`, `send`, `startCall`, `leaveCall`, `previewContent`, `focus` and `element`.
- All five: events for client changes, the connection status, errors and sign-in sessions.
- React: `useTeamsState(ref)` follows the workspace on screen, across reconnects; passing a client still works.
- React: `useTeamsBuildingBlocks` and `<TeamsBlock>` place the channel list, messages, composer and call panes in your own layout.
- Vue: `useTeamsState(ref)` follows the workspace on screen, across reconnects.
- Vue: `useTeamsBuildingBlocks` and `<TeamsBlock>` place the channel list, messages, composer and call panes in your own layout.
- Angular: a read-only `state` signal on the component, and `TeamsService.follow(workspace)`, follow the workspace on screen across reconnects.
- Angular: the `teamsBlock` directive and `createTeamsBuildingBlocks` place the channel list, messages, composer and call panes in your own layout.
- Svelte: `bind:state` gives the state of the workspace on screen, across reconnects, as a value runes track; `teamsState(...)` gives the same as a store.
- Svelte: `teamsBuildingBlocks` and the `teamsBlock` action place the channel list, messages, composer and call panes in your own layout.
- Solid: `createTeamsState` follows a client or the workspace on screen as a signal.
- Solid: `createTeamsBuildingBlocks` and `TeamsBlock` place the channel list, messages, composer and call panes in your own layout.
- React: `useTeamsCollaboration(ref)` reports who is in the workspace and the state of the connection.
- React: `useTeamsAssistant(ref, options)` lets your own AI assistant list conversations, read messages and draft one. A draft is posted only after a person approves it. There is no built-in model or chat panel.
- Vue: `useTeamsCollaboration(ref)` reports who is in the workspace and the state of the connection.
- Vue: `useTeamsAssistant(ref, options)` lets your own AI assistant list conversations, read messages and draft one. A draft is posted only after a person approves it. There is no built-in model or chat panel.
- Angular: `injectTeamsCollaboration(workspace)` reports who is in the workspace and the state of the connection.
- Angular: `injectTeamsAssistant(workspace, options)` lets your own AI assistant list conversations, read messages and draft one. A draft is posted only after a person approves it. There is no built-in model or chat panel.
- Svelte: `useTeamsCollaboration(source)` (from `openteams-svelte-viewer/runtime`) reports who is in the workspace and the state of the connection.
- Svelte: `useTeamsAssistant(source, options)` (from `openteams-svelte-viewer/runtime`) lets your own AI assistant list conversations, read messages and draft one. A draft is posted only after a person approves it. There is no built-in model or chat panel.
- Solid: `createTeamsCollaboration(source)` reports who is in the workspace and the state of the connection.
- Solid: `createTeamsAssistant(source, options)` lets your own AI assistant list conversations, read messages and draft one. A draft is posted only after a person approves it. There is no built-in model or chat panel.
- All five: a `theme` option (`light`, `dark` or `auto`), and a shared provider that gives every Office component below it the same theme and language. Teams ignores the shared colours.

### Fixed

- React: `useTeamsState` and `useTeamsBuildingBlocks` follow a workspace that is removed and shown again.
- Svelte: Removing a running workspace inside `{#if}` no longer raises `state_unsafe_mutation`.
- All five: an Add a tab dialog that is reopened quickly stays open.

## 2026-12-19

_Releases: openteams-vanilla-viewer@2.2.0_

### Features

- **teams:** Give the workspace a handle, lifecycle events and blocks ([921e7b5](https://github.com/ChristopherVR/ooxml/commit/921e7b5ff479619c9b2b376c1735585d872445e0))
- **teams:** Run the bindings on the kit's shared state and lifecycle ([085f52e](https://github.com/ChristopherVR/ooxml/commit/085f52eb07783cdf111f5cf1e3ff13a62ac199fc))
- **teams:** Add presence, assistant and shared theme hooks ([b3e3668](https://github.com/ChristopherVR/ooxml/commit/b3e366893bb22dc453805d394f76ebc5066b8dbf))

### Performance

- **ui:** Split the angular, state and teams block helpers out ([f217641](https://github.com/ChristopherVR/ooxml/commit/f217641b22d9d93cef8d13934c5f6114af40c156))

### Documentation

- Point changelog migration links at the release folders ([177d180](https://github.com/ChristopherVR/ooxml/commit/177d1801c577ea9ebcd7b40551c412f0e8b68933))
- **teams:** Document the binding handle, events and building blocks ([a14daf4](https://github.com/ChristopherVR/ooxml/commit/a14daf4964acf0c33ef417c1458001f4391740da))
- **teams:** Cover the shared state store, Angular signals, Svelte runes ([36d2792](https://github.com/ChristopherVR/ooxml/commit/36d279253eea986fdec0bfdb329cfe94c8be077f))
- **teams:** Document collaboration, defaults and the assistant ([301d48d](https://github.com/ChristopherVR/ooxml/commit/301d48df4b9645e49a2f1acdb1a65b5987b84b9d))

### Testing

- Wait longer for code the binding features load on first use ([5b3725e](https://github.com/ChristopherVR/ooxml/commit/5b3725e0b561c816bba57abd5ac8ed40ac16df73))

## 2026-12-16

_Releases: openteams-server@2.1.3, openteams-server@2.1.2_

### Bug Fixes

- **teams:** Let TEAMS_COMPACT_INTERVAL_MIN=0 turn compaction off ([3d4eb09](https://github.com/ChristopherVR/ooxml/commit/3d4eb0903adc763bb11472d2ec9f0268708dc3e7))

### Documentation

- Point changelog migration links at the release folders ([177d180](https://github.com/ChristopherVR/ooxml/commit/177d1801c577ea9ebcd7b40551c412f0e8b68933))

### Dependencies

- **deps:** Bump the production-minor-and-patch group across 1 directory with 20 updates ([5b47e1f](https://github.com/ChristopherVR/ooxml/commit/5b47e1f68b5574b63774d7ca11467335429996b4))

## 2026-12-10

_Releases: openteams-server@2.1.1_

### Bug Fixes

- **pptx:** Close code scanning file-system race and escape alerts ([0367cfa](https://github.com/ChristopherVR/ooxml/commit/0367cfa0b19a7b1fda3c3482ddcae350c959799f))

## 2026-12-05

_Releases: openteams-react-viewer@2.1.0, openteams-vue-viewer@2.1.0, openteams-angular-viewer@2.1.0, openteams-svelte-viewer@2.1.0, openteams-solid-viewer@2.1.0, openteams-vanilla-viewer@2.1.0, openteams-server@2.1.0_

### Documentation

- Move the viewer sites into docs/<product> ([307cb77](https://github.com/ChristopherVR/ooxml/commit/307cb77907807312f7885c7bf01a2fb7b26ba2d5))
- Group the root docs by product ([c3f0193](https://github.com/ChristopherVR/ooxml/commit/c3f019334e159dd2f029239fb4d456bfe1fa6c3a))

### Dependencies

- **deps:** Bump the production-minor-and-patch group across 1 directory with 20 updates ([dcc51b9](https://github.com/ChristopherVR/ooxml/commit/dcc51b9d240dab88bd7e2ec11d9fc9dd557672eb))
- **deps:** Merge the production dependency updates ([#497](https://github.com/ChristopherVR/ooxml/issues/497)) ([82c164d](https://github.com/ChristopherVR/ooxml/commit/82c164dabe4100afab89c5ca682fe5fbbd3ad0b1))

### Chores

- **deps-dev:** Bump the types group across 1 directory with 2 updates ([88ee234](https://github.com/ChristopherVR/ooxml/commit/88ee2341b052787ce76d6dad83d478c9d32e7f75))
- **deps-dev:** Merge the type definition updates ([#495](https://github.com/ChristopherVR/ooxml/issues/495)) ([7267463](https://github.com/ChristopherVR/ooxml/commit/72674639d16814fc077118506200e3a28a8ac901))

## 2026-12-03

_Releases: openteams-server@2.0.3_

### Bug Fixes

- **teams:** Bound the client list of one awareness message on the server ([c3957a4](https://github.com/ChristopherVR/ooxml/commit/c3957a4888040a1649587d23df59d7d066d4547f))
- **teams:** Drop long presence echoes instead of closing the socket ([73feab0](https://github.com/ChristopherVR/ooxml/commit/73feab0806c0d3964f23232afcb0417b1899ea1d))

## 2026-12-02

_Releases: openteams-server@2.0.2_

### Dependencies

- **deps:** Bump the production-minor-and-patch group across 1 directory with 12 updates ([65fb26d](https://github.com/ChristopherVR/ooxml/commit/65fb26db5a45a0adb1ebbafe4b1c301b014ac308))
- **deps:** Merge the production dependency updates ([#532](https://github.com/ChristopherVR/ooxml/issues/532)) ([70baded](https://github.com/ChristopherVR/ooxml/commit/70badeda72462d78cea78d17a3b69b5eaf74b45d))

## 2026-11-28

_Releases: openteams-react-viewer@2.0.2, openteams-vue-viewer@2.0.2, openteams-angular-viewer@2.0.2, openteams-svelte-viewer@2.0.2, openteams-solid-viewer@2.0.2, openteams-vanilla-viewer@2.0.2_

### Documentation

- Show the products in use in animated readme pictures ([9e5ec7c](https://github.com/ChristopherVR/ooxml/commit/9e5ec7c78d005042d2c3c23f24cccb912d036e3b))

## 2026-11-27

<!-- release-notes: 2.5 -->

_Releases: openteams-react-viewer@2.0.1, openteams-vue-viewer@2.0.1, openteams-angular-viewer@2.0.1, openteams-svelte-viewer@2.0.1, openteams-solid-viewer@2.0.1, openteams-vanilla-viewer@2.0.1, openteams-server@2.0.1_

Every OpenTeams package moves to 2.0.1, released with `ooxml-core` 2.5.0 and `ooxml-ui` 2.5.0. Workspace ids may now be as long as the 128-character room limit, the reference server's `/health` body no longer lists its maintenance hooks, and the READMEs of the bindings and the server were rewritten to say what each package does, what it does not do and what it sends over the network. The bindings keep their component and hook APIs, the protocol is unchanged, and OpenTeams stays in beta. There is nothing to migrate.

**[Introducing OOXML 2.5](https://christophervr.github.io/ooxml/releases/2.5/)** tells the story of this release. Every change to OpenTeams is listed in [the release notes](https://christophervr.github.io/ooxml/releases/2.5/#changes-openteams) ([Markdown on GitHub](https://github.com/ChristopherVR/ooxml/blob/main/docs/releases/2.5.md#changes-openteams)).

### Packages

- [`openteams-react-viewer` 2.0.1](packages/react/CHANGELOG.md)
- [`openteams-vue-viewer` 2.0.1](packages/vue/CHANGELOG.md)
- [`openteams-angular-viewer` 2.0.1](packages/angular/CHANGELOG.md)
- [`openteams-svelte-viewer` 2.0.1](packages/svelte/CHANGELOG.md)
- [`openteams-solid-viewer` 2.0.1](packages/solid/CHANGELOG.md)
- [`openteams-vanilla-viewer` 2.0.1](packages/vanilla/CHANGELOG.md)
- [`openteams-server` 2.0.1](server/CHANGELOG.md)
- Released with them: [`ooxml-core` 2.5.0](../../src/core/CHANGELOG.md) and [`ooxml-ui` 2.5.0](../../src/ui/CHANGELOG.md)

## 2026-11-21

<!-- release-notes: 2.0 -->

_Releases: openteams-react-viewer@2.0.0, openteams-vue-viewer@2.0.0, openteams-angular-viewer@2.0.0, openteams-svelte-viewer@2.0.0, openteams-solid-viewer@2.0.0, openteams-vanilla-viewer@2.0.0, openteams-server@2.0.0_

OpenTeams moves every package to its next major version on the same day. Most of the release hardens the reference server and the protocol against hostile peers: private chat membership is decided by the server, calls are bound to the signed-in user, and crafted updates, presence and file names can no longer stall a server or grow its storage. The client and the server now speak Teams protocol version 2 and do not work with 1.x, so deploy them together, after backing up the server's data directory, which the new server migrates on first start. The six bindings keep their component and hook APIs. OpenTeams stays in beta. The [migration guide](https://github.com/ChristopherVR/ooxml/blob/main/docs/releases/2.0/migration.md#openteams) gives the before and after of each step.

**[Introducing OOXML 2.0](https://christophervr.github.io/ooxml/releases/2.0/)** tells the story of this release. Every change to OpenTeams is listed in [the release notes](https://christophervr.github.io/ooxml/releases/2.0/#changes-openteams) ([Markdown on GitHub](https://github.com/ChristopherVR/ooxml/blob/main/docs/releases/2.0.md#changes-openteams)).

### Packages

- [`openteams-react-viewer` 2.0.0](packages/react/CHANGELOG.md)
- [`openteams-vue-viewer` 2.0.0](packages/vue/CHANGELOG.md)
- [`openteams-angular-viewer` 2.0.0](packages/angular/CHANGELOG.md)
- [`openteams-svelte-viewer` 2.0.0](packages/svelte/CHANGELOG.md)
- [`openteams-solid-viewer` 2.0.0](packages/solid/CHANGELOG.md)
- [`openteams-vanilla-viewer` 2.0.0](packages/vanilla/CHANGELOG.md)
- [`openteams-server` 2.0.0](server/CHANGELOG.md)
- Built on [`ooxml-core` 2.0.0](../../src/core/CHANGELOG.md) and [`ooxml-ui` 2.0.0](../../src/ui/CHANGELOG.md)

## 2026-11-16

_Releases: openteams-server@1.1.3_

### Dependencies

- **deps:** Take the open dependency updates in one change ([8eab074](https://github.com/ChristopherVR/ooxml/commit/8eab0749af462b944cda96a92e723132e9031f7a))

## 2026-11-13

_Releases: openteams-react-viewer@1.1.2, openteams-angular-viewer@1.1.2, openteams-vanilla-viewer@1.1.2, openteams-server@1.1.2_

### Documentation

- Correct outdated statements across the repository ([6ea98f5](https://github.com/ChristopherVR/ooxml/commit/6ea98f59c35894f7c2dc3e1037d82b17a482a80c))

## 2026-11-09

_Releases: openteams-server@1.1.1_

### Dependencies

- **deps:** Bump the production-minor-and-patch group with 25 updates ([4046ca3](https://github.com/ChristopherVR/ooxml/commit/4046ca399665d485da35696889c0212cc6526f63))

## 2026-11-06

_Releases: openteams-react-viewer@1.1.1, openteams-vue-viewer@1.1.1, openteams-angular-viewer@1.1.1, openteams-svelte-viewer@1.1.1, openteams-solid-viewer@1.1.1, openteams-vanilla-viewer@1.1.1_

### Documentation

- Disclose every outbound request in PRIVACY.md ([eb1810b](https://github.com/ChristopherVR/ooxml/commit/eb1810bd3dd1ede67a8c4872f3fe5daa64472fe1))

## 2026-11-04

_Releases: openteams-react-viewer@1.1.0, openteams-vue-viewer@1.1.0, openteams-angular-viewer@1.1.0, openteams-svelte-viewer@1.1.0, openteams-solid-viewer@1.1.0, openteams-vanilla-viewer@1.1.0, openteams-server@1.1.0_

### Features

- **embedding:** Connect office products to shared onedrive storage ([b8620c1](https://github.com/ChristopherVR/ooxml/commit/b8620c13a4903aa27fed365d113153cad76ed29f))

### Dependencies

- **deps:** Bump the angular group with 8 updates ([b233fe0](https://github.com/ChristopherVR/ooxml/commit/b233fe0bd00783876e01b5f0c7488a8f9e139fe6))
- **deps:** Merge angular dependency updates ([#234](https://github.com/ChristopherVR/ooxml/issues/234)) ([5c642cf](https://github.com/ChristopherVR/ooxml/commit/5c642cf7e6fc39265778fb062e4b13772af47a8e))
- **deps:** Bump the production-minor-and-patch group with 22 updates ([8e60b14](https://github.com/ChristopherVR/ooxml/commit/8e60b14e1d8ee3a1cb507670caa15a611632ef26))
- **deps:** Merge production dependency updates ([#236](https://github.com/ChristopherVR/ooxml/issues/236)) ([7eb137b](https://github.com/ChristopherVR/ooxml/commit/7eb137b03906ded043ce0e4adf83e01fcdaa44a9))

## 2026-10-29

_Releases: openteams-react-viewer@1.0.0, openteams-vue-viewer@1.0.0, openteams-angular-viewer@1.0.0, openteams-svelte-viewer@1.0.0, openteams-solid-viewer@1.0.0, openteams-vanilla-viewer@1.0.0, openteams-server@1.0.0_

### Features

- **teams:** Release openteams 1.0 on the versioned sync protocol ([e035417](https://github.com/ChristopherVR/ooxml/commit/e035417be1285095f9bbe1b9655743dcd059b55a))
- **teams:** Refuse to start the server without authentication ([d06e213](https://github.com/ChristopherVR/ooxml/commit/d06e213bf2eeba74e087204d768b12f96f31c070))
- **teams:** Enforce authorship, moderators and protocol in the server ([2840145](https://github.com/ChristopherVR/ooxml/commit/28401455bcc11a2342f1a5bdeb9038ca6c31bc69))
- **teams:** Validate meetings, roster, chat members and content size ([05565a0](https://github.com/ChristopherVR/ooxml/commit/05565a0dc83c0a292fa20202fa1be1b54623b7d4))
- **teams:** Scope files, compact rooms and add metrics to the server ([9c2f821](https://github.com/ChristopherVR/ooxml/commit/9c2f821d160f158176b426b9a5a2c7bf3212c083))

### Documentation

- **teams:** Document backups and hardening ([4ffdd3b](https://github.com/ChristopherVR/ooxml/commit/4ffdd3bb3ee1a5b4a5c965edbf1798352e58f352))

### Styling

- Format files from the stability work ([6ebb965](https://github.com/ChristopherVR/ooxml/commit/6ebb965ec54f2424db7297ff89a1fda5066ea280))
- Format visio evidence and teams server files ([3f5e2e0](https://github.com/ChristopherVR/ooxml/commit/3f5e2e0d46da8d8ffac7d61a088b0adb815b293a))

## 2026-10-23

_Releases: openteams-react-viewer@0.2.1, openteams-vue-viewer@0.3.1, openteams-angular-viewer@0.3.1, openteams-svelte-viewer@0.2.1, openteams-solid-viewer@0.3.1, openteams-vanilla-viewer@0.2.1, openteams-server@0.4.1_

### Features

- **server:** Add per-room sync permissions for host applications ([33643ec](https://github.com/ChristopherVR/ooxml/commit/33643ec02d475f4599f21c7ed7f6ac64cdb69acf))

### Refactor

- **teams:** Move bindTeams into ooxml-ui/teams on the binding kit ([fd417a5](https://github.com/ChristopherVR/ooxml/commit/fd417a515f76b580af69acc5b1e319d15d41fee5))

### Dependencies

- **deps:** Bump the production-minor-and-patch group with 22 updates ([02d7713](https://github.com/ChristopherVR/ooxml/commit/02d7713ceb301921fd6c7706138d64f4c10a9d38))
- **deps:** Merge dependency update ([#94](https://github.com/ChristopherVR/ooxml/issues/94)) ([e381aba](https://github.com/ChristopherVR/ooxml/commit/e381abaa11794233cdea85a9dc6d098d4cb338c4))
- **deps:** Bump the angular group with 7 updates ([c3aee14](https://github.com/ChristopherVR/ooxml/commit/c3aee1459d6f86422e51c20819d6203343993ef0))
- **deps:** Merge angular updates ([#90](https://github.com/ChristopherVR/ooxml/issues/90)) ([119c279](https://github.com/ChristopherVR/ooxml/commit/119c279502424ffc0e14a0543c334fc828fccdd5))

### Chores

- **teams:** Commit the server's bin scripts as executable ([#180](https://github.com/ChristopherVR/ooxml/issues/180)) ([0491277](https://github.com/ChristopherVR/ooxml/commit/0491277232a67f83c75ea233a86af1a17bd30ee2))

### Other

- Shared binding kit (wave6-1) ([98ab396](https://github.com/ChristopherVR/ooxml/commit/98ab396a11b31675c0266acd5242060412642bd3))
- Bring origin/main into wave 6 ([2fedfaa](https://github.com/ChristopherVR/ooxml/commit/2fedfaae708c279044fdf86ea192315e366f80da))

## 2026-10-21

_Releases: openteams-server@0.4.0_

### Features

- **server:** Add per-room sync permissions for host applications ([d28fe46](https://github.com/ChristopherVR/ooxml/commit/d28fe46a899c9c8a7a858e87c75346a74308a532))

### Testing

- **teams:** Stop the password hash test failing on a random salt ([e9d36c9](https://github.com/ChristopherVR/ooxml/commit/e9d36c98fc2793d775f072c88cfc2f66cb173f29))

## 2026-10-16

_Releases: openteams-react-viewer@0.2.0, openteams-vue-viewer@0.3.0, openteams-angular-viewer@0.3.0, openteams-svelte-viewer@0.2.0, openteams-solid-viewer@0.3.0, openteams-vanilla-viewer@0.2.0, openteams-server@0.3.0_

### Features

- **teams:** Pass a locale through every binding and demo ([bcea500](https://github.com/ChristopherVR/ooxml/commit/bcea500df4863fc296ff5020a6b6af0f8631d072))
- **teams:** Rate limit, hash and revoke sessions on the server ([32f9921](https://github.com/ChristopherVR/ooxml/commit/32f9921325769c74493517f89a6f0ce8a9b37583))

### Testing

- **teams:** Cover chats, the calendar and reminders in the browser ([544d1f0](https://github.com/ChristopherVR/ooxml/commit/544d1f0adb31802033102e009a66c338bb0c3df6))

### Dependencies

- **deps:** Bump the angular group with 7 updates ([#57](https://github.com/ChristopherVR/ooxml/issues/57)) ([7d7881b](https://github.com/ChristopherVR/ooxml/commit/7d7881bfd9615f32b32fbd5c856402926498a492))
- **deps:** Update production dependencies ([bbd7b53](https://github.com/ChristopherVR/ooxml/commit/bbd7b530c7a15ae48c0c0a2ff4ea7dcdfe2aa9d3))

## 2026-10-15

_Releases: openteams-server@0.2.0_

### Features

- **server:** Admit only the members of a private chat to its room ([e616ed3](https://github.com/ChristopherVR/ooxml/commit/e616ed3287fc3ced6833d139125d85c47c6b5557))
- **teams:** Authenticate users with signed sessions on the server ([8450cb0](https://github.com/ChristopherVR/ooxml/commit/8450cb0cff962c9a1b625fbab980dc6290eb33ef))

### Bug Fixes

- **teams:** Harden the reference server against abuse ([45ea3f7](https://github.com/ChristopherVR/ooxml/commit/45ea3f782957e85e323d0844c179393a5f4080f7))

### Documentation

- **teams:** Document private chats, the calendar and their limits ([02aa753](https://github.com/ChristopherVR/ooxml/commit/02aa75378403f2a8e537276c37f7a539091bfd8a))

## 2026-10-11

_Releases: openteams-react-viewer@0.1.8, openteams-vue-viewer@0.2.4, openteams-angular-viewer@0.2.4, openteams-svelte-viewer@0.1.8, openteams-solid-viewer@0.2.4, openteams-vanilla-viewer@0.1.8, openteams-server@0.1.3_

### Styling

- Fix the oxfmt and oxlint warnings in the viewers ([db0314f](https://github.com/ChristopherVR/ooxml/commit/db0314f319e3d0508960872260792215477d9ca5))

### Dependencies

- **deps:** Bump the production-minor-and-patch group with 5 updates ([#42](https://github.com/ChristopherVR/ooxml/issues/42)) ([fda493e](https://github.com/ChristopherVR/ooxml/commit/fda493e2697908c477ce845019d9c2fe8b591ab2))

## 2026-10-08

_Releases: openteams-react-viewer@0.1.7, openteams-react-viewer@0.1.6, openteams-vue-viewer@0.2.3, openteams-vue-viewer@0.2.2, openteams-angular-viewer@0.2.3, openteams-angular-viewer@0.2.2, openteams-svelte-viewer@0.1.7, openteams-svelte-viewer@0.1.6, openteams-solid-viewer@0.2.3, openteams-solid-viewer@0.2.2, openteams-vanilla-viewer@0.1.7, openteams-vanilla-viewer@0.1.6, openteams-server@0.1.2_

### Bug Fixes

- **teams:** Accept a host class in every binding ([629bb11](https://github.com/ChristopherVR/ooxml/commit/629bb118e6adc0ad21c78a34a60c884586b09869))

### Refactor

- Move the library into src/core, next to src/ui ([3933a88](https://github.com/ChristopherVR/ooxml/commit/3933a88e36784ce5f4bfab0af1ca12eb65d3cd0c))

### Documentation

- Refresh the readmes with webp images and the office suite ([6a800d0](https://github.com/ChristopherVR/ooxml/commit/6a800d062bc911d6c4ea682bdbffa7fc437d1556))

### Chores

- Merge the release commit into the restructure ([efdb30a](https://github.com/ChristopherVR/ooxml/commit/efdb30a34873f71211e11a39f315b5dc3c3cd82c))

## 2026-10-07

_Releases: openteams-react-viewer@0.1.5, openteams-react-viewer@0.1.4, openteams-react-viewer@0.1.3, openteams-vue-viewer@0.2.1, openteams-vue-viewer@0.2.0, openteams-vue-viewer@0.1.3, openteams-angular-viewer@0.2.1, openteams-angular-viewer@0.2.0, openteams-angular-viewer@0.1.3, openteams-svelte-viewer@0.1.5, openteams-svelte-viewer@0.1.4, openteams-svelte-viewer@0.1.3, openteams-solid-viewer@0.2.1, openteams-solid-viewer@0.2.0, openteams-solid-viewer@0.1.3, openteams-vanilla-viewer@0.1.5, openteams-vanilla-viewer@0.1.4, openteams-vanilla-viewer@0.1.3_

### Features

- **teams:** Add embedded content previews ([c127224](https://github.com/ChristopherVR/ooxml/commit/c127224861720dd2d37e24390f940e642588b559))

### Refactor

- Remove remaining relative typescript js suffixes ([e567a4a](https://github.com/ChristopherVR/ooxml/commit/e567a4a8a9abdea5b58d88a7dda7814e311787c9))

## 2026-10-06

_Releases: openteams-react-viewer@0.1.2, openteams-vue-viewer@0.1.2, openteams-angular-viewer@0.1.2, openteams-svelte-viewer@0.1.2, openteams-solid-viewer@0.1.2, openteams-vanilla-viewer@0.1.2_

### Refactor

- Move the library into src/core, next to src/ui ([3933a88](https://github.com/ChristopherVR/ooxml/commit/3933a88e36784ce5f4bfab0af1ca12eb65d3cd0c))

### Chores

- Merge the release commit into the restructure ([efdb30a](https://github.com/ChristopherVR/ooxml/commit/efdb30a34873f71211e11a39f315b5dc3c3cd82c))

## 2026-10-05

_Releases: openteams-react-viewer@0.1.1, openteams-vue-viewer@0.1.1, openteams-angular-viewer@0.1.1, openteams-svelte-viewer@0.1.1, openteams-solid-viewer@0.1.1, openteams-vanilla-viewer@0.1.1, openteams-server@0.1.1_

### Features

- **web-component:** Add the team-workspace app, bindings and reference server (by @ChristopherVR) ([36916ee](https://github.com/ChristopherVR/ooxml/commit/36916eeef144e9260144b5f0e87ddee6c8021b75))
- **release:** Package the bindings as openteams-*-viewer (by @ChristopherVR) ([2d5101e](https://github.com/ChristopherVR/ooxml/commit/2d5101e55f477834b591962409a37b078960dd1a))
- **server:** Ship the reference server as openteams-server (by @ChristopherVR) ([9b49f4d](https://github.com/ChristopherVR/ooxml/commit/9b49f4db57f60fd2c7a2979b32caa2e6fa0010d2))

### Bug Fixes

- **viewers:** Point every package's homepage, bugs and README links at ooxml (by @ChristopherVR) ([e40592e](https://github.com/ChristopherVR/ooxml/commit/e40592e1cc1331c8223e8fcc366041a933435dee))

### Refactor

- **web-component:** Take <teams-app> from ooxml-ui/teams and add oxlint (by @ChristopherVR) ([c8175e9](https://github.com/ChristopherVR/ooxml/commit/c8175e98a795206693c247a499112fb9ee079d15))

### Build & CI

- **deps:** Update all dependencies to latest (by @ChristopherVR) ([e49671d](https://github.com/ChristopherVR/ooxml/commit/e49671d9f2e360b85136b9604c7adaa191b5b288))
- **release:** Release the imported viewers from the root planner (by @ChristopherVR) ([86984f1](https://github.com/ChristopherVR/ooxml/commit/86984f1bbc4f4df828e8f1760586a3f0b7321b0b))
- **pages:** Serve the launcher and every viewer's docs and demos from one site (by @ChristopherVR) ([1048feb](https://github.com/ChristopherVR/ooxml/commit/1048febca7d914d11ca08a0c7a6b4c80622ca867))
- Fix the viewer checks that failed on the first run (by @ChristopherVR) ([2445d3a](https://github.com/ChristopherVR/ooxml/commit/2445d3a58688ea0917b15b48088afa03fc3562b7))

### Chores

- **viewers:** Import the teams-viewer repository with its history (by @ChristopherVR) ([7d29cec](https://github.com/ChristopherVR/ooxml/commit/7d29cecf88ac551cc5a80d2e9e35c65e130ab0de))
