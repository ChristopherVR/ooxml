# Changelog

> **Release notes:** read [what's new across every OOXML package](https://christophervr.github.io/ooxml/releases/latest/),
> with pictures, or [every release post](https://christophervr.github.io/ooxml/releases/).

All notable changes to this package, newest first. Major releases are written by hand; the other
entries are generated from [Conventional Commits](https://www.conventionalcommits.org).

## [3.1.3](https://github.com/ChristopherVR/ooxml/releases/tag/openteams-svelte-viewer@3.1.3) - 2027-01-01

### Documentation

- Refresh the Office overview and all 42 npm package pages ([fd0481b](https://github.com/ChristopherVR/ooxml/commit/fd0481b07cafee8171c2321ef4c375595783412e))

## [3.1.2](https://github.com/ChristopherVR/ooxml/releases/tag/openteams-svelte-viewer@3.1.2) - 2026-12-31

### Documentation

- Refresh the Office overview and all 42 npm package pages ([fd0481b](https://github.com/ChristopherVR/ooxml/commit/fd0481b07cafee8171c2321ef4c375595783412e))

## [3.1.1](https://github.com/ChristopherVR/ooxml/releases/tag/openteams-svelte-viewer@3.1.1) - 2026-12-28

### Styling

- Format Svelte components with oxfmt 0.84 ([71fe811](https://github.com/ChristopherVR/ooxml/commit/71fe811861ecafdbf624e5a217b396c479554e3c))

### Dependencies

- **deps:** Bump the production-minor-and-patch group across 1 directory with 30 updates ([fdb09d8](https://github.com/ChristopherVR/ooxml/commit/fdb09d848ae0ec1172d8484e659025d318e662db))
- **deps:** Merge the production group of 30 updates ([9363c46](https://github.com/ChristopherVR/ooxml/commit/9363c465279b22f689772e85de10b35a46c87a9e))

## [3.1.0](https://github.com/ChristopherVR/ooxml/releases/tag/openteams-svelte-viewer@3.1.0) - 2026-12-23

### Features

- **teams:** Add japanese and korean ([89a0396](https://github.com/ChristopherVR/ooxml/commit/89a03964bd76b2c817385e0750985941dc9d0492))

### Testing

- Load the document tools before the binding tests ([219d243](https://github.com/ChristopherVR/ooxml/commit/219d2433d9f1a6ec1b5ef944b52b30e7c4754882))

### Dependencies

- **deps:** Bump the production-minor-and-patch group with 27 updates ([15b64a7](https://github.com/ChristopherVR/ooxml/commit/15b64a797e8926d8f6631ecc86aa2f3ec5aae743))

## [3.0.0](https://github.com/ChristopherVR/ooxml/releases/tag/openteams-svelte-viewer@3.0.0) - 2026-12-19

<!-- release-notes: openteams-3.0 -->

`<Teams>` gains a handle for driving the workspace and bindable live state. Its props and callbacks work as before; the one thing that can break is CSS that expects `<teams-app>` directly inside your own element.

### Breaking changes

- `<teams-app>` now sits inside a `<div>` with `display: contents`. The div takes no space, but a CSS child selector such as `.panel > teams-app` no longer matches; use `.panel teams-app`.

### Added

- The handle every OpenTeams binding shares: `client`, `getState`, `subscribe`, `connect`, `disconnect`, `selectChannel`, `send`, `startCall`, `leaveCall`, `previewContent`, `focus` and `element`. Get it with `bind:handle`, or call the same members on `bind:this`.
- `bind:state` gives the state of the workspace on screen, across reconnects, as a value runes track; `teamsState(...)` gives the same as a store.
- `teamsBuildingBlocks` and the `teamsBlock` action place the channel list, messages, composer and call panes in your own layout.
- Events for client changes, the connection status, errors and sign-in sessions.
- `useTeamsCollaboration(source)` (from `openteams-svelte-viewer/runtime`) reports who is in the workspace and the state of the connection.
- `useTeamsAssistant(source, options)` (from `openteams-svelte-viewer/runtime`) lets your own AI assistant list conversations, read messages and draft one. A draft is posted only after a person approves it. There is no built-in model or chat panel.
- A `theme` option (`light`, `dark` or `auto`), and `setOfficeDefaults` (from `openteams-svelte-viewer/runtime`) to give every Office component below it the same theme and language. Teams ignores the shared colours.

### Fixed

- Removing a running workspace inside `{#if}` no longer raises `state_unsafe_mutation`.
- An Add a tab dialog that is reopened quickly stays open.

Guides: [Svelte](https://christophervr.github.io/ooxml/teams/frameworks/svelte), [how the bindings work](https://christophervr.github.io/ooxml/teams/bindings) and [building blocks](https://christophervr.github.io/ooxml/teams/building-blocks).

## [2.1.0](https://github.com/ChristopherVR/ooxml/releases/tag/openteams-svelte-viewer@2.1.0) - 2026-12-05

### Documentation

- Move the viewer sites into docs/<product> ([307cb77](https://github.com/ChristopherVR/ooxml/commit/307cb77907807312f7885c7bf01a2fb7b26ba2d5))
- Group the root docs by product ([c3f0193](https://github.com/ChristopherVR/ooxml/commit/c3f019334e159dd2f029239fb4d456bfe1fa6c3a))

### Dependencies

- **deps:** Bump the production-minor-and-patch group across 1 directory with 20 updates ([dcc51b9](https://github.com/ChristopherVR/ooxml/commit/dcc51b9d240dab88bd7e2ec11d9fc9dd557672eb))
- **deps:** Merge the production dependency updates ([#497](https://github.com/ChristopherVR/ooxml/issues/497)) ([82c164d](https://github.com/ChristopherVR/ooxml/commit/82c164dabe4100afab89c5ca682fe5fbbd3ad0b1))

## [2.0.2](https://github.com/ChristopherVR/ooxml/releases/tag/openteams-svelte-viewer@2.0.2) - 2026-11-28

### Documentation

- Show the products in use in animated readme pictures ([9e5ec7c](https://github.com/ChristopherVR/ooxml/commit/9e5ec7c78d005042d2c3c23f24cccb912d036e3b))

## [2.0.1](https://github.com/ChristopherVR/ooxml/releases/tag/openteams-svelte-viewer@2.0.1) - 2026-11-27

### Bug Fixes

- **teams:** Accept workspace ids up to the 128-character room limit ([66d9e54](https://github.com/ChristopherVR/ooxml/commit/66d9e54ae76010beef52939d857cacf4da95ee9d))

### Documentation

- Rewrite the OpenTeams viewer and server READMEs ([15e0b11](https://github.com/ChristopherVR/ooxml/commit/15e0b11b2dcf26edfe165577124e6a47b0ecc79e))

### Dependencies

- **deps:** Bump the production-minor-and-patch group with 19 updates ([8b8f178](https://github.com/ChristopherVR/ooxml/commit/8b8f1780e565ac02151ddad4f58e3c74903ab2f8))
- **deps:** Update compatible production dependencies ([69e7fba](https://github.com/ChristopherVR/ooxml/commit/69e7fba6a231e6b0461ed91840582667ae3d6012))
- **deps:** Bump the production-minor-and-patch group across 1 directory with 3 updates ([#328](https://github.com/ChristopherVR/ooxml/issues/328)) ([38becc0](https://github.com/ChristopherVR/ooxml/commit/38becc0cdb61a88f8282f14617a1778f4ffaef5b))

### Chores

- **ci:** Integrate Office fixes and dependency updates ([3d436e0](https://github.com/ChristopherVR/ooxml/commit/3d436e0c7505cee722dafa343e5c6c2b290e5e24))

## [2.0.0](https://github.com/ChristopherVR/ooxml/releases/tag/openteams-svelte-viewer@2.0.0) - 2026-11-21

<!-- release-notes: 2.0 -->

For Svelte 5 apps, the `Teams.svelte` component and the `teamsStore` store from `openteams-svelte-viewer/runtime` are unchanged. What changes is underneath them: the client speaks Teams protocol version 2, private chats get new ids and their membership is decided by the server, and a crafted update can no longer stall the page. Deploy this release and `openteams-server` 2.0.0 (or your own server, updated to protocol 2) in one step, and let clients finish syncing first, because changes still unsent at the upgrade are discarded. Upgrade together with the packages under "Released together", and read the [migration guide](https://github.com/ChristopherVR/ooxml/blob/main/docs/releases/2.0/migration.md#openteams) before you deploy.

**[Introducing OOXML 2.0](https://christophervr.github.io/ooxml/releases/2.0/)** tells the story of this release. Every change to OpenTeams is listed in [the release notes](https://christophervr.github.io/ooxml/releases/2.0/#changes-openteams) ([Markdown on GitHub](https://github.com/ChristopherVR/ooxml/blob/main/docs/releases/2.0.md#changes-openteams)).

### Released together

- [`ooxml-core` 2.0.0](https://github.com/ChristopherVR/ooxml/blob/main/src/core/CHANGELOG.md): `ooxml-core/teams`, the client behind this package: protocol 2, the new chat ids and the update budget.
- [`ooxml-ui` 2.0.0](https://github.com/ChristopherVR/ooxml/blob/main/src/ui/CHANGELOG.md): the `<teams-app>` element and the Teams primitives this package renders.
- [`openteams-server` 2.0.0](https://github.com/ChristopherVR/ooxml/blob/main/viewers/teams/server/CHANGELOG.md): the reference server that speaks protocol 2; deploy it with this release.
- [`openteams-react-viewer` 2.0.0](https://github.com/ChristopherVR/ooxml/blob/main/viewers/teams/packages/react/CHANGELOG.md): the same release for React apps.
- [`openteams-vue-viewer` 2.0.0](https://github.com/ChristopherVR/ooxml/blob/main/viewers/teams/packages/vue/CHANGELOG.md): the same release for Vue apps.
- [`openteams-angular-viewer` 2.0.0](https://github.com/ChristopherVR/ooxml/blob/main/viewers/teams/packages/angular/CHANGELOG.md): the same release for Angular apps.
- [`openteams-solid-viewer` 2.0.0](https://github.com/ChristopherVR/ooxml/blob/main/viewers/teams/packages/solid/CHANGELOG.md): the same release for Solid apps.
- [`openteams-vanilla-viewer` 2.0.0](https://github.com/ChristopherVR/ooxml/blob/main/viewers/teams/packages/vanilla/CHANGELOG.md): the same release for pages without a framework.

## [1.1.1](https://github.com/ChristopherVR/ooxml/releases/tag/openteams-svelte-viewer@1.1.1) - 2026-11-06

### Documentation

- Disclose every outbound request in PRIVACY.md ([eb1810b](https://github.com/ChristopherVR/ooxml/commit/eb1810bd3dd1ede67a8c4872f3fe5daa64472fe1))

## [1.1.0](https://github.com/ChristopherVR/ooxml/releases/tag/openteams-svelte-viewer@1.1.0) - 2026-11-04

### Features

- **embedding:** Connect office products to shared onedrive storage ([b8620c1](https://github.com/ChristopherVR/ooxml/commit/b8620c13a4903aa27fed365d113153cad76ed29f))

### Dependencies

- **deps:** Bump the production-minor-and-patch group with 22 updates ([8e60b14](https://github.com/ChristopherVR/ooxml/commit/8e60b14e1d8ee3a1cb507670caa15a611632ef26))
- **deps:** Merge production dependency updates ([#236](https://github.com/ChristopherVR/ooxml/issues/236)) ([7eb137b](https://github.com/ChristopherVR/ooxml/commit/7eb137b03906ded043ce0e4adf83e01fcdaa44a9))

## [1.0.0](https://github.com/ChristopherVR/ooxml/releases/tag/openteams-svelte-viewer@1.0.0) - 2026-10-29

### Features

- **teams:** Release openteams 1.0 on the versioned sync protocol ([e035417](https://github.com/ChristopherVR/ooxml/commit/e035417be1285095f9bbe1b9655743dcd059b55a))

## [0.2.1](https://github.com/ChristopherVR/ooxml/releases/tag/openteams-svelte-viewer@0.2.1) - 2026-10-23

### Other

- Shared binding kit (wave6-1) ([98ab396](https://github.com/ChristopherVR/ooxml/commit/98ab396a11b31675c0266acd5242060412642bd3))

### Refactor

- **teams:** Move bindTeams into ooxml-ui/teams on the binding kit ([fd417a5](https://github.com/ChristopherVR/ooxml/commit/fd417a515f76b580af69acc5b1e319d15d41fee5))

## [0.2.0](https://github.com/ChristopherVR/ooxml/releases/tag/openteams-svelte-viewer@0.2.0) - 2026-10-16

### Features

- **teams:** Pass a locale through every binding and demo ([bcea500](https://github.com/ChristopherVR/ooxml/commit/bcea500df4863fc296ff5020a6b6af0f8631d072))

### Testing

- **teams:** Cover chats, the calendar and reminders in the browser ([544d1f0](https://github.com/ChristopherVR/ooxml/commit/544d1f0adb31802033102e009a66c338bb0c3df6))

## [0.1.8](https://github.com/ChristopherVR/ooxml/releases/tag/openteams-svelte-viewer@0.1.8) - 2026-10-11

### Styling

- Fix the oxfmt and oxlint warnings in the viewers ([db0314f](https://github.com/ChristopherVR/ooxml/commit/db0314f319e3d0508960872260792215477d9ca5))

### Dependencies

- **deps:** Bump the production-minor-and-patch group with 5 updates ([#42](https://github.com/ChristopherVR/ooxml/issues/42)) ([fda493e](https://github.com/ChristopherVR/ooxml/commit/fda493e2697908c477ce845019d9c2fe8b591ab2))

## [0.1.7](https://github.com/ChristopherVR/ooxml/releases/tag/openteams-svelte-viewer@0.1.7) - 2026-10-08

### Documentation

- Refresh the readmes with webp images and the office suite ([6a800d0](https://github.com/ChristopherVR/ooxml/commit/6a800d062bc911d6c4ea682bdbffa7fc437d1556))

## [0.1.6](https://github.com/ChristopherVR/ooxml/releases/tag/openteams-svelte-viewer@0.1.6) - 2026-10-08

### Bug Fixes

- **teams:** Accept a host class in every binding ([629bb11](https://github.com/ChristopherVR/ooxml/commit/629bb118e6adc0ad21c78a34a60c884586b09869))

## [0.1.5](https://github.com/ChristopherVR/ooxml/releases/tag/openteams-svelte-viewer@0.1.5) - 2026-10-07

### Refactor

- Remove remaining relative typescript js suffixes ([e567a4a](https://github.com/ChristopherVR/ooxml/commit/e567a4a8a9abdea5b58d88a7dda7814e311787c9))

## [0.1.4](https://github.com/ChristopherVR/ooxml/releases/tag/openteams-svelte-viewer@0.1.4) - 2026-10-07

## [0.1.3](https://github.com/ChristopherVR/ooxml/releases/tag/openteams-svelte-viewer@0.1.3) - 2026-10-07

## [0.1.2](https://github.com/ChristopherVR/ooxml/releases/tag/openteams-svelte-viewer@0.1.2) - 2026-10-06

### Refactor

- Move the library into src/core, next to src/ui ([3933a88](https://github.com/ChristopherVR/ooxml/commit/3933a88e36784ce5f4bfab0af1ca12eb65d3cd0c))

### Chores

- Merge the release commit into the restructure ([efdb30a](https://github.com/ChristopherVR/ooxml/commit/efdb30a34873f71211e11a39f315b5dc3c3cd82c))

## [0.1.1](https://github.com/ChristopherVR/ooxml/releases/tag/openteams-svelte-viewer@0.1.1) - 2026-10-05

### Features

- **web-component:** Add the team-workspace app, bindings and reference server (by @ChristopherVR) ([36916ee](https://github.com/ChristopherVR/ooxml/commit/36916eeef144e9260144b5f0e87ddee6c8021b75))
- **release:** Package the bindings as openteams-*-viewer (by @ChristopherVR) ([2d5101e](https://github.com/ChristopherVR/ooxml/commit/2d5101e55f477834b591962409a37b078960dd1a))

### Bug Fixes

- **viewers:** Point every package's homepage, bugs and README links at ooxml (by @ChristopherVR) ([e40592e](https://github.com/ChristopherVR/ooxml/commit/e40592e1cc1331c8223e8fcc366041a933435dee))

### Refactor

- **web-component:** Take <teams-app> from ooxml-ui/teams and add oxlint (by @ChristopherVR) ([c8175e9](https://github.com/ChristopherVR/ooxml/commit/c8175e98a795206693c247a499112fb9ee079d15))

### Build & CI

- **release:** Release the imported viewers from the root planner (by @ChristopherVR) ([86984f1](https://github.com/ChristopherVR/ooxml/commit/86984f1bbc4f4df828e8f1760586a3f0b7321b0b))
- **pages:** Serve the launcher and every viewer's docs and demos from one site (by @ChristopherVR) ([1048feb](https://github.com/ChristopherVR/ooxml/commit/1048febca7d914d11ca08a0c7a6b4c80622ca867))
- Fix the viewer checks that failed on the first run (by @ChristopherVR) ([2445d3a](https://github.com/ChristopherVR/ooxml/commit/2445d3a58688ea0917b15b48088afa03fc3562b7))

### Chores

- **viewers:** Import the teams-viewer repository with its history (by @ChristopherVR) ([7d29cec](https://github.com/ChristopherVR/ooxml/commit/7d29cecf88ac551cc5a80d2e9e35c65e130ab0de))

