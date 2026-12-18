---
title: OpenTeams bindings get a handle, live state and building blocks
product: teams
date: 2026-12-18
---

Every OpenTeams binding now exposes the same imperative handle on its ref, template ref, Angular
component, Svelte `bind:handle` or `mountTeams` result: read the live client and state, open a
channel, post a message, start or leave a call, go offline and reconnect, or move the keyboard to
the message box. Every binding also carries one shared state store for the workspace on screen,
which keeps following it after it reconnects to another server or someone signs in again: React
and Vue read it with `useTeamsState(ref)`, Solid with `createTeamsState`, Svelte with
`<Teams bind:state />` (a value runes track), Angular with the component's `state` signal and
vanilla JavaScript with `mountTeams(...).state`. New events report client changes, the connection
status, errors and sign-in sessions, with `onReady` and `onError` under the same names as the
other OOXML bindings. The Angular component now uses signal inputs and outputs.

The standalone pieces of the workspace (channel list, messages, composer, pre-join, call controls
and call stage) can now be placed in your own layout as building blocks, over a mounted workspace
or a client of your own, in React, Vue, Angular, Svelte, Solid and plain JavaScript.

**Upgrading:** the React, Vue, Angular, Svelte and Solid packages move to 3.0.0. A React `ref` is
now the handle, so the element is `ref.current.element`; Solid's `Teams()` returns its host `<div>`;
Angular needs 17.3 or later, with inputs read as signals; and in all five `<teams-app>` sits inside
a `<div>` without a box, so write `.panel teams-app` rather than `.panel > teams-app`, and in Vue
use `class` or style the parent. Each package's changelog lists what to change.

Learn more: [How the bindings work](../../../teams/bindings.md) and
[Building blocks](../../../teams/building-blocks.md)
