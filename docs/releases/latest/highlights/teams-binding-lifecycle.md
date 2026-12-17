---
title: OpenTeams bindings get a handle, live state and building blocks
product: teams
date: 2026-12-18
---

Every OpenTeams binding now exposes the same imperative handle on its ref, template ref, Angular
component, Svelte `bind:handle` or `mountTeams` result: read the live client and state, open a
channel, post a message, start or leave a call, go offline and reconnect, or move the keyboard to
the message box. State hooks such as React `useTeamsState(ref)`, Vue `useTeamsState`, Solid
`createTeamsState`, Svelte `teamsState` and the Angular component's `state` signal follow the
workspace on screen, even after it reconnects to another server or someone signs in again. New
events report client changes, the connection status, errors and sign-in sessions.

The standalone pieces of the workspace (channel list, messages, composer, pre-join, call controls
and call stage) can now be placed in your own layout as building blocks, over a mounted workspace
or a client of your own, in React, Vue, Angular, Svelte, Solid and plain JavaScript.

Learn more: [How the bindings work](../../../teams/bindings.md) and
[Building blocks](../../../teams/building-blocks.md)
