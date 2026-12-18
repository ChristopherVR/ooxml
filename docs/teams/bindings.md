# How the bindings work

Every OpenTeams binding (React, Vue, Angular, Svelte, Solid and vanilla JavaScript) is a thin
lifecycle adapter over one custom element, `<teams-app>`. They all implement the same contract,
`TEAMS_CONTRACT` (in `ooxml-ui/teams`), so the props, events and imperative handle below are the
same in every framework; only the spelling follows each framework's idiom. A behaviour fix lands
once, in the element, and reaches every binding.

```text
your component --props--> binding --changed props--> <teams-app> --> core TeamsClient
your component <--callbacks, emits, outputs-- binding <--events-- <teams-app>
your component <--handle (ref, template ref, component, bind:handle)-- binding
```

## Props

| Prop          | Type                                                  | Notes                                                                                                                      |
| ------------- | ----------------------------------------------------- | -------------------------------------------------------------------------------------------------------------------------- |
| `workspaceId` | `string`                                              | The shared room: 1 to 128 letters, digits, `-` or `_`. Default `demo`.                                                     |
| `userName`    | `string`                                              | Display name.                                                                                                              |
| `userId`      | `string`                                              | Stable id for authorship; by default one remembered in this browser.                                                       |
| `locale`      | `string`                                              | BCP 47 tag such as `de` or `zh-CN`; empty or unknown means English.                                                        |
| `config`      | `TeamsServerConfig \| null`                           | Server settings. `null` clears them; leaving the prop out keeps the settings dialog's choice, or local mode.               |
| `uploadFile`  | `(file, { workspaceId, signal }) => Promise<{ url }>` | Where attachments go; by default the server's `/files` endpoint.                                                           |
| `openers`     | `{ docx?, xlsx?, pptx?, vsdx?, other? }`              | One function per file kind, called with the open-file detail instead of the built-in preview.                              |
| `embeds`      | `{ docx?, xlsx?, pptx?, vsdx?, other? }`              | One function per file kind returning a viewer page URL for the preview pane.                                               |
| `className`   | `string`                                              | Classes of the `<teams-app>` element (see [the host element](#the-host-element)). Vue, Svelte and Solid also take `class`. |

Only values that changed since the last render reach the element, so a framework can pass props
on every render. Changing `workspaceId`, `userName`, `userId` or `config` starts a new client.

## Events

| Event (element)       | Handler          | Detail                                     | When                                                                                      |
| --------------------- | ---------------- | ------------------------------------------ | ----------------------------------------------------------------------------------------- |
| `teams-ready`         | `onReady`        | `{ user: { id, name } }`                   | A client started and knows who the user is (again after every restart).                   |
| `teams-open-file`     | `onOpenFile`     | `(detail, event)`                          | Someone opened an attachment. Call `event.preventDefault()` to open it yourself.          |
| `teams-config-change` | `onConfigChange` | `{ config }`                               | The person saved new server settings in the app.                                          |
| `teams-client-change` | `onClientChange` | `{ client }`                               | A client started (workspace, user or server changed) or stopped (`client` is `null`).     |
| `teams-status-change` | `onStatusChange` | `{ status, mode }`                         | The connection status changed: `disconnected`, `connecting`, `connected` or `error`.      |
| `teams-error`         | `onError`        | `{ kind: 'start' \| 'connection', error }` | A client could not start from the settings, or its connection failed (it keeps retrying). |
| `teams-signed-in`     | `onSignedIn`     | `{ userId, expiresAt? }`                   | Someone signed in on a server that requires accounts.                                     |
| `teams-signed-out`    | `onSignedOut`    | `{ userId }`                               | The person signed out.                                                                    |
| `teams-session-ended` | `onSessionEnded` | `{ userId }`                               | The server ended the session (expired or revoked); the sign-in screen is back.            |

Handlers are read when the event fires, so the latest one always runs without re-binding.
`onReady` and `onError` are also the contract's standard lifecycle callbacks (the same names every
OOXML binding uses); each is delivered once per event.

The argument of `onReady` differs between products. Here it is the `teams-ready` detail,
`{ user: { id, name } }`, and it comes again after every client restart. Word and Visio pass the
binding's handle once per mount, and Excel passes the editor element. To reach the Teams handle,
use the `ref` (or the Angular component itself) rather than the `onReady` argument.

## The handle

Every binding exposes the same imperative handle, `TeamsHandle`. It reads whichever element is
mounted at call time, so one handle serves the whole life of the component.

| Member                              | Before mount              | Does                                                                                      |
| ----------------------------------- | ------------------------- | ----------------------------------------------------------------------------------------- |
| `element`                           | throws (Vue: `undefined`) | The `<teams-app>` element.                                                                |
| `client`                            | `null`                    | The live core client; `null` while signed out or disconnected.                            |
| `getState()`                        | `undefined`               | The state on screen, or `null` while no client runs.                                      |
| `subscribe(listener)`               | throws                    | Calls `listener` after every change and on every client restart; returns the unsubscribe. |
| `connect()`                         | throws                    | Starts the client again (after `disconnect()`, or to reconnect now).                      |
| `disconnect()`                      | does nothing              | Stops the client until `connect()`; the workspace stays on screen.                        |
| `selectChannel(id)`                 | throws                    | Opens a channel or chat as if it was clicked; `false` when an unsaved preview kept it.    |
| `send({ text, files?, mentions? })` | rejects                   | Posts to the selected channel or chat; the composer's draft is not touched.               |
| `startCall(channelId?)`             | throws                    | Opens the call of a channel or chat (default the selected one) at its pre-join screen.    |
| `leaveCall()`                       | does nothing              | Leaves the call.                                                                          |
| `previewContent(detail)`            | throws                    | Shows a website or file in the preview pane without posting it.                           |
| `focus()`                           | does nothing              | Moves the keyboard to the message box, or the app bar when there is none.                 |

The error thrown before mount is `Teams is not mounted`. How you get the handle:

| Framework | Handle                                                                                           |
| --------- | ------------------------------------------------------------------------------------------------ |
| React     | `ref` on `<Teams>` (`useRef<TeamsHandle>(null)`)                                                 |
| Vue       | the template ref of `<Teams>`                                                                    |
| Angular   | the component itself (`viewChild(TeamsWorkspaceComponent)`), or its `handle` property            |
| Svelte    | `bind:handle`, or `bind:this` and its exported functions (`getClient()`, `getStateStore()`, ...) |
| Solid     | the `ref` callback prop: `<Teams ref={setTeams} />`                                              |
| Vanilla   | what `mountTeams` returns (plus `state`, `update` and `destroy`)                                 |

## State: client, handle or element

The contract declares the element's state (`TEAMS_STATE`): the snapshot `<teams-app>` shows,
which follows every client the element starts. Every binding builds one shared **state store**
from it (`subscribe(listener)` and `getSnapshot()`, from the `ooxml-ui/bindings` kit) and puts it
on its handle, so a state hook given only a ref or a handle finds it. The snapshot is `null` before
mount, while no client runs and after unmount, and it keeps working after the user changes server
or signs in again.

A **state source** is anything with `getState()` and `subscribe(listener)`. Three things are one:

- the handle of a mounted binding (read through its shared store);
- a core `TeamsClient` from `createTeams` (the raw hooks create one; you own it, there is no bundled
  UI);
- the `<teams-app>` element itself, through `teamsStateSource(element)`.

`teamsStateStore(source)` (in `ooxml-ui/teams`) returns the shared store of a handle, or wraps a
client or other source in the same store shape. Each binding's state hook reads it:

| Framework | State of the workspace on screen                                                              |
| --------- | --------------------------------------------------------------------------------------------- |
| React     | `useTeamsState(ref)` (`useSyncExternalStore`)                                                 |
| Vue       | `useTeamsState(templateRef)` (a shallow ref)                                                  |
| Solid     | `createTeamsState(handle)` (a signal)                                                         |
| Svelte    | `<Teams bind:state />` (a rune-friendly snapshot), or `fromStore(teamsState(handle)).current` |
| Angular   | the component's `state` signal, or `TeamsService.follow(component)`                           |
| Vanilla   | `mountTeams(...).state` (`subscribe`, `getSnapshot`)                                          |

Every hook also takes a raw client. Use the handle when you want to read the workspace that is on
screen; use the raw client only for a UI of your own.

## The host element

The host class always goes on `<teams-app>` itself, in every binding: React `className`, Vue's
fallthrough `class` (mirrored onto the element), Svelte and Solid `class` or `className`, Angular
`className` and vanilla `mountTeams({ className })`. React, Vue, Svelte, Solid and Angular mount
the element inside a host `<div style="display: contents">`, which generates no box, so the element lays out
exactly as if it were placed directly. In Angular a plain `class` attribute styles the
`<teams-workspace>` host. `<teams-app>` is `display: block; height: 100%`, so give its container a
height.

## Handler names per framework

| Contract handler | React, Solid, vanilla | Vue emit         | Svelte                               | Angular output                    |
| ---------------- | --------------------- | ---------------- | ------------------------------------ | --------------------------------- |
| `onReady`        | `onReady`             | `@ready`         | `onready` or `onReady`               | `(ready)`                         |
| `onOpenFile`     | `onOpenFile`          | `@open-file`     | `onopenfile` or `onOpenFile`         | `(openFile)`: `{ detail, event }` |
| `onConfigChange` | `onConfigChange`      | `@config-change` | `onconfigchange` or `onConfigChange` | `(configChange)`                  |
| `onClientChange` | `onClientChange`      | `@client-change` | `onclientchange` or `onClientChange` | `(clientChange)`                  |
| `onStatusChange` | `onStatusChange`      | `@status-change` | `onstatuschange` or `onStatusChange` | `(statusChange)`                  |
| `onError`        | `onError`             | `@error`         | `onerror` or `onError`               | `(error)`                         |
| `onSignedIn`     | `onSignedIn`          | `@signed-in`     | `onsignedin` or `onSignedIn`         | `(signedIn)`                      |
| `onSignedOut`    | `onSignedOut`         | `@signed-out`    | `onsignedout` or `onSignedOut`       | `(signedOut)`                     |
| `onSessionEnded` | `onSessionEnded`      | `@session-ended` | `onsessionended` or `onSessionEnded` | `(sessionEnded)`                  |

Vue's `@open-file` receives `(detail, event)`. Angular uses signal inputs and outputs (`input()`,
`output()`); outputs carry one value, so `(openFile)` emits `{ detail, event }`.

## Lifecycle and cleanup

- **Mount:** the binding creates `<teams-app>`, applies the props, then the element starts a client
  and fires `teams-client-change`, `teams-ready` and `teams-status-change`.
- **Updates:** changed props are written to the element; a new workspace, user or server replaces
  the client (the old one is destroyed, its offline snapshot kept in localStorage).
- **Unmount:** the binding stops listening and removes the element, which destroys its client,
  closes the sync and signaling connections and leaves any call. The shared state store reads
  `null` from then on and state hooks that follow the handle stop with the component; a client you created with a raw hook is destroyed with its scope
  (React effect, Vue scope, Solid owner, Svelte store's last subscriber, Angular `ngOnDestroy`).
- Call `disconnect()` to go offline without unmounting, and `connect()` to come back.

## Collaboration

Every client of the same `workspaceId` on the same server shares one Yjs document: channels,
messages, reactions, pins, tabs and files sync live, presence shows who is online, and calls are
peer-to-peer WebRTC with signaling through your server. Without a server, local mode shares the
workspace between tabs of one browser. See [Collaboration](/collaboration) and
[Bring your own server](/server). There is no end-to-end encryption: your server can read chat
and files.

## Building blocks

The standalone pieces of the app (channel list, messages, composer, pre-join, call controls and
call stage) can be placed on their own over a client or a mounted handle: see
[Building blocks](/building-blocks).

## Presence, defaults and the assistant

Three features sit beside the component and read the same handle or client in each framework:
presence (`useTeamsCollaboration` and its equivalents), the theme and locale provider, and the
assistant bridge (`useTeamsAssistant`). They are exported from each framework package under its own
names, with `createAssistantBridge` shared by all of them. Teams has no join or leave. The `theme`
prop is applied to the element with `setHostTheme`. See
[Collaboration, defaults and the assistant](/host-features).
