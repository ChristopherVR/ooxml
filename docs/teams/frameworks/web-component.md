# Web component

`<teams-app>` is a standard custom element, so a page without any framework (or with one this
project has no binding for) can use it directly. It ships in `openteams-vanilla-viewer` (and in
`ooxml-ui/teams`); every framework binding wraps this same element.

```bash
npm install openteams-vanilla-viewer
```

## Markup

```html
<script type="module">
	import { defineTeamsApp } from 'openteams-vanilla-viewer';
	defineTeamsApp();
</script>

<teams-app
	workspace-id="acme"
	user-name="Ada"
	server-config='{"mode":"local","iceServers":[]}'
	style="display: block; height: 100vh"
></teams-app>
```

Attributes: `workspace-id`, `user-name`, `user-id`, `locale` and `server-config` (JSON).
Properties: `config` (an object, preferred over the attribute), `uploadFile`, `openers`, `embeds`.
Leave the server settings out and the element offers its settings dialog, or runs in local mode.

## Events

```ts
const app = document.querySelector('teams-app')!;
app.addEventListener('teams-ready', (e) => console.log('ready as', e.detail.user.name));
app.addEventListener('teams-status-change', (e) => console.log(e.detail.status));
app.addEventListener('teams-error', (e) => console.warn(e.detail.kind, e.detail.error));
app.addEventListener('teams-open-file', (e) => {
	e.preventDefault(); // open it yourself
	window.open(e.detail.url);
});
```

All events bubble and are composed: `teams-ready`, `teams-open-file` (cancelable),
`teams-config-change`, `teams-client-change`, `teams-status-change`, `teams-error`,
`teams-signed-in`, `teams-signed-out` and `teams-session-ended`. Details are on
[How the bindings work](/bindings#events).

## Methods and state

```ts
app.client; // the live core client, or null
app.getState(); // the state on screen, or null
const stop = app.subscribeState(() => render(app.getState())); // follows client restarts
app.openChannel(channelId);
app.startCall();
app.disconnect(); // offline until app.connect()
app.focusWorkspace();
app.previewContent({ attachment: { name: 'Site', kind: 'other', mime: 'text/html' }, url });
```

## Lifecycle

Connecting the element starts a client once it knows the user (a `user-name`, a remembered
identity, or a sign-in on servers that require accounts). Changing the workspace, user or server
replaces the client. Removing the element from the page destroys its client, closes the sync and
signaling connections and leaves any call.

## Collaboration

Everyone who opens the same workspace against the same server shares one Yjs workspace, with
presence and peer-to-peer calls; local mode shares it between tabs of one browser. See
[Collaboration](/collaboration) and [Bring your own server](/server). There is no end-to-end
encryption.

For a mount function with prop diffing, use [`mountTeams`](/frameworks/vanilla); for building
blocks, see [Building blocks](/building-blocks).

## Theme

`<teams-app>` has a method, `setHostTheme(theme)`, which the framework bindings use for their
`theme` prop. It takes `'light'`, `'dark'`, `'auto'` (follow the page) or `undefined`. A value you
set wins over the theme the person saved, and `undefined` gives the saved theme back. The method is
in the same package as `defineTeamsApp`, `openteams-vanilla-viewer`:

```js
import { defineTeamsApp } from 'openteams-vanilla-viewer';

defineTeamsApp();
const el = document.querySelector('teams-app');
el.setHostTheme('dark'); // wins over the saved theme
el.setHostTheme(undefined); // the saved theme applies again
```

The element has no presence or assistant of its own. Use `createTeamsCollaboration` and
`createTeamsAssistant` from the same package with the element. See
[Collaboration, defaults and the assistant](/host-features).
