# Angular

`openteams-angular-viewer` (peer: `@angular/core` 17.3 or later) gives you a standalone
`<teams-workspace>` component that is also the imperative handle and carries a `state` signal, an
injectable `TeamsService`, and the `teamsBlock` directive for the
[building blocks](/building-blocks).

```bash
npm install openteams-angular-viewer
```

The package is a bundled ES module with its decorators applied at runtime, so the consuming app
needs the Angular JIT compiler.

## The component

```ts
import { Component } from '@angular/core';
import { TeamsWorkspaceComponent, type TeamsErrorDetail } from 'openteams-angular-viewer';

@Component({
	standalone: true,
	imports: [TeamsWorkspaceComponent],
	template: `<teams-workspace
		workspaceId="acme"
		userName="Ada"
		[config]="config"
		(error)="onError($event)"
		(openFile)="onOpen($event.detail, $event.event)"
	/>`,
})
export class WorkspaceComponent {
	config = {
		mode: 'server' as const,
		syncUrl: 'wss://teams.example.com/sync',
		signalingUrl: 'wss://teams.example.com/signal',
		iceServers: [{ urls: 'stun:stun.example.com:3478' }],
	};
	onError({ kind, error }: TeamsErrorDetail) {
		console.warn(kind, error.message);
	}
	onOpen(detail: { url: string | undefined }, event: Event) {
		console.log(detail.url);
	}
}
```

The inputs and outputs are Angular signal inputs and outputs (`input()`, `output()`), so templates
bind them as usual (`[workspaceId]`, `(openFile)`), but code cannot assign an input as a property:
pass values through the template (or `setInput` on a `ComponentRef`).

Inputs: `workspaceId`, `userName`, `userId`, `locale`, `config`, `uploadFile`, `openers`, `embeds`
([table](/bindings#props)) and `className` (classes of the `<teams-app>` element, which sits in a
`display: contents` `<div>`; a plain `class` attribute styles the `<teams-workspace>` host).

| Output         | Emits                   | When                                                                        |
| -------------- | ----------------------- | --------------------------------------------------------------------------- |
| `ready`        | `{ user }`              | A client started and knows the user.                                        |
| `openFile`     | `{ detail, event }`     | An attachment was opened; `event.preventDefault()` takes over.              |
| `configChange` | `{ config }`            | New server settings were saved in the app.                                  |
| `clientChange` | `{ client }`            | A client started or stopped (`null`).                                       |
| `statusChange` | `{ status, mode }`      | The connection status changed.                                              |
| `error`        | `{ kind, error }`       | A client could not start (`start`) or its connection failed (`connection`). |
| `signedIn`     | `{ userId, expiresAt }` | Someone signed in (servers with accounts).                                  |
| `signedOut`    | `{ userId }`            | The person signed out.                                                      |
| `sessionEnded` | `{ userId }`            | The server ended the session.                                               |

Angular outputs carry one value, so `openFile` emits `{ detail, event }` where the other bindings
call `onOpenFile(detail, event)`.

## The handle and the state signal

The component is a `TeamsHandle`; reach it with `viewChild` (or `@ViewChild`). Its `handle`
property holds the same members as one plain object, handy to pass on:

```ts
@Component({
	standalone: true,
	imports: [TeamsWorkspaceComponent],
	template: `
		<button (click)="teams().startCall()">Call</button>
		<span>{{ teams().state()?.channels?.length }} channels</span>
		<teams-workspace workspaceId="acme" userName="Ada" />
	`,
})
export class Shell {
	readonly teams = viewChild.required(TeamsWorkspaceComponent);
}
```

Members: `element`, `client`, `getState()`, `subscribe(listener)`, `connect()`, `disconnect()`,
`selectChannel(id)`, `send(input)`, `startCall(channelId?)`, `leaveCall()`,
`previewContent(detail)` and `focus()`. Before `ngAfterViewInit`, `client` is `null` and the calls
that need the element throw `Teams is not mounted`.

`state` is a read-only Angular signal with the workspace on screen, mirrored from the binding's shared
state store: it follows every client the element starts and is `null` before mount, while no
client runs and after destroy. Use it in `computed()` and `effect()` like any signal.

## The service

```ts
import { TeamsService } from 'openteams-angular-viewer';

@Component({ providers: [TeamsService], template: `...` })
export class Panel {
	constructor(readonly teams: TeamsService) {
		teams.connect({ workspaceId: 'acme', user: { id: 'u1', name: 'Ada' }, config });
	}
}
// template: teams.state()?.channels, teams.client()?.send({ text: 'hi' })
```

`client` and `state` are read-only signals. `connect(options)` creates and owns a client;
`follow(source)` follows a client or a `<teams-workspace>` it does not own instead (its state and
client follow the workspace on screen, through the store the component carries, so it can be
called before the component has mounted and keeps following when it remounts). `disconnect()` (also called on destroy) releases the client it owns or stops
following.

## Building blocks

```ts
@Component({
	standalone: true,
	imports: [TeamsWorkspaceComponent, TeamsBlockDirective],
	template: `
		<div teamsBlock="channels" [teamsBlocks]="blocks"></div>
		<teams-workspace workspaceId="acme" userName="Ada" />
	`,
})
export class Layout implements AfterViewInit, OnDestroy {
	@ViewChild(TeamsWorkspaceComponent) teams!: TeamsWorkspaceComponent;
	readonly blocks = createTeamsBuildingBlocks();
	ngAfterViewInit() {
		this.blocks.setSource(this.teams);
	}
	ngOnDestroy() {
		this.blocks.destroy();
	}
}
```

See [Building blocks](/building-blocks).

## Cleanup

Destroying the component stops its listeners; the element leaves the DOM with the view, which
destroys its client, closes the connections and leaves any call. `TeamsService` disconnects on
destroy; destroy building blocks in `ngOnDestroy`. Call `disconnect()` to go offline without
destroying the component.

## Collaboration

Everyone who opens the same `workspaceId` against the same server shares one Yjs workspace:
channels, messages, reactions, pins and files sync live, presence shows who is online and typing,
and calls are peer-to-peer WebRTC with signaling through your server. Without `config`, local mode
shares the workspace between tabs of one browser. See [Collaboration](/collaboration) and
[Bring your own server](/server). There is no end-to-end encryption.

The [Angular demo](/demo-angular/){target="_self"} is `demos/teams/angular`.

## Presence, defaults and the assistant

`openteams-angular-viewer` exports `injectTeamsCollaboration`, `injectTeamsAssistant`,
`provideOfficeDefaults`, `injectOfficeDefaults`, `createAssistantBridge` and the types. Pass the
`viewChild` of `TeamsWorkspaceComponent` to the injectors. A provider gives `theme` and `locale`
to every workspace below it, and the `theme` input on the component wins:

```ts
import { viewChild } from '@angular/core';
import { bootstrapApplication } from '@angular/platform-browser';
import { injectTeamsCollaboration, provideOfficeDefaults, TeamsWorkspaceComponent } from 'openteams-angular-viewer';

bootstrapApplication(App, { providers: [provideOfficeDefaults({ theme: 'dark', locale: 'de' })] });

// In a component's field initialiser
readonly workspace = viewChild(TeamsWorkspaceComponent);
readonly presence = injectTeamsCollaboration(this.workspace); // presence().status
```

See [Collaboration, defaults and the assistant](/host-features) for the rules and the assistant.
