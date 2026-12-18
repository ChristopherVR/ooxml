# Angular

`openteams-angular-viewer` (Peer: `@angular/core` ab Version 17.3) stellt Ihnen eine eigenständige Komponente
`<teams-workspace>` bereit, die zugleich das imperative Handle ist und ein `state`-Signal mitführt, außerdem einen
injizierbaren `TeamsService` und die Direktive `teamsBlock` für die [Bausteine](/de/building-blocks).

```bash
npm install openteams-angular-viewer
```

Das Paket ist ein gebündeltes ES-Modul, dessen Decorators zur Laufzeit angewendet werden. Die verwendende App
braucht daher den JIT-Compiler von Angular.

## Die Komponente {#the-component}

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

Die Eingaben und Ausgaben sind Signal-Inputs und Signal-Outputs von Angular (`input()`, `output()`). Templates binden sie
daher wie gewohnt (`[workspaceId]`, `(openFile)`), aber Code kann einer Eingabe keinen Wert als Eigenschaft zuweisen:
übergeben Sie Werte über das Template (oder `setInput` auf einer `ComponentRef`).

Eingaben: `workspaceId`, `userName`, `userId`, `locale`, `config`, `uploadFile`, `openers` und `embeds`
([Tabelle](/de/bindings#props)) sowie `className` (Klassen des Elements `<teams-app>`, das in einem
`<div>` mit `display: contents` sitzt; ein einfaches Attribut `class` formatiert den Host `<teams-workspace>`).

| Ausgabe        | Gibt aus                | Wann                                                                                               |
| -------------- | ----------------------- | -------------------------------------------------------------------------------------------------- |
| `ready`        | `{ user }`              | Ein Client wurde gestartet und kennt den Benutzer.                                                 |
| `openFile`     | `{ detail, event }`     | Ein Anhang wurde geöffnet; `event.preventDefault()` übernimmt die Kontrolle.                       |
| `configChange` | `{ config }`            | Neue Servereinstellungen wurden in der App gespeichert.                                            |
| `clientChange` | `{ client }`            | Ein Client wurde gestartet oder beendet (`null`).                                                  |
| `statusChange` | `{ status, mode }`      | Der Verbindungsstatus hat sich geändert.                                                           |
| `error`        | `{ kind, error }`       | Ein Client konnte nicht starten (`start`) oder seine Verbindung ist fehlgeschlagen (`connection`). |
| `signedIn`     | `{ userId, expiresAt }` | Jemand hat sich angemeldet (Server mit Konten).                                                    |
| `signedOut`    | `{ userId }`            | Die Person hat sich abgemeldet.                                                                    |
| `sessionEnded` | `{ userId }`            | Der Server hat die Sitzung beendet.                                                                |

Angular-Ausgaben tragen genau einen Wert, daher gibt `openFile` `{ detail, event }` aus, wo die anderen Bindings
`onOpenFile(detail, event)` aufrufen.

## Das Handle und das State-Signal {#the-handle-and-the-state-signal}

Die Komponente ist ein `TeamsHandle`; erreichen Sie sie mit `viewChild` (oder `@ViewChild`). Ihre Eigenschaft
`handle` enthält dieselben Member als ein einfaches Objekt, praktisch zum Weitergeben:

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

Die Member sind: `element`, `client`, `getState()`, `subscribe(listener)`, `connect()`, `disconnect()`,
`selectChannel(id)`, `send(input)`, `startCall(channelId?)`, `leaveCall()`,
`previewContent(detail)` und `focus()`. Vor `ngAfterViewInit` ist `client` `null`, und die Aufrufe,
die das Element brauchen, werfen `Teams is not mounted`.

`state` ist ein schreibgeschütztes Angular-Signal mit dem Arbeitsbereich auf dem Bildschirm, gespiegelt aus dem
gemeinsamen State-Store des Bindings: Es folgt jedem Client, den das Element startet, und ist vor dem Einbinden,
solange kein Client läuft, und nach dem Zerstören `null`. Verwenden Sie es in `computed()` und `effect()` wie jedes
andere Signal.

## Der Service {#the-service}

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

`client` und `state` sind schreibgeschützte Signale. `connect(options)` erzeugt einen Client und besitzt ihn;
`follow(source)` folgt stattdessen einem Client oder einem `<teams-workspace>`, den er nicht besitzt (sein Zustand
und sein Client folgen dem Arbeitsbereich auf dem Bildschirm, über den Store, den die Komponente mitführt; daher
lässt sich der Aufruf vor dem Einbinden der Komponente machen, und er folgt weiter, wenn die Komponente erneut
eingebunden wird). `disconnect()` (wird auch beim Zerstören aufgerufen) gibt den Client frei, den er besitzt, oder
beendet das Folgen.

## Bausteine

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

Siehe [Bausteine](/de/building-blocks).

## Aufräumen

Das Zerstören der Komponente beendet ihre Listener; das Element verlässt mit der View den DOM, was seinen Client
zerstört, die Verbindungen schließt und jeden Anruf verlässt. `TeamsService` trennt beim Zerstören die Verbindung;
zerstören Sie Bausteine in `ngOnDestroy`. Rufen Sie `disconnect()` auf, um offline zu gehen, ohne die Komponente
zu zerstören.

## Zusammenarbeit

Alle, die über denselben Server dieselbe `workspaceId` öffnen, teilen einen Yjs-Arbeitsbereich: Kanäle,
Nachrichten, Reaktionen, Anheftungen und Dateien synchronisieren sich live, die Präsenz zeigt, wer online ist und
tippt, und Anrufe laufen Peer-to-Peer über WebRTC, mit Signalisierung über Ihren Server. Ohne `config` teilt der
lokale Modus den Arbeitsbereich zwischen Tabs eines Browsers. Siehe [Zusammenarbeit](/de/collaboration) und
[Eigenen Server mitbringen](/de/server). Es gibt keine Ende-zu-Ende-Verschlüsselung.

Die [Angular-Demo](/demo-angular/){target="_self"} ist `demos/teams/angular`.

## Präsenz, Voreinstellungen und Assistent

`openteams-angular-viewer` exportiert `injectTeamsCollaboration`, `injectTeamsAssistant`,
`provideOfficeDefaults`, `injectOfficeDefaults`, `createAssistantBridge` und die Typen. Übergeben Sie das
`viewChild` von `TeamsWorkspaceComponent` an die Injectors. Ein Provider gibt `theme` und `locale` an jeden
Arbeitsbereich darunter weiter, und der Input `theme` an der Komponente gewinnt:

```ts
import { viewChild } from '@angular/core';
import { bootstrapApplication } from '@angular/platform-browser';
import { injectTeamsCollaboration, provideOfficeDefaults, TeamsWorkspaceComponent } from 'openteams-angular-viewer';

bootstrapApplication(App, { providers: [provideOfficeDefaults({ theme: 'dark', locale: 'de' })] });

// Im Feldinitialisierer einer Komponente
readonly workspace = viewChild(TeamsWorkspaceComponent);
readonly presence = injectTeamsCollaboration(this.workspace); // presence().status
```

Siehe [Zusammenarbeit, Voreinstellungen und Assistent](/de/host-features) für die Regeln und den Assistenten.
