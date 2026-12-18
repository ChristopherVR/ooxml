# Angular

`openteams-angular-viewer` (pair homologue : `@angular/core` 17.3 ou plus récent) vous fournit un
composant autonome `<teams-workspace>` qui est aussi le handle impératif et porte un signal `state`, un
service injectable `TeamsService` et la directive `teamsBlock` pour les
[blocs de construction](/fr/building-blocks).

```bash
npm install openteams-angular-viewer
```

Le paquet est un module ES regroupé, dont les décorateurs sont appliqués à l’exécution ; l’application
qui l’utilise a donc besoin du compilateur JIT d’Angular.

## Le composant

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

Les entrées et sorties sont des entrées et sorties à base de signaux Angular (`input()`, `output()`) :
les templates les lient comme d’habitude (`[workspaceId]`, `(openFile)`), mais le code ne peut pas assigner
une entrée comme propriété : transmettez les valeurs par le template (ou `setInput` sur un `ComponentRef`).

Entrées : `workspaceId`, `userName`, `userId`, `locale`, `config`, `uploadFile`, `openers`, `embeds`
([tableau](/fr/bindings#props)) et `className` (classes de l’élément `<teams-app>`, placé dans une `<div>`
en `display: contents` ; un attribut `class` ordinaire stylise l’hôte `<teams-workspace>`).

| Sortie         | Émet                    | Quand                                                                            |
| -------------- | ----------------------- | -------------------------------------------------------------------------------- |
| `ready`        | `{ user }`              | Un client a démarré et connaît l’utilisateur.                                    |
| `openFile`     | `{ detail, event }`     | Une pièce jointe a été ouverte ; `event.preventDefault()` reprend la main.       |
| `configChange` | `{ config }`            | De nouveaux paramètres de serveur ont été enregistrés dans l’application.        |
| `clientChange` | `{ client }`            | Un client a démarré ou s’est arrêté (`null`).                                    |
| `statusChange` | `{ status, mode }`      | L’état de la connexion a changé.                                                 |
| `error`        | `{ kind, error }`       | Un client n’a pas pu démarrer (`start`) ou sa connexion a échoué (`connection`). |
| `signedIn`     | `{ userId, expiresAt }` | Quelqu’un s’est connecté (serveurs avec comptes).                                |
| `signedOut`    | `{ userId }`            | La personne s’est déconnectée.                                                   |
| `sessionEnded` | `{ userId }`            | Le serveur a mis fin à la session.                                               |

Les sorties Angular ne portent qu’une seule valeur ; `openFile` émet donc `{ detail, event }` là où les
autres liaisons appellent `onOpenFile(detail, event)`.

## Le handle et le signal d’état

Le composant est un `TeamsHandle` ; accédez-y avec `viewChild` (ou `@ViewChild`). Sa propriété `handle`
contient les mêmes membres sous forme d’objet simple, pratique à transmettre :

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

Membres : `element`, `client`, `getState()`, `subscribe(listener)`, `connect()`, `disconnect()`,
`selectChannel(id)`, `send(input)`, `startCall(channelId?)`, `leaveCall()`,
`previewContent(detail)` et `focus()`. Avant `ngAfterViewInit`, `client` vaut `null` et les appels qui
ont besoin de l’élément lèvent l’erreur `Teams is not mounted`.

`state` est un signal Angular en lecture seule contenant l’espace de travail affiché, recopié depuis le
magasin d’état partagé de la liaison : il suit chaque client que l’élément démarre et vaut `null` avant le
montage, tant qu’aucun client ne fonctionne et après la destruction. Utilisez-le dans `computed()` et
`effect()` comme n’importe quel signal.

## Le service

```ts
import { TeamsService } from 'openteams-angular-viewer';

@Component({ providers: [TeamsService], template: `...` })
export class Panel {
	constructor(readonly teams: TeamsService) {
		teams.connect({ workspaceId: 'acme', user: { id: 'u1', name: 'Ada' }, config });
	}
}
// template : teams.state()?.channels, teams.client()?.send({ text: 'hi' })
```

`client` et `state` sont des signaux en lecture seule. `connect(options)` crée un client et en a la
responsabilité ; `follow(source)` suit à la place un client ou un `<teams-workspace>` dont il n’est pas
propriétaire (son état et son client suivent l’espace de travail affiché, par le magasin porté par le
composant ; il peut donc être appelé avant le montage du composant et continue de suivre lorsque celui-ci
est monté de nouveau). `disconnect()` (aussi appelé à la destruction) libère le client dont il est
propriétaire, ou arrête de suivre la source.

## Blocs de construction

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

Voir [Blocs de construction](/fr/building-blocks).

## Nettoyage

La destruction du composant arrête ses écouteurs ; l’élément quitte le DOM avec la vue, ce qui détruit son
client, ferme les connexions et quitte tout appel. `TeamsService` se déconnecte à la destruction ; détruisez
les blocs de construction dans `ngOnDestroy`. Appelez `disconnect()` pour passer hors ligne sans détruire
le composant.

## Collaboration

Toutes les personnes qui ouvrent le même `workspaceId` sur le même serveur partagent un seul espace de
travail Yjs : canaux, messages, réactions, épingles et fichiers se synchronisent en direct, la présence
indique qui est en ligne et qui écrit, et les appels sont des WebRTC de pair à pair dont la signalisation
passe par votre serveur. Sans `config`, le mode local partage l’espace de travail entre les onglets d’un
même navigateur. Voir [Collaboration](/fr/collaboration) et [Apportez votre propre serveur](/fr/server).
Il n’y a pas de chiffrement de bout en bout.

La [démo Angular](/demo-angular/){target="_self"} est `demos/teams/angular`.

## Présence, valeurs par défaut et assistant

`openteams-angular-viewer` exporte `injectTeamsCollaboration`, `injectTeamsAssistant`,
`provideOfficeDefaults`, `injectOfficeDefaults`, `createAssistantBridge` et les types. Passez le
`viewChild` de `TeamsWorkspaceComponent` aux injecteurs. Un fournisseur donne `theme` et `locale` à
chaque espace de travail situé en dessous, et l’entrée `theme` du composant l’emporte :

```ts
import { viewChild } from '@angular/core';
import { bootstrapApplication } from '@angular/platform-browser';
import { injectTeamsCollaboration, provideOfficeDefaults, TeamsWorkspaceComponent } from 'openteams-angular-viewer';

bootstrapApplication(App, { providers: [provideOfficeDefaults({ theme: 'dark', locale: 'de' })] });

// Dans l’initialiseur de champ d’un composant
readonly workspace = viewChild(TeamsWorkspaceComponent);
readonly presence = injectTeamsCollaboration(this.workspace); // presence().status
```

Voir [Collaboration, valeurs par défaut et assistant](/fr/host-features) pour les règles et l’assistant.
