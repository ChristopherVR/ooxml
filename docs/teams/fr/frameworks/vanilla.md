# JavaScript natif

`openteams-vanilla-viewer` n’a besoin d’aucun framework. Il exporte `mountTeams`, l’élément `<teams-app>`
(`TeamsApp`, enregistré par `defineTeamsApp()`), le `createTeams` brut, `createTeamsBlocks` pour les
[blocs de construction](/fr/building-blocks) et `teamsStateSource`.

```bash
npm install openteams-vanilla-viewer
```

## Le monter

```ts
import { mountTeams } from 'openteams-vanilla-viewer';

const props = {
	workspaceId: 'acme',
	userName: 'Ada',
	className: 'workspace',
	config: {
		mode: 'server' as const,
		syncUrl: 'wss://teams.example.com/sync',
		signalingUrl: 'wss://teams.example.com/signal',
		iceServers: [{ urls: 'stun:stun.example.com:3478' }],
	},
	onError: ({ kind, error }) => console.warn(kind, error.message),
	onOpenFile: (detail, event) => console.log(detail.attachment.kind, detail.url),
};
const teams = mountTeams(document.getElementById('teams')!, props);

teams.update({ ...props, userName: 'Ada Lovelace' }); // seules les valeurs modifiées sont appliquées
teams.destroy();
```

`update` remplace les propriétés, gestionnaires compris ; passez donc de nouveau chaque gestionnaire.
Les propriétés et les événements sont listés dans [Comment fonctionnent les liaisons](/fr/bindings) :
`onReady`, `onOpenFile(detail, event)`, `onConfigChange`, `onClientChange`, `onStatusChange`, `onError`,
`onSignedIn`, `onSignedOut` et `onSessionEnded`. `className` se place sur l’élément `<teams-app>`.

## Le handle

Ce que renvoie `mountTeams` est le `TeamsHandle` plus `state`, `update` et `destroy` :

```ts
teams.element; // <teams-app>
teams.client; // le client du cœur en cours, ou null
teams.getState(); // l’état affiché
const stop = teams.subscribe(() => render(teams.getState())); // suit les redémarrages du client
// Le magasin d’état partagé que lisent tous les hooks des frameworks ; null après destroy() :
const off = teams.state.subscribe(() => render(teams.state.getSnapshot()));
teams.selectChannel(channelId);
await teams.send({ text: 'On my way' });
teams.startCall();
teams.leaveCall();
teams.disconnect(); // hors ligne jusqu’à connect()
teams.connect();
teams.focus();
```

## Balisage simple

```ts
import { defineTeamsApp, teamsStateSource } from 'openteams-vanilla-viewer';

defineTeamsApp();
const app = document.querySelector('teams-app')!;
app.config = { mode: 'local', iceServers: [] };
app.addEventListener('teams-open-file', (event) => console.log(event.detail.url));
app.addEventListener('teams-error', (event) => console.warn(event.detail.error));
const state = teamsStateSource(app); // getState() et subscribe()
```

Voir l’[API de l’élément](/fr/api) pour chaque attribut, propriété, méthode et événement, et
[Composant web](/fr/frameworks/web-component) pour les pages en balisage seul.

## Le client brut

```ts
import { createTeams } from 'openteams-vanilla-viewer';

const teams = createTeams({ workspaceId: 'acme', user: { id: 'u1', name: 'Ada' }, config });
const stop = teams.subscribe(() => render(teams.getState()));
teams.send({ text: 'hello' });
// plus tard : stop(); teams.destroy();
```

## Blocs de construction

```ts
import { createTeamsBlocks } from 'openteams-vanilla-viewer';

const blocks = createTeamsBlocks(teams); // un handle monté ou un client brut
blocks.mount('channels', document.querySelector<HTMLElement>('#channels')!);
blocks.mount('composer', document.querySelector<HTMLElement>('#composer')!);
// plus tard : blocks.destroy();
```

## Nettoyage

`destroy()` arrête l’écoute, libère `state` et retire l’élément, ce qui détruit son client, ferme les
connexions et quitte tout appel. Un client brut a besoin de son propre `destroy()` ; les blocs de
construction ont besoin de `blocks.destroy()`.

## Collaboration

Toutes les personnes qui ouvrent le même `workspaceId` sur le même serveur partagent un seul espace de
travail Yjs : canaux, messages, réactions, épingles et fichiers se synchronisent en direct, la présence
indique qui est en ligne et qui écrit, et les appels sont des WebRTC de pair à pair dont la signalisation
passe par votre serveur. Sans `config`, le mode local partage l’espace de travail entre les onglets d’un
même navigateur. Voir [Collaboration](/fr/collaboration) et [Apportez votre propre serveur](/fr/server).
Il n’y a pas de chiffrement de bout en bout.

La [démo vanilla](/demo/){target="_self"} est `demos/teams/vanilla` à la racine du dépôt : un seul
`<teams-app>` monté avec `mountTeams` et quelques lignes de configuration.

## Présence, valeurs par défaut et assistant

`openteams-vanilla-viewer` exporte `createTeamsCollaboration`, `createTeamsAssistant`, le type
`OfficeDefaults` et `createAssistantBridge`. Les deux fonctions `createTeams...` acceptent ce que
renvoie `mountTeams`, un élément `<teams-app>` ou un client. Il n’y a pas de fournisseur : répartissez
un même objet de valeurs par défaut dans chaque montage.

```ts
import {
	createTeamsCollaboration,
	mountTeams,
	type OfficeDefaults,
} from 'openteams-vanilla-viewer';

const shared: OfficeDefaults = { theme: 'dark', locale: 'de' };
const mounted = mountTeams(container, { ...shared, workspaceId: 'acme', userName: 'Ada' });
const presence = createTeamsCollaboration(mounted);
presence.subscribe(() => render(presence.getSnapshot()));
```

Voir [Collaboration, valeurs par défaut et assistant](/fr/host-features) pour les règles et l’assistant.
