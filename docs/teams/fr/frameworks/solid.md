# Solid

`openteams-solid-viewer` (pair homologue : `solid-js` 1.9) vous fournit l’interface complète sous la forme
`Teams`, son handle au moyen d’un rappel `ref`, un signal d’état qui suit l’espace de travail monté, le client
brut sous forme de signaux et les [blocs de construction](/fr/building-blocks).

```bash
npm install openteams-solid-viewer solid-js
```

## Le composant

`Teams(props)` est une simple fonction : le paquet n’a donc pas besoin de transformation JSX. Utilisez-la
comme `<Teams />` ou `{Teams(props)}` :

```tsx
import type { TeamsServerConfig } from 'ooxml-core/teams';
import { Teams } from 'openteams-solid-viewer';

export function Workspace(props: { config: TeamsServerConfig }) {
	return (
		<div style={{ height: '100%' }}>
			<Teams
				workspaceId="acme"
				userName="Ada"
				config={props.config}
				onError={({ kind, error }) => console.warn(kind, error.message)}
				onOpenFile={(detail) => console.log(detail.url)}
			/>
		</div>
	);
}
```

Les propriétés sont réappliquées de façon réactive (avec `{Teams(...)}`, utilisez des accesseurs pour les
valeurs réactives), et les gestionnaires sont lus au moment où l’événement se produit. `class` (ou
`className`) se place sur l’élément `<teams-app>` ; son `<div>` hôte est `display: contents`.

Propriétés : `workspaceId`, `userName`, `userId`, `locale`, `config`, `uploadFile`, `openers`, `embeds`
([tableau](/fr/bindings#props)). Événements : `onReady`, `onOpenFile(detail, event)`, `onConfigChange`,
`onClientChange`, `onStatusChange`, `onError`, `onSignedIn`, `onSignedOut`, `onSessionEnded`
([détails](/fr/bindings#events)).

## Le handle

Le rappel `ref` reçoit un `TeamsHandle` une fois monté :

```tsx
import { createSignal } from 'solid-js';
import { Teams, type TeamsHandle } from 'openteams-solid-viewer';

const [teams, setTeams] = createSignal<TeamsHandle>();

<>
	<button onClick={() => teams()?.startCall()}>Call</button>
	<Teams ref={setTeams} workspaceId="acme" userName="Ada" />
</>;
```

Membres : `element`, `client`, `getState()`, `subscribe(listener)`, `connect()`, `disconnect()`,
`selectChannel(id)`, `send(input)`, `startCall(channelId?)`, `leaveCall()`,
`previewContent(detail)` et `focus()`. Les versions antérieures renvoyaient l’élément `<teams-app>` depuis
`Teams()` ; c’est désormais la `<div>` hôte, et l’élément est `handle.element`.

## L’état qui suit l’interface

```tsx
import { createTeamsState } from 'openteams-solid-viewer';

const state = createTeamsState(teams); // Accessor<TeamsState | null>
// state()?.channels
```

`createTeamsState(source)` accepte un accesseur de handle, un client ou toute source d’état. Un handle est
lu par le magasin d’état partagé qu’il porte : il suit chaque client que l’élément démarre, et vaut `null`
avant le montage et après le démontage. Il se réabonne lorsque l’accesseur change.

## Votre propre interface : la primitive brute

```tsx
import { createTeamsClient } from 'openteams-solid-viewer';

const { client, state } = createTeamsClient(() => ({ workspaceId: 'acme', user, config }));
// state()?.channels, client()?.send({ text: 'hi' })
```

Le client est recréé lorsque `options()` change, et détruit avec son propriétaire.

## Blocs de construction

```tsx
const blocks = createTeamsBuildingBlocks(teams);

{
	TeamsBlock({ blocks, kind: 'channels' });
}
<div ref={blocks.ref('composer')} />;
```

Voir [Blocs de construction](/fr/building-blocks).

## Nettoyage et rendu côté serveur

La disposition du propriétaire retire l’élément, qui détruit son client, ferme les connexions et quitte tout
appel ; les primitives nettoient avec leur propriétaire. Sur le serveur, `Teams` rend l’hôte vide, que le
navigateur prend en charge pendant l’hydratation.

## Collaboration

Toutes les personnes qui ouvrent le même `workspaceId` sur le même serveur partagent un seul espace de
travail Yjs : canaux, messages, réactions, épingles et fichiers se synchronisent en direct, la présence
indique qui est en ligne et qui écrit, et les appels sont des WebRTC de pair à pair dont la signalisation
passe par votre serveur. Sans `config`, le mode local partage l’espace de travail entre les onglets d’un
même navigateur. Voir [Collaboration](/fr/collaboration) et [Apportez votre propre serveur](/fr/server).
Il n’y a pas de chiffrement de bout en bout.

La [démo Solid](/demo-solid/){target="_self"} est `demos/teams/solid`.

## Présence, valeurs par défaut et assistant

`openteams-solid-viewer` exporte `createTeamsCollaboration`, `createTeamsAssistant`,
`OfficeDefaultsProvider`, `useOfficeDefaults`, `createAssistantBridge` et
`createAssistantBridgeState`. Un fournisseur donne `theme` et `locale` à chaque `Teams` situé en
dessous, et une propriété sur `Teams` l’emporte :

```tsx
import { createSignal } from 'solid-js';
import {
	createTeamsCollaboration,
	OfficeDefaultsProvider,
	Teams,
	type TeamsHandle,
} from 'openteams-solid-viewer';

const [teams, setTeams] = createSignal<TeamsHandle>();
const presence = createTeamsCollaboration(teams); // presence().status

<OfficeDefaultsProvider theme="dark" locale="de">
	<Teams ref={setTeams} workspaceId="acme" userName="Ada" />
</OfficeDefaultsProvider>;
```

Voir [Collaboration, valeurs par défaut et assistant](/fr/host-features) pour les règles et l’assistant.
