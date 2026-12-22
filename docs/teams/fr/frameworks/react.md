# React

`openteams-react-viewer` (pair homologue : `react` 18 ou plus récent) vous fournit l’interface complète
sous la forme `<Teams />`, son handle impératif sur une `ref`, des hooks d’état qui suivent l’espace de
travail monté, le client brut sous forme de hooks et les [blocs de construction](/fr/building-blocks).

```bash
npm install openteams-react-viewer react
```

## Le composant

```tsx
import { Teams } from 'openteams-react-viewer';

export function Workspace({ config }) {
	return (
		<div style={{ height: '100vh' }}>
			<Teams
				workspaceId="acme"
				userName="Ada"
				userId="u-ada"
				config={config}
				onError={({ kind, error }) => console.warn(kind, error.message)}
				onOpenFile={(detail, event) => {
					if (detail.attachment.kind === 'docx') {
						event.preventDefault();
						openInWord(detail.url);
					}
				}}
			/>
		</div>
	);
}
```

Les propriétés sont appliquées après chaque rendu, et seules les valeurs modifiées atteignent l’élément.
`<teams-app>` remplit son conteneur, donc donnez une hauteur au conteneur.

### Propriétés

| Propriété     | Type                                                  | Remarques                                                                                |
| ------------- | ----------------------------------------------------- | ---------------------------------------------------------------------------------------- |
| `workspaceId` | `string`                                              | La salle partagée. Par défaut `demo`.                                                    |
| `userName`    | `string`                                              | Nom affiché.                                                                             |
| `userId`      | `string`                                              | Identifiant stable ; par défaut, un identifiant mémorisé dans ce navigateur.             |
| `locale`      | `string`                                              | `de`, `es`, `fr`, `zh-CN`, `ja`, `ko` ; vide ou inconnue, c’est l’anglais.               |
| `config`      | `TeamsServerConfig \| null`                           | Paramètres du serveur ; `null` les efface, l’omettre conserve le choix de l’application. |
| `uploadFile`  | `(file, { workspaceId, signal }) => Promise<{ url }>` | Destination des pièces jointes.                                                          |
| `openers`     | `{ docx?, xlsx?, pptx?, vsdx?, other? }`              | Ouvrir vous-même un type de fichier.                                                     |
| `embeds`      | `{ docx?, xlsx?, pptx?, vsdx?, other? }`              | URL de pages de visionneuse pour le volet d’aperçu.                                      |
| `className`   | `string`                                              | Classes de l’élément `<teams-app>` (son `<div>` hôte est `display: contents`).           |

### Événements

| Propriété        | Appelée avec              | Quand                                                                            |
| ---------------- | ------------------------- | -------------------------------------------------------------------------------- |
| `onReady`        | `({ user })`              | Un client a démarré et connaît l’utilisateur.                                    |
| `onOpenFile`     | `(detail, event)`         | Une pièce jointe a été ouverte ; `event.preventDefault()` reprend la main.       |
| `onConfigChange` | `({ config })`            | De nouveaux paramètres de serveur ont été enregistrés dans l’application.        |
| `onClientChange` | `({ client })`            | Un client a démarré ou s’est arrêté (`null`).                                    |
| `onStatusChange` | `({ status, mode })`      | L’état de la connexion a changé.                                                 |
| `onError`        | `({ kind, error })`       | Un client n’a pas pu démarrer (`start`) ou sa connexion a échoué (`connection`). |
| `onSignedIn`     | `({ userId, expiresAt })` | Quelqu’un s’est connecté (serveurs avec comptes).                                |
| `onSignedOut`    | `({ userId })`            | La personne s’est déconnectée.                                                   |
| `onSessionEnded` | `({ userId })`            | Le serveur a mis fin à la session.                                               |

Le contrat complet est décrit dans [Comment fonctionnent les liaisons](/fr/bindings).

## Le handle

La `ref` est un `TeamsHandle` :

```tsx
import { useRef } from 'react';
import { Teams, type TeamsHandle } from 'openteams-react-viewer';

function Workspace() {
	const teams = useRef<TeamsHandle>(null);
	return (
		<>
			<button onClick={() => teams.current?.startCall()}>Call</button>
			<button onClick={() => void teams.current?.send({ text: 'On my way' })}>Post</button>
			<button onClick={() => teams.current?.focus()}>Write</button>
			<Teams ref={teams} workspaceId="acme" userName="Ada" />
		</>
	);
}
```

Membres : `element`, `client`, `getState()`, `subscribe(listener)`, `connect()`, `disconnect()`,
`selectChannel(id)`, `send(input)`, `startCall(channelId?)`, `leaveCall()`,
`previewContent(detail)` et `focus()`. Avant le montage, `client` vaut `null`, `getState()` renvoie
`undefined`, `disconnect`, `leaveCall` et `focus` ne font rien, `send` rejette la promesse et les autres
lèvent l’erreur `Teams is not mounted`.

Les versions antérieures plaçaient l’élément `<teams-app>` lui-même sur la `ref` ; c’est désormais
`ref.current.element`, et `client` ainsi que `previewContent` restent sur le handle comme avant.

## L’état qui suit l’interface

`useTeamsState(ref)` se rend de nouveau avec l’état de l’espace de travail affiché, y compris lorsque
l’élément démarre un nouveau client (autre serveur, connexion). Il lit le magasin d’état partagé porté
par le handle (`useSyncExternalStore`) ; il vaut donc `null` avant le montage et après le démontage :

```tsx
const teams = useRef<TeamsHandle>(null);
const state = useTeamsState(teams);
const unread = state?.channels.reduce((sum, c) => sum + c.unread, 0) ?? 0;

return (
	<>
		<title>{unread ? `(${unread}) Team` : 'Team'}</title>
		<Teams ref={teams} workspaceId="acme" userName="Ada" />
	</>
);
```

Appelez-le dans le composant qui rend `<Teams ref>`. Il accepte aussi un client ou toute source d’état
(`getState` et `subscribe`).

## Votre propre interface : les hooks bruts

```tsx
import { useMemo } from 'react';
import { useTeams } from 'openteams-react-viewer';

function Panel({ config }) {
	const options = useMemo(
		() => ({ workspaceId: 'acme', user: { id: 'u1', name: 'Ada' }, config }),
		[config],
	);
	const { client, state } = useTeams(options);
	if (!client || !state) return <p>Connecting...</p>;
	return state.channels.map((c) => (
		<button key={c.id} onClick={() => client.select(c.id)}>
			# {c.name}
		</button>
	));
}
```

`useTeams` équivaut à `useTeamsClient` plus `useTeamsState` (`useSyncExternalStore`). Le client est
recréé lorsque l’espace de travail, l’utilisateur ou le serveur change, et détruit au démontage ; passez
`null` pour retarder la connexion. Les actions sont listées dans [le client brut](/fr/api#le-client-brut).

## Blocs de construction

```tsx
const teams = useRef<TeamsHandle>(null);
const blocks = useTeamsBuildingBlocks(teams);

<TeamsBlock blocks={blocks} kind="channels" />
<div ref={blocks.ref('composer')} />
```

`useTeamsBuildingBlocks(source, options)` accepte la `ref`, un handle ou un client, et renvoie
`{ blocks, ref, client, state }`. Voir [Blocs de construction](/fr/building-blocks).

## Nettoyage

Le démontage de `<Teams>` retire l’élément, qui détruit son client, ferme les connexions et quitte tout
appel. `useTeamsClient` détruit son client au démontage, et les blocs de construction cessent de suivre
leur source. En StrictMode, le montage s’exécute deux fois en développement ; c’est normal. Appelez
`disconnect()` pour passer hors ligne sans démonter.

## Rendu côté serveur

Sur le serveur, `<Teams>` rend une `<div>` hôte vide ; l’élément est créé dans le navigateur après
l’hydratation. Les hooks renvoient `null` côté serveur.

## Collaboration

Toutes les personnes qui ouvrent le même `workspaceId` sur le même serveur partagent un seul espace de
travail Yjs : canaux, messages, réactions, épingles et fichiers se synchronisent en direct, la présence
indique qui est en ligne et qui écrit, et les appels sont des WebRTC de pair à pair dont la signalisation
passe par votre serveur. Sans `config`, le mode local partage l’espace de travail entre les onglets d’un
même navigateur. Voir [Collaboration](/fr/collaboration) et [Apportez votre propre serveur](/fr/server).
OpenTeams n’est pas Microsoft Teams, et il n’y a pas de chiffrement de bout en bout : votre serveur peut
lire les discussions et les fichiers.

La [démo React](/demo-react/){target="_self"} est `demos/teams/react/src/App.tsx`.

## Présence, valeurs par défaut et assistant

`openteams-react-viewer` exporte `useTeamsCollaboration`, `useTeamsAssistant`,
`OfficeDefaultsProvider`, `useOfficeDefaults`, `createAssistantBridge` et `useAssistantBridge`.
Un fournisseur donne `theme` et `locale` à chaque `<Teams>` situé en dessous, et une propriété sur `<Teams>` l’emporte :

```tsx
import {
	OfficeDefaultsProvider,
	Teams,
	useTeamsCollaboration,
	type TeamsHandle,
} from 'openteams-react-viewer';

const teams = useRef<TeamsHandle>(null);
const presence = useTeamsCollaboration(teams); // presence.status, presence.peers

<OfficeDefaultsProvider theme="dark" locale="de">
	<Teams ref={teams} workspaceId="acme" userName="Ada" />
</OfficeDefaultsProvider>;
```

Voir [Collaboration, valeurs par défaut et assistant](/fr/host-features) pour les règles et l’assistant.
