# Vue 3

`openteams-vue-viewer` (pair homologue : `vue` 3.4 ou plus récent) vous fournit l’interface complète
sous la forme `<Teams>`, son handle impératif sur la ref de template, un composable d’état qui suit
l’espace de travail monté, le client brut sous forme de composable et les
[blocs de construction](/fr/building-blocks).

```bash
npm install openteams-vue-viewer vue
```

## Le composant

```vue
<script setup lang="ts">
import { Teams } from 'openteams-vue-viewer';

const config = {
	mode: 'server' as const,
	syncUrl: 'wss://teams.example.com/sync',
	signalingUrl: 'wss://teams.example.com/signal',
	iceServers: [{ urls: 'stun:stun.example.com:3478' }],
};
</script>

<template>
	<div style="height: 100vh">
		<Teams
			workspace-id="acme"
			user-name="Ada"
			:config="config"
			@error="({ kind, error }) => console.warn(kind, error.message)"
			@open-file="(detail, event) => console.log(detail.url)"
		/>
	</div>
</template>
```

### Propriétés

`workspaceId`, `userName`, `userId`, `locale`, `config` (`null` efface les paramètres du serveur ;
l’omettre conserve le choix de l’application), `uploadFile`, `openers` et `embeds` ; voir
[le tableau des propriétés](/fr/bindings#props). Une `class` est transmise implicitement et recopiée sur
l’élément `<teams-app>` (son `<div>` hôte est `display: contents`).

### Événements

| Émission        | Arguments               | Quand                                                                            |
| --------------- | ----------------------- | -------------------------------------------------------------------------------- |
| `ready`         | `{ user }`              | Un client a démarré et connaît l’utilisateur.                                    |
| `open-file`     | `(detail, event)`       | Une pièce jointe a été ouverte ; `event.preventDefault()` reprend la main.       |
| `config-change` | `{ config }`            | De nouveaux paramètres de serveur ont été enregistrés dans l’application.        |
| `client-change` | `{ client }`            | Un client a démarré ou s’est arrêté (`null`).                                    |
| `status-change` | `{ status, mode }`      | L’état de la connexion a changé.                                                 |
| `error`         | `{ kind, error }`       | Un client n’a pas pu démarrer (`start`) ou sa connexion a échoué (`connection`). |
| `signed-in`     | `{ userId, expiresAt }` | Quelqu’un s’est connecté (serveurs avec comptes).                                |
| `signed-out`    | `{ userId }`            | La personne s’est déconnectée.                                                   |
| `session-ended` | `{ userId }`            | Le serveur a mis fin à la session.                                               |

## Le handle

La ref de template est un `TeamsHandle` :

```vue
<script setup lang="ts">
import { ref } from 'vue';
import { Teams, type TeamsHandle } from 'openteams-vue-viewer';

const teams = ref<TeamsHandle>();
</script>

<template>
	<button @click="teams?.startCall()">Call</button>
	<button @click="teams?.send({ text: 'On my way' })">Post</button>
	<Teams ref="teams" workspace-id="acme" user-name="Ada" />
</template>
```

Membres : `element`, `client`, `getState()`, `subscribe(listener)`, `connect()`, `disconnect()`,
`selectChannel(id)`, `send(input)`, `startCall(channelId?)`, `leaveCall()`,
`previewContent(detail)` et `focus()`. Avant le montage, `element` vaut `undefined` (les templates lisent
les refs tôt), `client` vaut `null`, `send` rejette la promesse, et les appels qui ont besoin de l’élément
lèvent l’erreur `Teams is not mounted`. `element` était le seul membre auparavant ; il fonctionne toujours.

## L’état qui suit l’interface

```ts
import { computed, ref } from 'vue';
import { useTeamsState, type TeamsHandle } from 'openteams-vue-viewer';

const teams = ref<TeamsHandle>();
const state = useTeamsState(teams); // ShallowRef<TeamsState | null>
const unread = computed(() => state.value?.channels.reduce((n, c) => n + c.unread, 0) ?? 0);
```

`useTeamsState` accepte la ref de template, un client ou toute source d’état (une valeur, une ref ou un
accesseur). Avec la ref de template, il lit le magasin d’état partagé porté par le handle : il suit chaque
client que l’élément démarre, vaut `null` avant le montage et après le démontage, et s’arrête avec la portée.

## Votre propre interface : le composable brut

```ts
import { useTeams } from 'openteams-vue-viewer';

const { client, state } = useTeams(() => ({ workspaceId: 'acme', user, config }));
// state.value?.channels, client.value?.send({ text: 'hi' })
```

`options` peut être une valeur, une ref ou un accesseur ; le client est recréé lorsqu’elle change, et
détruit avec la portée. `client` et `state` sont des refs superficielles.

## Blocs de construction

```vue
<script setup lang="ts">
const teams = ref<TeamsHandle>();
const blocks = useTeamsBuildingBlocks(teams);
</script>

<template>
	<TeamsBlock :blocks="blocks" kind="channels" />
	<div :ref="blocks.ref('composer')" />
	<Teams ref="teams" workspace-id="acme" user-name="Ada" />
</template>
```

Voir [Blocs de construction](/fr/building-blocks).

## Nettoyage

Le démontage de `<Teams>` retire l’élément, qui détruit son client, ferme les connexions et quitte tout
appel. `useTeams`, `useTeamsState` et `useTeamsBuildingBlocks` nettoient avec leur portée d’effets. Appelez
`disconnect()` pour passer hors ligne sans démonter.

## Collaboration

Toutes les personnes qui ouvrent le même `workspaceId` sur le même serveur partagent un seul espace de
travail Yjs : canaux, messages, réactions, épingles et fichiers se synchronisent en direct, la présence
indique qui est en ligne et qui écrit, et les appels sont des WebRTC de pair à pair dont la signalisation
passe par votre serveur. Sans `config`, le mode local partage l’espace de travail entre les onglets d’un
même navigateur. Voir [Collaboration](/fr/collaboration) et [Apportez votre propre serveur](/fr/server).
Il n’y a pas de chiffrement de bout en bout : votre serveur peut lire les discussions et les fichiers.

La [démo Vue](/demo-vue/){target="_self"} est `demos/teams/vue`.

## Présence, valeurs par défaut et assistant

`openteams-vue-viewer` exporte `useTeamsCollaboration` (un `ComputedRef`), `useTeamsAssistant`,
`OfficeDefaultsProvider`, `provideOfficeDefaults`, `useOfficeDefaults`, `createAssistantBridge` et
`useAssistantBridge`. Un fournisseur donne `theme` et `locale` à chaque `<Teams>` situé en dessous, et
une propriété sur `<Teams>` l’emporte :

```ts
import { ref } from 'vue';
import {
	provideOfficeDefaults,
	useTeamsCollaboration,
	type TeamsHandle,
} from 'openteams-vue-viewer';

const theme = ref<'light' | 'dark' | 'auto'>('dark');
provideOfficeDefaults(() => ({ theme: theme.value, locale: 'de' })); // dans le setup du parent
const teams = ref<TeamsHandle | null>(null); // <Teams ref="teams" ... />
const presence = useTeamsCollaboration(teams); // presence.value.status
```

Voir [Collaboration, valeurs par défaut et assistant](/fr/host-features) pour les règles et l’assistant.
