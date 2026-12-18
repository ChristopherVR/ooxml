# Svelte

`openteams-svelte-viewer` (pair homologue : `svelte` 5) fournit `Teams.svelte` sous forme de source (l’export
par défaut), à côté d’un environnement d’exécution regroupé, `openteams-svelte-viewer/runtime`, qui contient
les helpers d’état et de blocs de construction ainsi que le store brut.

```bash
npm install openteams-svelte-viewer svelte
```

## Le composant

```svelte
<script>
	import Teams from 'openteams-svelte-viewer';

	const config = {
		mode: 'server',
		syncUrl: 'wss://teams.example.com/sync',
		signalingUrl: 'wss://teams.example.com/signal',
		iceServers: [{ urls: 'stun:stun.example.com:3478' }],
	};
</script>

<div style="height: 100vh">
	<Teams
		workspaceId="acme"
		userName="Ada"
		{config}
		onerror={({ kind, error }) => console.warn(kind, error.message)}
		onopenfile={(detail, event) => console.log(detail.url)}
	/>
</div>
```

Propriétés : `workspaceId`, `userName`, `userId`, `locale`, `config`, `uploadFile`, `openers`, `embeds`
([tableau](/fr/bindings#props)). `class` (ou `className`) se place sur l’élément `<teams-app>` ; son `<div>` hôte
est `display: contents`.

Les rappels acceptent l’écriture Svelte ou l’écriture partagée : `onready` ou `onReady`, `onopenfile` ou
`onOpenFile` (`(detail, event)`), `onconfigchange`, `onclientchange`, `onstatuschange`, `onerror`,
`onsignedin`, `onsignedout` et `onsessionended` ([détails](/fr/bindings#events)).

## Le handle

`bind:handle` fournit le `TeamsHandle` une fois monté (et `undefined` après le démontage) :

```svelte
<script lang="ts">
	import Teams from 'openteams-svelte-viewer';
	import type { TeamsHandle } from 'openteams-svelte-viewer/runtime';

	let handle: TeamsHandle | undefined = $state();
</script>

<button onclick={() => handle?.startCall()}>Call</button>
<Teams bind:handle workspaceId="acme" userName="Ada" />
```

`bind:this` fonctionne aussi : le composant exporte `getHandle()`, `getStateStore()`, `getClient()`,
`getElement()`, `getState()`, `subscribe()`, `connect()`, `disconnect()`, `selectChannel()`, `send()`,
`startCall()`, `leaveCall()`, `previewContent()` et `focus()`.

## L’état qui suit l’interface

`bind:state` fournit l’état de l’espace de travail affiché sous forme de valeur simple que les runes suivent :
il suit chaque client que l’élément démarre, vaut `null` avant le montage, tant qu’aucun client ne fonctionne
et après le démontage.

```svelte
<script lang="ts">
	import Teams from 'openteams-svelte-viewer';
	import type { TeamsState } from 'openteams-svelte-viewer/runtime';

	let state: TeamsState | null = $state(null);
	const unread = $derived(state?.channels.reduce((n, c) => n + c.unread, 0) ?? 0);
</script>

<p>{unread} unread</p>
<Teams bind:state workspaceId="acme" userName="Ada" />
```

Hors du composant, `teamsState(source)` est un store Svelte construit sur un handle (son magasin d’état
partagé), un client ou toute source d’état. Utilisez `$store` dans le balisage, ou `fromStore` avec les runes :

```svelte
<script lang="ts">
	import { fromStore } from 'svelte/store';
	import { teamsState } from 'openteams-svelte-viewer/runtime';

	let handle = $state();
	const state = $derived(handle ? fromStore(teamsState(handle)) : null);
</script>

{#each state?.current?.channels ?? [] as channel}
	<span>{channel.name} ({channel.unread})</span>
{/each}
```

Avec `bind:this`, `getStateStore()` renvoie le même store pour ce composant.

## Votre propre interface : le store brut

```svelte
<script>
	import { teamsStore } from 'openteams-svelte-viewer/runtime';

	const teams = teamsStore({ workspaceId: 'acme', user: { id: 'u1', name: 'Ada' }, config });
</script>

{#each $teams?.channels ?? [] as channel}
	<button onclick={() => teams.client()?.select(channel.id)}># {channel.name}</button>
{/each}
```

Le client vit tant que le store a des abonnés ; ses actions se trouvent sur `teams.client()`.

## Blocs de construction

```svelte
<script lang="ts">
	import { onDestroy } from 'svelte';
	import { teamsBlock, teamsBuildingBlocks } from 'openteams-svelte-viewer/runtime';

	let handle = $state();
	const blocks = teamsBuildingBlocks();
	$effect(() => blocks.setSource(handle ?? null));
	onDestroy(() => blocks.destroy());
</script>

<div use:teamsBlock={{ blocks, kind: 'channels' }}></div>
<Teams bind:handle workspaceId="acme" userName="Ada" />
```

Voir [Blocs de construction](/fr/building-blocks).

## Nettoyage

La destruction du composant retire l’élément, qui détruit son client, ferme les connexions et quitte tout
appel. Un client de `teamsStore` est détruit lorsque son dernier abonné se retire ; appelez `destroy()` sur
les blocs de construction dans `onDestroy`. Appelez `disconnect()` pour passer hors ligne sans démonter.

## Collaboration

Toutes les personnes qui ouvrent le même `workspaceId` sur le même serveur partagent un seul espace de
travail Yjs : canaux, messages, réactions, épingles et fichiers se synchronisent en direct, la présence
indique qui est en ligne et qui écrit, et les appels sont des WebRTC de pair à pair dont la signalisation
passe par votre serveur. Sans `config`, le mode local partage l’espace de travail entre les onglets d’un
même navigateur. Voir [Collaboration](/fr/collaboration) et [Apportez votre propre serveur](/fr/server).
Il n’y a pas de chiffrement de bout en bout.

La [démo Svelte](/demo-svelte/){target="_self"} est `demos/teams/svelte`.

## Présence, valeurs par défaut et assistant

Les hooks et les valeurs par défaut viennent de l’entrée `/runtime`, `openteams-svelte-viewer/runtime` :
ils fonctionnent avec les getters des runes. `setOfficeDefaults` donne `theme` et `locale` à chaque
`Teams` situé sous le composant appelant, et une propriété sur `Teams` l’emporte. `setOfficeDefaults`
et `getOfficeDefaults` portent les mêmes noms dans chaque produit Svelte.

```svelte
<script>
	import Teams from 'openteams-svelte-viewer';
	import { setOfficeDefaults, useTeamsCollaboration } from 'openteams-svelte-viewer/runtime';

	let theme = $state('dark');
	setOfficeDefaults(() => ({ theme, locale: 'de' }));

	let handle = $state();
	const presence = useTeamsCollaboration(() => handle);
</script>

<Teams bind:handle workspaceId="acme" userName="Ada" />
<p>{presence.state.status}</p>
```

Voir [Collaboration, valeurs par défaut et assistant](/fr/host-features) pour les règles et l’assistant.
