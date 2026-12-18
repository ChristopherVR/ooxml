# Blocs de construction

L’espace de travail complet est un seul élément, `<teams-app>`. Lorsque vous voulez n’en utiliser que
certaines parties dans votre propre mise en page, placez ses pièces autonomes seules. Chaque bloc est le
même élément `office-ui-*` que celui de l’application, relié au client exactement comme l’application le
fait ; rien n’est donc réimplémenté dans votre framework, et l’apparence, la gestion du clavier et les
traductions correspondent à celles de l’application.

| Bloc            | Élément                   | Affiche                                                                                  | Agit                                                                                                                                                |
| --------------- | ------------------------- | ---------------------------------------------------------------------------------------- | --------------------------------------------------------------------------------------------------------------------------------------------------- |
| `channels`      | `office-ui-channel-list`  | Les canaux, avec le nombre de non-lus, et le canal sélectionné.                          | Sélectionner un canal ; Nouveau canal (par défaut, demande un nom et le crée).                                                                      |
| `messages`      | `office-ui-chat-list`     | Les publications du canal sélectionné, nombres de réponses, épingles, cartes de réunion. | Réagir, épingler, désépingler, répondre, modifier, ouvrir un fil, supprimer (après confirmation), ouvrir les pièces jointes, rejoindre une réunion. |
| `composer`      | `office-ui-chat-composer` | La zone de message avec le brouillon, qui écrit et les mentions @.                       | Envoyer, conserver le brouillon, annuler une réponse ou une modification.                                                                           |
| `prejoin`       | `office-ui-prejoin`       | L’écran de pré-connexion pendant l’ouverture d’un appel.                                 | Activer ou désactiver la caméra et le microphone, rejoindre, annuler.                                                                               |
| `call-controls` | `office-ui-call-controls` | La barre d’appel pendant un appel.                                                       | Microphone, caméra, partage d’écran, lever la main, quitter ; Discussion et Participants appellent votre gestionnaire.                              |
| `call`          | `office-ui-call-grid`     | Les vignettes vidéo des participants pendant un appel.                                   | (affichage seul)                                                                                                                                    |

Un bloc n’affiche rien tant que sa source n’a pas de client, et les blocs d’appel n’affichent rien hors
d’un appel (`prejoin` seulement avant de rejoindre, les deux autres seulement après).

## La source

Les blocs lisent une **source** :

- un client du cœur (`createTeams`, ou le hook brut de votre liaison) : les blocs forment alors toute votre interface ;
- le handle d’une liaison Teams montée (voir [Comment fonctionnent les liaisons](/fr/bindings#the-handle)) :
  les blocs suivent l’application affichée, à travers chaque client qu’elle démarre. Sélectionner un canal
  dans un bloc l’ouvre aussi dans l’application.

Les hôtes peuvent être transmis avant que la source n’existe (une ref de framework s’exécute souvent avant
qu’un `<Teams>` voisin ne soit monté) ; ils se remplissent dès que la source est définie.

## Options

| Option            | Type                                  | Par défaut                                                             |
| ----------------- | ------------------------------------- | ---------------------------------------------------------------------- |
| `locale`          | `string`                              | Anglais. Mêmes étiquettes que la propriété `locale`.                   |
| `onOpenFile`      | `(detail: OpenFileDetail) => void`    | Ouvre le lien de la pièce jointe dans un nouvel onglet.                |
| `onCreateChannel` | `() => void`                          | Demande un nom dans une boîte de dialogue et crée le canal.            |
| `onCallPanel`     | `(panel: 'chat' \| 'people') => void` | Rien : les panneaux Discussion et Participants d’un appel sont à vous. |
| `onDeleteMessage` | `(messageId: string) => void`         | Demande confirmation dans une boîte de dialogue, puis supprime.        |

## React

```tsx
import { useRef } from 'react';
import {
	Teams,
	TeamsBlock,
	useTeamsBuildingBlocks,
	type TeamsHandle,
} from 'openteams-react-viewer';

export function Layout() {
	const teams = useRef<TeamsHandle>(null);
	const blocks = useTeamsBuildingBlocks(teams, { locale: 'de' });
	return (
		<div className="layout">
			<TeamsBlock blocks={blocks} kind="channels" className="sidebar" />
			<Teams ref={teams} workspaceId="acme" userName="Ada" config={config} />
		</div>
	);
}
```

`useTeamsBuildingBlocks(source, options)` accepte un client, un handle ou une `ref`, et renvoie
`{ blocks, ref, client, state }`. Utilisez `<TeamsBlock blocks kind className />`, ou
`ref={blocks.ref('composer')}` sur un élément qui vous appartient. Appelez-le dans le composant qui rend
`<Teams ref>`.

## Vue

```vue
<script setup lang="ts">
import { ref } from 'vue';
import { Teams, TeamsBlock, useTeamsBuildingBlocks, type TeamsHandle } from 'openteams-vue-viewer';

const teams = ref<TeamsHandle>();
const blocks = useTeamsBuildingBlocks(teams, { locale: 'de' });
</script>

<template>
	<TeamsBlock :blocks="blocks" kind="channels" class="sidebar" />
	<Teams ref="teams" workspace-id="acme" user-name="Ada" :config="config" />
</template>
```

La source et les options peuvent être des valeurs, des refs ou des getters. Le résultat contient `blocks`,
`ref`, `state` (une ref superficielle) et `client()`.

## Solid

```tsx
import { createSignal } from 'solid-js';
import {
	Teams,
	TeamsBlock,
	createTeamsBuildingBlocks,
	type TeamsHandle,
} from 'openteams-solid-viewer';

export function Layout() {
	const [teams, setTeams] = createSignal<TeamsHandle>();
	const blocks = createTeamsBuildingBlocks(teams);
	return (
		<>
			{TeamsBlock({ blocks, kind: 'channels', class: 'sidebar' })}
			<Teams ref={setTeams} workspaceId="acme" userName="Ada" config={config} />
		</>
	);
}
```

`createTeamsBuildingBlocks(source, options?)` prend des accesseurs et renvoie
`{ blocks, ref, state, client }` ; `ref={blocks.ref('composer')}` fonctionne sur vos propres éléments.

## Svelte

```svelte
<script lang="ts">
	import { onDestroy } from 'svelte';
	import Teams from 'openteams-svelte-viewer';
	import {
		teamsBlock,
		teamsBuildingBlocks,
		type TeamsHandle,
	} from 'openteams-svelte-viewer/runtime';

	let handle: TeamsHandle | undefined = $state();
	const blocks = teamsBuildingBlocks();
	$effect(() => blocks.setSource(handle ?? null));
	onDestroy(() => blocks.destroy());
</script>

<div class="sidebar" use:teamsBlock={{ blocks, kind: 'channels' }}></div>
<Teams bind:handle workspaceId="acme" userName="Ada" {config} />
```

## Angular

```ts
import { Component, ViewChild, type AfterViewInit, type OnDestroy } from '@angular/core';
import {
	TeamsBlockDirective,
	TeamsWorkspaceComponent,
	createTeamsBuildingBlocks,
} from 'openteams-angular-viewer';

@Component({
	standalone: true,
	imports: [TeamsWorkspaceComponent, TeamsBlockDirective],
	template: `
		<div class="sidebar" teamsBlock="channels" [teamsBlocks]="blocks"></div>
		<teams-workspace workspaceId="acme" userName="Ada" [config]="config" />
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

## JavaScript natif

```ts
import { createTeams, createTeamsBlocks } from 'openteams-vanilla-viewer';

const client = createTeams({ workspaceId: 'acme', user: { id: 'u1', name: 'Ada' }, config });
const blocks = createTeamsBlocks(client, { locale: 'fr' });
const stopChannels = blocks.mount('channels', document.querySelector<HTMLElement>('#channels')!);
blocks.mount('messages', document.querySelector<HTMLElement>('#messages')!);
blocks.mount('composer', document.querySelector<HTMLElement>('#composer')!);

// plus tard
stopChannels(); // un seul bloc
blocks.destroy(); // tous
client.destroy();
```

`createTeamsBlocks(source, options)` renvoie `mount(kind, host)`, `ref(kind)` (un rappel stable qui
prend un hôte ou `null`), `setSource(source)`, `update(options)` et `destroy()`. Ce que renvoie
`mountTeams` est aussi une source.

## Ce que les blocs ne couvrent pas

Les blocs sont les pièces qui tiennent seules. Le volet des fils, les fichiers, les onglets de canal, les
discussions, le calendrier, l’activité, les paramètres, la connexion et l’aperçu de contenu n’existent que
dans l’élément `<teams-app>` complet ; montez-le (il peut se placer à côté de vos blocs) lorsque vous en
avez besoin. Les panneaux Discussion et Participants d’un appel vous appartiennent (`onCallPanel`).
La suppression d’un message demande confirmation dans une boîte de dialogue propre, sauf si vous
passez `onDeleteMessage`.
