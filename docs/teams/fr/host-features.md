# Collaboration, valeurs par défaut et assistant

Trois fonctionnalités se placent à côté d’un composant `<Teams>` (ou de `mountTeams`, ou de `<teams-app>`). Elles travaillent sur le même handle que [Comment fonctionnent les liaisons](/fr/bindings), ou sur un client brut :

- **Présence** : qui se trouve dans l’espace de travail et si la connexion est établie, en lecture seule.
- **Valeurs par défaut** : un thème et une langue qu’un fournisseur donne à chaque composant Teams situé en dessous.
- **Assistant** : un pont qui permet à votre propre modèle de lister les canaux, de lire les messages et de rédiger un message. Une personne approuve chaque brouillon avant sa publication.

Chaque fonctionnalité se trouve dans le paquet du framework, sous les noms propres à ce framework. Le paquet n’embarque aucun panneau de discussion, n’inclut aucun fournisseur de modèle et n’émet aucune requête réseau pour ces fonctionnalités. Votre modèle et vos appels au serveur relèvent de votre propre code.

## Présence

`useTeamsCollaboration` (et ses équivalents) renvoie cet état. Il est en lecture seule et suit l’espace de travail affiché, y compris après que l’élément a démarré un nouveau client :

| Champ      | Ce qu’il contient                                                                                                        |
| ---------- | ------------------------------------------------------------------------------------------------------------------------ |
| `active`   | `true` tant qu’un client fonctionne, `false` sinon.                                                                      |
| `status`   | L’état de la connexion : `disconnected`, `connecting`, `connected` ou `error`. `off` tant qu’aucun client ne fonctionne. |
| `mode`     | `local` (onglets d’un même navigateur) ou `server`. `undefined` tant qu’aucun client ne fonctionne.                      |
| `people`   | Toutes les personnes de l’espace de travail, cette fenêtre comprise.                                                     |
| `peers`    | Toutes les personnes sauf cette fenêtre.                                                                                 |
| `role`     | `moderator` ou `member`. `undefined` tant qu’aucun client ne fonctionne.                                                 |
| `readOnly` | `true` lorsque cette fenêtre ne peut que lire l’espace de travail.                                                       |

Teams n’a ni salle à rejoindre ni salle à quitter : un espace de travail est partagé par nature. Il n’existe donc ni commandes `join`, `leave` ou `reconnect`, ni propriété de collaboration qui pourrait l’emporter sur elles. Utilisez `connect()` et `disconnect()` sur le handle pour passer en ligne ou hors ligne. Démonter le composant retire la présence qu’il affichait, et le monter de nouveau pour le même `workspaceId` l’affiche à nouveau.

::: code-group

```tsx [React]
import { useRef } from 'react';
import { Teams, useTeamsCollaboration, type TeamsHandle } from 'openteams-react-viewer';

const teams = useRef<TeamsHandle>(null);
const presence = useTeamsCollaboration(teams);
// <p>{presence.status}, {presence.peers.length} autres</p>
// <Teams ref={teams} workspaceId="acme" userName="Ada" />
```

```ts [Vue]
import { ref } from 'vue';
import { useTeamsCollaboration, type TeamsHandle } from 'openteams-vue-viewer';

const teams = ref<TeamsHandle | null>(null); // la ref de template de <Teams ref="teams">
const presence = useTeamsCollaboration(teams); // ComputedRef : presence.value.status
```

```ts [Angular]
import { viewChild } from '@angular/core';
import { injectTeamsCollaboration, TeamsWorkspaceComponent } from 'openteams-angular-viewer';

// Dans l’initialiseur de champ d’un composant (un contexte d’injection)
readonly workspace = viewChild(TeamsWorkspaceComponent);
readonly presence = injectTeamsCollaboration(this.workspace); // presence().status
```

```svelte [Svelte]
<script>
	import Teams from 'openteams-svelte-viewer';
	import { useTeamsCollaboration } from 'openteams-svelte-viewer/runtime';

	let handle = $state();
	const presence = useTeamsCollaboration(() => handle);
</script>

<Teams bind:handle workspaceId="acme" userName="Ada" />
<p>{presence.state.status}</p>
```

```tsx [Solid]
import { createSignal } from 'solid-js';
import { Teams, createTeamsCollaboration, type TeamsHandle } from 'openteams-solid-viewer';

const [teams, setTeams] = createSignal<TeamsHandle>();
const presence = createTeamsCollaboration(teams); // presence().status
// <Teams ref={setTeams} workspaceId="acme" userName="Ada" />
```

```ts [Vanilla]
import { createTeamsCollaboration, mountTeams } from 'openteams-vanilla-viewer';

const mounted = mountTeams(container, { workspaceId: 'acme', userName: 'Ada' });
const presence = createTeamsCollaboration(mounted);
const stop = presence.subscribe(() => render(presence.getSnapshot()));
// Appelez stop() lorsque vous ne l’affichez plus.
```

:::

## Valeurs par défaut du thème et de la langue

Un fournisseur donne `theme` et `locale` à chaque composant Teams situé en dessous. Le même fournisseur sert aussi les composants Word, Excel et Visio, qui lisent ces deux mêmes valeurs (ainsi que les couleurs, que Teams ignore).

D’où vient chaque valeur, la première correspondance l’emporte :

1. Une propriété du composant (`theme`, `locale`). Elle l’emporte sur tout le reste.
2. Le fournisseur le plus proche qui définit la valeur.
3. Pour `theme`, le thème que la personne a enregistré dans la boîte de dialogue des paramètres. Pour `locale`, l’anglais.

Les valeurs de `theme` sont :

- `light` ou `dark` : l’élément affiche ce thème.
- `auto` : l’élément suit la page. Les jetons suivent alors le thème de couleurs du système, ou l’attribut `data-office-theme` de la page (voir [Thèmes](/fr/theming)).
- `undefined` (ou un fournisseur qui le laisse de côté) : le thème enregistré par la personne s’applique de nouveau.

Tant que l’hôte définit `theme`, un choix dans la boîte de dialogue des paramètres reste affiché et enregistré. La valeur de l’hôte reprend le dessus lorsque celui-ci en définit une autre. Un nouveau rendu avec la même valeur conserve le choix de la personne. Modifier la valeur met à jour l’élément monté sur place : il n’est pas remonté et sa connexion est conservée.

Les fournisseurs s’imbriquent. Un fournisseur imbriqué hérite de ce qu’il laisse de côté, et une propriété explicite sur un composant l’emporte toujours. Teams n’a pas d’option de couleurs : les `themeColors` d’un fournisseur sont donc ignorés ici.

::: code-group

```tsx [React]
import { OfficeDefaultsProvider, Teams } from 'openteams-react-viewer';

<OfficeDefaultsProvider theme="dark" locale="de">
	<Teams workspaceId="acme" userName="Ada" />
</OfficeDefaultsProvider>;
```

```vue [Vue]
<script setup lang="ts">
import { computed, ref } from 'vue';
import { provideOfficeDefaults } from 'openteams-vue-viewer';

const theme = ref<'light' | 'dark' | 'auto'>('dark');
// Tout ce qui se trouve sous ce composant reçoit la valeur courante ; un changement l’atteint sur place.
provideOfficeDefaults(() => ({ theme: theme.value, locale: 'de' }));
</script>
```

```ts [Angular]
import { signal } from '@angular/core';
import { bootstrapApplication } from '@angular/platform-browser';
import { provideOfficeDefaults } from 'openteams-angular-viewer';

export const theme = signal<'light' | 'dark' | 'auto'>('dark');

bootstrapApplication(App, {
	providers: [provideOfficeDefaults(() => ({ theme: theme(), locale: 'de' }))],
});
```

```svelte [Svelte]
<script>
	import { setOfficeDefaults } from 'openteams-svelte-viewer/runtime';

	let theme = $state('dark');
	// Appelez-la pendant l’initialisation du composant. La fonction d’accès suit le $state.
	setOfficeDefaults(() => ({ theme, locale: 'de' }));
</script>
```

```tsx [Solid]
import { createSignal } from 'solid-js';
import { OfficeDefaultsProvider, Teams } from 'openteams-solid-viewer';

const [theme] = createSignal<'light' | 'dark' | 'auto'>('dark');

<OfficeDefaultsProvider theme={theme()} locale="de">
	<Teams workspaceId="acme" userName="Ada" />
</OfficeDefaultsProvider>;
```

```ts [Vanilla]
import { mountTeams, type OfficeDefaults } from 'openteams-vanilla-viewer';

// Le JS natif n’a pas d’arbre : répartissez un seul objet dans chaque montage.
const shared: OfficeDefaults = { theme: 'dark', locale: 'de' };
const mounted = mountTeams(container, { ...shared, workspaceId: 'acme' });
mounted.update({ ...shared, workspaceId: 'acme', theme: 'light' }); // appliqué sur place
```

:::

## L’assistant

L’assistant permet à un modèle de votre choix de travailler avec un espace de travail. Il propose trois outils :

| Outil                 | Paramètres                                      | Ce qu’il fait                                                                               |
| --------------------- | ----------------------------------------------- | ------------------------------------------------------------------------------------------- |
| `teams_list_channels` | aucun                                           | Liste les canaux et discussions que la personne peut voir : `id`, `name`, `kind`, `unread`. |
| `teams_read_messages` | `channelId`, `limit` (1 à 100, 30 par défaut)   | Lit les derniers messages d’un canal ou d’une discussion.                                   |
| `teams_draft_message` | `channelId`, `text` (jusqu’à 20 000 caractères) | Propose un message. Rien n’est publié tant qu’une personne ne l’a pas approuvé.             |

L’assistant est un pont. `describe()` renvoie les spécifications d’appel de fonction pour votre modèle. Votre modèle demande un outil, et votre code appelle `call(name, { target, params })`. La cible d’un espace de travail Teams est `teams` par défaut ; passez `id` dans les options pour en utiliser une autre.

```ts
const tools = await describe(); // transmettez-les à votre modèle
const listed = await call('teams_list_channels', { target: 'teams', params: {} });
```

L’état et les commandes sont :

- `pending` : les brouillons qui attendent une décision, du plus ancien au plus récent. Chacun a `id`, `target`, `tool`, `params`, `format` et `result`. Pour un brouillon, `result` vaut `{ channelId, channelName, text }`. Il n’y a pas de champs `before` ni `after` pour Teams.
- `approve(id)` : publie le brouillon dans son canal ou sa discussion, au nom de la personne. L’appel qui a proposé le brouillon se résout alors avec `changed: true` et le nouveau `messageId`.
- `reject(id)` : supprime le brouillon. Cet appel se résout avec `discarded: true` et `changed: false`.
- `mode`, `running`, `error` et `targets` (les espaces de travail ouverts).

Modes :

- `review` (par défaut) : les brouillons attendent dans `pending`.
- `auto` : applique tout de suite les modifications de documents, mais un brouillon Teams attend toujours son approbation. Une personne doit approuver chaque brouillon.
- `read-only` : les brouillons sont refusés, la lecture reste possible. Passer en `read-only` rejette ce qui est en attente.

**Options.** Les options peuvent être un seul objet réactif que vous modifiez sur place (`$state` de Svelte, un store Solid, un objet `reactive` de Vue) : la modification prend effet immédiatement. En JavaScript natif, un objet modifié ne prend effet que lorsque vous le repassez à `update()` ou `configure()`.

Une `policy` ne peut que retirer des droits. Construisez-la avec `normalizeAiPolicy` depuis `ooxml-core/ai`. Les outils Teams exigent que la fonctionnalité de politique `teamsContext` soit activée. Sans elle, l’espace de travail n’est pas proposé à l’assistant, et les appels échouent avec `Teams content is not available to the assistant in this workspace.`

Démonter l’espace de travail, ou le composant qui appelle le hook, rejette ce qui est en attente. Rien n’est publié, et l’appel en attente se résout avec `discarded: true`.

::: code-group

```tsx [React]
import { useRef } from 'react';
import { Teams, useTeamsAssistant, type TeamsHandle } from 'openteams-react-viewer';

const teams = useRef<TeamsHandle>(null);
const { pending, describe, call, approve, reject } = useTeamsAssistant(teams, { mode: 'review' });
// pending.map((draft) => <button onClick={() => approve(draft.id)}>Publier</button>)
// <Teams ref={teams} workspaceId="acme" userName="Ada" />
```

```ts [Vue]
import { ref } from 'vue';
import { useTeamsAssistant, type TeamsHandle } from 'openteams-vue-viewer';

const teams = ref<TeamsHandle | null>(null);
const { state, describe, call, approve, reject } = useTeamsAssistant(teams);
// state.value.pending : les brouillons qui attendent une décision
```

```ts [Angular]
import { viewChild } from '@angular/core';
import { injectTeamsAssistant, TeamsWorkspaceComponent } from 'openteams-angular-viewer';

readonly workspace = viewChild(TeamsWorkspaceComponent);
readonly assistant = injectTeamsAssistant(this.workspace, () => ({ mode: 'review' }));
// assistant.state().pending, assistant.approve(id)
```

```svelte [Svelte]
<script>
	import Teams from 'openteams-svelte-viewer';
	import { useTeamsAssistant } from 'openteams-svelte-viewer/runtime';

	let handle = $state();
	const assistant = useTeamsAssistant(() => handle);
</script>

<Teams bind:handle workspaceId="acme" userName="Ada" />
{#each assistant.state.pending as draft (draft.id)}
	<button onclick={() => assistant.approve(draft.id)}>Publier</button>
{/each}
```

```tsx [Solid]
import { createSignal } from 'solid-js';
import { createTeamsAssistant, type TeamsHandle } from 'openteams-solid-viewer';

const [teams, setTeams] = createSignal<TeamsHandle>();
const { state, describe, call, approve, reject } = createTeamsAssistant(teams);
// state().pending : les brouillons qui attendent une décision
```

```ts [Vanilla]
import { createTeamsAssistant, mountTeams } from 'openteams-vanilla-viewer';

const mounted = mountTeams(container, { workspaceId: 'acme', userName: 'Ada' });
const assistant = createTeamsAssistant({ mode: 'review' });
assistant.follow(mounted);
assistant.subscribe(() => render(assistant.getSnapshot().pending));
// Appelez release() avant de retirer l’espace de travail : elle rejette ce qui est en attente.
```

:::

### Un seul panneau de discussion pour plusieurs éditeurs

Lorsqu’une page contient un espace de travail Teams et un éditeur Word ou Excel, créez un seul pont et passez-le à chaque hook. Le pont détient alors les éléments en attente de tous. Le pont a la même forme dans chaque framework : `createAssistantBridge(options?)`. Lisez-le avec la fonction de hook ou d’état propre au framework :

| Framework | Créer le pont                   | Le lire                                        |
| --------- | ------------------------------- | ---------------------------------------------- |
| React     | `createAssistantBridge` (React) | `useAssistantBridge(bridge)`                   |
| Vue       | `createAssistantBridge` (Vue)   | `useAssistantBridge(bridge)`                   |
| Angular   | `createAssistantBridge`         | le `bridge` renvoyé par `injectTeamsAssistant` |
| Svelte    | `createAssistantBridge`         | le `bridge` renvoyé par `useTeamsAssistant`    |
| Solid     | `createAssistantBridge`         | `createAssistantBridgeState(bridge)`           |
| JS natif  | `createAssistantBridge`         | `assistant.bridge`                             |

Donnez à chaque éditeur son propre `id` dans ses options.

## Ce que les fonctionnalités ne font pas

- Aucun panneau de discussion, aucun modèle et aucun fournisseur. L’assistant ne propose que des outils et conserve des brouillons.
- Aucune requête réseau pour la présence, les valeurs par défaut ou l’assistant. Un message n’est publié que lorsqu’une personne l’approuve, par la connexion propre à l’espace de travail.
- Un brouillon approuvé publie un message. Aucun document n’est modifié, si bien que rien n’est réinitialisé dans un document Word, Excel ou Visio ouvert. (Ces éditeurs appliquent une modification approuvée au document ouvert sur place ; Word et Excel la refusent tant que le document est partagé dans une salle.)
- L’état de présence n’est pas un moyen de rejoindre ou de quitter un espace de travail. Il ne montre que ce que l’espace de travail affiché contient.

Voir aussi [les guides par framework](/fr/frameworks/react), [l’API de l’élément](/fr/api) et [Thèmes](/fr/theming).
