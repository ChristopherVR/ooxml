# Collaboration, valeurs par défaut et assistant

Trois fonctionnalités facultatives fonctionnent à côté de l’éditeur Word dans tous les paquets de frameworks : des hooks de collaboration pour votre propre bouton Partager et votre liste de personnes, un fournisseur de thème et de langue pour une page entière, et un pont vers l’assistant qui sert les outils de document à un modèle que vous apportez. Chacune est un import distinct, si bien qu’une application qui n’en utilise aucune ne les charge pas. La page [Adaptateurs de frameworks](/fr/bindings) énumère les props et les événements ; cette page couvre les trois fonctionnalités.

Le paquet ne livre ni panneau de discussion ni fournisseur de modèle. Le pont de l’assistant n’effectue aucune requête réseau de son propre chef. La collaboration se connecte au serveur de salle que vous indiquez, comme décrit dans [Collaboration](/fr/collaboration).

## Hooks de collaboration

Les hooks affichent la salle dans laquelle se trouve l’éditeur. Ils ne remplacent pas la propriété `collaboration` ; ils la définissent à votre place, ou la lisent.

L’état comporte ces champs :

| Champ     | Signification                                                                                                                                  |
| --------- | ---------------------------------------------------------------------------------------------------------------------------------------------- |
| `active`  | Le document est partagé dans une salle.                                                                                                        |
| `roomId`  | Le nom de la salle, s’il y en a une.                                                                                                           |
| `status`  | `off` lorsqu’il n’y a pas de partage ; sinon l’état de la connexion.                                                                           |
| `synced`  | Le premier échange avec la salle est terminé.                                                                                                  |
| `role`    | Le rôle de cette fenêtre, lorsque la session en a un. `viewer` est en lecture seule.                                                           |
| `owner`   | Qui tient la salle : `none`, `prop` (la propriété `collaboration`), `join` (votre appel à `join`) ou `editor` (la boîte de dialogue Partager). |
| `peers`   | Toutes les personnes présentes dans la salle, sauf cette fenêtre.                                                                              |
| `mounted` | L’éditeur est présent sur la page.                                                                                                             |
| `joining` | `join` a été appelé et la salle n’est pas encore ouverte.                                                                                      |
| `error`   | Pourquoi la dernière adhésion a échoué, ou pourquoi le partage s’est arrêté. Effacé par `join` et `leave`.                                     |

Les commandes sont `join(options)`, `leave()` et `reconnect()`. `join` accepte les mêmes options que la propriété `collaboration` (`roomId`, `serverUrl`, `authToken`, `provider`, `webrtc` ou `session`). Elle se résout une fois la salle ouverte, et elle écrit aussi tout échec dans `error` ; la promesse peut donc être ignorée. `leave()` termine une salle que le hook a ouverte, ou une salle que la personne a lancée dans la boîte de dialogue Partager (propriétaire `editor`). Elle renvoie `false`, sans rien modifier, lorsqu’il n’existe aucune telle salle ou lorsque la propriété `collaboration` la tient. `reconnect()` redémarre la connexion et conserve le document ; elle renvoie `false` lorsque le document n’est pas partagé.

**La propriété `collaboration` l’emporte.** `join` est refusé tant que la propriété ou la boîte de dialogue Partager tient une salle. Une propriété définie après un `join` reprend la salle. Effacer la propriété ne rétablit pas le `join`.

**Montage et démontage.** `join` peut être appelé avant le montage de l’éditeur ; il attend l’éditeur. Un éditeur remonté rejoint de nouveau sa salle. Démonter le composant qui appelle le hook ne quitte pas la salle, si bien que fermer un panneau latéral n’arrête pas le partage. Démonter l’éditeur quitte en revanche une salle ouverte par la propriété, par `join` ou depuis la boîte de dialogue Partager. Une session démarrée avec `startYjsCollaboration` n’est pas quittée. Passez la poignée des blocs de construction (`handle: ref` dans les options de `useViewerBuildingBlocks`) : les hooks de collaboration et d’assistant l’acceptent aussi et suivent son canevas lors du montage, du démontage et du remontage.

Exemples :

React, avec `useWordCollaboration` de `docx-react-viewer` :

```tsx
const editor = useRef<EditorHandle>(null);
const { status, owner, peers, error, join, leave } = useWordCollaboration(editor);
<WordEditor ref={editor} />;
<button onClick={() => join({ roomId: 'report-1' })}>Partager</button>;
```

Vue, avec `useWordCollaboration` de `docx-vue-viewer`. `state` est une ref en lecture seule :

```vue
<script setup lang="ts">
import { ref } from 'vue';
import { useWordCollaboration, WordEditor, type EditorHandle } from 'docx-vue-viewer';
const editor = ref<EditorHandle>();
const { state, join, leave } = useWordCollaboration(editor);
</script>
<template>
	<WordEditor ref="editor" />
	<button @click="join({ roomId: 'report-1' })">Partager</button>
	<p>{{ state.status }}</p>
</template>
```

Solid, avec `createWordCollaboration` de `docx-solid-viewer`. Le handle vient de `editorRef`, et `state` est un accesseur :

```tsx
const [editor, setEditor] = createSignal<EditorHandle>();
const sharing = createWordCollaboration(editor);
<WordEditor editorRef={setEditor} />;
<button onClick={() => sharing.join({ roomId: 'report-1' })}>Partager</button>;
<p>{sharing.state().status}</p>;
```

Angular, avec `injectWordCollaboration` de `docx-angular-viewer`. Appelez-la dans un contexte d’injection, comme un initialiseur de champ. `state` est un signal :

```ts
export class ShareComponent {
	private readonly editor = viewChild(WordEditorComponent);
	protected readonly sharing = injectWordCollaboration(this.editor);
	share() {
		void this.sharing.join({ roomId: 'report-1' });
	}
}
```

Svelte, avec `useWordCollaboration` de `docx-svelte-viewer/runes`. Passez un getter pour l’élément. `state` est un getter :

```svelte
<script lang="ts">
	import WordEditor from 'docx-svelte-viewer';
	import { useWordCollaboration } from 'docx-svelte-viewer/runes';
	let editor: ReturnType<typeof WordEditor>;
	const sharing = useWordCollaboration(() => editor?.element);
</script>

<WordEditor bind:this={editor} />
<button onclick={() => sharing.join({ roomId: 'report-1' })}>Partager</button>
<p>{sharing.state.status}</p>
```

JavaScript natif, avec `createWordCollaboration` de `docx-vanilla-viewer`. Suivez l’éditeur monté, puis abonnez-vous à son état :

```js
const sharing = createWordCollaboration();
sharing.follow(editor); // le handle de mountEditor, ou l’élément <docx-editor>
sharing.subscribe(() => render(sharing.getSnapshot()));
await sharing.join({ roomId: 'report-1' });
// lorsque la page n’en a plus besoin :
sharing.release();
```

## Valeurs par défaut de thème et de langue

Un fournisseur définit `theme`, `themeColors` et `locale` pour chaque composant situé en dessous. Sans fournisseur, chaque composant utilise ses propres props. Le JavaScript natif n’a pas de fournisseur : passez `theme` et `locale` dans les options de chaque montage.

Chaque framework a sa propre forme :

| Framework | Fournir                                                             | Lire                     |
| --------- | ------------------------------------------------------------------- | ------------------------ |
| React     | `<OfficeDefaultsProvider theme locale themeColors>`                 | `useOfficeDefaults()`    |
| Vue       | `provideOfficeDefaults(source)`, ou `<OfficeDefaultsProvider>`      | `useOfficeDefaults()`    |
| Solid     | `<OfficeDefaultsProvider theme locale themeColors>`                 | `useOfficeDefaults()`    |
| Angular   | `provideOfficeDefaults(source)` dans `providers`                    | `injectOfficeDefaults()` |
| Svelte    | `setOfficeDefaults(source)` pendant l’initialisation d’un composant | `getOfficeDefaults()`    |

**Priorité.** Une prop explicite sur un composant l’emporte en bloc : une prop `themeColors` n’est pas fusionnée avec celle du fournisseur. Les fournisseurs imbriqués fusionnent couleur par couleur, et chacun hérite des valeurs qu’il ne définit pas. Un composant hors de tout fournisseur conserve ses props telles quelles.

**Changements en direct.** Un changement atteint les éditeurs montés sous forme de changement de prop, si bien que rien ne se remonte. Une valeur que le fournisseur retire remet l’éditeur à la valeur par défaut de la règle. Angular et Vue acceptent une fonction ou une ref, et Svelte accepte un getter ; chacun est suivi, de sorte qu’il peut lire des signaux ou `$state`.

**Plusieurs produits.** Le même fournisseur sert les composants de chaque produit Office qui y adhère. Word et Excel utilisent les règles par défaut ; Visio fait correspondre ses propres noms de couleurs. Les produits compilés séparément partagent un seul fournisseur, car le contexte est retrouvé via `globalThis` pour chaque copie du framework.

Exemples :

React :

```tsx
<OfficeDefaultsProvider theme="dark" locale="de">
	<WordEditor />
</OfficeDefaultsProvider>
```

Vue, avec la forme de composant :

```vue
<OfficeDefaultsProvider theme="dark" locale="de">
	<WordEditor />
</OfficeDefaultsProvider>
```

Solid :

```tsx
<OfficeDefaultsProvider theme="dark" locale="de">
	<WordEditor />
</OfficeDefaultsProvider>
```

Angular, dans `bootstrapApplication` ou une route :

```ts
providers: [provideOfficeDefaults(() => ({ theme: theme(), locale: 'de' }))];
```

Svelte, dans le composant parent. Appelez-la pendant l’initialisation du composant :

```svelte
<script lang="ts">
	import { setOfficeDefaults } from 'docx-svelte-viewer';
	let theme = $state<'light' | 'dark'>('dark');
	setOfficeDefaults(() => ({ theme, locale: 'de' }));
</script>
```

JavaScript natif, par montage :

```js
mountEditor(container, { theme: 'dark', locale: 'de' });
```

## Remplacement du document ouvert {#replacing-the-open-document}

`replaceContent(bytes)` sur `<docx-editor>` place les octets que vous passez (un `Uint8Array` ou un `ArrayBuffer`) dans le document ouvert, comme une modification. Elle se résout une fois la modification appliquée. Elle rejette avec un `AbortError`, et laisse le document tel quel, lorsque la modification est refusée : le document est en lecture seule, modifié entre-temps ou fermé, ou il est partagé dans une salle (quittez d’abord la salle).

Une modification appliquée n’ouvre pas un nouveau fichier. Le nom du fichier, le stockage (y compris un fichier ouvert depuis un fournisseur cloud), l’indicateur de lecture seule et les données de récupération restent, si bien que Enregistrer écrit vers l’emplacement d’origine. Le document est marqué comme modifié, les événements de modification se déclenchent et aucun événement de chargement ne se déclenche. La sélection et la position de défilement restent ; l’historique d’annulation repart de zéro.

Le pont de l’assistant utilise cet appel pour les modifications approuvées. Un éditeur qu’un hôte enregistre sans `replaceContent` reçoit la même modification qu’un chargement de document, si bien que sa sélection et son historique d’annulation sont perdus.

## Pont de l’assistant

Le pont de l’assistant sert un assistant que vous apportez. Il expose les outils de document de la couche d’automatisation pour les éditeurs montés. Vous envoyez les descriptions d’outils à votre modèle, exécutez les appels d’outils qu’il effectue, et affichez les modifications qui attendent une personne.

- `describe()` renvoie les outils sous forme de spécifications d’appel de fonctions. Chacun exige une `target`.
- `call(name, { target, params })` exécute un outil. Pour une modification, l’appel se résout une fois la modification décidée et appliquée. `changed` indique si le document a changé.
- `pending` liste les modifications qui attendent une personne, de la plus ancienne à la plus récente. `approve(id)` en applique une ; `reject(id)` l’écarte. Toutes deux renvoient `false` lorsque la modification n’est plus en attente.
- `running` compte les appels non terminés, y compris ceux qui attendent une personne. `error` contient la raison de l’échec du dernier appel.

La `target` est l’identifiant de l’éditeur. Elle prend par défaut le format, si bien qu’un éditeur Word est `docx`. Passez `id` au hook pour la nommer autrement.

**Modes.** `mode` vaut `review` (par défaut), `auto` ou `read-only`.

- `review` place chaque modification dans `pending`.
- `auto` applique les modifications immédiatement.
- `read-only` refuse les modifications.

Une `policy` (issue de `normalizeAiPolicy` dans `ooxml-core/ai`) ne peut que retirer des droits au mode. L’option `tools` expose une liste plus courte que le lot par défaut. Le lot couvre tous les outils Word, Excel et Visio ; il est chargé par le premier `describe()` ou `call()`.

**Options.** Les options peuvent être un seul objet réactif que vous modifiez sur place (`$state` de Svelte, un store Solid, un objet `reactive` de Vue) : la modification prend effet immédiatement. En JavaScript natif, un objet modifié ne prend effet que lorsque vous le repassez à `update()` ou `configure()`.

**Limites.**

- Les appels pour un même éditeur s’exécutent un à la fois. Tant qu’une modification attend une personne, l’appel suivant vers cet éditeur attend aussi.
- Une modification approuvée change le document ouvert sur place (voir [remplacement du document ouvert](#replacing-the-open-document)).
- Un éditeur Word partagé dans une salle refuse les modifications de l’assistant, car la modification remplacerait le document de la salle. Quittez d’abord la salle.
- Démonter l’éditeur ou le composant qui appelle le hook rejette ce qui est en attente. Remplacer l’éditeur fait de même. Passer `mode` à `read-only` rejette aussi ce qui est en attente.

**Une conversation sur plusieurs éditeurs.** Créez un pont avec `createAssistantBridge()` et passez-le à chaque hook comme `bridge`, avec un `id` distinct pour chaque éditeur. Lorsqu’un pont est passé, son propre `configure` décide de `mode`, `policy` et `tools`, et non les options du hook. Lisez l’état du pont avec `useAssistantBridge(bridge)` en React ou Vue, ou `createAssistantBridgeState(bridge)` en Solid.

Exemples :

React, avec `useWordAssistant` de `docx-react-viewer` :

```tsx
function Assistant() {
	const editor = useRef<EditorHandle>(null);
	// envoyez describe() à votre modèle ; exécutez ses appels avec call(name, { target: 'docx', params })
	const { pending, approve } = useWordAssistant(editor, { mode: 'review' });
	return (
		<>
			<WordEditor ref={editor} />
			{pending.map((edit) => (
				<button key={edit.id} onClick={() => approve(edit.id)}>
					Accepter {edit.tool}
				</button>
			))}
		</>
	);
}
```

Vue, avec `useWordAssistant` de `docx-vue-viewer`. `state` est une ref en lecture seule :

```ts
const editor = ref<EditorHandle>();
const { state, describe, call, approve, reject } = useWordAssistant(editor, { mode: 'review' });
// state.value.pending liste les modifications qui attendent une personne
```

Solid, avec `createWordAssistant` de `docx-solid-viewer`. `options` est un accesseur, et `state` aussi :

```ts
const [editor, setEditor] = createSignal<EditorHandle>();
const assistant = createWordAssistant(editor, () => ({ mode: 'review' }));
// assistant.state().pending liste les modifications qui attendent une personne
```

Angular, avec `injectWordAssistant` de `docx-angular-viewer`, dans un contexte d’injection. `state` est un signal :

```ts
export class AssistantComponent {
	private readonly editor = viewChild(WordEditorComponent);
	protected readonly assistant = injectWordAssistant(this.editor, () => ({ mode: 'review' }));
	// this.assistant.state().pending liste les modifications qui attendent une personne
}
```

Svelte, avec `useWordAssistant` de `docx-svelte-viewer/runes`. Passez un getter pour l’élément et, facultativement, un getter pour les options :

```svelte
<script lang="ts">
	import { useWordAssistant } from 'docx-svelte-viewer/runes';
	let editor: ReturnType<typeof WordEditor>;
	const assistant = useWordAssistant(
		() => editor?.element,
		() => ({ mode: 'review' }),
	);
</script>

{#each assistant.state.pending as edit (edit.id)}
	<button onclick={() => assistant.approve(edit.id)}>Accepter {edit.tool}</button>
{/each}
```

JavaScript natif, avec `createWordAssistant` de `docx-vanilla-viewer`. Suivez l’éditeur monté, puis lisez son instantané :

```js
const assistant = createWordAssistant({ mode: 'review' });
assistant.follow(editor); // le handle de mountEditor, ou l’élément <docx-editor>
assistant.subscribe(() => render(assistant.getSnapshot().pending));
// name et params viennent de l’appel d’outil de votre modèle ; les descriptions viennent de describe()
const result = await assistant.call(name, { target: 'docx', params });
assistant.approve(assistant.getSnapshot().pending[0].id);
// lorsque la page n’en a plus besoin :
assistant.release();
```

L’assistant JavaScript natif est aussi celui à utiliser avec un élément `<docx-editor>` nu, qui n’a aucun hook de framework.
