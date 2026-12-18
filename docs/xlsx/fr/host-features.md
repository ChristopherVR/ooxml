# Collaboration, valeurs par défaut et assistant

Chaque paquet de framework offre à votre application trois outils à côté de l’éditeur :

- **Des hooks de collaboration** indiquent qui se trouve dans la salle et permettent à votre propre bouton Partager d’y entrer ou d’en sortir.
- **Un fournisseur de valeurs par défaut** définit le thème, les couleurs et la langue de chaque éditeur situé en dessous.
- **Un pont d’assistant** met les outils du classeur à la disposition d’un modèle que vous apportez, et retient chaque modification jusqu’à ce qu’une personne l’approuve.

Ces outils passent par l’élément éditeur. Le paquet ne fournit aucun panneau de discussion, n’inclut aucun fournisseur de modèle et n’effectue aucune requête réseau pour l’assistant. Le partage ne communique qu’avec le serveur que vous lui indiquez, comme le décrit la page [collaboration](/fr/collaboration).

## Hooks de collaboration {#collaboration-hooks}

Chaque framework propose un seul appel pour l’éditeur que vous montez. Il renvoie l’état de la salle et trois commandes : `join(options)`, `leave()` et `reconnect()`.

| Framework | Appel                                                                      |
| --------- | -------------------------------------------------------------------------- |
| React     | `useExcelCollaboration(ref)`                                               |
| Vue       | `useExcelCollaboration(editor)`, avec `editor` une référence de modèle     |
| Solid     | `createExcelCollaboration(handle)`, avec `handle` la valeur de `editorRef` |
| Angular   | `injectExcelCollaboration(editor)`, avec `editor` un signal `viewChild`    |
| Svelte    | `useExcelCollaboration(() => editor?.element)` depuis `/runtime`           |
| Vanilla   | `createExcelCollaboration()`, puis `follow(editor)`                        |

L’état contient les champs suivants :

- `active`, `roomId`, `status` et `synced` : la salle, telle que la signale l’éditeur. `active` vaut false lorsque l’éditeur n’est pas partagé.
- `people` : toutes les personnes de la salle, cette fenêtre en premier. `peers` exclut cette fenêtre.
- `owner` : qui détient la salle : `prop` (la prop `collaboration`), `join` (votre appel), `editor` (l’utilisateur, depuis la boîte de dialogue Partager) ou `none`.
- `mounted` et `joining` : si l’éditeur est présent sur la page, et si un `join` est en attente.
- `error` : la raison de l’échec du dernier `join`, ou de l’arrêt du partage. Un `join` échoué rejette aussi sa promesse.

Les commandes :

- `join(options)` partage le document dans une salle. Sa promesse se résout lorsque la salle est ouverte. Elle peut être appelée avant le montage de l’éditeur : elle attend alors l’éditeur.
- `leave()` termine une salle que `join` a ouverte, ou une salle que la personne a lancée depuis la boîte de dialogue Partager (propriétaire `editor`). Elle renvoie false lorsqu’il n’existe pas de salle de ce type, ou lorsque la prop `collaboration` la tient.
- `reconnect()` relance la connexion et conserve le document. Elle renvoie false lorsque l’éditeur n’est pas partagé.

Les règles :

- **La prop `collaboration` l’emporte.** Tant que la prop contient une salle, `join` est refusé et la prop reste inchangée. Une prop définie après un `join` prend la salle en charge. Effacer la prop ne rétablit pas la salle rejointe.
- **Un éditeur remonté rejoint à nouveau la salle.** Le remontage ne met pas fin au `join`.
- **La poignée des blocs de construction fonctionne aussi.** Passez la poignée (`handle: ref` dans les options de `useViewerBuildingBlocks`) : les hooks suivent son canevas lors du montage, du démontage et du remontage.
- **Démonter le composant qui appelle le hook ne quitte pas la salle.** Fermer un panneau latéral n’arrête pas le partage. Démonter l’éditeur, si.
- **`join` accepte les mêmes options que la prop `collaboration`**, comme `roomId`, `serverUrl` et `user`. Sans `serverUrl`, le partage ne fonctionne qu’entre des fenêtres du même navigateur.

React :

```tsx
import { useRef } from 'react';
import {
	SpreadsheetEditor,
	useExcelCollaboration,
	type EditorHandle,
} from '@christophervr/xlsx-react-viewer';

export function Budget() {
	const editor = useRef<EditorHandle>(null);
	const sharing = useExcelCollaboration(editor);
	return (
		<>
			<button onClick={() => void sharing.join({ roomId: 'budget-2026' })}>
				{sharing.active ? 'Partagé' : 'Partager'}
			</button>
			<SpreadsheetEditor ref={editor} src="/files/budget.xlsx" />
		</>
	);
}
```

Vue :

```vue
<script setup lang="ts">
import { ref } from 'vue';
import { SpreadsheetEditor, useExcelCollaboration, type EditorHandle } from 'xlsx-vue-viewer';

const editor = ref<EditorHandle>();
const sharing = useExcelCollaboration(editor);
</script>

<template>
	<button @click="sharing.join({ roomId: 'budget-2026' })">
		{{ sharing.state.value.active ? 'Partagé' : 'Partager' }}
	</button>
	<SpreadsheetEditor ref="editor" src="/files/budget.xlsx" />
</template>
```

Solid :

```tsx
import { createSignal } from 'solid-js';
import { createExcelCollaboration, SpreadsheetEditor, type EditorHandle } from 'xlsx-solid-viewer';

export function Budget() {
	const [handle, setHandle] = createSignal<EditorHandle>();
	const sharing = createExcelCollaboration(handle);
	return (
		<>
			<button onClick={() => void sharing.join({ roomId: 'budget-2026' })}>
				{sharing.state().active ? 'Partagé' : 'Partager'}
			</button>
			<SpreadsheetEditor editorRef={setHandle} src="/files/budget.xlsx" />
		</>
	);
}
```

Angular :

```ts
import { Component, viewChild } from '@angular/core';
import { injectExcelCollaboration, SpreadsheetEditorComponent } from 'xlsx-angular-viewer';

@Component({
	selector: 'app-budget',
	standalone: true,
	imports: [SpreadsheetEditorComponent],
	template: `
		<button (click)="sharing.join({ roomId: 'budget-2026' })">
			{{ sharing.state().active ? 'Partagé' : 'Partager' }}
		</button>
		<spreadsheet-editor src="/files/budget.xlsx" />
	`,
})
export class BudgetComponent {
	private readonly editor = viewChild(SpreadsheetEditorComponent);
	readonly sharing = injectExcelCollaboration(this.editor);
}
```

Svelte :

```svelte
<script>
	import XlsxEditor from 'xlsx-svelte-viewer';
	import { useExcelCollaboration } from 'xlsx-svelte-viewer/runtime';

	let editor = $state();
	const sharing = useExcelCollaboration(() => editor?.element);
</script>

<button onclick={() => sharing.join({ roomId: 'budget-2026' })}>
	{sharing.state.active ? 'Partagé' : 'Partager'}
</button>
<XlsxEditor bind:this={editor} src="/files/budget.xlsx" />
```

Vanilla :

```ts
import { createExcelCollaboration, mountEditor } from 'xlsx-vanilla-viewer';

const sharing = createExcelCollaboration();
const editor = mountEditor(document.querySelector('#editor')!, { src: '/files/budget.xlsx' });
sharing.follow(editor);
sharing.subscribe(() => render(sharing.getSnapshot()));
await sharing.join({ roomId: 'budget-2026' });
// Plus tard : sharing.release() cesse de suivre l’éditeur et laisse la salle ouverte ; sharing.leave() la quitte.
```

## Valeurs par défaut du thème et de la langue {#theme-and-locale-defaults}

Un fournisseur de valeurs par défaut transmet `theme`, `themeColors` et `locale` à chaque éditeur situé en dessous. Utilisez-le lorsqu’un même réglage doit couvrir toute une page.

- **Priorité.** Une prop sur l’éditeur l’emporte sur le fournisseur, et le fournisseur l’emporte sur la valeur propre à l’éditeur (thème `auto`, langue `en`, aucune surcharge de couleurs).
- **Un `themeColors` explicite remplace les couleurs du fournisseur.** Les deux ne sont pas fusionnés. Les fournisseurs imbriqués sont fusionnés couleur par couleur : un fournisseur intérieur règle les couleurs qu’il nomme et hérite du reste.
- **Changements en direct.** Un changement dans le fournisseur atteint un éditeur monté sous forme de changement de prop. Rien n’est remonté : le classeur ouvert, la sélection et l’historique d’annulation sont conservés. Un changement de langue charge les chaînes de cette langue lorsqu’elles sont nécessaires.
- **Une valeur retirée revient à la valeur par défaut.** Si le fournisseur ne fournit plus une valeur, l’éditeur reprend sa propre valeur par défaut pour ce réglage.
- **Sans fournisseur**, un composant transmet ses props telles quelles.
- **Plusieurs produits.** Le fournisseur n’est pas propre à Excel. Seuls les paquets Excel le lisent dans cette version : un éditeur Word ou Visio situé en dessous n’est pas encore concerné.
- **Le JavaScript vanilla n’a pas de fournisseur.** Définissez `theme` et `locale` dans les options de chaque montage.

Fournisseurs et lecteurs, par framework :

| Framework | Fournisseur                                                           | Lecteur                                 |
| --------- | --------------------------------------------------------------------- | --------------------------------------- |
| React     | `OfficeDefaultsProvider` (props `theme`, `themeColors`, `locale`)     | `useOfficeDefaults()`                   |
| Vue       | composant `OfficeDefaultsProvider` ou `provideOfficeDefaults(source)` | `useOfficeDefaults()`, une ref calculée |
| Solid     | `OfficeDefaultsProvider` (mêmes props que React)                      | `useOfficeDefaults()`, un accesseur     |
| Angular   | `provideOfficeDefaults(source)` dans `providers`                      | `injectOfficeDefaults()`, un signal     |
| Svelte    | `setOfficeDefaults(source)` dans le script d’un composant             | `getOfficeDefaults()`, un getter        |

React :

```tsx
import { OfficeDefaultsProvider, SpreadsheetEditor } from '@christophervr/xlsx-react-viewer';

<OfficeDefaultsProvider theme="dark" locale="de">
	<SpreadsheetEditor src="/files/budget.xlsx" />
</OfficeDefaultsProvider>;
```

Vue :

```vue
<OfficeDefaultsProvider theme="dark" locale="de">
	<SpreadsheetEditor src="/files/budget.xlsx" />
</OfficeDefaultsProvider>
```

Solid :

```tsx
import { OfficeDefaultsProvider, SpreadsheetEditor } from 'xlsx-solid-viewer';

<OfficeDefaultsProvider theme="dark" locale="de">
	<SpreadsheetEditor src="/files/budget.xlsx" />
</OfficeDefaultsProvider>;
```

Angular, dans les providers de l’application. La source est une fonction : un signal lu à l’intérieur reste donc réactif :

```ts
import { bootstrapApplication } from '@angular/platform-browser';
import { provideOfficeDefaults } from 'xlsx-angular-viewer';

bootstrapApplication(AppComponent, {
	providers: [provideOfficeDefaults(() => ({ theme: 'dark', locale: 'de' }))],
});
```

Svelte, dans un composant de mise en page. Le getter garde les valeurs actives :

```svelte
<script>
	import { setOfficeDefaults } from 'xlsx-svelte-viewer';

	let theme = $state('dark');
	setOfficeDefaults(() => ({ theme, locale: 'de' }));
</script>
```

## Remplacement du classeur ouvert {#replacing-the-open-workbook}

`replaceContent(bytes)` sur `<xlsx-editor>` place les octets que vous passez (un `Uint8Array` ou un `ArrayBuffer`) dans le classeur ouvert, comme une modification. Elle se résout une fois la modification appliquée. Elle rejette avec un `AbortError`, et laisse le classeur tel quel, lorsque la modification est refusée : le classeur est en lecture seule, modifié entre-temps ou fermé, ou il est partagé dans une salle (quittez d’abord la salle).

Une modification appliquée n’ouvre pas un nouveau fichier. Le nom du fichier, le stockage (y compris un fichier ouvert depuis un fournisseur cloud), l’indicateur de lecture seule et les données de récupération restent, si bien que Enregistrer écrit vers l’emplacement d’origine. Le classeur est marqué comme modifié, les événements de modification se déclenchent et aucun événement de chargement ne se déclenche. La feuille active, la sélection et la position de défilement restent ; l’historique d’annulation repart de zéro.

Le pont de l’assistant utilise cet appel pour les modifications approuvées. Un éditeur qu’un hôte enregistre sans `replaceContent` reçoit la même modification qu’un chargement de document, si bien que sa sélection et son historique d’annulation sont perdus.

## Pont de l’assistant {#assistant-bridge}

L’assistant permet à un modèle que vous exécutez de travailler sur le classeur ouvert. Vous apportez le modèle. Le pont fait trois choses :

- `describe()` renvoie les outils sous forme de spécifications d’appel de fonction pour votre modèle.
- `call(name, { target, params })` exécute un appel d’outil. `target` est l’identifiant de l’éditeur, qui vaut par défaut `xlsx`.
- Chaque modification attend dans `pending` jusqu’à ce qu’une personne appelle `approve(id)` ou `reject(id)`. Les outils de lecture s’exécutent immédiatement.

Une modification en attente possède un `id`, le `tool` et ses `params`, le rapport `result` de l’outil, et le fichier sous forme d’octets `before` et `after`, pour afficher un diff.

Les modes, réglés avec l’option `mode` :

- `review` (par défaut) : chaque modification attend dans `pending`.
- `auto` : les modifications s’appliquent immédiatement.
- `read-only` : les modifications sont refusées. Les lectures fonctionnent toujours.

Une `policy` ne peut que retirer des droits. Construisez-la avec `normalizeAiPolicy` depuis `ooxml-core/ai`, et passez `null` ou ne la fournissez pas pour n’avoir aucune politique. Une politique avec `enabled: false` refuse les modifications. L’option `tools` ne sert qu’une liste réduite d’outils. Elle est lue une seule fois, lorsque le premier outil est décrit ou appelé.

**Options.** Les options peuvent être un seul objet réactif que vous modifiez sur place (`$state` de Svelte, un store Solid, un objet `reactive` de Vue) : la modification prend effet immédiatement. En JavaScript natif, un objet modifié ne prend effet que lorsque vous le repassez à `update()` ou `configure()`.

Les modifications d’un même éditeur s’exécutent une à la fois. Tant qu’une modification attend une personne, l’appel suivant à cet éditeur attend aussi : ne bloquez pas votre interface de discussion sur `call` pour une modification.

Passer `mode` à `read-only` rejette ce qui est en attente. Démonter l’éditeur ou le composant appelant, ou remplacer l’éditeur, rejette aussi ce qui est en attente. L’appel se résout alors avec `changed: false`.

React :

```tsx
import { useRef } from 'react';
import {
	SpreadsheetEditor,
	useExcelAssistant,
	type EditorHandle,
} from '@christophervr/xlsx-react-viewer';

const assistantOptions = { mode: 'review' } as const;

export function Budget() {
	const editor = useRef<EditorHandle>(null);
	const assistant = useExcelAssistant(editor, assistantOptions);
	return (
		<>
			{assistant.pending.map((edit) => (
				<button key={edit.id} onClick={() => assistant.approve(edit.id)}>
					Appliquer {edit.tool}
				</button>
			))}
			<SpreadsheetEditor ref={editor} src="/files/budget.xlsx" />
		</>
	);
}
// Votre modèle : const tools = await assistant.describe(); puis, pour chaque appel d’outil qu’il fait :
// await assistant.call('xlsx_set_cells', { target: 'xlsx', params: { sheetIndex: 0, cells: [{ address: 'B2', input: '=SUM(A1:A9)' }] } });
```

Vue :

```vue
<script setup lang="ts">
import { ref } from 'vue';
import { SpreadsheetEditor, useExcelAssistant, type EditorHandle } from 'xlsx-vue-viewer';

const editor = ref<EditorHandle>();
const assistant = useExcelAssistant(editor, { mode: 'review' });
</script>

<template>
	<button
		v-for="edit in assistant.state.value.pending"
		:key="edit.id"
		@click="assistant.approve(edit.id)"
	>
		Appliquer {{ edit.tool }}
	</button>
	<SpreadsheetEditor ref="editor" src="/files/budget.xlsx" />
</template>
```

Solid :

```tsx
import { createSignal, For } from 'solid-js';
import { createExcelAssistant, SpreadsheetEditor, type EditorHandle } from 'xlsx-solid-viewer';

export function Budget() {
	const [handle, setHandle] = createSignal<EditorHandle>();
	const assistant = createExcelAssistant(handle, () => ({ mode: 'review' }));
	return (
		<>
			<For each={assistant.state().pending}>
				{(edit) => (
					<button onClick={() => assistant.approve(edit.id)}>Appliquer {edit.tool}</button>
				)}
			</For>
			<SpreadsheetEditor editorRef={setHandle} src="/files/budget.xlsx" />
		</>
	);
}
```

Angular :

```ts
import { Component, viewChild } from '@angular/core';
import { injectExcelAssistant, SpreadsheetEditorComponent } from 'xlsx-angular-viewer';

@Component({
	selector: 'app-budget',
	standalone: true,
	imports: [SpreadsheetEditorComponent],
	template: `
		@for (edit of assistant.state().pending; track edit.id) {
			<button (click)="assistant.approve(edit.id)">Appliquer {{ edit.tool }}</button>
		}
		<spreadsheet-editor src="/files/budget.xlsx" />
	`,
})
export class BudgetComponent {
	private readonly editor = viewChild(SpreadsheetEditorComponent);
	readonly assistant = injectExcelAssistant(this.editor, () => ({ mode: 'review' }));
}
```

Svelte :

```svelte
<script>
	import XlsxEditor from 'xlsx-svelte-viewer';
	import { useExcelAssistant } from 'xlsx-svelte-viewer/runtime';

	let editor = $state();
	const assistant = useExcelAssistant(
		() => editor?.element,
		() => ({ mode: 'review' }),
	);
</script>

{#each assistant.state.pending as edit (edit.id)}
	<button onclick={() => assistant.approve(edit.id)}>Appliquer {edit.tool}</button>
{/each}
<XlsxEditor bind:this={editor} src="/files/budget.xlsx" />
```

Vanilla :

```ts
import { createExcelAssistant, mountEditor } from 'xlsx-vanilla-viewer';

const assistant = createExcelAssistant({ mode: 'review' });
const editor = mountEditor(document.querySelector('#editor')!, { src: '/files/budget.xlsx' });
assistant.follow(editor);
assistant.subscribe(() => render(assistant.getSnapshot().pending));
```

### Un seul chat sur plusieurs éditeurs {#one-chat-over-several-editors}

Créez un pont partagé avec `createAssistantBridge`, et passez-le à l’assistant de chaque éditeur sous la forme `bridge`. Donnez à chaque éditeur son propre `id`, car deux éditeurs d’un même format ont besoin d’identifiants distincts. Lorsqu’un pont est partagé, ses propres `mode`, `policy` et `tools` s’appliquent, et non ceux de chaque éditeur.

React :

```tsx
import {
	createAssistantBridge,
	useAssistantBridge,
	useExcelAssistant,
} from '@christophervr/xlsx-react-viewer';

const bridge = createAssistantBridge({ mode: 'review' });
// Dans le composant :
useExcelAssistant(budgetRef, { bridge, id: 'budget' });
useExcelAssistant(forecastRef, { bridge, id: 'forecast' });
const chat = useAssistantBridge(bridge); // chat.pending liste les modifications des deux éditeurs
```

### Limites {#limits}

- **Une modification approuvée change le classeur ouvert sur place** (voir [remplacement du classeur ouvert](#replacing-the-open-workbook)). L’historique d’annulation repart de zéro ; prévenez donc les personnes avant qu’elles n’approuvent.
- **Les documents partagés refusent les modifications.** Tant que l’éditeur est partagé dans une salle, une modification de l’assistant est refusée, car la modification remplacerait le document de la salle. L’appel est rejeté avec un message qui demande de quitter d’abord la salle. La modification est aussi refusée lorsque le classeur est en lecture seule, modifié entre-temps ou fermé. Les lectures fonctionnent toujours.
- **Le paquet n’a ni panneau de discussion ni modèle.** Vous construisez la discussion, choisissez le modèle et envoyez ses requêtes. Le pont n’effectue aucune requête réseau.
