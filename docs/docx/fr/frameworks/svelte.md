# Svelte

La racine du paquet est un composant Svelte 5 (export par défaut). Les propriétés de rappel portent les noms d’événements en minuscules (`ondocumentchange`) ; les exports du composant constituent le handle. Les aides en JavaScript simple (`mountEditor`, `loadDocument`, les blocs de construction et les types) se trouvent sous `docx-svelte-viewer/runtime`.

[Essayer la démo](/demo-svelte/) · [Contrat des adaptateurs](/fr/bindings) · [API de l’élément](/fr/api)

## Installation

```bash
npm install docx-svelte-viewer
```

Dépendance peer : `svelte` 5. Le paquet apporte `docx-core`, `ooxml-core` et `ooxml-ui` et réexporte l’API du modèle Word (`createDocument`, `loadDocument`, `loadDocx`, `saveDocx` et les types), si bien qu’une seule installation suffit. Utilisez un seul paquet d’éditeur Word par application : chacun enregistre le même élément `<docx-editor>`. L’éditeur applique son propre style dans sa shadow root ; donnez une hauteur à son hôte.

## Utilisation

```svelte
<script lang="ts">
	import WordEditor from 'docx-svelte-viewer';
	import { createDocument } from 'docx-svelte-viewer/runtime';
	let editor: WordEditor;
	let model = $state(createDocument());
	let zoom = $state(100);
	let dirty = $state(false);
</script>

<button disabled={!dirty} onclick={() => editor.download()}>Save</button>
<button onclick={() => editor.zoomIn()}>Zoom in ({zoom}%)</button>
<WordEditor
	bind:this={editor}
	documentModel={model}
	ondocumentchange={(next) => (model = next)}
	ondirtychange={(next) => (dirty = next)}
	onzoomchange={(percent) => (zoom = percent)}
/>
```

## Propriétés

Chaque propriété est facultative.

| Propriété                     | Type                                         | Par défaut                 | Effet                                                                                                                                                                                      |
| ----------------------------- | -------------------------------------------- | -------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| `documentModel`               | `DocumentModel`                              | aucun (un document vierge) | Le document à afficher. Un autre objet remplace le document ; le modèle émis par l’éditeur ne lui est jamais réaffecté.                                                                    |
| `readOnly`                    | `boolean`                                    | `false`                    | L’interrupteur de lecture seule de l’hôte. Un rôle `viewer`, `capabilities.edit` désactivé, un document signé ou un fichier cloud non modifiable rendent aussi l’éditeur en lecture seule. |
| `fileName`                    | `string`                                     | `Document1.docx`           | Nom affiché dans la barre de titre, utilisé par Enregistrer et Télécharger. Transmis à la définition ou au changement.                                                                     |
| `reviewAuthor`                | `string`                                     | `Author`                   | Auteur des modifications suivies et des commentaires.                                                                                                                                      |
| `reviewDisplay`               | `'all' \| 'simple' \| 'final' \| 'original'` | `'all'`                    | Mode d’affichage des modifications suivies.                                                                                                                                                |
| `locale`                      | `string`                                     | `'en'`                     | Langue de l’interface : `en`, `fr`, `de`, `es`, `zh-CN`, `ja`, `ko` ou une étiquette qui correspond à l’une d’elles.                                                                       |
| `theme`                       | `'light' \| 'dark' \| 'auto'`                | `'auto'`                   | Schéma de couleurs de l’habillage ; voir [Thèmes](/fr/theming).                                                                                                                            |
| `themeColors`                 | `Partial<EditorTheme>`                       | aucun                      | Remplacements appliqués sous forme de propriétés personnalisées `--dve-*`.                                                                                                                 |
| `showToolbar`                 | `boolean`                                    | `true`                     | Affiche le ruban.                                                                                                                                                                          |
| `showThumbnails`              | `boolean`                                    | `false`                    | Colonne de miniatures des pages (mise en page Impression).                                                                                                                                 |
| `hiddenActions`               | `RibbonActionInput[]`                        | `[]`                       | Contrôles du ruban à masquer par identifiant (`RIBBON_ACTION_IDS`).                                                                                                                        |
| `ribbonAddIns`                | `RibbonAddInTab[]`                           | aucun                      | Onglets de ruban de l’hôte, placés après ceux de Word.                                                                                                                                     |
| `customization`               | `WordCustomization \| null`                  | `null`                     | Capacités, onglets masqués, pages du backstage, commandes du menu contextuel. Gardez l’objet stable.                                                                                       |
| `atomicFields`                | `boolean`                                    | `false`                    | Chaque champ du corps forme une seule unité.                                                                                                                                               |
| `highlightEditableControls`   | `boolean`                                    | `false`                    | Ombre les contrôles de contenu modifiables en mise en page Impression.                                                                                                                     |
| `contentLockAllowsFormatting` | `boolean`                                    | `false`                    | Mise en forme des caractères à l’intérieur des contrôles verrouillés.                                                                                                                      |
| `fieldShading`                | `'never' \| 'always' \| 'selected'`          | `'never'`                  | Ombrage des champs de Word (affichage seulement).                                                                                                                                          |
| `decorations`                 | `DocxDecoration[]`                           | `[]`                       | Cadres de l’hôte posés sur des cibles en mise en page Impression (affichage seulement).                                                                                                    |
| `readAloud`                   | `ReadAloudOptions \| null`                   | `null`                     | Options de la lecture à voix haute (`stopOnEdit`).                                                                                                                                         |
| `collaboration`               | `DocxCollaborationOptions \| null`           | `null`                     | Partage le document dans une salle tant qu’elle est définie ; `null` quitte la salle. Gardez l’objet stable.                                                                               |
| `storage`                     | `DocumentStorage \| null`                    | `null`                     | Stockage de l’hôte pour Fichier > Enregistrer et Ouvrir.                                                                                                                                   |
| `fileProviders`               | `CloudFileProvider[] \| null`                | `null`                     | Emplacements cloud dans Fichier > Ouvrir.                                                                                                                                                  |
| `onlineVideoHosts`            | `string[] \| null`                           | `null`                     | Sites que Insertion > Vidéo en ligne peut intégrer.                                                                                                                                        |
| `onlineVideoSearch`           | `OnlineVideoSearchProvider \| null`          | `null`                     | Recherche de vidéos fournie par l’hôte.                                                                                                                                                    |
| `buildingBlocksStore`         | `WordBuildingBlocksStore \| null`            | `null`                     | Blocs de construction partagés par tous les documents.                                                                                                                                     |
| `fieldFileSource`             | `WordFieldFileSource \| null`                | `null`                     | Ouvre les fichiers nommés par INCLUDETEXT et INCLUDEPICTURE lors de la mise à jour des champs.                                                                                             |
| `documentSigner`              | `PackageSigner \| null`                      | `null`                     | Clé de signature pour Signer.                                                                                                                                                              |
| `fonts`                       | `HostFontsOption`                            | aucun                      | Fichiers de polices enregistrés avant la mise en page et intégrés à l’export PDF.                                                                                                          |
| `limits`                      | `DocxLoadLimits`                             | valeurs par défaut du cœur | Limites du paquet pour les chargements suivants.                                                                                                                                           |

`collaboration`, `customization`, `storage`, `fileProviders` et les autres objets sont transmis lorsque l’objet change ; gardez-les donc stables plutôt que de créer un nouveau littéral à chaque mise à jour. Un autre objet `documentModel` remplace le document ; ne modifiez jamais un modèle sur place.

## Événements

| Propriété de rappel     | Charge utile                                     | Quand                                                                                    |
| ----------------------- | ------------------------------------------------ | ---------------------------------------------------------------------------------------- |
| `ondocumentchange`      | `DocumentModel`                                  | Le document a été modifié.                                                               |
| `ondocumenterror`       | `Error`                                          | Un chargement, un enregistrement, une impression ou une modification a échoué.           |
| `ondocumentwarning`     | `string`                                         | Un avis non bloquant.                                                                    |
| `ondocumentload`        | `{ model, fileName, source }`                    | Un document est affiché et prêt (`source` : `file`, `cloud` ou `model`).                 |
| `onlivestatus`          | `{ state, connection, received }`                | Les modifications en direct ont commencé, ou leur état a changé.                         |
| `ondirtychange`         | `boolean`                                        | Des modifications non enregistrées sont apparues ou ont été effacées.                    |
| `onpagechange`          | `{ page, pageCount }`                            | La page ou le nombre de pages en mise en page Impression a changé.                       |
| `onzoomchange`          | `number`                                         | Le zoom a changé, en pourcentage.                                                        |
| `onmodechange`          | `{ mode, view }`                                 | Le mode d’édition ou l’affichage du document a changé.                                   |
| `onreadonlychange`      | `(readOnly, { readOnly, locked, hostReadOnly })` | Modification / Affichage a changé ; reprenez `hostReadOnly`.                             |
| `onselectionchange`     | `DocxSelectionRange \| null`                     | La sélection dans le corps s’est déplacée.                                               |
| `onfieldselect`         | `FieldSelection`                                 | La sélection est passée sur un autre champ du corps.                                     |
| `onfilecommand`         | `CustomEvent<FileCommandDetail>`                 | Annulable : `preventDefault()` prend en charge une commande Fichier.                     |
| `onribbonaction`        | `RibbonAction`                                   | Un contrôle du ruban a été utilisé.                                                      |
| `onribboncustomize`     | `string[]`                                       | Les commandes affichées du ruban ont changé ; conservez les identifiants.                |
| `onribbonaddin`         | `{ tab, command }`                               | Une commande d’un onglet de l’hôte a été choisie.                                        |
| `oncollaborationchange` | `DocxCollaborationState`                         | Le partage a démarré, s’est arrêté, s’est reconnecté ou les participants ont changé.     |
| `onready`               | `EditorHandle`                                   | Une seule fois, juste après le montage de l’éditeur (avant le chargement d’un document). |
| `onload`                | `{ model, fileName, source }`                    | Le nom partagé de `ondocumentload`.                                                      |
| `onerror`               | `Error`                                          | Le nom partagé de `ondocumenterror`.                                                     |

Le gestionnaire de `file-command` reçoit l’événement annulable lui-même ; les autres reçoivent le détail. Lorsque vous reprenez `readOnly`, enregistrez `hostReadOnly`, afin qu’un rôle `viewer` dans une salle partagée ne devienne jamais votre propre réglage.

Les dernières lignes sont les rappels de cycle de vie standard que partagent les adaptateurs de chaque produit ; chacun se déclenche une fois par événement, en même temps que son nom Word.

## Le handle impératif {#the-imperative-handle}

`bind:this` donne les exports du composant : chaque méthode du handle, ainsi que `element` et `dirty`, qui sont des valeurs actives (`$derived`).

```ts
editor.goToPage(2);
const mode = editor.getMode();
```

| Membre                                                   | Renvoie                      | Effet                                                                                    |
| -------------------------------------------------------- | ---------------------------- | ---------------------------------------------------------------------------------------- |
| `element`                                                | `DocxEditorElement`          | Le `<docx-editor>`, pour l’[API de l’élément](/fr/api).                                  |
| `load(bytes)`                                            | `Promise<void>`              | Ouvre des octets `.docx`, `.doc` ou PDF.                                                 |
| `save()`                                                 | `Promise<Blob>`              | Le `.docx` enregistré ; `dirty` reste vrai jusqu’à `markClean()`.                        |
| `download(fileName?)`                                    | `Promise<void>`              | Enregistre, télécharge et marque comme propre.                                           |
| `markClean()`                                            | `void`                       | Déclare le contenu enregistré.                                                           |
| `openCloudFile(file)`                                    | `Promise<void>`              | Ouvre un fichier d’un `CloudFileProvider`.                                               |
| `setLiveEnabled(isEnabled)`                              | `void`                       | Active ou non l'enregistrement automatique et le direct.                                 |
| `dirty`                                                  | `boolean`                    | Modifications non enregistrées (relisez-le à `dirty-change`).                            |
| `getPage()`, `getPageCount()`                            | `number`                     | Page et nombre de pages en mise en page Impression ; `1` sans pages.                     |
| `goToPage(page)`, `nextPage()`, `previousPage()`         | `boolean`                    | Navigation entre les pages ; `false` s’il n’y a nulle part où aller.                     |
| `getZoom()`, `setZoom(percent)`, `zoomIn()`, `zoomOut()` | `number` / `boolean`         | Zoom en pourcentage (25 à 200, pas de 10).                                               |
| `undo()`, `redo()`, `canUndo()`, `canRedo()`             | `boolean`                    | Historique ; `false` en lecture seule, pendant un chargement ou s’il n’y a rien à faire. |
| `getSelection()`                                         | `DocxSelectionRange \| null` | La sélection dans le corps, en positions d’automatisation.                               |
| `getMode()`, `setMode(mode)`                             | `'edit' \| 'view'`           | Mode d’édition effectif ; `setMode` règle l’interrupteur de l’hôte.                      |
| `getView()`, `setView(view)`                             | `DocumentView` / `boolean`   | `print`, `draft`, `web`, `read`, `outline` ou `focus`.                                   |

Avant le montage et après le démontage, les méthodes lèvent l’erreur `Editor is not mounted` (les méthodes asynchrones rejettent leur promesse), `markClean()` ne fait rien et `dirty` vaut `false`. Exécutez le code qui a besoin d’un document depuis l’événement document-load : le nombre de pages, le zoom et la sélection le décrivent alors.

## État réactif {#reactive-state}

Le composant exporte `getState()`, un store Svelte d’instantanés `WordEditorState` (`loading`, `dirty`, `mode`, `view`, `zoom`, `page`, `pageCount`, `canUndo`, `canRedo`, `selection`, `collaboration` et `fileName`), valant `null` tant qu’il n’est pas monté. Le module `docx-svelte-viewer/runes` propose les versions à runes : `useWordEditorState(() => element)` renvoie un objet dont `current` est réactif, et `useViewerBuildingBlocks(() => options)` renvoie les blocs de construction avec chaque champ sous forme de getter actif.

```svelte
<script lang="ts">
	import WordEditor from 'docx-svelte-viewer';
	import { useWordEditorState } from 'docx-svelte-viewer/runes';
	let editor: ReturnType<typeof WordEditor> | undefined = $state();
	const state = useWordEditorState(() => editor?.element);
</script>

<WordEditor bind:this={editor} onready={(handle) => handle.setZoom(120)} />
<span>{state.current?.dirty ? 'Unsaved' : 'Saved'}</span>
```

Dans le balisage, `fromStore(editor.getState())` de `svelte/store` donne la même valeur.

## Blocs de construction {#building-blocks}

`createViewerBuildingBlocks(options)` de `docx-svelte-viewer/runtime`, appelé pendant l’initialisation du composant, accepte un objet d’options ou un store en lecture et renvoie `canvasProps`, `handle`, `update`, `destroy`, ainsi que les stores en lecture `toolbarProps`, `navigationProps`, `statusProps`, `loading`, `error`, `mode`, `dirty`, `selection`, `collaboration` et `actions`. `docx-svelte-viewer/DocumentCanvas`, `/Toolbar`, `/PageNavigation` et `/StatusBar` sont les composants facultatifs ; `documentCanvas` est une action pour votre propre balisage.

```svelte
<script lang="ts">
	const blocks = createViewerBuildingBlocks({ documentModel, canEdit: true });
	const { actions } = blocks;
</script>

<button disabled={!$actions.availability.undo} onclick={() => $actions.undo()}>Undo</button>
<DocumentCanvas {...blocks.canvasProps} />
```

Voir [Blocs de construction](/fr/building-blocks) pour chaque champ et le modèle `actions`.

## Nettoyage {#cleanup}

La destruction du composant détruit l’éditeur (la méthode `destroy` de l’action de montage) : les écouteurs sont retirés, une salle que la liaison a rejointe est quittée et l’élément est supprimé.

## Collaboration {#collaboration}

Définissez `collaboration` pour partager le document chargé dans une salle, et `null` pour la quitter ; `collaboration-change` signale l’état (`{ active, roomId, status, synced, people }`) et les blocs de construction le conservent dans `collaboration`. Un rôle `viewer` verrouille la modification (`getMode()` renvoie `view`). Voir [Collaboration](/fr/collaboration).

## Thèmes {#theming}

`theme` vaut `light`, `dark` ou `auto` (suit la portée `data-office-theme` la plus proche, puis le système). L’habillage lit les jetons partagés `--office-*`, si bien qu’un ancêtre `data-office-theme` thème l’éditeur avec le reste de la page ; `themeColors` applique par-dessus les remplacements `--dve-*` de Word. Le thème ne modifie jamais le document. Voir [Thèmes](/fr/theming).

## Collaboration, valeurs par défaut et assistant

Le point d’entrée principal (`docx-svelte-viewer`) exporte `setOfficeDefaults` et `getOfficeDefaults`. Appelez `setOfficeDefaults` dans le composant parent pendant son initialisation ; elle accepte une valeur ou un getter. Les hooks viennent de `docx-svelte-viewer/runes` : `useWordCollaboration` et `useWordAssistant`, qui prennent un getter pour l’élément. `state` est un getter.

```svelte
<script lang="ts">
	import WordEditor, { setOfficeDefaults } from 'docx-svelte-viewer';
	import { useWordCollaboration, useWordAssistant } from 'docx-svelte-viewer/runes';
	setOfficeDefaults({ theme: 'dark', locale: 'de' });
	let editor: ReturnType<typeof WordEditor>;
	const sharing = useWordCollaboration(() => editor?.element);
	const assistant = useWordAssistant(
		() => editor?.element,
		() => ({ mode: 'review' }),
	);
</script>

<WordEditor bind:this={editor} />
```

Les règles, les modes et les limites figurent dans [Collaboration, valeurs par défaut et assistant](/fr/host-features).
