# Vue

`WordEditor` est un composant Vue 3 généré à partir du contrat partagé : une propriété par propriété de l’éditeur, un événement émis en kebab-case par événement, `v-model:readOnly`, et le handle sur la référence de template.

[Essayer la démo](/demo-vue/) · [Contrat des adaptateurs](/fr/bindings) · [API de l’élément](/fr/api)

## Installation

```bash
npm install docx-vue-viewer
```

Dépendance peer : `vue` 3. Le paquet apporte `docx-core`, `ooxml-core` et `ooxml-ui` et réexporte l’API du modèle Word (`createDocument`, `loadDocument`, `loadDocx`, `saveDocx` et les types), si bien qu’une seule installation suffit. Utilisez un seul paquet d’éditeur Word par application : chacun enregistre le même élément `<docx-editor>`. L’éditeur applique son propre style dans sa shadow root ; donnez une hauteur à son hôte.

## Utilisation

```vue
<script setup lang="ts">
import { ref, shallowRef } from 'vue';
import { createDocument, WordEditor, type EditorHandle } from 'docx-vue-viewer';
const editor = ref<EditorHandle>();
const model = shallowRef(createDocument());
const readOnly = ref(false);
const zoom = ref(100);
</script>

<template>
	<button @click="editor?.zoomIn()">Zoom in ({{ zoom }}%)</button>
	<WordEditor
		ref="editor"
		class="editor"
		:document-model="model"
		v-model:readOnly="readOnly"
		@document-change="model = $event"
		@zoom-change="zoom = $event"
	/>
</template>
```

Gardez le modèle dans un `shallowRef` : un `ref` profond l’envelopperait dans un proxy, alors que l’éditeur compare les modèles par identité.

## Propriétés

Chaque propriété est facultative.

| Propriété Vue                    | Type                                         | Par défaut                 | Effet                                                                                                                                                                                      |
| -------------------------------- | -------------------------------------------- | -------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| `document-model`                 | `DocumentModel`                              | aucun (un document vierge) | Le document à afficher. Un autre objet remplace le document ; le modèle émis par l’éditeur ne lui est jamais réaffecté.                                                                    |
| `read-only`                      | `boolean`                                    | `false`                    | L’interrupteur de lecture seule de l’hôte. Un rôle `viewer`, `capabilities.edit` désactivé, un document signé ou un fichier cloud non modifiable rendent aussi l’éditeur en lecture seule. |
| `file-name`                      | `string`                                     | `Document1.docx`           | Nom affiché dans la barre de titre, utilisé par Enregistrer et Télécharger. Transmis à la définition ou au changement.                                                                     |
| `review-author`                  | `string`                                     | `Author`                   | Auteur des modifications suivies et des commentaires.                                                                                                                                      |
| `review-display`                 | `'all' \| 'simple' \| 'final' \| 'original'` | `'all'`                    | Mode d’affichage des modifications suivies.                                                                                                                                                |
| `locale`                         | `string`                                     | `'en'`                     | Langue de l’interface : `en`, `fr`, `de`, `es`, `zh-CN`, `ja`, `ko` ou une étiquette qui correspond à l’une d’elles.                                                                       |
| `theme`                          | `'light' \| 'dark' \| 'auto'`                | `'auto'`                   | Schéma de couleurs de l’habillage ; voir [Thèmes](/fr/theming).                                                                                                                            |
| `theme-colors`                   | `Partial<EditorTheme>`                       | aucun                      | Remplacements appliqués sous forme de propriétés personnalisées `--dve-*`.                                                                                                                 |
| `show-toolbar`                   | `boolean`                                    | `true`                     | Affiche le ruban.                                                                                                                                                                          |
| `show-thumbnails`                | `boolean`                                    | `false`                    | Colonne de miniatures des pages (mise en page Impression).                                                                                                                                 |
| `hidden-actions`                 | `RibbonActionInput[]`                        | `[]`                       | Contrôles du ruban à masquer par identifiant (`RIBBON_ACTION_IDS`).                                                                                                                        |
| `ribbon-add-ins`                 | `RibbonAddInTab[]`                           | aucun                      | Onglets de ruban de l’hôte, placés après ceux de Word.                                                                                                                                     |
| `customization`                  | `WordCustomization \| null`                  | `null`                     | Capacités, onglets masqués, pages du backstage, commandes du menu contextuel. Gardez l’objet stable.                                                                                       |
| `atomic-fields`                  | `boolean`                                    | `false`                    | Chaque champ du corps forme une seule unité.                                                                                                                                               |
| `highlight-editable-controls`    | `boolean`                                    | `false`                    | Ombre les contrôles de contenu modifiables en mise en page Impression.                                                                                                                     |
| `content-lock-allows-formatting` | `boolean`                                    | `false`                    | Mise en forme des caractères à l’intérieur des contrôles verrouillés.                                                                                                                      |
| `field-shading`                  | `'never' \| 'always' \| 'selected'`          | `'never'`                  | Ombrage des champs de Word (affichage seulement).                                                                                                                                          |
| `decorations`                    | `DocxDecoration[]`                           | `[]`                       | Cadres de l’hôte posés sur des cibles en mise en page Impression (affichage seulement).                                                                                                    |
| `read-aloud`                     | `ReadAloudOptions \| null`                   | `null`                     | Options de la lecture à voix haute (`stopOnEdit`).                                                                                                                                         |
| `collaboration`                  | `DocxCollaborationOptions \| null`           | `null`                     | Partage le document dans une salle tant qu’elle est définie ; `null` quitte la salle. Gardez l’objet stable.                                                                               |
| `storage`                        | `DocumentStorage \| null`                    | `null`                     | Stockage de l’hôte pour Fichier > Enregistrer et Ouvrir.                                                                                                                                   |
| `file-providers`                 | `CloudFileProvider[] \| null`                | `null`                     | Emplacements cloud dans Fichier > Ouvrir.                                                                                                                                                  |
| `online-video-hosts`             | `string[] \| null`                           | `null`                     | Sites que Insertion > Vidéo en ligne peut intégrer.                                                                                                                                        |
| `online-video-search`            | `OnlineVideoSearchProvider \| null`          | `null`                     | Recherche de vidéos fournie par l’hôte.                                                                                                                                                    |
| `building-blocks-store`          | `WordBuildingBlocksStore \| null`            | `null`                     | Blocs de construction partagés par tous les documents.                                                                                                                                     |
| `field-file-source`              | `WordFieldFileSource \| null`                | `null`                     | Ouvre les fichiers nommés par INCLUDETEXT et INCLUDEPICTURE lors de la mise à jour des champs.                                                                                             |
| `document-signer`                | `PackageSigner \| null`                      | `null`                     | Clé de signature pour Signer.                                                                                                                                                              |
| `fonts`                          | `HostFontsOption`                            | aucun                      | Fichiers de polices enregistrés avant la mise en page et intégrés à l’export PDF.                                                                                                          |
| `limits`                         | `DocxLoadLimits`                             | valeurs par défaut du cœur | Limites du paquet pour les chargements suivants.                                                                                                                                           |

`collaboration`, `customization`, `storage`, `fileProviders` et les autres objets sont transmis lorsque l’objet change ; gardez-les donc stables plutôt que de créer un nouveau littéral à chaque mise à jour. Un autre objet `documentModel` remplace le document ; ne modifiez jamais un modèle sur place.

## Événements

| Événement Vue           | Charge utile                                     | Quand                                                                                    |
| ----------------------- | ------------------------------------------------ | ---------------------------------------------------------------------------------------- |
| `@document-change`      | `DocumentModel`                                  | Le document a été modifié.                                                               |
| `@document-error`       | `Error`                                          | Un chargement, un enregistrement, une impression ou une modification a échoué.           |
| `@document-warning`     | `string`                                         | Un avis non bloquant.                                                                    |
| `@document-load`        | `{ model, fileName, source }`                    | Un document est affiché et prêt (`source` : `file`, `cloud` ou `model`).                 |
| `@live-status`          | `{ state, connection, received }`                | Les modifications en direct ont commencé, ou leur état a changé.                         |
| `@dirty-change`         | `boolean`                                        | Des modifications non enregistrées sont apparues ou ont été effacées.                    |
| `@page-change`          | `{ page, pageCount }`                            | La page ou le nombre de pages en mise en page Impression a changé.                       |
| `@zoom-change`          | `number`                                         | Le zoom a changé, en pourcentage.                                                        |
| `@mode-change`          | `{ mode, view }`                                 | Le mode d’édition ou l’affichage du document a changé.                                   |
| `@readonly-change`      | `(readOnly, { readOnly, locked, hostReadOnly })` | Modification / Affichage a changé ; reprenez `hostReadOnly`.                             |
| `@selection-change`     | `DocxSelectionRange \| null`                     | La sélection dans le corps s’est déplacée.                                               |
| `@field-select`         | `FieldSelection`                                 | La sélection est passée sur un autre champ du corps.                                     |
| `@file-command`         | `CustomEvent<FileCommandDetail>`                 | Annulable : `preventDefault()` prend en charge une commande Fichier.                     |
| `@ribbon-action`        | `RibbonAction`                                   | Un contrôle du ruban a été utilisé.                                                      |
| `@ribbon-customize`     | `string[]`                                       | Les commandes affichées du ruban ont changé ; conservez les identifiants.                |
| `@office-ribbon-add-in` | `{ tab, command }`                               | Une commande d’un onglet de l’hôte a été choisie.                                        |
| `@collaboration-change` | `DocxCollaborationState`                         | Le partage a démarré, s’est arrêté, s’est reconnecté ou les participants ont changé.     |
| `@ready`                | `EditorHandle`                                   | Une seule fois, juste après le montage de l’éditeur (avant le chargement d’un document). |
| `@load`                 | `{ model, fileName, source }`                    | Le nom partagé de `@document-load`.                                                      |
| `@error`                | `Error`                                          | Le nom partagé de `@document-error`.                                                     |

Le gestionnaire de `file-command` reçoit l’événement annulable lui-même ; les autres reçoivent le détail. Lorsque vous reprenez `readOnly`, enregistrez `hostReadOnly`, afin qu’un rôle `viewer` dans une salle partagée ne devienne jamais votre propre réglage.

Les dernières lignes sont les rappels de cycle de vie standard que partagent les adaptateurs de chaque produit ; chacun se déclenche une fois par événement, en même temps que son nom Word.

## Le handle impératif {#the-imperative-handle}

La référence de template est le handle (`EditorHandle`), exposé avec `defineExpose`. Avant le montage, `element` vaut `undefined` et les méthodes lèvent une erreur.

```ts
const editor = ref<EditorHandle>();
onMounted(() => editor.value?.setView('print'));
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

`useWordEditorState(templateRef)` est un composable qui s’appuie sur la même référence de template que le handle. Il renvoie un `shallowRef` en lecture seule contenant un instantané `WordEditorState` (`loading`, `dirty`, `mode`, `view`, `zoom`, `page`, `pageCount`, `canUndo`, `canRedo`, `selection`, `collaboration` et `fileName`) ; il vaut `null` avant le montage et après le démontage, et suit la référence lorsque le composant est remplacé.

```vue
<script setup lang="ts">
import { ref } from 'vue';
import { WordEditor, useWordEditorState, type EditorHandle } from 'docx-vue-viewer';
const editor = ref<EditorHandle>();
const state = useWordEditorState(editor);
</script>
<template>
	<WordEditor ref="editor" @ready="(handle) => handle.setZoom(120)" />
	<span
		>{{ state?.dirty ? 'Unsaved' : 'Saved' }}, page {{ state?.page }} of
		{{ state?.pageCount }}</span
	>
</template>
```

Les événements (`@dirty-change`, `@zoom-change`, `@mode-change`...) fonctionnent toujours lorsque vous n’avez besoin que d’une valeur.

## Blocs de construction {#building-blocks}

`useViewerBuildingBlocks(options)` accepte une référence, une référence calculée ou un getter et renvoie `canvasProps`, `handle`, ainsi que les références calculées en lecture seule `toolbarProps`, `navigationProps`, `statusProps`, `loading`, `error`, `mode`, `dirty`, `selection`, `collaboration` et `actions`. Il détruit le moteur avec sa portée d’effets.

```vue
<script setup lang="ts">
const { canvasProps, actions } = useViewerBuildingBlocks(() => ({
	documentModel: model.value,
	canEdit: true,
}));
</script>
<template>
	<button :disabled="!actions.availability.undo" @click="actions.undo()">Undo</button>
	<DocumentCanvas v-bind="canvasProps" class="page" />
</template>
```

Voir [Blocs de construction](/fr/building-blocks) pour chaque champ et le modèle `actions`.

## Nettoyage {#cleanup}

L’éditeur est détruit dans `onBeforeUnmount` : les écouteurs sont retirés, une salle que l’adaptateur a rejointe est quittée et l’élément est supprimé.

## Collaboration {#collaboration}

Définissez `collaboration` pour partager le document chargé dans une salle, et `null` pour la quitter ; `collaboration-change` signale l’état (`{ active, roomId, status, synced, people }`) et les blocs de construction le conservent dans `collaboration`. Un rôle `viewer` verrouille la modification (`getMode()` renvoie `view`). Voir [Collaboration](/fr/collaboration).

## Thèmes {#theming}

`theme` vaut `light`, `dark` ou `auto` (suit la portée `data-office-theme` la plus proche, puis le système). L’habillage lit les jetons partagés `--office-*`, si bien qu’un ancêtre `data-office-theme` thème l’éditeur avec le reste de la page ; `themeColors` applique par-dessus les remplacements `--dve-*` de Word. Le thème ne modifie jamais le document. Voir [Thèmes](/fr/theming).

## Collaboration, valeurs par défaut et assistant

Importez depuis `docx-vue-viewer` : `useWordCollaboration`, `useWordAssistant`, `useAssistantBridge`, `provideOfficeDefaults`, `OfficeDefaultsProvider` et `useOfficeDefaults`. Les composables prennent la ref de template de `WordEditor` ; `state` est une ref en lecture seule.

```vue
<script setup lang="ts">
import { ref } from 'vue';
import {
	useWordCollaboration,
	useWordAssistant,
	WordEditor,
	type EditorHandle,
} from 'docx-vue-viewer';
const editor = ref<EditorHandle>();
const { state, join } = useWordCollaboration(editor);
const assistant = useWordAssistant(editor, { mode: 'review' });
</script>
<template>
	<WordEditor ref="editor" />
	<button @click="join({ roomId: 'report-1' })">Partager</button>
</template>
```

Les règles, les modes et les limites figurent dans [Collaboration, valeurs par défaut et assistant](/fr/host-features).
