# Vue

`SpreadsheetEditor` est un composant Vue 3 doté des props communes, d’événements en kebab-case, de `v-model:readOnly`
et de la poignée impérative sur sa référence de gabarit.

## Installation {#install}

```sh
npm install xlsx-vue-viewer
```

Vue 3.5 ou une version ultérieure est une dépendance de pair. Le paquet réexporte l’API du modèle de classeur
(`createWorkbook`, `loadWorkbook`, ...).

## Utiliser le composant {#use-the-component}

```vue
<script setup lang="ts">
import { shallowRef, useTemplateRef } from 'vue';
import { createWorkbook, SpreadsheetEditor, type EditorHandle } from 'xlsx-vue-viewer';

const workbook = shallowRef(createWorkbook());
const readOnly = shallowRef(false);
const zoom = shallowRef(100);
const editor = useTemplateRef<EditorHandle>('editor');
</script>

<template>
	<button @click="editor?.setZoom(zoom + 10)">Zoom in ({{ zoom }}%)</button>
	<button @click="editor?.undo()">Undo</button>
	<SpreadsheetEditor
		ref="editor"
		v-model:read-only="readOnly"
		:workbook="workbook"
		file-name="Budget.xlsx"
		@workbook-change="workbook = $event"
		@zoom-change="zoom = $event"
		@workbook-load="({ fileName }) => console.log('opened', fileName)"
	/>
</template>
```

Utilisez `shallowRef` pour le classeur : c’est un gros objet simple, et la réactivité profonde n’apporte rien.

## Props {#props}

Déclarées comme props Vue ; écrivez-les en kebab-case dans les gabarits (`file-name`, `show-toolbar`).

| Prop              | Type                               | Remarques                                                                                                   |
| ----------------- | ---------------------------------- | ----------------------------------------------------------------------------------------------------------- |
| `workbook`        | `Workbook`                         | Un modèle à afficher ; il n’est assigné que lorsqu’un nouvel objet est passé, et n’est jamais renvoyé.      |
| `bytes`           | `Uint8Array \| ArrayBuffer`        | Octets du fichier (.xlsx, .xlsm, .xltx, .xls, .csv) ; rechargés pour chaque nouveau tableau.                |
| `src`             | `string`                           | URL récupérée et ouverte lorsqu’elle change ; le nom par défaut est le dernier segment de l’URL.            |
| `fileName`        | `string`                           | Barre de titre et nom de Enregistrer (par défaut `Book1.xlsx`) ; transmis seulement si vous le changez.     |
| `readOnly`        | `boolean`                          | Le commutateur de lecture seule de l’hôte (par défaut `false`).                                             |
| `locale`          | `string`                           | `en`, `fr`, `de`, `es`, `zh-CN`, `ja`, `ko` ou une balise qui correspond à l’une d’elles (par défaut `en`). |
| `theme`           | `'light' \| 'dark' \| 'auto'`      | Par défaut `auto` (suit le système d’exploitation).                                                         |
| `authorName`      | `string`                           | Enregistré sur les nouveaux commentaires (par défaut `Author`).                                             |
| `validateReplace` | `boolean`                          | Remplacer vérifie la validation des données (par défaut `false`, comme Excel).                              |
| `showToolbar`     | `boolean`                          | Le ruban (par défaut `true`).                                                                               |
| `showFormulaBar`  | `boolean`                          | La zone de nom et la barre de formule (par défaut `true`).                                                  |
| `hiddenActions`   | `string[]`                         | Commandes du ruban, de la barre de titre et des menus à masquer, par identifiant stable.                    |
| `ribbonAddIns`    | `RibbonAddInTab[]`                 | Onglets de l’hôte après ceux d’Excel ([onglets complémentaires](/fr/bindings#ribbon-add-in-tabs)).          |
| `themeColors`     | `XlsxThemeColors`                  | Surcharges de jetons ([thèmes](/fr/theming)).                                                               |
| `collaboration`   | `XlsxCollaborationOptions \| null` | Partage le classeur dans une salle tant qu’elle est définie ([collaboration](/fr/collaboration)).           |
| `storage`         | `DocumentStorage \| null`          | Enregistrer, Enregistrer sous et Ouvrir gérés par l’hôte.                                                   |
| `fileProviders`   | `CloudFileProvider[]`              | Emplacements cloud dans Fichier > Ouvrir ([OneDrive](/fr/onedrive)) ; gardez le tableau stable.             |
| `imageProvider`   | `ImageProvider`                    | Accord explicite pour les formules `IMAGE`.                                                                 |
| `googleFonts`     | `false \| { baseUrl }`             | Repli sur des polices web ; non défini, c’est le Centre de confidentialité qui décide (désactivé).          |
| `fonts`           | `HostFont[]`                       | Fichiers de police fournis par l’hôte, enregistrés avant la mise en page et l’impression.                   |
| `limits`          | `XlsxLoadLimits`                   | Limites du paquet pour les chargements suivants (`maxInputBytes`, ...).                                     |
| `customization`   | `ExcelCustomization \| null`       | Capacités, onglets masqués, pages de Fichier et commandes de menu ; gardez-le stable.                       |

`v-model:read-only` (ou `v-model:readOnly`) lie le commutateur de l’hôte : la mise à jour transporte
`hostReadOnly`, si bien qu’un verrou du rôle `viewer` de collaboration n’est jamais renvoyé.

## Événements {#events}

Chaque événement de l’élément est émis sous son propre nom, avec les arguments du rappel.

| Événement               | Événement de l’élément | Arguments                                       | Quand                                                                                                                                                                        |
| ----------------------- | ---------------------- | ----------------------------------------------- | ---------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `@ready`                | (liaison)              | l’élément `<xlsx-editor>`                       | Une fois, après que l’élément est attaché.                                                                                                                                   |
| `@workbook-load`        | `workbook-load`        | `{ workbook, fileName, sheetCount }`            | Un fichier a fini de s’ouvrir (pas `newWorkbook()` ni un modèle).                                                                                                            |
| `@workbook-change`      | `workbook-change`      | `Workbook`                                      | Après une modification, un chargement ou un nouveau classeur.                                                                                                                |
| `@workbook-error`       | `workbook-error`       | `Error`                                         | Un chargement, une récupération, un enregistrement ou une commande a échoué.                                                                                                 |
| `@error`                | `workbook-error`       | `Error`                                         | Nom standard du même rappel : la même `Error`, une fois par échec.                                                                                                           |
| `@workbook-warning`     | `workbook-warning`     | `string[]`                                      | Contenu que le chargeur a lu mais n’a pas pu modéliser.                                                                                                                      |
| `@dirty-change`         | `dirty-change`         | `boolean`                                       | Les modifications non enregistrées ont changé d’état.                                                                                                                        |
| `@readonly-change`      | `readonly-change`      | `boolean`, `{ readOnly, locked, hostReadOnly }` | Recopie `hostReadOnly`, jamais `readOnly`.                                                                                                                                   |
| `@mode-change`          | `mode-change`          | `'edit' \| 'view'`, `{ mode, locked }`          | Le mode effectif a changé.                                                                                                                                                   |
| `@zoom-change`          | `zoom-change`          | pourcentage, `{ zoom, sheet }`                  | Le zoom de la feuille affichée a changé.                                                                                                                                     |
| `@selection-change`     | `selection-change`     | `{ sheet, ref, active }`                        | Texte A1 de la sélection et de la cellule active.                                                                                                                            |
| `@sheet-change`         | `sheet-change`         | `{ index, name }`                               | La feuille active a changé.                                                                                                                                                  |
| `@file-command`         | `file-command`         | `CustomEvent<FileCommandDetail>`                | Annulable : `preventDefault()` prend la commande en charge.                                                                                                                  |
| `@ribbon-action`        | `ribbon-action`        | `{ id }`                                        | Une commande s’est exécutée.                                                                                                                                                 |
| `@ribbon-customize`     | `ribbon-customize`     | `string[]`                                      | Personnaliser le ruban a modifié les commandes masquées.                                                                                                                     |
| `@office-ribbon-add-in` | `office-ribbon-add-in` | `{ tab, command }`                              | Une commande d’onglet de l’hôte a été choisie.                                                                                                                               |
| `@collaboration-change` | `collaboration-change` | `XlsxCollaborationState`                        | Le partage, la connexion ou les participants ont changé.                                                                                                                     |
| `@live-status`          | `live-status`          | `LiveStatus`                                    | Modifications en direct (Enregistrement automatique) : l’état a changé, par exemple enregistré, en cours d’enregistrement, en attente d’un fichier verrouillé ou en conflit. |

## Poignée {#handle}

La référence de gabarit est un `EditorHandle`. Avant le montage, `element` vaut `undefined` dans les gabarits
et les méthodes lèvent l’erreur `Editor is not mounted`.

| Membre                      | Effet                                                                                                                                                    |
| --------------------------- | -------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `element`                   | l’élément `<xlsx-editor>`                                                                                                                                |
| `load(bytes, fileName?)`    | Ouvre des octets `.xlsx`, `.xlsm`, `.xls`, `.csv` ; rejette la promesse en cas d’échec.                                                                  |
| `newWorkbook()`             | Un `Book1.xlsx` vierge.                                                                                                                                  |
| `save()`                    | Se résout en un Blob `.xlsx` ; n’efface pas `dirty`.                                                                                                     |
| `saveBytes(format?)`        | Octets `'xlsx'` (par défaut), `'csv'` (feuille active) ou `'ods'`.                                                                                       |
| `download(fileName?)`       | Enregistre, télécharge et marque le classeur comme enregistré.                                                                                           |
| `markClean()`               | Réinitialise `dirty` après que vous avez conservé les octets.                                                                                            |
| `openCloudFile(file)`       | Ouvre un fichier d’un `CloudFileProvider` avec son nom, son état lecture seule et son stockage.                                                          |
| `select(ref)`               | Sélectionne `'B2:D8'` ou `'Sheet2!A1'` et fait défiler jusqu’à elle.                                                                                     |
| `getSelection()`            | La sélection sous forme de texte A1.                                                                                                                     |
| `setActiveSheet(index)`     | Change de feuille.                                                                                                                                       |
| `getActiveSheet()`          | L’index de la feuille affichée.                                                                                                                          |
| `share()`                   | Ouvre la boîte de dialogue Partager (ou `onOpenShareDialog` de la surface).                                                                              |
| `undo()`                    | Annule la dernière modification ; pendant un partage, seulement celles de cette fenêtre.                                                                 |
| `redo()`                    | Rétablit la dernière modification annulée.                                                                                                               |
| `canUndo()`                 | Indique si `undo()` aurait un effet maintenant.                                                                                                          |
| `canRedo()`                 | Indique si `redo()` aurait un effet maintenant.                                                                                                          |
| `setLiveEnabled(isEnabled)` | Active ou désactive les modifications en direct du classeur ouvert, comme le bouton Enregistrement automatique. Sans effet pour un stockage sans `live`. |
| `getZoom()`                 | Le zoom de la feuille affichée, en pourcentage.                                                                                                          |
| `setZoom(percent)`          | Le définit, ramené entre 10 et 400 ; enregistré avec la feuille, pas une étape d’annulation.                                                             |
| `getMode()`                 | `'edit'` ou `'view'`.                                                                                                                                    |
| `setMode(mode)`             | Règle le commutateur de lecture seule de l’hôte ; signalé par le rappel de lecture seule.                                                                |
| `dirty`                     | Modifications non enregistrées (`false` avant le montage).                                                                                               |

## État réactif {#reactive-state}

`useSpreadsheetEditorState(templateRef)` renvoie l’état de l’éditeur sous forme de `shallowRef` en lecture seule
qui suit la référence de gabarit (montage, remplacement, démontage) :

```vue
<script setup lang="ts">
import { ref } from 'vue';
import { SpreadsheetEditor, useSpreadsheetEditorState, type EditorHandle } from 'xlsx-vue-viewer';

const editor = ref<EditorHandle>();
const state = useSpreadsheetEditorState(editor);
</script>

<template>
	<p>{{ state?.dirty ? 'Unsaved changes' : 'Saved' }} - {{ state?.zoom ?? 100 }}%</p>
	<button :disabled="!state?.canUndo" @click="editor?.undo()">Undo</button>
	<SpreadsheetEditor ref="editor" :bytes="bytes" />
</template>
```

L’état comporte ces champs :

| Champ         | Type               | Signification                                                                                 |
| ------------- | ------------------ | --------------------------------------------------------------------------------------------- |
| `dirty`       | `boolean`          | Modifications non enregistrées depuis le dernier chargement, enregistrement ou `markClean()`. |
| `readOnly`    | `boolean`          | L’état effectif de lecture seule (commutateur de l’hôte, rôle `viewer` ou capacités).         |
| `mode`        | `'edit' \| 'view'` | Modification ou Affichage.                                                                    |
| `zoom`        | `number`           | Le zoom de la feuille affichée, en pourcentage.                                               |
| `activeSheet` | `number`           | Index de la feuille affichée.                                                                 |
| `selection`   | `string`           | La sélection sous forme de texte A1.                                                          |
| `loading`     | `boolean`          | Un fichier est en cours d’ouverture.                                                          |
| `canUndo`     | `boolean`          | Annuler a quelque chose à annuler.                                                            |
| `canRedo`     | `boolean`          | Rétablir a quelque chose à rétablir.                                                          |
| `fileName`    | `string`           | Le nom du fichier courant.                                                                    |

L’instantané n’est un nouvel objet que lorsqu’une valeur a changé, il est donc sûr de le comparer par identité. Il vaut
`null` avant le montage de l’éditeur et après son démontage.

## Blocs de construction {#building-blocks}

`useViewerBuildingBlocks(() => options)` (appelez-le dans `setup`) monte la seule grille et renvoie
`canvasProps`, `handle` et des refs calculées : `toolbarProps`, `loading`, `error`, `mode`, `dirty`,
`selection`, `collaboration`, `editError` et `availability`. Passez un getter afin que les entrées réactives et les
changements d’autorisation soient suivis. `SpreadsheetCanvas`, `Toolbar`, `FormulaBar` et `SheetTabs`
sont des composants qui reçoivent `toolbar-props`. Voir [Blocs de construction](/fr/building-blocks#vue).

## Nettoyage {#cleanup}

Démonter le composant (ou détruire la portée qui a appelé `useViewerBuildingBlocks`) retire
l’élément, ses écouteurs et toute récupération en cours, et quitte une salle partagée.

## Collaboration {#collaboration}

Définissez la prop `collaboration` avec une salle (`roomId`, `serverUrl` ou `provider`, `user`) ; un nouvel objet
rejoint la salle et `null` la quitte. `@collaboration-change` signale `{ active, roomId, status, synced, people }`.
Un rôle `viewer` rend l’éditeur en lecture seule : `@mode-change` signale `'view'` avec `locked: true`, et
le rappel de lecture seule laisse `hostReadOnly` inchangé afin qu’un parent contrôlé ne stocke jamais le verrou.
Le démontage quitte la salle. Voir [Collaboration](/fr/collaboration).

## Hooks, valeurs par défaut et assistant {#hooks-defaults-and-the-assistant}

Importez les composables et le fournisseur depuis le paquet. `useExcelCollaboration(editor)` renvoie `{ state, join, leave, reconnect }` pour l’éditeur derrière une référence de modèle, `useExcelAssistant(editor, options)` met les outils du classeur à la disposition de votre propre modèle, et `provideOfficeDefaults(source)` (ou le composant `OfficeDefaultsProvider`) définit `theme`, `themeColors` et `locale` pour les éditeurs situés en dessous.

```vue
<script setup lang="ts">
import { ref } from 'vue';
import {
	SpreadsheetEditor,
	useExcelAssistant,
	useExcelCollaboration,
	type EditorHandle,
} from 'xlsx-vue-viewer';

const editor = ref<EditorHandle>();
const sharing = useExcelCollaboration(editor);
const assistant = useExcelAssistant(editor, { mode: 'review' });
</script>

<template>
	<button @click="sharing.join({ roomId: 'budget-2026' })">Partager</button>
	<SpreadsheetEditor ref="editor" src="/files/budget.xlsx" />
</template>
```

Les règles, les champs d’état et les limites figurent sur [Collaboration, valeurs par défaut et assistant](/fr/host-features).

## Thèmes {#theming}

`theme` (`'light'`, `'dark'` ou `'auto'`) et `themeColors` (surcharges de jetons, appliquées sous forme de
propriétés personnalisées `--xve-*`) sont des props ; l’éditeur hérite aussi du
`data-office-theme` et des jetons `--office-*` de l’hôte. Modifier l’un ou l’autre conserve le classeur ouvert, la
sélection et l’historique d’annulation. Voir [Thèmes](/fr/theming).

Consultez le [contrat complet des liaisons](/fr/bindings), l’[API de l’élément](/fr/api) ou [essayez la démo Vue](/demo-vue/).
