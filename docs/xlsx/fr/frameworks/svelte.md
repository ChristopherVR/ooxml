# Svelte

La racine du paquet est un composant Svelte 5 (export par défaut) doté des props communes, de props de rappel en
minuscules et de la poignée sous forme d’exports du composant. Les utilitaires en JavaScript simple (`mountEditor`,
`createWorkbook`, `loadWorkbook`, les blocs de construction et les types communs) se trouvent dans
`xlsx-svelte-viewer/runtime`.

## Installation {#install}

```sh
npm install xlsx-svelte-viewer
```

Svelte 5 est une dépendance de pair.

## Utiliser le composant {#use-the-component}

```svelte
<script lang="ts">
	import XlsxEditor from 'xlsx-svelte-viewer';
	import { createWorkbook } from 'xlsx-svelte-viewer/runtime';

	let workbook = $state.raw(createWorkbook());
	let zoom = $state(100);
	let editor: XlsxEditor;
</script>

<button onclick={() => editor.undo()}>Undo</button>
<button onclick={() => editor.setZoom(zoom + 10)}>Zoom in ({zoom}%)</button>
<button disabled={!editor?.dirty} onclick={() => editor.download('Budget.xlsx')}>Download</button>
<XlsxEditor
	bind:this={editor}
	{workbook}
	onworkbookchange={(next) => (workbook = next)}
	onzoomchange={(percent) => (zoom = percent)}
	onload={({ fileName }) => console.log('opened', fileName)}
	class="sheet"
/>
```

## Props {#props}

`class` et `style` s’appliquent à la `<div>` hôte.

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

## Props de rappel {#callback-props}

Les rappels portent les noms d’options en minuscules.

| Prop de rappel          | Événement de l’élément | Arguments                                       | Quand                                                                                                                                                                        |
| ----------------------- | ---------------------- | ----------------------------------------------- | ---------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `onready`               | (liaison)              | l’élément `<xlsx-editor>`                       | Une fois, après que l’élément est attaché.                                                                                                                                   |
| `onload`                | `workbook-load`        | `{ workbook, fileName, sheetCount }`            | Un fichier a fini de s’ouvrir (pas `newWorkbook()` ni un modèle).                                                                                                            |
| `onworkbookchange`      | `workbook-change`      | `Workbook`                                      | Après une modification, un chargement ou un nouveau classeur.                                                                                                                |
| `onworkbookerror`       | `workbook-error`       | `Error`                                         | Un chargement, une récupération, un enregistrement ou une commande a échoué.                                                                                                 |
| `onerror`               | `workbook-error`       | `Error`                                         | Nom standard du même rappel : la même `Error`, une fois par échec.                                                                                                           |
| `onworkbookwarning`     | `workbook-warning`     | `string[]`                                      | Contenu que le chargeur a lu mais n’a pas pu modéliser.                                                                                                                      |
| `ondirtychange`         | `dirty-change`         | `boolean`                                       | Les modifications non enregistrées ont changé d’état.                                                                                                                        |
| `onreadonlychange`      | `readonly-change`      | `boolean`, `{ readOnly, locked, hostReadOnly }` | Recopie `hostReadOnly`, jamais `readOnly`.                                                                                                                                   |
| `onmodechange`          | `mode-change`          | `'edit' \| 'view'`, `{ mode, locked }`          | Le mode effectif a changé.                                                                                                                                                   |
| `onzoomchange`          | `zoom-change`          | pourcentage, `{ zoom, sheet }`                  | Le zoom de la feuille affichée a changé.                                                                                                                                     |
| `onselectionchange`     | `selection-change`     | `{ sheet, ref, active }`                        | Texte A1 de la sélection et de la cellule active.                                                                                                                            |
| `onsheetchange`         | `sheet-change`         | `{ index, name }`                               | La feuille active a changé.                                                                                                                                                  |
| `onfilecommand`         | `file-command`         | `CustomEvent<FileCommandDetail>`                | Annulable : `preventDefault()` prend la commande en charge.                                                                                                                  |
| `onribbonaction`        | `ribbon-action`        | `{ id }`                                        | Une commande s’est exécutée.                                                                                                                                                 |
| `onribboncustomize`     | `ribbon-customize`     | `string[]`                                      | Personnaliser le ruban a modifié les commandes masquées.                                                                                                                     |
| `onribbonaddin`         | `office-ribbon-add-in` | `{ tab, command }`                              | Une commande d’onglet de l’hôte a été choisie.                                                                                                                               |
| `oncollaborationchange` | `collaboration-change` | `XlsxCollaborationState`                        | Le partage, la connexion ou les participants ont changé.                                                                                                                     |
| `onlivestatus`          | `live-status`          | `LiveStatus`                                    | Modifications en direct (Enregistrement automatique) : l’état a changé, par exemple enregistré, en cours d’enregistrement, en attente d’un fichier verrouillé ou en conflit. |

## Poignée {#handle}

`bind:this` donne le composant, dont les exports forment la poignée. `element`, `dirty` et `editorState` sont des
propriétés actives (réactives dans le balisage) ; `isDirty()` et `getElement()` restent disponibles comme alias dépréciés.
Les méthodes lèvent l’erreur `Editor is not mounted` avant le montage.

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
| `editorState`               | L’état de l’éditeur (voir [État réactif](#reactive-state)) ; `null` avant le montage.                                                                    |

## État réactif {#reactive-state}

`editor.editorState` est l’état de l’éditeur, réactif comme `editor.dirty` (lisez-le dans le balisage ou dans
`$derived`). Pour le code qui détient l’élément ou la liaison vanilla, `createSpreadsheetEditorState`
renvoie un magasin Svelte.

```svelte
<script lang="ts">
	import XlsxEditor from 'xlsx-svelte-viewer';
	let editor: XlsxEditor;
	const current = $derived(editor?.editorState);
</script>

<p>{current?.dirty ? 'Unsaved changes' : 'Saved'} - {current?.zoom ?? 100}%</p>
<button disabled={!current?.canUndo} onclick={() => editor.undo()}>Undo</button>
<XlsxEditor bind:this={editor} {bytes} />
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

`createViewerBuildingBlocks(options)` depuis `xlsx-svelte-viewer/runtime` (appelez-la pendant l’initialisation
du composant) renvoie un magasin : `$blocks` contient `toolbarProps`, `loading`, `error`, `mode`,
`dirty`, `selection`, `collaboration`, `editError` et `availability` ; transmettez les options réactives avec
`$effect(() => blocks.update(options))`. `SpreadsheetCanvas.svelte`, `Toolbar.svelte`,
`FormulaBar.svelte` et `SheetTabs.svelte` sont des sous-chemins publiés. Voir
[Blocs de construction](/fr/building-blocks#svelte-5).

## Nettoyage {#cleanup}

Détruire le composant retire l’élément et ses écouteurs et quitte une salle partagée ; le magasin de blocs de
construction est détruit avec le composant qui l’a créé.

## Collaboration {#collaboration}

Définissez la prop `collaboration` avec une salle (`roomId`, `serverUrl` ou `provider`, `user`) ; un nouvel objet
rejoint la salle et `null` la quitte. `oncollaborationchange` signale `{ active, roomId, status, synced, people }`.
Un rôle `viewer` rend l’éditeur en lecture seule : `onmodechange` signale `'view'` avec `locked: true`, et
le rappel de lecture seule laisse `hostReadOnly` inchangé afin qu’un parent contrôlé ne stocke jamais le verrou.
Le démontage quitte la salle. Voir [Collaboration](/fr/collaboration).

## Hooks, valeurs par défaut et assistant {#hooks-defaults-and-the-assistant}

Les hooks sont du TypeScript ordinaire, exportés depuis `/runtime`. `useExcelCollaboration(() => editor?.element)` renvoie `{ state, join, leave, reconnect }`, et `useExcelAssistant(() => editor?.element, () => options)` met les outils du classeur à la disposition de votre propre modèle. Appelez-les pendant l’initialisation du composant. Les valeurs par défaut se règlent avec `setOfficeDefaults(source)` dans un composant de mise en page, et se lisent avec `getOfficeDefaults()` plus bas ; les deux sont exportées depuis le point d’entrée principal.

```svelte
<script>
	import XlsxEditor, { setOfficeDefaults } from 'xlsx-svelte-viewer';
	import { useExcelCollaboration } from 'xlsx-svelte-viewer/runtime';

	let theme = $state('dark');
	setOfficeDefaults(() => ({ theme }));
	let editor = $state();
	const sharing = useExcelCollaboration(() => editor?.element); // sharing.state.active, sharing.join(...)
</script>

<XlsxEditor bind:this={editor} src="/files/budget.xlsx" />
```

Les règles, les champs d’état et les limites figurent sur [Collaboration, valeurs par défaut et assistant](/fr/host-features).

## Thèmes {#theming}

`theme` (`'light'`, `'dark'` ou `'auto'`) et `themeColors` (surcharges de jetons, appliquées sous forme de
propriétés personnalisées `--xve-*`) sont des props ; l’éditeur hérite aussi du
`data-office-theme` et des jetons `--office-*` de l’hôte. Modifier l’un ou l’autre conserve le classeur ouvert, la
sélection et l’historique d’annulation. Voir [Thèmes](/fr/theming).

Consultez le [contrat complet des liaisons](/fr/bindings), l’[API de l’élément](/fr/api) ou [essayez la démo Svelte](/demo-svelte/).
