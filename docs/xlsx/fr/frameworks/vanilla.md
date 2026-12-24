# JavaScript natif

Sans framework : `mountEditor(container, options)` crée `<xlsx-editor>` dans un conteneur et renvoie
la [poignée](/fr/bindings#handle), ainsi que `update(options)` et `destroy()`. Chaque liaison de framework repose sur lui.

## Installation {#install}

```sh
npm install xlsx-vanilla-viewer
```

Aucune dépendance de pair. Le paquet enregistre aussi l’élément nu (`defineXlsxEditor`), voir
[Composant web](/fr/frameworks/web-component), et réexporte l’API du modèle de classeur.

## Monter un éditeur {#mount-an-editor}

```ts
import { mountEditor } from 'xlsx-vanilla-viewer';

const editor = mountEditor(document.querySelector('#editor')!, {
	fileName: 'Budget.xlsx',
	onLoad: ({ fileName, sheetCount }) => console.log(fileName, sheetCount),
	onWorkbookError: (error) => console.error(error),
	onZoomChange: (zoom) => (zoomLabel.textContent = `${zoom}%`),
	onModeChange: (mode) => document.body.classList.toggle('viewing', mode === 'view'),
});
await editor.load(bytes, 'Budget.xlsx');
editor.setZoom(120);
editor.update({ readOnly: true, fileName: 'Budget.xlsx' });
const blob = await editor.save();
editor.destroy();
```

`update(options)` prend à chaque fois l’ensemble complet des options : les props qui n’ont pas changé ne sont pas
réécrites, et les rappels sont remplacés.

## Options {#options}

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

## Rappels {#callbacks}

| Option                  | Événement de l’élément | Arguments                                       | Quand                                                                                                                                                                        |
| ----------------------- | ---------------------- | ----------------------------------------------- | ---------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `onReady`               | (liaison)              | l’élément `<xlsx-editor>`                       | Une fois, après que l’élément est attaché.                                                                                                                                   |
| `onLoad`                | `workbook-load`        | `{ workbook, fileName, sheetCount }`            | Un fichier a fini de s’ouvrir (pas `newWorkbook()` ni un modèle).                                                                                                            |
| `onWorkbookChange`      | `workbook-change`      | `Workbook`                                      | Après une modification, un chargement ou un nouveau classeur.                                                                                                                |
| `onWorkbookError`       | `workbook-error`       | `Error`                                         | Un chargement, une récupération, un enregistrement ou une commande a échoué.                                                                                                 |
| `onError`               | `workbook-error`       | `Error`                                         | Nom standard du même rappel : la même `Error`, une fois par échec.                                                                                                           |
| `onWorkbookWarning`     | `workbook-warning`     | `string[]`                                      | Contenu que le chargeur a lu mais n’a pas pu modéliser.                                                                                                                      |
| `onDirtyChange`         | `dirty-change`         | `boolean`                                       | Les modifications non enregistrées ont changé d’état.                                                                                                                        |
| `onReadOnlyChange`      | `readonly-change`      | `boolean`, `{ readOnly, locked, hostReadOnly }` | Recopie `hostReadOnly`, jamais `readOnly`.                                                                                                                                   |
| `onModeChange`          | `mode-change`          | `'edit' \| 'view'`, `{ mode, locked }`          | Le mode effectif a changé.                                                                                                                                                   |
| `onZoomChange`          | `zoom-change`          | pourcentage, `{ zoom, sheet }`                  | Le zoom de la feuille affichée a changé.                                                                                                                                     |
| `onSelectionChange`     | `selection-change`     | `{ sheet, ref, active }`                        | Texte A1 de la sélection et de la cellule active.                                                                                                                            |
| `onSheetChange`         | `sheet-change`         | `{ index, name }`                               | La feuille active a changé.                                                                                                                                                  |
| `onFileCommand`         | `file-command`         | `CustomEvent<FileCommandDetail>`                | Annulable : `preventDefault()` prend la commande en charge.                                                                                                                  |
| `onRibbonAction`        | `ribbon-action`        | `{ id }`                                        | Une commande s’est exécutée.                                                                                                                                                 |
| `onRibbonCustomize`     | `ribbon-customize`     | `string[]`                                      | Personnaliser le ruban a modifié les commandes masquées.                                                                                                                     |
| `onRibbonAddIn`         | `office-ribbon-add-in` | `{ tab, command }`                              | Une commande d’onglet de l’hôte a été choisie.                                                                                                                               |
| `onCollaborationChange` | `collaboration-change` | `XlsxCollaborationState`                        | Le partage, la connexion ou les participants ont changé.                                                                                                                     |
| `onLiveStatus`          | `live-status`          | `LiveStatus`                                    | Modifications en direct (Enregistrement automatique) : l’état a changé, par exemple enregistré, en cours d’enregistrement, en attente d’un fichier verrouillé ou en conflit. |

## Poignée {#handle}

La liaison renvoyée est la poignée (plus `update` et `destroy`).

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

`createSpreadsheetEditorState(binding)` suit l’éditeur jusqu’à ce que vous le détruisiez : `current` est le
dernier instantané et `subscribe(run)` appelle `run` immédiatement puis à chaque changement (c’est aussi un
magasin Svelte).

```ts
import { createSpreadsheetEditorState, mountEditor } from 'xlsx-vanilla-viewer';

const binding = mountEditor(host, { bytes });
const state = createSpreadsheetEditorState(binding);
const stop = state.subscribe((value) => {
	undoButton.disabled = !value?.canUndo;
	status.textContent = value?.dirty ? 'Unsaved changes' : 'Saved';
});
// Plus tard :
stop();
state.dispose();
binding.destroy();
```

Pour la seule grille avec vos propres contrôles, `createViewerBuildingBlocks` fournit `getState()` et
`subscribe(listener)`.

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

`createViewerBuildingBlocks(options)` monte la seule grille ; `mountCanvas`, `mountToolbar`,
`mountFormulaBar` et `mountSheetTabs` renvoient chacun un dispositif de destruction, et `getState()` renvoie
`toolbarProps`, `loading`, `error`, `mode`, `dirty`, `selection`, `collaboration`, `editError`
et `availability`. `toolbarModel`, `selectReference` et `runBlockAction` sont exportés pour les rendus personnalisés.
Voir [Blocs de construction](/fr/building-blocks#vanilla).

## Nettoyage {#cleanup}

`destroy()` retire l’élément et ses écouteurs, annule une récupération `src` et quitte une salle partagée.
L’appeler deux fois est sans effet.

## Collaboration {#collaboration}

Définissez l’option `collaboration` avec une salle (`roomId`, `serverUrl` ou `provider`, `user`) ; un nouvel objet
rejoint la salle et `null` la quitte. `onCollaborationChange` signale `{ active, roomId, status, synced, people }`.
Un rôle `viewer` rend l’éditeur en lecture seule : `onModeChange` signale `'view'` avec `locked: true`, et
le rappel de lecture seule laisse `hostReadOnly` inchangé afin qu’un parent contrôlé ne stocke jamais le verrou.
Le démontage quitte la salle. Voir [Collaboration](/fr/collaboration).

## Hooks et assistant {#hooks-and-the-assistant}

Importez les contrôleurs depuis le paquet. `createExcelCollaboration()` est un store doté de `follow`, `subscribe`, `getSnapshot`, `join`, `leave`, `reconnect` et `release`. `createExcelAssistant(options)` est un store de même nature, doté de `describe`, `call`, `approve`, `reject` et `bridge`. Les deux prennent dans `follow` ce que `mountEditor` a renvoyé, ou un élément `<xlsx-editor>`. Il n’existe pas de fournisseur de valeurs par défaut en JavaScript vanilla : définissez `theme` et `locale` dans les options de chaque montage.

```ts
import { createExcelAssistant, createExcelCollaboration, mountEditor } from 'xlsx-vanilla-viewer';

const editor = mountEditor(host, { src: '/files/budget.xlsx' });
const sharing = createExcelCollaboration();
sharing.follow(editor); // sharing.getSnapshot().active, await sharing.join({ roomId: 'budget-2026' })
const assistant = createExcelAssistant({ mode: 'review' });
assistant.follow(editor); // assistant.getSnapshot().pending, assistant.approve(id)
```

Les règles, les champs d’état et les limites figurent sur [Collaboration, valeurs par défaut et assistant](/fr/host-features).

## Thèmes {#theming}

`theme` (`'light'`, `'dark'` ou `'auto'`) et `themeColors` (surcharges de jetons, appliquées sous forme de
propriétés personnalisées `--xve-*`) sont des options ; l’éditeur hérite aussi du
`data-office-theme` et des jetons `--office-*` de l’hôte. Modifier l’un ou l’autre conserve le classeur ouvert, la
sélection et l’historique d’annulation. Voir [Thèmes](/fr/theming).

Consultez le [contrat complet des liaisons](/fr/bindings), l’[API de l’élément](/fr/api) ou [essayez la démo JavaScript natif](/demo-vanilla/).
