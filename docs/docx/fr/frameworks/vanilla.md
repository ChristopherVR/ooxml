# JavaScript natif

`mountEditor(host, options)` enregistre `<docx-editor>`, le monte dans `host` et renvoie le handle, ainsi que `update(options)` et `destroy()`.

[Essayer la démo](/demo-vanilla/) · [Contrat des adaptateurs](/fr/bindings) · [API de l’élément](/fr/api)

## Installation

```bash
npm install docx-vanilla-viewer
```

Dépendance peer : aucun framework. Le paquet apporte `docx-core`, `ooxml-core` et `ooxml-ui` et réexporte l’API du modèle Word (`createDocument`, `loadDocument`, `loadDocx`, `saveDocx` et les types), si bien qu’une seule installation suffit. Utilisez un seul paquet d’éditeur Word par application : chacun enregistre le même élément `<docx-editor>`. L’éditeur applique son propre style dans sa shadow root ; donnez une hauteur à son hôte.

## Utilisation

```ts
import { createDocument, mountEditor } from 'docx-vanilla-viewer';

let model = createDocument();
const editor = mountEditor(document.querySelector('#editor')!, {
	documentModel: model,
	onDocumentChange(next) {
		model = next;
	},
	onDocumentLoad({ fileName }) {
		document.title = fileName;
	},
	onZoomChange(percent) {
		zoomLabel.textContent = `${percent}%`;
	},
});

editor.update({ documentModel: model, readOnly: true }); // remplace toutes les options
```

`update` prend l’ensemble des options à chaque appel, comme le fait un rendu de framework.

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

| Option                  | Charge utile                                     | Quand                                                                                |
| ----------------------- | ------------------------------------------------ | ------------------------------------------------------------------------------------ |
| `onDocumentChange`      | `DocumentModel`                                  | Le document a été modifié.                                                           |
| `onDocumentError`       | `Error`                                          | Un chargement, un enregistrement, une impression ou une modification a échoué.       |
| `onDocumentWarning`     | `string`                                         | Un avis non bloquant.                                                                |
| `onDocumentLoad`        | `{ model, fileName, source }`                    | Un document est affiché et prêt (`source` : `file`, `cloud` ou `model`).             |
| `onLiveStatus`          | `{ state, connection, received }`                | Les modifications en direct ont commencé, ou leur état a changé.                     |
| `onDirtyChange`         | `boolean`                                        | Des modifications non enregistrées sont apparues ou ont été effacées.                |
| `onPageChange`          | `{ page, pageCount }`                            | La page ou le nombre de pages en mise en page Impression a changé.                   |
| `onZoomChange`          | `number`                                         | Le zoom a changé, en pourcentage.                                                    |
| `onModeChange`          | `{ mode, view }`                                 | Le mode d’édition ou l’affichage du document a changé.                               |
| `onReadOnlyChange`      | `(readOnly, { readOnly, locked, hostReadOnly })` | Modification / Affichage a changé ; reprenez `hostReadOnly`.                         |
| `onSelectionChange`     | `DocxSelectionRange \| null`                     | La sélection dans le corps s’est déplacée.                                           |
| `onFieldSelect`         | `FieldSelection`                                 | La sélection est passée sur un autre champ du corps.                                 |
| `onFileCommand`         | `CustomEvent<FileCommandDetail>`                 | Annulable : `preventDefault()` prend en charge une commande Fichier.                 |
| `onRibbonAction`        | `RibbonAction`                                   | Un contrôle du ruban a été utilisé.                                                  |
| `onRibbonCustomize`     | `string[]`                                       | Les commandes affichées du ruban ont changé ; conservez les identifiants.            |
| `onRibbonAddIn`         | `{ tab, command }`                               | Une commande d’un onglet de l’hôte a été choisie.                                    |
| `onCollaborationChange` | `DocxCollaborationState`                         | Le partage a démarré, s’est arrêté, s’est reconnecté ou les participants ont changé. |
| `onReady`               | `EditorBinding`                                  | Une seule fois, juste après que `mountEditor` a monté l’éditeur.                     |
| `onLoad`                | `{ model, fileName, source }`                    | Le nom partagé de `onDocumentLoad`.                                                  |
| `onError`               | `Error`                                          | Le nom partagé de `onDocumentError`.                                                 |

Le gestionnaire de `file-command` reçoit l’événement annulable lui-même ; les autres reçoivent le détail. Lorsque vous reprenez `readOnly`, enregistrez `hostReadOnly`, afin qu’un rôle `viewer` dans une salle partagée ne devienne jamais votre propre réglage.

Les dernières lignes sont les rappels de cycle de vie standard que partagent les adaptateurs de chaque produit ; chacun se déclenche une fois par événement, en même temps que son nom Word.

## Le handle impératif {#the-imperative-handle}

L’objet renvoyé par `mountEditor` est le handle, auquel s’ajoutent `update(options)` et `destroy()`.

```ts
editor.setZoom(120);
if (editor.canUndo()) editor.undo();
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

`createWordEditorState(binding.element)` suit l’élément : `current` est un instantané `WordEditorState` (`loading`, `dirty`, `mode`, `view`, `zoom`, `page`, `pageCount`, `canUndo`, `canRedo`, `selection`, `collaboration` et `fileName`), `subscribe(run)` appelle `run` avec chaque nouvel instantané (il s’agit aussi d’un store Svelte), et `dispose()` l’arrête.

```ts
import { createWordEditorState, mountEditor } from 'docx-vanilla-viewer';

const binding = mountEditor(host, { onReady: (editor) => editor.setZoom(120) });
const state = createWordEditorState(binding.element);
const stop = state.subscribe((value) => (saved.hidden = !value?.dirty));
// plus tard
stop();
state.dispose();
binding.destroy();
```

La session des blocs de construction (`blocks.subscribe(state => ...)`) porte aussi `dirty`, `selection`, `collaboration` et `actions`.

## Blocs de construction {#building-blocks}

`createViewerBuildingBlocks(options)` renvoie la session partagée (`canvasProps`, `handle`, `state`, `subscribe`, `update`, `destroy`) ; `mountDocumentCanvas`, `mountToolbar`, `mountPageNavigation` et `mountStatusBar` s’affichent dans vos éléments hôtes et renvoient des fonctions de libération.

```ts
const blocks = createViewerBuildingBlocks({ documentModel, canEdit: true });
const stop = mountDocumentCanvas(page, blocks);
blocks.subscribe(({ actions }) => (undoButton.disabled = !actions.availability.undo));
```

Voir [Blocs de construction](/fr/building-blocks) pour chaque champ et le modèle `actions`.

## Nettoyage {#cleanup}

`destroy()` retire les écouteurs, quitte une salle que l’adaptateur a rejointe (une session que vous avez démarrée vous-même reste la vôtre) et supprime l’élément. L’appeler deux fois est sans danger.

## Collaboration {#collaboration}

Définissez `collaboration` pour partager le document chargé dans une salle, et `null` pour la quitter ; `collaboration-change` signale l’état (`{ active, roomId, status, synced, people }`) et les blocs de construction le conservent dans `collaboration`. Un rôle `viewer` verrouille la modification (`getMode()` renvoie `view`). Voir [Collaboration](/fr/collaboration).

## Thèmes {#theming}

`theme` vaut `light`, `dark` ou `auto` (suit la portée `data-office-theme` la plus proche, puis le système). L’habillage lit les jetons partagés `--office-*`, si bien qu’un ancêtre `data-office-theme` thème l’éditeur avec le reste de la page ; `themeColors` applique par-dessus les remplacements `--dve-*` de Word. Le thème ne modifie jamais le document. Voir [Thèmes](/fr/theming).

## Collaboration, valeurs par défaut et assistant

Importez depuis `docx-vanilla-viewer` : `createWordCollaboration`, `createWordAssistant` et `createAssistantBridge`. Il n’existe pas de fournisseur de valeurs par défaut : passez `theme` et `locale` dans les options de chaque montage. Chaque aide suit le handle renvoyé par `mountEditor`, ou l’élément `<docx-editor>` lui-même.

```js
const sharing = createWordCollaboration();
sharing.follow(editor);
const assistant = createWordAssistant({ mode: 'review' });
assistant.follow(editor);
assistant.subscribe(() => render(assistant.getSnapshot().pending));
```

Les règles, les modes et les limites figurent dans [Collaboration, valeurs par défaut et assistant](/fr/host-features).
