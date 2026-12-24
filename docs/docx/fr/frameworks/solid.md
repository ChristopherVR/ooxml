# SolidJS

`WordEditor` crée son `<div>` hôte, réapplique les propriétés de façon réactive et transmet le handle à la propriété de rappel `editorRef`.

[Essayer la démo](/demo-solid/) · [Contrat des adaptateurs](/fr/bindings) · [API de l’élément](/fr/api)

## Installation

```bash
npm install docx-solid-viewer
```

Dépendance peer : `solid-js` 1.9. Le paquet apporte `docx-core`, `ooxml-core` et `ooxml-ui` et réexporte l’API du modèle Word (`createDocument`, `loadDocument`, `loadDocx`, `saveDocx` et les types), si bien qu’une seule installation suffit. Utilisez un seul paquet d’éditeur Word par application : chacun enregistre le même élément `<docx-editor>`. L’éditeur applique son propre style dans sa shadow root ; donnez une hauteur à son hôte.

## Utilisation

```tsx
import { createSignal } from 'solid-js';
import { createDocument, WordEditor, type EditorHandle } from 'docx-solid-viewer';

export function Editor() {
	const [model, setModel] = createSignal(createDocument());
	const [zoom, setZoom] = createSignal(100);
	let editor: EditorHandle | undefined;
	return (
		<>
			<button onClick={() => editor?.zoomIn()}>Zoom in ({zoom()}%)</button>
			<WordEditor
				class="editor"
				documentModel={model()}
				onDocumentChange={setModel}
				onZoomChange={setZoom}
				editorRef={(handle) => (editor = handle)}
			/>
		</>
	);
}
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
| `onDocumentChange`      | `DocumentModel`                                  | Le document a été modifié.                                                               |
| `onDocumentError`       | `Error`                                          | Un chargement, un enregistrement, une impression ou une modification a échoué.           |
| `onDocumentWarning`     | `string`                                         | Un avis non bloquant.                                                                    |
| `onDocumentLoad`        | `{ model, fileName, source }`                    | Un document est affiché et prêt (`source` : `file`, `cloud` ou `model`).                 |
| `onLiveStatus`          | `{ state, connection, received }`                | Les modifications en direct ont commencé, ou leur état a changé.                         |
| `onDirtyChange`         | `boolean`                                        | Des modifications non enregistrées sont apparues ou ont été effacées.                    |
| `onPageChange`          | `{ page, pageCount }`                            | La page ou le nombre de pages en mise en page Impression a changé.                       |
| `onZoomChange`          | `number`                                         | Le zoom a changé, en pourcentage.                                                        |
| `onModeChange`          | `{ mode, view }`                                 | Le mode d’édition ou l’affichage du document a changé.                                   |
| `onReadOnlyChange`      | `(readOnly, { readOnly, locked, hostReadOnly })` | Modification / Affichage a changé ; reprenez `hostReadOnly`.                             |
| `onSelectionChange`     | `DocxSelectionRange \| null`                     | La sélection dans le corps s’est déplacée.                                               |
| `onFieldSelect`         | `FieldSelection`                                 | La sélection est passée sur un autre champ du corps.                                     |
| `onFileCommand`         | `CustomEvent<FileCommandDetail>`                 | Annulable : `preventDefault()` prend en charge une commande Fichier.                     |
| `onRibbonAction`        | `RibbonAction`                                   | Un contrôle du ruban a été utilisé.                                                      |
| `onRibbonCustomize`     | `string[]`                                       | Les commandes affichées du ruban ont changé ; conservez les identifiants.                |
| `onRibbonAddIn`         | `{ tab, command }`                               | Une commande d’un onglet de l’hôte a été choisie.                                        |
| `onCollaborationChange` | `DocxCollaborationState`                         | Le partage a démarré, s’est arrêté, s’est reconnecté ou les participants ont changé.     |
| `onReady`               | `EditorHandle`                                   | Une seule fois, juste après le montage de l’éditeur (avant le chargement d’un document). |
| `onLoad`                | `{ model, fileName, source }`                    | Le nom partagé de `onDocumentLoad`.                                                      |
| `onError`               | `Error`                                          | Le nom partagé de `onDocumentError`.                                                     |

Le gestionnaire de `file-command` reçoit l’événement annulable lui-même ; les autres reçoivent le détail. Lorsque vous reprenez `readOnly`, enregistrez `hostReadOnly`, afin qu’un rôle `viewer` dans une salle partagée ne devienne jamais votre propre réglage.

Les dernières lignes sont les rappels de cycle de vie standard que partagent les adaptateurs de chaque produit ; chacun se déclenche une fois par événement, en même temps que son nom Word.

## Le handle impératif {#the-imperative-handle}

`editorRef` est appelé une fois l’éditeur monté, avec le handle. Après le nettoyage, ses méthodes lèvent l’erreur `Editor is not mounted`.

```ts
editor?.setView('draft');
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

`createWordEditorState(handle)` prend un accesseur vers le handle que `editorRef` a fourni (un signal convient) et renvoie un accesseur vers un instantané `WordEditorState` (`loading`, `dirty`, `mode`, `view`, `zoom`, `page`, `pageCount`, `canUndo`, `canRedo`, `selection`, `collaboration` et `fileName`) : il vaut `null` tant que le handle n’est pas arrivé et après le nettoyage.

```tsx
import { createSignal } from 'solid-js';
import { WordEditor, createWordEditorState, type EditorHandle } from 'docx-solid-viewer';

const [editor, setEditor] = createSignal<EditorHandle>();
const state = createWordEditorState(editor);
<WordEditor editorRef={setEditor} />;
<span>{state()?.dirty ? 'Unsaved' : 'Saved'}</span>;
```

Le handle lit la liaison active : après le nettoyage, ses membres lèvent l’erreur `not mounted` (les getters renvoient leurs valeurs par défaut).

## Blocs de construction {#building-blocks}

`createViewerBuildingBlocks(() => options)` suit son accesseur d’options et renvoie `canvasProps`, `handle`, ainsi que les accesseurs `toolbarProps()`, `navigationProps()`, `statusProps()`, `loading()`, `error()`, `mode()`, `dirty()`, `selection()`, `collaboration()` et `actions()`.

```tsx
const blocks = createViewerBuildingBlocks(() => ({ documentModel: model(), canEdit: true }));
<button disabled={!blocks.actions().availability.undo} onClick={() => blocks.actions().undo()}>Undo</button>
<DocumentCanvas {...blocks.canvasProps} />
```

Voir [Blocs de construction](/fr/building-blocks) pour chaque champ et le modèle `actions`.

## Nettoyage {#cleanup}

Le `onCleanup` du propriétaire détruit l’éditeur : les écouteurs sont retirés, une salle que la liaison a rejointe est quittée et l’élément est supprimé.

## Collaboration {#collaboration}

Définissez `collaboration` pour partager le document chargé dans une salle, et `null` pour la quitter ; `collaboration-change` signale l’état (`{ active, roomId, status, synced, people }`) et les blocs de construction le conservent dans `collaboration`. Un rôle `viewer` verrouille la modification (`getMode()` renvoie `view`). Voir [Collaboration](/fr/collaboration).

## Thèmes {#theming}

`theme` vaut `light`, `dark` ou `auto` (suit la portée `data-office-theme` la plus proche, puis le système). L’habillage lit les jetons partagés `--office-*`, si bien qu’un ancêtre `data-office-theme` thème l’éditeur avec le reste de la page ; `themeColors` applique par-dessus les remplacements `--dve-*` de Word. Le thème ne modifie jamais le document. Voir [Thèmes](/fr/theming).

## Collaboration, valeurs par défaut et assistant

Importez depuis `docx-solid-viewer` : `createWordCollaboration`, `createWordAssistant`, `createAssistantBridgeState`, `OfficeDefaultsProvider` et `useOfficeDefaults`. Passez le signal que remplit `editorRef` ; `state` est un accesseur.

```tsx
const [editor, setEditor] = createSignal<EditorHandle>();
const sharing = createWordCollaboration(editor);
const assistant = createWordAssistant(editor, () => ({ mode: 'review' }));
<OfficeDefaultsProvider theme="dark" locale="de">
	<WordEditor editorRef={setEditor} />
</OfficeDefaultsProvider>;
```

Les règles, les modes et les limites figurent dans [Collaboration, valeurs par défaut et assistant](/fr/host-features).
