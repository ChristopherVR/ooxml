# React

`WordEditor` est un composant `forwardRef` qui monte `<docx-editor>` dans un effet et transmet à celui-ci les propriétés de chaque rendu.

[Essayer la démo](/demo/) · [Contrat des adaptateurs](/fr/bindings) · [API de l’élément](/fr/api)

## Installation

```bash
npm install docx-react-viewer
```

Dépendance peer : `react` et `react-dom` en version 18 ou ultérieure. Le paquet apporte `docx-core`, `ooxml-core` et `ooxml-ui` et réexporte l’API du modèle Word (`createDocument`, `loadDocument`, `loadDocx`, `saveDocx` et les types), si bien qu’une seule installation suffit. Utilisez un seul paquet d’éditeur Word par application : chacun enregistre le même élément `<docx-editor>`. L’éditeur applique son propre style dans sa shadow root ; donnez une hauteur à son hôte.

## Utilisation

```tsx
import { useRef, useState } from 'react';
import { createDocument, WordEditor, type EditorHandle } from 'docx-react-viewer';

export function Editor() {
	const editor = useRef<EditorHandle>(null);
	const [model, setModel] = useState(createDocument);
	const [dirty, setDirty] = useState(false);
	return (
		<>
			<button disabled={!dirty} onClick={() => editor.current?.download()}>
				Save
			</button>
			<WordEditor
				ref={editor}
				className="editor"
				documentModel={model}
				onDocumentChange={setModel}
				onDirtyChange={setDirty}
				onDocumentLoad={() => editor.current?.setZoom(100)}
			/>
		</>
	);
}
```

Donnez une hauteur à l’hôte grâce à `className`. `WordEditor` accepte aussi `className`.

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

La `ref` est le handle (`EditorHandle`). Elle reste stable pendant toute la vie du composant ; chaque membre lit l’éditeur monté au moment de l’appel.

```tsx
const editor = useRef<EditorHandle>(null);
editor.current?.goToPage(3);
const canUndo = editor.current?.canUndo() ?? false;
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

`useWordEditorState(ref)` suit l’éditeur à travers la même ref que le handle. Il renvoie un instantané `WordEditorState` (`loading`, `dirty`, `mode`, `view`, `zoom`, `page`, `pageCount`, `canUndo`, `canRedo`, `selection`, `collaboration` et `fileName`), valant `null` avant le montage et après le démontage, et garde le même objet tant que rien ne change, si bien que le composant ne se rend à nouveau qu’en cas de changement réel. Il est sûr en StrictMode.

```tsx
import { WordEditor, useWordEditorState, type EditorHandle } from 'docx-react-viewer';

const editor = useRef<EditorHandle>(null);
const state = useWordEditorState(editor);
<WordEditor ref={editor} onReady={(handle) => handle.setZoom(120)} />;
<span>
	{state?.dirty ? 'Unsaved' : 'Saved'}, page {state?.page} of {state?.pageCount}
</span>;
```

Les rappels (`onDirtyChange`, `onZoomChange`, `onModeChange`...) fonctionnent toujours lorsque vous n’avez besoin que d’une valeur.

## Blocs de construction {#building-blocks}

`useViewerBuildingBlocks(options)` renvoie `canvasProps` (pour `DocumentCanvas`), `toolbarProps`, `navigationProps`, `statusProps`, `loading`, `error`, `mode`, `dirty`, `selection`, `collaboration` et `actions` sous forme d’état React ; passez `handle: ref` dans les options pour recevoir le handle. `Toolbar`, `PageNavigation` et `StatusBar` sont des composants facultatifs qui reçoivent les mêmes propriétés.

```tsx
const { canvasProps, actions, dirty } = useViewerBuildingBlocks({ documentModel, canEdit: true });
<button disabled={!actions.availability.undo} onClick={actions.undo}>Undo</button>
<DocumentCanvas {...canvasProps} className="page" />
```

Voir [Blocs de construction](/fr/building-blocks) pour chaque champ et le modèle `actions`.

## Nettoyage {#cleanup}

Le démontage du composant détruit l’éditeur : les écouteurs sont retirés, une salle que l’adaptateur a rejointe est quittée et l’élément est supprimé. React StrictMode monte, démonte puis remonte le composant ; la ref suit l’éditeur actif.

## Collaboration {#collaboration}

Définissez `collaboration` pour partager le document chargé dans une salle, et `null` pour la quitter ; `collaboration-change` signale l’état (`{ active, roomId, status, synced, people }`) et les blocs de construction le conservent dans `collaboration`. Un rôle `viewer` verrouille la modification (`getMode()` renvoie `view`). Voir [Collaboration](/fr/collaboration).

## Thèmes {#theming}

`theme` vaut `light`, `dark` ou `auto` (suit la portée `data-office-theme` la plus proche, puis le système). L’habillage lit les jetons partagés `--office-*`, si bien qu’un ancêtre `data-office-theme` thème l’éditeur avec le reste de la page ; `themeColors` applique par-dessus les remplacements `--dve-*` de Word. Le thème ne modifie jamais le document. Voir [Thèmes](/fr/theming).

## Collaboration, valeurs par défaut et assistant

Importez depuis `docx-react-viewer` : `useWordCollaboration`, `useWordAssistant`, `useAssistantBridge`, `OfficeDefaultsProvider` et `useOfficeDefaults`. Les hooks prennent la même `ref` que `WordEditor`.

```tsx
const editor = useRef<EditorHandle>(null);
const { status, owner, join, leave } = useWordCollaboration(editor);
const { pending, approve, reject } = useWordAssistant(editor, { mode: 'review' });
<OfficeDefaultsProvider theme="dark" locale="de">
	<WordEditor ref={editor} />
</OfficeDefaultsProvider>;
```

Les règles, les modes et les limites figurent dans [Collaboration, valeurs par défaut et assistant](/fr/host-features).
