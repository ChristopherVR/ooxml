# Composant web

Chaque adaptateur monte le même élément personnalisé `<docx-editor>`. Utilisez-le directement lorsque votre page n’a pas de framework, ou un framework sans adaptateur. `docx-vanilla-viewer` l’enregistre (`registerDocxEditor()`) ; `ooxml-ui/docx` est le même élément.

[Essayer la démo](/demo-vanilla/) · [Contrat des adaptateurs](/fr/bindings) · [API de l’élément](/fr/api)

## Installation

```bash
npm install docx-vanilla-viewer
```

Dépendance peer : aucun framework. Le paquet apporte `docx-core`, `ooxml-core` et `ooxml-ui` et réexporte l’API du modèle Word (`createDocument`, `loadDocument`, `loadDocx`, `saveDocx` et les types), si bien qu’une seule installation suffit. Utilisez un seul paquet d’éditeur Word par application : chacun enregistre le même élément `<docx-editor>`. L’éditeur applique son propre style dans sa shadow root ; donnez une hauteur à son hôte.

## Utilisation

```html
<docx-editor id="editor" file-name="Report.docx" locale="de" theme="dark"></docx-editor>
<script type="module">
	import { registerDocxEditor } from 'docx-vanilla-viewer';
	registerDocxEditor();
	const editor = document.querySelector('#editor');
	editor.addEventListener('document-load', (event) => console.log(event.detail.fileName));
	editor.addEventListener('zoom-change', (event) => console.log(`${event.detail}%`));
	const bytes = await (await fetch('/report.docx')).arrayBuffer();
	await editor.load(bytes);
</script>
```

Attributs : `locale`, `read-only`, `file-name`, `review-author`, `review-display`, `theme`, `show-thumbnails` et `show-toolbar` (`DOCX_EDITOR_ATTRIBUTES`). Tout le reste est une propriété.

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

| Événement DOM          | Charge utile                                     | Quand                                                                                |
| ---------------------- | ------------------------------------------------ | ------------------------------------------------------------------------------------ |
| `document-change`      | `DocumentModel`                                  | Le document a été modifié.                                                           |
| `document-error`       | `Error`                                          | Un chargement, un enregistrement, une impression ou une modification a échoué.       |
| `document-warning`     | `string`                                         | Un avis non bloquant.                                                                |
| `document-load`        | `{ model, fileName, source }`                    | Un document est affiché et prêt (`source` : `file`, `cloud` ou `model`).             |
| `live-status`          | `{ state, connection, received }`                | Les modifications en direct ont commencé, ou leur état a changé.                     |
| `dirty-change`         | `boolean`                                        | Des modifications non enregistrées sont apparues ou ont été effacées.                |
| `page-change`          | `{ page, pageCount }`                            | La page ou le nombre de pages en mise en page Impression a changé.                   |
| `zoom-change`          | `number`                                         | Le zoom a changé, en pourcentage.                                                    |
| `mode-change`          | `{ mode, view }`                                 | Le mode d’édition ou l’affichage du document a changé.                               |
| `readonly-change`      | `(readOnly, { readOnly, locked, hostReadOnly })` | Modification / Affichage a changé ; reprenez `hostReadOnly`.                         |
| `selection-change`     | `DocxSelectionRange \| null`                     | La sélection dans le corps s’est déplacée.                                           |
| `field-select`         | `FieldSelection`                                 | La sélection est passée sur un autre champ du corps.                                 |
| `file-command`         | `CustomEvent<FileCommandDetail>`                 | Annulable : `preventDefault()` prend en charge une commande Fichier.                 |
| `ribbon-action`        | `RibbonAction`                                   | Un contrôle du ruban a été utilisé.                                                  |
| `ribbon-customize`     | `string[]`                                       | Les commandes affichées du ruban ont changé ; conservez les identifiants.            |
| `office-ribbon-add-in` | `{ tab, command }`                               | Une commande d’un onglet de l’hôte a été choisie.                                    |
| `collaboration-change` | `DocxCollaborationState`                         | Le partage a démarré, s’est arrêté, s’est reconnecté ou les participants ont changé. |

`readonly-change` transporte `{ readOnly, locked, hostReadOnly }` ; `file-command` est l’événement annulable lui-même. Lorsque vous reprenez `readOnly`, enregistrez `hostReadOnly`, afin qu’un rôle `viewer` dans une salle partagée ne devienne jamais votre propre réglage.

## Le handle impératif {#the-imperative-handle}

L’élément est son propre handle. Ses méthodes sont celles du handle (sauf `getSelection`, qui correspond à `getSelectionRange()` sur l’élément), auxquelles s’ajoutent le reste de l’[API de l’élément](/fr/api) : `saveBytes()`, `exportPdf()`, `reveal()`, `applyDocumentModel()`, `focusText()` et les méthodes de collaboration.

```ts
editor.goToPage(2);
editor.setMode('view');
console.log(editor.getZoom(), editor.getView(), editor.dirty);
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

Écoutez les événements ; chacun indique quel getter relire. La table d’événements de l’élément (`DocxEditorEventMap`) type `addEventListener` pour TypeScript. Pour obtenir un instantané unique qui suit tous ces événements, `createWordEditorState(element)` de `docx-vanilla-viewer` fonctionne sur un élément que vous avez créé vous-même : `current`, `subscribe(run)` et `dispose()`.

## Blocs de construction {#building-blocks}

`mountEditorSurface(host, options)` (de n’importe quel paquet) ne monte que la surface du document, sans le ruban ; les [blocs de construction](/fr/building-blocks#vanilla) en JavaScript natif s’appuient dessus.

Voir [Blocs de construction](/fr/building-blocks) pour chaque champ et le modèle `actions`.

## Nettoyage {#cleanup}

Retirer l’élément de la page libère ses vues, ses fenêtres contextuelles et les polices de l’hôte ; une salle qu’il a rejointe est quittée une fois qu’il reste absent au-delà de la tâche en cours (un déplacement entre parents conserve la salle). Appelez vous-même `stopCollaboration()` pour quitter immédiatement.

## Collaboration {#collaboration}

Définissez `collaboration` pour partager le document chargé dans une salle, et `null` pour la quitter ; `collaboration-change` signale l’état (`{ active, roomId, status, synced, people }`) et les blocs de construction le conservent dans `collaboration`. Un rôle `viewer` verrouille la modification (`getMode()` renvoie `view`). Voir [Collaboration](/fr/collaboration).

## Thèmes {#theming}

`theme` vaut `light`, `dark` ou `auto` (suit la portée `data-office-theme` la plus proche, puis le système). L’habillage lit les jetons partagés `--office-*`, si bien qu’un ancêtre `data-office-theme` thème l’éditeur avec le reste de la page ; `themeColors` applique par-dessus les remplacements `--dve-*` de Word. Le thème ne modifie jamais le document. Voir [Thèmes](/fr/theming).

## Collaboration, valeurs par défaut et assistant

L’élément `<docx-editor>` n’a aucun hook de framework. Pour la salle et l’assistant, utilisez les aides de `docx-vanilla-viewer` et suivez l’élément : `createWordCollaboration()` et `createWordAssistant(options?)`, chacun avec `follow(element)`. La propriété `collaboration` de l’élément partage le document comme décrit sur [Collaboration](/fr/collaboration).

```js
import { createWordAssistant } from 'docx-vanilla-viewer';
const assistant = createWordAssistant({ mode: 'review' });
assistant.follow(element); // l’élément <docx-editor>
```

Les règles, les modes et les limites figurent dans [Collaboration, valeurs par défaut et assistant](/fr/host-features).
