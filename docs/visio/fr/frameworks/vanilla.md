# JavaScript natif (Vanilla)

`visio-vanilla-viewer` vous donne le `<visio-viewer>` partagé sans framework : un objet contrôleur avec le handle, l'état, les événements, les setters et `destroy()`, et des fonctions de montage des blocs de construction qui renvoient chacune un destructeur.

## Installation {#install}

```bash
npm install visio-vanilla-viewer
```

## Utilisation {#usage}

```ts
import { createVisioViewer } from 'visio-vanilla-viewer';

const viewer = createVisioViewer(document.getElementById('diagram')!, {
	theme: 'auto',
	onReady: () => console.log('mounted'),
	onDirtyChange: (dirty) => (saveButton.disabled = !dirty),
	onModeChange: (mode) => console.log('now', mode),
	onError: console.error,
});
fileInput.addEventListener('change', () => {
	const file = fileInput.files?.[0];
	if (file) void viewer.load(file);
});
const stop = viewer.subscribe((state) => (pageLabel.textContent = `Page ${state.pageIndex + 1}`));
// Plus tard :
stop();
viewer.destroy(); // idempotent
```

L'élément hôte doit avoir une hauteur. Vous pouvez aussi utiliser directement l'élément (`<visio-viewer>`, enregistré par `registerVisioViewer()`), ou `mountViewer(host, options)`, la liaison de plus bas niveau que partagent les frameworks (`update()` et `destroy()` uniquement).

## Options {#options}

`createVisioViewer(host, options)` accepte chaque propriété ci-dessous, la table `events` et les emplacements de rappel nommés. `update(patch)` modifie l'une d'elles plus tard ; celles qui sont omises gardent leur valeur.

| Option          | Type                                | Ce qu'elle fait                                                                                                                                                                  |
| --------------- | ----------------------------------- | -------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `document`      | `VisioDocument \| null`             | Un dessin analysé à afficher, ou `null` pour le vider. Utilisez `load()` pour des octets, un `Blob` ou un `File`.                                                                |
| `pageIndex`     | `number`                            | La page à afficher, à partir de zéro.                                                                                                                                            |
| `zoom`          | `number`                            | Le zoom, où `1` vaut 100 % (10 % à 800 %).                                                                                                                                       |
| `showToolbar`   | `boolean`                           | Affiche ou masque le ruban.                                                                                                                                                      |
| `canEdit`       | `boolean`                           | Autorisation de modification. Le visualiseur est modifiable sauf si vous passez `false`.                                                                                         |
| `readOnly`      | `boolean`                           | `true` rend le dessin en lecture seule et l'emporte sur `canEdit` ; l'omettre ne lève que cette restriction.                                                                     |
| `locale`        | `string`                            | Langue de l'interface, par exemple `fr` ou `zh-CN`. Vide : suit Fichier > Options, `lang`, la page et le navigateur.                                                             |
| `theme`         | `'light' \| 'dark' \| 'auto'`       | Limite le thème Office à ce visualiseur ; `auto` (par défaut, aussi lorsque vous retirez la prop) suit la page. Voir [thèmes](/fr/theming#the-theme-and-themecolors-properties). |
| `themeColors`   | `VisioThemeColors \| null`          | Surcharges de couleurs `--vv-*`, par exemple `{ accent: '#0f6cbd' }` ; retirer la prop les supprime.                                                                             |
| `ribbonAddIns`  | `RibbonAddInTab[]`                  | Onglets que votre application ajoute après Aide, comme le fait un complément Office.                                                                                             |
| `collaboration` | `VisioCollaborationOptions \| null` | Partage le dessin ouvert dans une salle tant qu'elle est définie ; `null` le quitte.                                                                                             |
| `storage`       | `DocumentStorage \| null`           | Enregistrer, Ouvrir et récupération automatique gérés par l'hôte, au lieu des téléchargements et d'IndexedDB.                                                                    |
| `fileProviders` | `CloudFileProvider[]`               | Emplacements cloud pour Fichier > Ouvrir, comme OneDrive.                                                                                                                        |
| `customization` | `VisioCustomization \| null`        | Capacités, onglets du ruban masqués, pages de l'onglet Fichier de l'hôte et commandes du menu contextuel.                                                                        |
| `fonts`         | `HostFontsOption`                   | Fichiers de polices fournis par votre application : dessinés, imprimés et intégrés au PDF.                                                                                       |
| `limits`        | `Partial<VisioPackageLimits>`       | Limites de paquet pour les dessins ouverts ensuite ; retirer la prop restaure les valeurs par défaut.                                                                            |
| `events`        | `ViewerCallbacks`                   | La table de rappels d'événements, indexée par nom d'événement. Renvoyez `false` depuis `file-command` pour l'annuler.                                                            |

| Emplacement de rappel | Appelé avec                                                             |
| --------------------- | ----------------------------------------------------------------------- |
| `onReady`             | L'instance, une fois montée (avant que `createVisioViewer` ne renvoie). |
| `onLoad`              | Le `VisioDocument` chargé.                                              |
| `onError`             | Une `Error`.                                                            |
| `onDirtyChange`       | `true` ou `false`, une fois par transition.                             |
| `onModeChange`        | `'edit'` ou `'view'`.                                                   |
| `onPageChange`        | L'index de page.                                                        |
| `onZoomChange`        | Le zoom.                                                                |
| `onSelectionChange`   | Les formes sélectionnées.                                               |

## Événements {#events}

Chaque événement atteint la table `events`, l'emplacement ci-dessus et tout écouteur `on(name, listener)`, dans cet ordre. Renvoyez `false` depuis `events['file-command']` pour annuler une commande Fichier.

| Événement              | Charge utile                                                                                                                                              |
| ---------------------- | --------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `document-load`        | Le `VisioDocument` chargé.                                                                                                                                |
| `document-change`      | `{ document, dirty, kind }`, `kind` valant `edit`, `undo`, `redo`, `remote` ou `save`.                                                                    |
| `document-error`       | Une `Error`, son message dans la langue du visualiseur.                                                                                                   |
| `dirty-change`         | `true` quand des modifications non enregistrées apparaissent, `false` une fois enregistré (ou annulé jusqu'au point enregistré). Une fois par transition. |
| `mode-change`          | `'edit'` ou `'view'` : le dessin est devenu modifiable ou en lecture seule (autorisation, rôle `viewer`, fichier en lecture seule, ancien dessin).        |
| `page-change`          | Le nouvel index de page.                                                                                                                                  |
| `zoom-change`          | Le nouveau zoom, une fois par geste de zoom.                                                                                                              |
| `shape-select`         | La forme sélectionnée principale, ou `null`.                                                                                                              |
| `selection-change`     | Chaque forme sélectionnée, dans l'ordre.                                                                                                                  |
| `office-ribbon-add-in` | Une commande d'un de vos onglets `ribbonAddIns` a été choisie.                                                                                            |
| `collaboration-change` | Le partage a démarré, s'est arrêté, ou son état, sa synchronisation ou ses personnes ont changé.                                                          |
| `live-status`          | Ce que fait l'enregistrement automatique d'un dessin dont le stockage offre les modifications en direct.                                                  |
| `file-command`         | Nouveau, Ouvrir, Enregistrer ou Partager est sur le point de s'exécuter ; annulable par `events`.                                                         |

## Contrôleur {#controller}

L'instance possède chaque membre du handle, qui lève une erreur (ou rejette) une fois détruite :

| Membre                                         | Ce qu'il fait                                                                                                                                             |
| ---------------------------------------------- | --------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `element`                                      | L'élément `<visio-viewer>` (membres propres à l'élément, comme `googleFonts`, `collaborationState`, `reconnectCollaboration()` et `stopCollaboration()`). |
| `controller`                                   | Le contrôleur d'état : `state`, `subscribe(listener)`, `markClean()`, `commitTextEdit()`.                                                                 |
| `load(source, fileName?)`                      | Ouvre un `File`, un `Blob`, un `Uint8Array` ou un `ArrayBuffer`.                                                                                          |
| `createBlankDrawing(options?)`                 | Démarre un dessin vierge.                                                                                                                                 |
| `openCloudFile(file)`                          | Ouvre un fichier d'un `CloudFileProvider`, comme le fait Fichier > Ouvrir.                                                                                |
| `applyEdits(edits)`                            | Modifications validées par le cœur, en une seule étape d'annulation.                                                                                      |
| `replacePlainText(pageId, shapeId, text)`      | Remplace le texte brut d'une forme.                                                                                                                       |
| `selectShapes(shapes)`                         | Sélectionne des formes par leur identité limitée à la page.                                                                                               |
| `selectAll()`                                  | Sélectionne toutes les formes de la page.                                                                                                                 |
| `clearSelection()`                             | Vide la sélection.                                                                                                                                        |
| `duplicateSelection()`                         | Duplique la sélection.                                                                                                                                    |
| `copySelection()`                              | Copie la sélection (nécessite un geste de l'utilisateur).                                                                                                 |
| `cutSelection()`                               | Coupe la sélection (nécessite un geste de l'utilisateur).                                                                                                 |
| `pasteSelection()`                             | Colle des formes (nécessite un geste de l'utilisateur).                                                                                                   |
| `undo()`                                       | Annule une étape.                                                                                                                                         |
| `redo()`                                       | Rétablit une étape.                                                                                                                                       |
| `cancelEdit()`                                 | Annule une modification en cours.                                                                                                                         |
| `exportVsdx()`                                 | Renvoie `{ bytes, dirty, diagnostics }` ; ne modifie jamais `dirty`.                                                                                      |
| `saveDrawing()`                                | Comme `exportVsdx()`, écrit aussi les modifications de projet VBA en attente.                                                                             |
| `fit()`                                        | Ajuste la page à la fenêtre.                                                                                                                              |
| `setLayerVisibility(pageId, layerId, visible)` | Affiche ou masque un calque, dans cette seule vue.                                                                                                        |
| `resetLayerVisibility(pageId?)`                | Restaure la visibilité enregistrée des calques.                                                                                                           |
| `exportSvg(options?)`                          | SVG statique de la page courante.                                                                                                                         |
| `createPrintSnapshot(options?)`                | Pages figées, prêtes à imprimer.                                                                                                                          |

et ceux qui lui sont propres :

| Membre                                                               | Ce qu'il fait                                                                                            |
| -------------------------------------------------------------------- | -------------------------------------------------------------------------------------------------------- |
| `getState()`                                                         | L'état du contrôleur, `null` une fois détruit.                                                           |
| `subscribe(listener)`                                                | Appelle `listener` immédiatement puis à chaque changement d'état ; renvoie la fonction de désabonnement. |
| `on(event, listener)`                                                | Écoute un seul événement ; renvoie la fonction de désabonnement.                                         |
| `update(patch)`                                                      | Modifie des propriétés et des rappels ; les valeurs omises sont conservées.                              |
| `setTheme(theme, colors?)`                                           | Définit `theme` et, si fourni, `themeColors`.                                                            |
| `setLocale(locale)`, `setEditable(canEdit)`, `setReadOnly(readOnly)` | Raccourcis pour `update`.                                                                                |
| `destroyed`                                                          | Indique si `destroy()` a été exécuté.                                                                    |
| `destroy()`                                                          | Démonte le visualiseur et supprime chaque écouteur ; peut être appelé deux fois sans risque.             |

## Blocs de construction {#building-blocks}

`createViewerBuildingBlocks(options)` renvoie le contrôleur, `toolbarProps`, `state`, `loading`, `error`, `mode`, `update(options)`, `subscribe(listener)`, `markClean()`, `commitTextEdit()` et des fonctions de montage qui renvoient chacune leur destructeur : `mountCanvas(host)`, `mountToolbar(host, include?)`, `mountPageNavigation(select)`, `mountInspector(host)` et `mountShapes(host)`. `destroy()` détruit ce qui reste monté.

```ts
const blocks = createViewerBuildingBlocks({ content: bytes, canEdit: true, onDirtyChange });
const disposeCanvas = blocks.mountCanvas(canvasHost);
blocks.mountToolbar(toolbarHost, ['history', 'zoom']);
const paste = blocks.toolbarProps.actions.paste; // { available, reason?, needsHostUi }
```

`toolbarProps` transporte la liste des pages, le zoom, la sélection, la recherche, les `labels` localisés, les indicateurs `can...`, chaque rappel d'action et `actions`, la disponibilité de chaque action avec un code d'échec (`not-ready`, `read-only`, `no-selection` et ainsi de suite ; voir [disponibilité des actions](/fr/building-blocks#action-availability)). Les blocs sont en lecture seule tant que vous ne passez pas `canEdit: true`. `onDirtyChange` et `onModeChange` se déclenchent une fois par transition, et `markClean()` acquitte un enregistrement.

## Nettoyage {#cleanup}

Appelez `destroy()` sur le visualiseur et sur les blocs de construction lorsque l'hôte disparaît ; les deux sont idempotents. Le destructeur de chaque fonction de montage ne retire que son propre élément.

## Collaboration {#collaboration}

Définissez l'option `collaboration` (ou appelez `update({ collaboration })`) pour partager le dessin ouvert dans une salle ; `null` le quitte. L'état du partage arrive par l'événement `collaboration-change`, et l'`element` du handle dispose de `collaborationState`, `reconnectCollaboration()` et `stopCollaboration()`. Voir [collaboration](/fr/collaboration).

## Thèmes {#theming}

`theme` choisit le mode clair ou sombre pour ce seul visualiseur, et `themeColors` surcharge ses couleurs `--vv-*` ; aucune des deux ne recharge le dessin ni ne modifie ses couleurs. Sans elles, le visualiseur suit les jetons `--office-*` partagés de la page (et `data-office-theme` sur la racine du document). Voir [thèmes](/fr/theming).

## Collaboration, défauts et assistant

`visio-vanilla-viewer` exporte `createVisioCollaboration()` et `createVisioAssistant(options?)`. Chacune renvoie un contrôleur : `follow(target)` prend un résultat de `createVisioViewer` ou un élément `<visio-viewer>`, `subscribe` et `getSnapshot` lisent l'état, et `release` arrête le suivi. Il n'y a pas de fournisseur de valeurs par défaut ici : définissez `theme`, `themeColors` et `locale` sur chaque visualiseur. L'assistant ne fait aucune requête réseau et le paquet n'embarque aucun panneau de discussion.

```js
import { createVisioCollaboration, createVisioViewer } from 'visio-vanilla-viewer';

const viewer = createVisioViewer(document.querySelector('#diagram'));
const sharing = createVisioCollaboration();
sharing.follow(viewer);
sharing.subscribe(() => console.log(sharing.getSnapshot().status));
sharing.join({ roomId: 'plan' });
```

Lisez les règles et les limites dans [collaboration, défauts et assistant](/fr/host-features).

Voir aussi : le [contrat des liaisons](/fr/bindings), l'[API du visualiseur](/fr/api), les [blocs de construction](/fr/building-blocks). [Essayer la démo JavaScript natif](/demo/){target="_self"}.
