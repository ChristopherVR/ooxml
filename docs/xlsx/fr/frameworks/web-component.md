# Composant web

`<xlsx-editor>` est l’éditeur lui-même : chaque liaison de framework enveloppe cet unique élément. Utilisez-le
directement depuis du HTML simple ou depuis n’importe quel framework qui rend des éléments personnalisés.

## Installer et enregistrer {#install-and-register}

```sh
npm install xlsx-vanilla-viewer
```

```ts
import { defineXlsxEditor } from 'xlsx-vanilla-viewer';

defineXlsxEditor(); // enregistre <xlsx-editor> une seule fois ; sans DOM, ne fait rien
```

L’élément est aussi livré dans `ooxml-ui/xlsx`, que `xlsx-vanilla-viewer` réexporte.

## Utiliser l’élément {#use-the-element}

```html
<xlsx-editor id="sheet" locale="de" theme="auto" style="display:block;height:600px"></xlsx-editor>
```

```ts
const sheet = document.querySelector('xlsx-editor')!;
sheet.addEventListener('workbook-load', (event) => console.log(event.detail.sheetCount));
sheet.addEventListener('zoom-change', (event) => (label.textContent = `${event.detail.zoom}%`));
sheet.addEventListener('mode-change', (event) => console.log(event.detail.mode));
await sheet.load(bytes, 'Budget.xlsx');
sheet.zoom = 125;
sheet.mode = 'view';
```

## Attributs et propriétés {#attributes-and-properties}

Attributs : `locale`, `read-only`, `file-name`, `author-name`, `theme`, `show-toolbar`,
`show-formula-bar`. Chaque option des liaisons est une propriété du même nom (`workbook`,
`hiddenActions`, `themeColors`, `collaboration`, `storage`, `fileProviders`, `imageProvider`,
`googleFonts`, `fonts`, `limits`, `customization`, ...), ainsi que `zoom`, `mode`, `activeSheet`,
`dirty`, `loading` et `collaborationState`. L’[API de l’élément](/fr/api#attributes-and-properties) les liste
toutes.

## Événements {#events}

Tous les événements sont des `CustomEvent` qui remontent et sont `composed`.

| Événement              | `detail`                                        | Quand                                                                                                                                                                        |
| ---------------------- | ----------------------------------------------- | ---------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `workbook-load`        | `{ workbook, fileName, sheetCount }`            | Un fichier a fini de s’ouvrir (pas `newWorkbook()` ni un modèle).                                                                                                            |
| `workbook-change`      | `Workbook`                                      | Après une modification, un chargement ou un nouveau classeur.                                                                                                                |
| `workbook-error`       | `Error`                                         | Un chargement, une récupération, un enregistrement ou une commande a échoué.                                                                                                 |
| `workbook-warning`     | `string[]`                                      | Contenu que le chargeur a lu mais n’a pas pu modéliser.                                                                                                                      |
| `dirty-change`         | `boolean`                                       | Les modifications non enregistrées ont changé d’état.                                                                                                                        |
| `readonly-change`      | `boolean`, `{ readOnly, locked, hostReadOnly }` | Recopie `hostReadOnly`, jamais `readOnly`.                                                                                                                                   |
| `mode-change`          | `'edit' \| 'view'`, `{ mode, locked }`          | Le mode effectif a changé.                                                                                                                                                   |
| `zoom-change`          | pourcentage, `{ zoom, sheet }`                  | Le zoom de la feuille affichée a changé.                                                                                                                                     |
| `selection-change`     | `{ sheet, ref, active }`                        | Texte A1 de la sélection et de la cellule active.                                                                                                                            |
| `sheet-change`         | `{ index, name }`                               | La feuille active a changé.                                                                                                                                                  |
| `file-command`         | `CustomEvent<FileCommandDetail>`                | Annulable : `preventDefault()` prend la commande en charge.                                                                                                                  |
| `ribbon-action`        | `{ id }`                                        | Une commande s’est exécutée.                                                                                                                                                 |
| `ribbon-customize`     | `string[]`                                      | Personnaliser le ruban a modifié les commandes masquées.                                                                                                                     |
| `office-ribbon-add-in` | `{ tab, command }`                              | Une commande d’onglet de l’hôte a été choisie.                                                                                                                               |
| `collaboration-change` | `XlsxCollaborationState`                        | Le partage, la connexion ou les participants ont changé.                                                                                                                     |
| `live-status`          | `LiveStatus`                                    | Modifications en direct (Enregistrement automatique) : l’état a changé, par exemple enregistré, en cours d’enregistrement, en attente d’un fichier verrouillé ou en conflit. |
| `validation-error`     | `{ message, title?, ref, style? }`              | Une modification de cellule en cours n’a pas passé la validation.                                                                                                            |

## Méthodes {#methods}

`load`, `newWorkbook`, `save`, `saveBytes`, `download`, `markClean`, `openCloudFile`, `select`,
`getSelection`, `setActiveSheet`, `share`, `undo`, `redo`, `canUndo`, `canRedo`, `focusGrid`,
`commitEdit`, `calculateNow`, `startCollaboration`, `stopCollaboration`, `reconnectCollaboration`,
`getToolbarProps` et `subscribeEditorState`. Les `getZoom()` / `setZoom()` et
`getMode()` / `setMode()` des liaisons sont ici les propriétés `zoom` et `mode`, et `getActiveSheet()` est
`activeSheet`. Voir l’[API de l’élément](/fr/api#methods).

## État réactif {#reactive-state}

Écoutez les événements, ou appelez `subscribeEditorState(listener)`, qui se déclenche à chaque changement
d’état (sélection, mise en forme, historique, chargement) et renvoie la fonction de désabonnement ; lisez à l’intérieur
les propriétés (`dirty`, `readOnly`, `mode`, `zoom`, `activeSheet`, `loading`, `fileName`),
`getSelection()`, `canUndo()`, `canRedo()` et `getToolbarProps()`. Les paquets de framework lisent exactement
ces valeurs pour en faire un seul instantané (`createSpreadsheetEditorState` dans
`xlsx-vanilla-viewer`).

## Blocs de construction {#building-blocks}

Définissez `surfaceOnly = true` avant la connexion pour monter la seule grille, passez `surfaceActions` pour
les dialogues, et construisez vos contrôles à partir de `getToolbarProps()` (ses `enabled` et `availability` indiquent
ce qui peut s’exécuter maintenant). Voir [Blocs de construction](/fr/building-blocks).

## Nettoyage {#cleanup}

Retirer l’élément de la page ferme ses fenêtres contextuelles et ses pages de Fichier, met de côté les polices de l’hôte et
quitte une salle partagée ; le déplacer vers un autre parent dans la même tâche conserve la salle. Retirez vos
propres écouteurs d’événements comme d’habitude.

## Collaboration {#collaboration}

Définissez `collaboration` (ou appelez `startCollaboration(options)`) ; `collaboration-change` signale l’état,
et un rôle `viewer` déclenche `mode-change` avec `locked: true`. Voir [Collaboration](/fr/collaboration).

## Hooks, valeurs par défaut et assistant {#hooks-defaults-and-the-assistant}

L’élément `<xlsx-editor>` n’a pas de helpers propres. Sa propriété `collaboration`, ses méthodes `startCollaboration`, `stopCollaboration` et `reconnectCollaboration`, et sa méthode `share()` couvrent le partage. Pour le bouton Partager ou l’assistant d’un hôte, utilisez les contrôleurs vanilla `createExcelCollaboration()` et `createExcelAssistant()` depuis `xlsx-vanilla-viewer`, et désignez l’élément avec `follow(element)`. Les paquets de framework ont leurs propres hooks, décrits dans [Collaboration, valeurs par défaut et assistant](/fr/host-features).

## Thèmes {#theming}

L’attribut `theme` et la propriété `themeColors`, ainsi que les jetons `data-office-theme` et
`--office-*` hérités. Voir [Thèmes](/fr/theming).
