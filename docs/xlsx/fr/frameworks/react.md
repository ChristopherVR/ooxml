# React

`SpreadsheetEditor` est un composant `forwardRef` construit sur l’élément commun `<xlsx-editor>`. Il
se monte une seule fois, transmet les props de chaque rendu, renvoie les événements de l’élément
sous forme de props de rappel et expose la poignée impérative sur son `ref`.

## Installation {#install}

```sh
npm install @christophervr/xlsx-react-viewer
```

React 18 ou 19 est une dépendance de pair ; `ooxml-core` et `ooxml-ui` s’installent avec le paquet. Le
paquet réexporte aussi l’API du modèle de classeur (`createWorkbook`, `loadWorkbook`,
`saveWorkbook`, ...), si bien qu’une seule installation suffit.

## Utiliser le composant {#use-the-component}

```tsx
import { useRef, useState } from 'react';
import {
	createWorkbook,
	SpreadsheetEditor,
	type EditorHandle,
} from '@christophervr/xlsx-react-viewer';

export function Editor() {
	const [workbook, setWorkbook] = useState(() => createWorkbook());
	const [dirty, setDirty] = useState(false);
	const [zoom, setZoom] = useState(100);
	const editor = useRef<EditorHandle>(null);
	return (
		<>
			<button disabled={!dirty} onClick={() => void editor.current?.download('Budget.xlsx')}>
				Download
			</button>
			<button onClick={() => editor.current?.setZoom(zoom + 10)}>Zoom in ({zoom}%)</button>
			<SpreadsheetEditor
				ref={editor}
				workbook={workbook}
				onWorkbookChange={setWorkbook}
				onDirtyChange={setDirty}
				onZoomChange={setZoom}
				onLoad={({ fileName, sheetCount }) => console.log(fileName, sheetCount)}
				className="sheet"
			/>
		</>
	);
}
```

Donnez une hauteur au conteneur de l’éditeur. Passez `bytes` (avec `fileName`) ou `src` pour ouvrir
un fichier, ou un modèle `workbook`.

## Props {#props}

Chaque prop n’est transmise que lorsque sa valeur change, si bien qu’un nouveau rendu n’annule jamais
ce que l’utilisateur a modifié dans l’éditeur. `className` définit la classe de la `<div>` hôte.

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

Chaque rappel est lu au moment où l’événement se déclenche ; passer une nouvelle fonction à chaque rendu
ne coûte donc presque rien et ne relie jamais l’élément à nouveau.

| Prop de rappel          | Événement de l’élément | Arguments                                       | Quand                                                                                                                                                                        |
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

`onReady` correspond à l’attachement de l’élément ; `onLoad` signale qu’un fichier est prêt à être lu. Avec
un `readOnly` contrôlé, la valeur `detail.hostReadOnly` de `onReadOnlyChange` est stockée.

## Poignée {#handle}

`ref` reçoit un `EditorHandle`. Chaque membre lit l’éditeur courant, si bien qu’une seule poignée sert pendant
toute la vie du composant ; appeler une méthode avant le montage lève l’erreur `Editor is not mounted`.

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

```tsx
const editor = useRef<EditorHandle>(null);
const persist = async () => {
	const bytes = await editor.current!.saveBytes();
	await upload(bytes);
	editor.current!.markClean();
};
```

## État réactif {#reactive-state}

`useSpreadsheetEditorState(ref)` renvoie l’état de l’éditeur et redessine le composant lorsqu’il
change (il utilise `useSyncExternalStore`, il est donc sûr en rendu concurrent et en StrictMode) :

```tsx
import { useRef } from 'react';
import {
	SpreadsheetEditor,
	useSpreadsheetEditorState,
	type EditorHandle,
} from '@christophervr/xlsx-react-viewer';

export function Workbook({ bytes }: { bytes: Uint8Array }) {
	const editor = useRef<EditorHandle>(null);
	const state = useSpreadsheetEditorState(editor);
	return (
		<>
			<p>
				{state?.dirty ? 'Unsaved changes' : 'Saved'} - {state?.zoom ?? 100}% - {state?.selection}
			</p>
			<button disabled={!state?.canUndo} onClick={() => editor.current?.undo()}>
				Undo
			</button>
			<SpreadsheetEditor ref={editor} bytes={bytes} />
		</>
	);
}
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

`useViewerBuildingBlocks(options)` monte la seule grille, sans ruban, et renvoie
`canvasProps`, `toolbarProps` ainsi que les valeurs réactives `loading`, `error`, `mode`, `dirty`, `selection`,
`collaboration`, `editError` et `availability` (pourquoi chaque action ne peut pas s’exécuter maintenant). Les composants
facultatifs `Toolbar`, `FormulaBar` et `SheetTabs`, ainsi que vos propres contrôles, reçoivent `toolbarProps`.
Passez `handle` (un ref) pour obtenir le même `EditorHandle`. Voir [Blocs de construction](/fr/building-blocks).

```tsx
const { canvasProps, toolbarProps, availability } = useViewerBuildingBlocks({
	workbook,
	canEdit: true,
});
return (
	<>
		{toolbarProps && <Toolbar {...toolbarProps} />}
		<button disabled={!availability?.bold.available} title={availability?.bold.reason}>
			Bold
		</button>
		<SpreadsheetCanvas {...canvasProps} className="sheet" />
	</>
);
```

## Nettoyage {#cleanup}

Démonter le composant retire l’élément, ses écouteurs et toute récupération `src` en cours, et quitte une
salle partagée. Le double montage de StrictMode crée un seul éditeur.

## Collaboration {#collaboration}

Définissez la prop `collaboration` avec une salle (`roomId`, `serverUrl` ou `provider`, `user`) ; un nouvel objet
rejoint la salle et `null` la quitte. `onCollaborationChange` signale `{ active, roomId, status, synced, people }`.
Un rôle `viewer` rend l’éditeur en lecture seule : `onModeChange` signale `'view'` avec `locked: true`, et
le rappel de lecture seule laisse `hostReadOnly` inchangé afin qu’un parent contrôlé ne stocke jamais le verrou.
Le démontage quitte la salle. Voir [Collaboration](/fr/collaboration).

## Hooks, valeurs par défaut et assistant {#hooks-defaults-and-the-assistant}

Importez les hooks et le fournisseur depuis le paquet. `useExcelCollaboration(ref)` indique la salle et permet de la rejoindre ou de la quitter, `useExcelAssistant(ref, options)` met les outils du classeur à la disposition de votre propre modèle, et `OfficeDefaultsProvider` définit `theme`, `themeColors` et `locale` pour les éditeurs situés en dessous.

```tsx
import { useRef } from 'react';
import {
	OfficeDefaultsProvider,
	useExcelAssistant,
	useExcelCollaboration,
	type EditorHandle,
} from '@christophervr/xlsx-react-viewer';

const editor = useRef<EditorHandle>(null);
const sharing = useExcelCollaboration(editor); // sharing.active, sharing.join({ roomId: 'budget-2026' })
const assistant = useExcelAssistant(editor, { mode: 'review' }); // assistant.pending, assistant.approve(id)

<OfficeDefaultsProvider theme="dark">{/* éditeurs */}</OfficeDefaultsProvider>;
```

Les règles, les champs d’état et les limites figurent sur [Collaboration, valeurs par défaut et assistant](/fr/host-features).

## Thèmes {#theming}

`theme` (`'light'`, `'dark'` ou `'auto'`) et `themeColors` (surcharges de jetons, appliquées sous forme de
propriétés personnalisées `--xve-*`) sont des props ; l’éditeur hérite aussi du
`data-office-theme` et des jetons `--office-*` de l’hôte. Modifier l’un ou l’autre conserve le classeur ouvert, la
sélection et l’historique d’annulation. Voir [Thèmes](/fr/theming).

Consultez le [contrat complet des liaisons](/fr/bindings), l’[API de l’élément](/fr/api) ou [essayez la démo React](/demo/).
