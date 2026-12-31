---
title: Personnalisation de l'interface
description: Masquez, verrouillez, remappez ou remplacez n'importe quelle partie du chrome de la visionneuse depuis le code - onglets et boutons du ruban, pages, sections et paramètres de Fichier > Options, onglet Fichier, menus contextuels, raccourcis clavier, panneaux, fonctionnalités, boîtes de dialogue et capacités, ou remplacez la boîte de dialogue Paramètres, l'inspecteur, les panneaux et les pages Fichier par votre propre interface - avec un seul objet indépendant du framework qui fonctionne de la même façon dans React, Vue, Angular, Svelte et JS Vanilla.
---

# Personnalisation de l'interface {#ui-customization}

Définissez l'option `inspectorInitiallyOpen` de la visionneuse à `false` pour démarrer avec
l'inspecteur de propriétés fermé. La bascule du panneau et les lanceurs de groupes du ruban
peuvent toujours l'ouvrir. Omettez l'option pour conserver la valeur par défaut de la liaison
(bureau ou mobile) ; les modifications ultérieures de cette option initiale ne réinitialisent
pas l'état du panneau de l'utilisateur.

Masquez des cartes individuelles de l'inspecteur sans sélection avec la personnalisation partagée :

```ts
const customization: ViewerCustomization = {
	inspector: { hiddenCards: ['presentation', 'theme', 'themeOverride', 'slideSize'] },
};
```

Les identifiants de cartes sont `presentation`, `theme`, `themeOverride`, `slideSize`,
`slideTransition`, `notesHandout`, `document`, `tags`, `slide`, `slideBackground`
et `templateBackground`. Chaque identifiant masque cette carte partout où la liaison la
fournit. `updateCustomization({ inspector: { hiddenCards: [] } })` rétablit les cartes
en direct. La visibilité des cartes est limitée à chaque visionneuse, indépendamment de
l'ouverture et de la fermeture de l'inspecteur.

L'onglet Propriétés est un volet Format composé de sections réductibles choisies selon la
sélection (Police et Paragraphe pour une zone de texte, Remplissage et Contour pour une forme,
Image, Tableau, Graphique, Organiser, Taille et position, ...). Masquez des sections avec
`inspector.hiddenSections` et placez des sections en tête avec
`inspector.sectionOrder` ; la touche Tab suit cet ordre :

```ts
const customization: ViewerCustomization = {
	inspector: { hiddenSections: ['effects'], sectionOrder: ['sizePosition'] },
};
```

Les identifiants de sections sont `slide`, `font`, `paragraph`, `picture`, `table`, `chart`,
`smartArt`, `media`, `object`, `fill`, `outline`, `effects`, `arrange`,
`sizePosition`, `altText` et `action`. Les sections ouvertes sont mémorisées
par type de sélection pour la session seulement ; rien n'est stocké.

Chaque liaison affiche le même chrome de style PowerPoint : un ruban, un onglet Fichier,
une boîte de dialogue Fichier > Options (Paramètres), des menus contextuels, une carte du clavier,
un volet de diapositives, un inspecteur, une barre d'état et quelques boîtes de dialogue. La plupart
des intégrations n'ont pas besoin de tout cela. Une borne n'a besoin d'aucun chrome d'édition ;
un portail d'entreprise veut supprimer l'assistant IA et figer le nom d'auteur sur l'utilisateur
connecté ; un outil pédagogique veut un ruban de trois onglets.

Tout cela tient dans un seul objet, `ViewerCustomization`, que vous transmettez à la visionneuse
et que vous pouvez modifier à l'exécution :

```ts
import type { ViewerCustomization } from 'pptx-react-viewer'; // or vue / angular / svelte / vanilla

const customization: ViewerCustomization = {
	ribbon: {
		hiddenTabs: ['draw', 'record'],
		hiddenGroups: ['insert.media'],
		hiddenButtons: ['broadcast', 'home.font.changeCase'],
	},
	options: {
		hiddenPages: ['trust', 'addIns'],
		locked: { 'general.userName': 'Ada Lovelace' },
		defaults: { 'advanced.showGrid': true },
	},
	contextMenu: { hiddenElementCommands: ['save-as-picture'] },
	keyboard: { disabled: ['newSlide'], remap: { duplicate: 'Mod+Shift+D' } },
	hiddenPanels: ['notes'],
	disabledFeatures: ['ai'],
	hiddenDialogs: ['broadcast'],
	hiddenExportFormats: ['video', 'gif'],
	capabilities: { print: false },
	regions: { 'dialog.options': 'acme-settings' }, // your own Settings view
};
```

L'objet, ses types, ses catalogues d'identifiants et les méthodes d'aide sont identiques
dans les cinq liaisons. La logique vit une seule fois dans `ooxml-ui/pptx` (`src/ui/src/pptx/render/customization/`), de sorte qu'une
personnalisation qui fonctionne dans React fonctionne de la même façon dans Svelte.

[[toc]]

## Ce que vous pouvez configurer {#what-you-can-configure}

Tout ce qui suit est soit un champ de `customization` (ce guide), soit une prop du
composant de visionneuse (le guide propre à la liaison). Les champs de personnalisation :

| Vous voulez                                                                                                                                  | Champ                                                                                                           |
| -------------------------------------------------------------------------------------------------------------------------------------------- | --------------------------------------------------------------------------------------------------------------- |
| Masquer des onglets, groupes, contrôles du ruban et boutons de la barre d'outils                                                             | `ribbon.hiddenTabs`, `ribbon.hiddenGroups`, `ribbon.hiddenButtons`                                              |
| Ajouter vos propres onglets de ruban                                                                                                         | la prop `ribbonAddIns` ([ci-dessous](#host-ribbon-tabs-ribbonaddins))                                           |
| Masquer, verrouiller ou définir des valeurs par défaut pour les pages, sections et paramètres de Fichier > Options                           | `options.hiddenPages`, `options.hiddenSections`, `options.hiddenSettings`, `options.locked`, `options.defaults` |
| Supprimer entièrement Fichier > Options                                                                                                      | `hiddenDialogs: ['options']`                                                                                    |
| Remplacer Fichier > Options par votre propre vue Paramètres                                                                                  | `regions['dialog.options']`                                                                                     |
| Masquer des pages et des cartes de l'onglet Fichier                                                                                          | `backstage.hiddenPages`, `backstage.hiddenCards`                                                                |
| Ajouter vos propres pages à l'onglet Fichier                                                                                                 | `backstage.extraPages`                                                                                          |
| Remplacer une page de l'onglet Fichier                                                                                                       | `regions['backstage.<page>']`                                                                                   |
| Masquer ou ajouter des commandes de menu contextuel                                                                                          | `contextMenu.*`                                                                                                 |
| Désactiver ou remapper des raccourcis                                                                                                        | `keyboard.*`                                                                                                    |
| Masquer des panneaux (inspecteur, volet de diapositives, notes, barre d'état, barre de titre, Volet Sélection, Rechercher et remplacer, ...) | `hiddenPanels`                                                                                                  |
| Remplacer l'inspecteur, le volet de diapositives, les notes ou la barre d'état                                                               | `regions.inspector`, `regions.slidesPane`, `regions.notes`, `regions.statusBar`                                 |
| Masquer des cartes de l'inspecteur                                                                                                           | `inspector.hiddenCards`                                                                                         |
| Désactiver l'IA, la collaboration, les commentaires, le mode Présentation, Modifier les points                                               | `disabledFeatures`                                                                                              |
| Supprimer des boîtes de dialogue et chaque point d'entrée qui les ouvre                                                                      | `hiddenDialogs`                                                                                                 |
| Remplacer le corps de la boîte de dialogue Partager, Diffuser ou Imprimer                                                                    | `regions['dialog.share']`, `regions['dialog.broadcast']`, `regions['dialog.print']`                             |
| Supprimer des formats d'exportation                                                                                                          | `hiddenExportFormats`                                                                                           |
| Supprimer des outils de dessin                                                                                                               | `hiddenDrawingTools`                                                                                            |
| Rendre la présentation en lecture seule, ou interdire l'exportation, l'impression, le partage, la copie, la présentation ou les commentaires | `capabilities`                                                                                                  |

## Concepts {#concepts}

### Masquer, verrouiller, valeur par défaut {#hide-lock-default}

Vous pouvez faire trois choses différentes avec un paramètre de Fichier > Options,
et elles se combinent :

| Vous voulez                                                            | Utilisez                                                                   |
| ---------------------------------------------------------------------- | -------------------------------------------------------------------------- |
| L'utilisateur ne voit jamais le paramètre                              | `options.hiddenSettings: ['general.userInitials']`                         |
| Le paramètre a une valeur fixe que l'utilisateur ne peut pas modifier  | `options.locked: { 'general.userName': 'Ada' }` (affiché en lecture seule) |
| Les deux : une valeur fixe et aucun contrôle                           | placez l'identifiant dans `locked` **et** dans `hiddenSettings`            |
| Une valeur de départ différente que l'utilisateur peut encore modifier | `options.defaults: { 'advanced.showGrid': true }`                          |

- Une valeur **verrouillée** est imposée immédiatement dans le magasin d'options et toute
  écriture ultérieure est ignorée, quelle qu'en soit l'origine (la boîte de dialogue, une
  bascule du ruban qui écrit la même option, Réinitialiser). Le contrôle s'affiche
  désactivé avec l'infobulle « This setting is managed by your organization ».
  Les valeurs verrouillées ne sont jamais écrites dans les préférences enregistrées de l'utilisateur,
  si bien que lever le verrou rend à l'utilisateur sa propre valeur.
- Une **valeur par défaut** remplace la valeur par défaut intégrée pour les utilisateurs qui n'ont pas
  enregistré de choix personnel, et devient la valeur à laquelle Réinitialiser revient. Les valeurs par défaut de l'hôte ne sont pas non plus
  persistées : modifiez la valeur par défaut dans une version ultérieure et chaque utilisateur qui
  n'a jamais touché ce paramètre la suit, tandis que ceux qui ont conservé leur choix le gardent.

### Règles dérivées {#derived-rules}

Certains identifiants désactivent plus d'un point d'entrée, de sorte que vous n'avez pas à lister
chaque bouton qui ouvre une boîte de dialogue. Ces règles sont appliquées une seule fois, dans le
résolveur partagé :

- `hiddenDialogs: ['share']` supprime le bouton Partager, la page Fichier > Partager
  et la carte Partager. `['print']` supprime Fichier > Imprimer et la carte Imprimer ;
  `['export']` supprime le bouton Exporter et Fichier > Exporter ; `['options']`
  supprime Fichier > Options.
- `disabledFeatures: ['collaboration']` masque les boîtes de dialogue Partager et Diffuser
  (et donc tout ce qui précède pour elles).
- `disabledFeatures: ['ai']` supprime la bascule et le panneau IA, les entrées « Ask AI » /
  « Fix with AI » du menu contextuel et la page IA de Fichier > Options, même
  lorsque l'hôte transmet une configuration `ai`.
- `disabledFeatures: ['comments']` supprime l'entrée Ajouter un commentaire du menu contextuel
  et les groupes Commentaires des onglets Insertion et Révision.
- `disabledFeatures: ['presentMode']` supprime l'onglet de ruban Diaporama et les
  raccourcis F5 / Maj+F5 de démarrage du diaporama.
- `hiddenExportFormats` supprime des cartes individuelles de Fichier > Exporter ; masquer les six
  supprime aussi le bouton Exporter et la page.
- Masquer un panneau supprime les contrôles du ruban et les raccourcis qui l'ouvrent :
  `findReplace` emporte Accueil > Rechercher / Remplacer et Ctrl+F / Ctrl+H,
  `selectionPane` Affichage > Volet Sélection, `accessibilityPane` Révision > Vérifier
  l'accessibilité et Aide > Vérificateur d'accessibilité, `comparePane` Révision >
  Comparer, et `notes` les boutons Notes.
- Masquer une boîte de dialogue fait de même pour ses points d'entrée : `hyperlink` supprime
  Insertion > Lien, l'entrée de menu Lien et Ctrl+K ; `equation` Insertion > Équation ;
  `pasteSpecial` son raccourci ; `slideTemplates` l'entrée Modèles de diapositives d'Accueil > Nouvelle diapositive ;
  `passwordProtection` et `signatures` leurs cartes Fichier > Informations.
- `capabilities` se développe dans les listes ci-dessus (voir [Capacités](#capabilities)).
- Une section d'Options qui perd tous ses contrôles est supprimée ; une page d'Options qui
  perd toutes ses sections est supprimée. Les menus réparent leurs séparateurs lorsque la première
  entrée d'un groupe est masquée.

### Props et API impérative {#props-and-the-imperative-api}

Transmettez l'objet comme prop `customization` (entrée, option) pour le définir
dès le départ, et utilisez les aides impératives du descripteur du composant pour le modifier
pendant que la visionneuse s'exécute. Chaque modification réaffiche immédiatement le chrome concerné ;
rien n'a besoin d'être remonté.

- La **prop remplace** : lorsque vous donnez à la visionneuse un nouvel objet `customization`,
  il devient la personnalisation entière, en écartant les modifications faites par les méthodes d'aide
  depuis. Gardez l'objet stable (mémoïsez-le, ou conservez-le dans un état) sauf si vous
  voulez le remplacer.
- Les **aides fusionnent** : `hideRibbonTab('draw')` ajoute un identifiant à ce qui existe.
  `updateCustomization(patch)` fusionne sur un niveau de profondeur (chaque section fusionne champ
  par champ ; une liste que vous transmettez remplace cette liste).

### Rétrocompatibilité : `hiddenActions` et Personnaliser le ruban {#back-compat-hiddenactions-and-customize-ribbon}

L'ancienne prop `hiddenActions` continue de fonctionner. Elle est réunie avec
`ribbon.hiddenTabs` et `ribbon.hiddenButtons`, vous pouvez donc migrer à votre
rythme. Les choix de l'utilisateur dans Fichier > Options > Personnaliser le ruban sont réunis
en plus : un onglet n'est affiché que si ni l'hôte ni l'utilisateur ne l'a masqué.

### Groupes et contrôles du ruban {#ribbon-groups-and-controls}

Sous le niveau de l'onglet, chaque groupe du ruban et chaque contrôle d'un groupe possède
un identifiant stable issu d'un catalogue partagé : `<tab>.<group>` pour un groupe et
`<tab>.<group>.<control>` pour un contrôle, nommés d'après les libellés propres de PowerPoint
(`home.font`, `home.font.bold`, `insert.media.media`,
`view.show.ruler`). Les onglets contextuels qui apparaissent pour une sélection
(`shapeFormat`, `pictureFormat`, `tableDesign`, `tableLayout`, `chartDesign`,
`chartFormat`, `smartArtDesign`) sont adressés de la même façon, et leurs identifiants d'onglet sont acceptés
par `ribbon.hiddenTabs`.

```ts
const customization: ViewerCustomization = {
	ribbon: {
		hiddenGroups: ['home.editing', 'insert.media'],
		hiddenButtons: ['home.font.changeCase', 'home.paragraph.columns', 'mergeShapes'],
		hiddenTabs: ['chartDesign'],
	},
};
```

`ribbon.hiddenButtons` accepte les deux types d'identifiants : les anciens boutons de barre d'outils
de premier niveau (`share`, `zoom`, ...) et les contrôles de ruban catalogués.
`mergeShapes` / `home.arrange.mergeShapes` et `crop` / `home.arrange.crop`
désignent le même contrôle, donc l'une ou l'autre graphie le masque. L'une ou l'autre graphie de crop masque
aussi le second point d'entrée de rognage, `pictureFormat.size.crop` (Format de l'image >
Taille) ; nommer `pictureFormat.size` ou `pictureFormat.size.crop` ne masque que
celui-là.
Les listes complètes figurent dans la [référence](#ribbon-groups-ribbon-hiddengroups) ci-dessous.

Un onglet sans aucune commande restante se masque et revient avec sa première commande.
Diaporama reste toujours, car ses options n'ont pas d'id. Dans un onglet contextuel, masquez le
groupe Organiser par son propre id : ses commandes portent les ids d'Accueil. Un onglet
Enregistrer vide laisse le bouton Enregistrer à côté des onglets.

Le menu Présenter suit les mêmes réglages de groupe et de bouton que l'onglet Diaporama. Masquer `slideShow.setUp` retire Vérifier le minutage et Configurer le diaporama de ce menu. Masquer `slideShow.captions` ou seulement `slideShow.captions.subtitles` retire aussi la bascule des sous-titres du Mode Présentateur. Vous pouvez modifier ces réglages pendant un diaporama.

Les sous-titres en direct utilisent la reconnaissance vocale du navigateur qui, dans certains navigateurs, envoie le son du micro à un serveur de l'éditeur du navigateur. Masquer le bouton laisse actives la touche `J` et la case de Configurer le diaporama. Pour désactiver les sous-titres partout :

```ts
const customization = { captions: { enabled: false } };
```

Répéter avec le Coach mesure le son du micro sur l'appareil. Les mots ne sont reconnus que là où le navigateur le fait sur l'appareil ; avec `speech`, c'est votre propre service qui s'en charge. La boîte de dialogue avant la répétition nomme le service, qui ne reçoit le son que si la personne l'a coché :

```ts
const customization: ViewerCustomization = {
	coach: {
		speech: { name: 'Contoso Speech', languages: ['en', 'de'], listen: listenWithContoso },
		pace: { min: 110, max: 150 },
	},
};
```

`coach: { enabled: false }` retire la commande. `allowsDeviceSpeech: false` ne laisse que le son et `speech`. `allowsOnlineSpeech: true` propose aussi la reconnaissance en ligne du navigateur, qui envoie la voix à son éditeur ; la question est posée avant chaque répétition. `fillers` et `wording` complètent les listes de mots intégrées. Les types proviennent de `ooxml-core/speech`.

Les idées de conception sont créées sur l'appareil. Votre propre service peut en ajouter : c'est une fonction qui reçoit le texte et la position des objets de la diapositive et répond par des positions. Chaque réponse est vérifiée ; celle qui couperait, couvrirait ou perdrait du contenu est écartée. Le volet nomme le service et, tant qu'il est ouvert, le texte de la diapositive y est envoyé :

```ts
const customization: ViewerCustomization = {
	designer: { provider: { name: 'Contoso Design', suggest: askContoso } },
};
```

`hasOnlyProviderIdeas: true` écarte les idées intégrées, et `designer: { enabled: false }` retire la commande et le volet. Les types proviennent de `ooxml-core/pptx/designer`.

Chaque liaison balise son balisage de ruban avec `data-ribbon-group` et
`data-ribbon-control` et affiche une feuille de style que le modèle partagé génère
à partir de la personnalisation résolue, limitée à cette visionneuse
(`data-pptx-ribbon-scope`), de sorte qu'un groupe ou un contrôle masqué est retiré de la
mise en page et de l'arbre d'accessibilité de la même façon dans les cinq liaisons.
Les attributs constituent aussi un point d'accroche stable pour votre propre style ou vos tests.

### Onglets de ruban de l'hôte (`ribbonAddIns`) {#host-ribbon-tabs-ribbonaddins}

La personnalisation retire des éléments ; `ribbonAddIns` ajoute un onglet de votre cru après
Aide, comme le fait un complément Office. C'est une prop distincte dans chaque liaison
(`ribbonAddIns` dans React, Svelte et les options vanilla, `:ribbon-add-ins` dans
Vue, `[ribbonAddIns]` dans Angular ; l'instance vanilla possède aussi
`setRibbonAddIns(tabs)`), et elle accepte le même descripteur simple que les éditeurs Word, Excel
et Visio :

```tsx
const tabs = [
	{
		id: 'reports',
		label: 'Reports',
		groups: [
			{
				label: 'Export',
				commands: [
					{ id: 'export', label: 'Export', icon: 'save', run: () => exportReport() },
					{ id: 'options', label: 'Options', size: 'small' },
				],
			},
		],
	},
];

<PowerPointViewer content={bytes} ribbonAddIns={tabs} />;
```

Une commande choisie exécute son rappel `run` puis envoie un événement DOM
`office-ribbon-add-in` qui remonte (`detail: { tab, command }`) depuis l'intérieur de la
visionneuse, de sorte qu'un seul écouteur sur le conteneur de la visionneuse entend chaque commande de l'hôte.
Il n'existe pas de prop de rappel par liaison pour cela.

- Un onglet ne peut pas reprendre l'identifiant d'un onglet intégré ou contextuel ; un tel onglet est
  ignoré. `label` est votre propre texte et n'est pas traduit.
- Les commandes `size: 'small'` remplissent des colonnes de trois. Le ruban PowerPoint n'a pas
  de liste déroulante pour les commandes de l'hôte, donc une commande avec `items` est dessinée sous la forme de ses éléments,
  comme de petites commandes titrées du libellé du parent.
- Retransmettre un descripteur égal, comme le fait un framework à chaque rendu, conserve
  les contrôles de l'onglet et ne remplace que les rappels. Supprimer l'onglet affiché
  ramène le ruban à Accueil.
- Les onglets de l'hôte ne s'affichent que dans le ruban de bureau ; la barre d'outils du téléphone et sa feuille de menu
  ne les listent pas.
- `hiddenActions` et `ribbon.hiddenTabs` ne s'appliquent pas aux onglets de l'hôte : omettez
  un onglet de la liste pour le masquer.

## L'API impérative {#the-imperative-api}

Chaque liaison expose ces méthodes sur le descripteur de son composant (`ref` React, ref de
template Vue, instance de composant Angular, `bind:this` Svelte, instance Vanilla) :

| Méthode                                                                 | Effet                                                                                            |
| ----------------------------------------------------------------------- | ------------------------------------------------------------------------------------------------ |
| `getCustomization()`                                                    | Le `ViewerCustomization` actuel (un instantané ; ne le modifiez pas).                            |
| `setCustomization(c)`                                                   | Remplace la personnalisation entière.                                                            |
| `updateCustomization(patch)`                                            | Fusionne une personnalisation partielle.                                                         |
| `resetCustomization()`                                                  | Retour à l'interface d'origine.                                                                  |
| `hideRibbonTab(id)` / `showRibbonTab(id)`                               | Bascule un onglet du ruban (un identifiant d'onglet contextuel empêche cet onglet d'apparaître). |
| `hideRibbonGroup(id)` / `showRibbonGroup(id)`                           | Bascule un groupe à l'intérieur d'un onglet (`home.font`).                                       |
| `hideToolbarButton(id)` / `showToolbarButton(id)`                       | Bascule un bouton de barre d'outils, un groupe de contrôles ou un contrôle du ruban.             |
| `hideRibbonControl(id)` / `showRibbonControl(id)`                       | Bascule un contrôle du ruban (`home.font.bold`).                                                 |
| `hideOptionsPage(id)` / `showOptionsPage(id)`                           | Bascule une page de Fichier > Options.                                                           |
| `hideOptionsSection(id)` / `showOptionsSection(id)`                     | Bascule une section d'une page d'Options.                                                        |
| `hideSetting(id)` / `showSetting(id)`                                   | Bascule un paramètre.                                                                            |
| `lockSetting(id, value, hidden?)`                                       | Fige un paramètre à `value` ; `hidden: true` supprime aussi son contrôle.                        |
| `unlockSetting(id)`                                                     | Retire un verrou.                                                                                |
| `setSettingDefault(id, value)`                                          | Définit une valeur par défaut de l'hôte (`undefined` l'efface).                                  |
| `hideBackstagePage(id)` / `showBackstagePage(id)`                       | Bascule une page de l'onglet Fichier.                                                            |
| `hideBackstageCard(id)` / `showBackstageCard(id)`                       | Bascule une carte d'action de l'onglet Fichier.                                                  |
| `hideContextMenuCommand(id)` / `showContextMenuCommand(id)`             | Bascule une entrée du menu contextuel d'un élément.                                              |
| `hideCanvasContextMenuCommand(id)` / `showCanvasContextMenuCommand(id)` | Bascule une entrée du menu contextuel du canevas vide.                                           |
| `disableShortcut(id)` / `enableShortcut(id)`                            | Bascule un raccourci de l'éditeur.                                                               |
| `remapShortcut(id, chords)`                                             | Déplace une commande vers de nouveaux accords ; `undefined` rétablit l'accord intégré.           |
| `setPanelVisible(id, visible)`                                          | Affiche ou masque une région du chrome.                                                          |
| `setFeatureEnabled(id, enabled)`                                        | Active ou désactive un domaine fonctionnel.                                                      |
| `setDialogAvailable(id, available)`                                     | Autorise ou supprime une boîte de dialogue et ses points d'entrée.                               |
| `setCapability(id, allowed)`                                            | Bascule une capacité ; `undefined` la ramène à la valeur par défaut.                             |
| `setRegion(id, renderer)`                                               | Remplace une région par votre interface ; `undefined` rétablit l'interface intégrée.             |
| `addBackstagePage(page)` / `removeBackstagePage(id)`                    | Ajoute (ou remplace par identifiant) et supprime une page de l'onglet Fichier de l'hôte.         |

### Accords de raccourcis {#shortcut-chords}

Un accord s'écrit `Modifier+Modifier+Key` : les modificateurs sont `Mod` (Ctrl sous Windows et
Linux, Cmd sous macOS), `Ctrl`, `Meta`, `Alt` et `Shift` ; la touche est une valeur
`KeyboardEvent.key` telle que `D`, `Delete`, `ArrowLeft` ou `F2` (écrivez
`Plus` pour `+`). Les lettres sont comparées sans tenir compte de la casse. Une commande remappée cesse
de répondre à son accord intégré. Les accords remappés conservent toutes les gardes intégrées :
ils ne se déclenchent jamais dans une visionneuse en lecture seule, pendant un diaporama, pendant que l'utilisateur
saisit du texte dans une zone de texte, ni (pour les commandes de sélection) sans sélection.
`nudge` et `escape` peuvent être désactivés mais pas remappés.

## Utilisation par liaison {#per-binding-usage}

::: code-group

```tsx [React]
import { PowerPointViewer } from 'pptx-react-viewer';
import type { PowerPointViewerHandle, ViewerCustomization } from 'pptx-react-viewer';
import { useMemo, useRef } from 'react';

export function Deck({ bytes }: { bytes: Uint8Array }) {
	const viewer = useRef<PowerPointViewerHandle>(null);
	// Memoise: a new object each render would replace helper edits.
	const customization = useMemo<ViewerCustomization>(
		() => ({ ribbon: { hiddenTabs: ['draw'] }, disabledFeatures: ['ai'] }),
		[],
	);
	return (
		<>
			<button onClick={() => viewer.current?.hideRibbonTab('insert')}>Hide Insert</button>
			<PowerPointViewer ref={viewer} content={bytes} canEdit customization={customization} />
		</>
	);
}
```

```vue [Vue]
<script setup lang="ts">
import { PowerPointViewer } from 'pptx-vue-viewer';
import type { PowerPointViewerExpose, ViewerCustomization } from 'pptx-vue-viewer';
import { ref } from 'vue';

defineProps<{ bytes: Uint8Array }>();
const viewer = ref<PowerPointViewerExpose | null>(null);
const customization: ViewerCustomization = {
	ribbon: { hiddenTabs: ['draw'] },
	disabledFeatures: ['ai'],
};
</script>

<template>
	<button @click="viewer?.hideRibbonTab('insert')">Hide Insert</button>
	<PowerPointViewer ref="viewer" :content="bytes" can-edit :customization="customization" />
</template>
```

```ts [Angular]
import { Component, viewChild } from '@angular/core';
import { PowerPointViewerComponent } from 'pptx-angular-viewer';
import type { ViewerCustomization } from 'pptx-angular-viewer';

@Component({
	selector: 'app-deck',
	imports: [PowerPointViewerComponent],
	template: `
		<button (click)="viewer()?.hideRibbonTab('insert')">Hide Insert</button>
		<pptx-viewer #viewer [content]="bytes" [canEdit]="true" [customization]="customization" />
	`,
})
export class DeckComponent {
	bytes: Uint8Array | null = null;
	readonly viewer = viewChild<PowerPointViewerComponent>('viewer');
	readonly customization: ViewerCustomization = {
		ribbon: { hiddenTabs: ['draw'] },
		disabledFeatures: ['ai'],
	};
}
```

```svelte [Svelte]
<script lang="ts">
	import { PowerPointViewer } from 'pptx-svelte-viewer';
	import type { ViewerCustomization } from 'pptx-svelte-viewer';

	let { bytes }: { bytes: Uint8Array } = $props();
	let viewer: ReturnType<typeof PowerPointViewer> | undefined = $state();
	const customization: ViewerCustomization = {
		ribbon: { hiddenTabs: ['draw'] },
		disabledFeatures: ['ai'],
	};
</script>

<button onclick={() => viewer?.hideRibbonTab('insert')}>Hide Insert</button>
<PowerPointViewer bind:this={viewer} source={bytes} editable {customization} />
```

```ts [Vanilla]
import { createPptxViewer } from 'pptx-vanilla-viewer';
import type { ViewerCustomization } from 'pptx-vanilla-viewer';

const customization: ViewerCustomization = {
	ribbon: { hiddenTabs: ['draw'] },
	disabledFeatures: ['ai'],
};
const viewer = createPptxViewer(document.getElementById('deck')!, {
	source: bytes,
	editable: true,
	customization,
});

document.getElementById('hide-insert')!.addEventListener('click', () => {
	viewer.hideRibbonTab('insert');
});
```

:::

## Remplacer une région par votre propre interface {#replace-a-region-with-your-own-ui}

Masquer supprime une région ; remplacer conserve sa place dans la mise en page et vous la
confie. La visionneuse affiche un conteneur vide là où se trouverait l'interface intégrée
(la colonne de l'inspecteur, le corps de la boîte de dialogue Options, une page de l'onglet Fichier)
et vous le remplissez, dans n'importe quel framework ou aucun. Placez le moteur de rendu sous `regions` :

```ts
const customization: ViewerCustomization = {
	regions: {
		'dialog.options': 'acme-settings', // a custom element you registered
		inspector: (container, context) => {
			const view = new AcmeInspector(container, context.viewer);
			view.show(context.selectedElementIds);
			return {
				update: (next) => view.show(next.selectedElementIds),
				destroy: () => view.dispose(),
			};
		},
	},
};
```

### Régions {#regions}

| Région                                             | Ce que vous remplacez                                                               | Ce que la visionneuse conserve                                                                      |
| -------------------------------------------------- | ----------------------------------------------------------------------------------- | --------------------------------------------------------------------------------------------------- |
| `inspector`                                        | Le volet de l'inspecteur                                                            | Sa colonne, sa largeur, sa poignée de redimensionnement, son état ouvert/fermé et sa feuille mobile |
| `slidesPane`                                       | Le rail des miniatures de diapositives                                              | Sa largeur et son état réduit                                                                       |
| `notes`                                            | Le panneau des notes du présentateur                                                | Sa hauteur, sa poignée de redimensionnement et son état réduit                                      |
| `statusBar`                                        | La barre d'état                                                                     | Sa ligne sous le canevas                                                                            |
| `dialog.options`                                   | Le corps de Fichier > Options (la boîte de dialogue Paramètres)                     | Le cadre de la boîte de dialogue : fond, titre, bouton de fermeture, Échap                          |
| `dialog.share`, `dialog.broadcast`, `dialog.print` | Le corps de cette boîte de dialogue                                                 | Le cadre de la boîte de dialogue                                                                    |
| `backstage.<page>`                                 | Le corps d'une page de l'onglet Fichier (`backstage.info`, `backstage.export`, ...) | La navigation, le titre et le bouton de retour de l'onglet Fichier                                  |

La liste complète figure dans la [référence](#replaceable-regions-regions). Masquer l'emporte
sur remplacer : une région également masquée (par `hiddenPanels`,
`hiddenDialogs`, `backstage.hiddenPages` ou une capacité) n'est pas affichée
du tout.

### Formes de moteur de rendu {#renderer-forms}

Une région accepte l'une de trois formes. Utilisez celle qui convient à votre pile :

- **Une fonction de montage** `(container, context) => cleanup | handle | void`. Elle
  s'exécute une fois lorsque la région apparaît. Renvoyez une fonction de nettoyage, ou un descripteur
  `{ update?(context), destroy?() }` pour recevoir aussi les changements de contexte.
- **Une balise d'élément personnalisé**, sous forme de chaîne (`'acme-settings'`). La visionneuse crée
  l'élément, l'ajoute au conteneur et lui assigne sa propriété `context`,
  puis assigne de nouveau `context` à chaque changement de contexte. Enregistrez
  l'élément vous-même avant que la région n'apparaisse pour la première fois.
- **Une spécification d'élément personnalisé** `{ element: 'acme-settings', properties: { tenant } }`.
  Identique, avec `properties` assigné une fois avant que l'élément ne soit attaché. Une
  spécification égale transmise de nouveau (même balise, mêmes valeurs de propriétés) conserve l'élément.

La visionneuse remonte une région uniquement lorsque son moteur de rendu change : une fonction différente,
une balise différente ou des `properties` différentes. Définissez les fonctions de montage
une seule fois (en dehors d'une fonction de rendu, ou mémoïsées), comme vous le faites pour le reste de
l'objet `customization`.

Un moteur de rendu qui lève une exception est intercepté et consigné ; il ne fait jamais tomber la visionneuse.

### Quand une région est montée {#when-a-region-is-mounted}

Une région remplacée apparaît exactement là et quand l'élément intégré le ferait, et la
visionneuse conserve le comportement propre à l'emplacement :

- **Les règles de visibilité sont conservées.** Une présentation en lecture seule n'a pas d'inspecteur, donc elle
  n'a pas non plus d'inspecteur de l'hôte ; une région que l'élément intégré n'affiche que sur ordinateur, ou
  uniquement pendant l'édition, suit la même règle.
- **Réduire masque, cela ne démonte pas.** Des notes réduites ou un inspecteur fermé
  conservent votre moteur de rendu monté et masqué, de sorte que son état survit ; il est
  détruit lorsque la région cesse d'être remplacée, que son moteur de rendu change, ou que la
  visionneuse est détruite.
- **La taille reste gérée par la visionneuse.** L'inspecteur conserve sa largeur et sa poignée de
  redimensionnement, le panneau de notes sa hauteur, sa poignée de redimensionnement et sa bascule de réduction. Votre
  contenu remplit le conteneur (`width` et `height` valent 100 %).
- **Les mises en page de téléphone** remplacent le même contenu à l'intérieur des feuilles inférieures qui contiennent
  l'inspecteur, les notes et le rail de diapositives.
- **`close()` sur une boîte de dialogue** se comporte comme le bouton de fermeture (X) de la boîte de dialogue : il
  ferme la boîte de dialogue et conserve toutes les modifications faites via `setOption`.

Chaque conteneur porte un attribut `data-pptx-region="<id>"`, un point d'accroche stable pour
votre propre CSS et vos tests.

### Le contexte {#the-context}

Chaque moteur de rendu reçoit un `ViewerRegionContext` :

| Champ                            | Signification                                                                                                                                                                                    |
| -------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| `region`                         | L'identifiant de la région (`inspector`, `dialog.options`, `backstage.host.<id>`, ...)                                                                                                           |
| `viewer`                         | L'API impérative de la visionneuse, le même objet que le descripteur du composant : `getSlides()`, `getElementById()`, `updateElement()`, `goTo()`, `undo()`, les aides de personnalisation, ... |
| `mode`                           | `'edit'`, `'preview'`, `'present'` ou `'master'`                                                                                                                                                 |
| `canEdit`                        | `false` lorsque la présentation est en lecture seule (prop d'édition, `capabilities.edit` ou protection)                                                                                         |
| `activeSlideIndex`, `slideCount` | La diapositive active (indexée à partir de zéro) et le nombre de diapositives                                                                                                                    |
| `selectedElementIds`             | Les éléments sélectionnés sur la diapositive active (vide : rien n'est sélectionné)                                                                                                              |
| `locale`                         | La langue active de l'interface                                                                                                                                                                  |
| `close()`                        | Ferme la boîte de dialogue, quitte l'onglet Fichier ou ferme l'inspecteur ; sans effet pour la barre d'état, les notes et le volet des diapositives                                              |

`dialog.options` ajoute le modèle de Fichier > Options, de sorte qu'une vue Paramètres de l'hôte peut
lire et écrire les mêmes paramètres que la boîte de dialogue intégrée :

| Champ                  | Signification                                                                                                          |
| ---------------------- | ---------------------------------------------------------------------------------------------------------------------- |
| `options`              | Les `ViewerOptions` actuelles (verrous de l'hôte appliqués)                                                            |
| `setOption(id, value)` | Modifie un paramètre par son identifiant `<group>.<key>` (`advanced.showGrid`) ; les paramètres verrouillés l'ignorent |
| `resetOptions()`       | Retour aux valeurs par défaut de l'hôte, ou aux valeurs intégrées                                                      |

`close`, `setOption` et `resetOptions` sont stables : conserver un ancien contexte
et les appeler plus tard est sans danger.

Chaque liaison affiche Fichier > Options dans l'élément partagé `<pptx-ui-options-dialog>`.
Un corps remplacé y est inséré dans un emplacement (`slot="body"`), dans le DOM propre à la page
plutôt que dans l'arbre shadow de l'élément, de sorte que les styles de votre page l'atteignent. Votre
vue se dimensionne elle-même ; la boîte de dialogue la fait défiler lorsqu'elle est plus haute que la fenêtre.
Le bouton de fermeture et Échap conservent vos modifications `setOption`, comme dans la boîte de dialogue
intégrée.

### Monter un composant de framework {#mounting-a-framework-component}

La fonction de montage est indépendante du framework, de sorte qu'une région peut contenir un composant de
n'importe quel framework, y compris un autre que celui de la liaison de la visionneuse :

::: code-group

```tsx [React]
import type { ViewerRegionMount } from 'ooxml-ui/pptx';
import { createRoot } from 'react-dom/client';

const settings: ViewerRegionMount = (container, context) => {
	const root = createRoot(container);
	root.render(<AcmeSettings context={context} />);
	return {
		update: (next) => root.render(<AcmeSettings context={next} />),
		destroy: () => root.unmount(),
	};
};

<PowerPointViewer content={bytes} customization={{ regions: { 'dialog.options': settings } }} />;
```

```ts [Vue]
import type { ViewerRegionContext, ViewerRegionMount } from 'ooxml-ui/pptx';
import { createApp, shallowRef } from 'vue';

const settings: ViewerRegionMount = (container, context) => {
	const current = shallowRef<ViewerRegionContext>(context);
	const app = createApp(AcmeSettings, { context: current });
	app.mount(container);
	return { update: (next) => (current.value = next), destroy: () => app.unmount() };
};
```

```ts [Angular]
import { createComponent, type ApplicationRef, type EnvironmentInjector } from '@angular/core';
import type { ViewerRegionMount } from 'pptx-angular-viewer';

function settingsRegion(app: ApplicationRef, injector: EnvironmentInjector): ViewerRegionMount {
	return (container, context) => {
		const ref = createComponent(AcmeSettingsComponent, {
			environmentInjector: injector,
			hostElement: container.appendChild(document.createElement('acme-settings-host')),
		});
		ref.setInput('context', context);
		app.attachView(ref.hostView);
		return {
			update: (next) => ref.setInput('context', next),
			destroy: () => {
				app.detachView(ref.hostView);
				ref.destroy();
			},
		};
	};
}
```

```ts [Svelte]
import type { ViewerRegionMount } from 'ooxml-ui/pptx';
// settings-region.svelte.ts (runes need a .svelte.ts module)
import { mount, unmount } from 'svelte';

const settings: ViewerRegionMount = (container, context) => {
	const props = $state({ context });
	const component = mount(AcmeSettings, { target: container, props });
	return { update: (next) => (props.context = next), destroy: () => unmount(component) };
};
```

```ts [Vanilla]
import type { ViewerRegionMount, ViewerSettingsRegionContext } from 'ooxml-ui/pptx';

const settings: ViewerRegionMount = (container, context) => {
	// `dialog.options` receives the settings model on top of the base context.
	const { options, setOption } = context as ViewerSettingsRegionContext;
	const grid = document.createElement('label');
	const box = document.createElement('input');
	box.type = 'checkbox';
	box.checked = options.advanced.showGrid;
	box.addEventListener('change', () => setOption('advanced.showGrid', box.checked));
	grid.append(box, ' Show gridlines');
	container.append(grid);
};
```

:::

### Vos propres pages de l'onglet Fichier {#your-own-file-tab-pages}

`backstage.extraPages` ajoute des pages à l'onglet Fichier, après les pages intégrées de
leur groupe. Le corps de chaque page est une région (`backstage.host.<id>`) et accepte
les mêmes formes de moteur de rendu :

```ts
const customization: ViewerCustomization = {
	backstage: {
		extraPages: [
			{ id: 'policies', label: 'Policies', render: 'acme-policies' },
			{ id: 'about', label: 'About Acme', group: 'footer', render: mountAbout },
		],
	},
};
```

`label` est votre propre texte et n'est pas traduit. Les identifiants de pages doivent être uniques parmi
vos pages ; un identifiant répété est ignoré. `addBackstagePage(page)` et
`removeBackstagePage(id)` les modifient à l'exécution.

## Capacités {#capabilities}

`capabilities` indique ce que l'utilisateur peut faire, avec un interrupteur par capacité, et
supprime tous les chemins vers ce qui est désactivé : boutons, entrées de menu, raccourcis,
pages et cartes Fichier. Une clé omise (ou `true`) laisse les règles propres de la visionneuse
aux commandes.

```ts
const portal: ViewerCustomization = {
	capabilities: { edit: false, export: false, print: false, copy: false },
};
```

| Capacité  | `false` signifie                                                                                                          |
| --------- | ------------------------------------------------------------------------------------------------------------------------- |
| `edit`    | La présentation s'ouvre en lecture seule, quelle que soit la prop d'édition (`canEdit`, `editable`).                      |
| `export`  | Pas de page Fichier > Exporter, de bouton Exporter ni de cartes d'exportation.                                            |
| `print`   | Pas de boîte de dialogue Imprimer, de page Fichier > Imprimer ni de carte Imprimer.                                       |
| `share`   | Pas de boîtes de dialogue, boutons, pages ou cartes Partager ou Diffuser.                                                 |
| `copy`    | Pas de Copier, Couper ni Enregistrer comme image (menus, ruban, raccourcis) et pas de Copier comme image.                 |
| `present` | Pas d'onglet Diaporama ni de F5 / Maj+F5 (la fonctionnalité `presentMode`).                                               |
| `comment` | Pas d'entrée Ajouter un commentaire ni de groupes Commentaires dans Insertion et Révision (la fonctionnalité `comments`). |

Les capacités sont une politique d'interface, pas une protection du document. Un utilisateur disposant des
outils de développement du navigateur a toujours les octets que vous avez remis à la visionneuse ; si une présentation ne doit pas
être copiée ou exportée, ne l'envoyez pas au navigateur.

`setCapability(id, allowed)` en modifie une à l'exécution. Passez `undefined` pour la ramener à la valeur par défaut. Par exemple, `setCapability('edit', false)` ferme le menu ouvert d'une miniature de diapositive et masque le pied de page Ajouter une diapositive. Vous pouvez toujours utiliser les miniatures pour naviguer dans le document.

## Recettes {#recipes}

### Borne : une visionneuse sans chrome d'édition {#kiosk-a-viewer-with-no-editing-chrome}

La lecture seule masque déjà les commandes d'édition ; ceci supprime aussi tout ce dans quoi un
visiteur de borne pourrait s'égarer.

```ts
const kiosk: ViewerCustomization = {
	ribbon: {
		hiddenTabs: [
			'file',
			'home',
			'insert',
			'draw',
			'design',
			'transitions',
			'animations',
			'record',
			'review',
			'view',
			'help',
		],
		hiddenButtons: ['share', 'broadcast', 'export', 'undo', 'redo', 'record'],
	},
	hiddenPanels: ['inspector', 'notes', 'quickAccessToolbar'],
	disabledFeatures: ['ai', 'collaboration', 'comments'],
	hiddenDialogs: ['options', 'print', 'export'],
	contextMenu: { disableElementMenu: true, disableCanvasMenu: true },
	keyboard: { disableAll: true },
};
```

Laissez `slideShow` (ainsi que les boutons `navigation` et `fullscreen`) visible afin que
les visiteurs puissent toujours présenter.

### Masquer les pages de Paramètres dont les utilisateurs n'ont pas besoin {#hide-the-settings-pages-users-do-not-need}

```ts
const settings: ViewerCustomization = {
	options: {
		hiddenPages: ['proofing', 'addIns', 'trust', 'quickAccess', 'ribbon'],
		hiddenSections: ['general.startup', 'save.cache', 'advanced.print'],
		hiddenSettings: ['advanced.disableHardwareAcceleration'],
	},
};
```

Pour supprimer entièrement Fichier > Options, utilisez `hiddenDialogs: ['options']`.

### Figer l'identité de l'utilisateur, la langue et le thème {#pin-the-user-identity-locale-and-theme}

Le nom d'auteur provient de l'utilisateur connecté et ne doit pas être modifié :

```ts
viewer.lockSetting('general.userName', currentUser.displayName);
viewer.lockSetting('general.userInitials', currentUser.initials, true); // locked and hidden
```

La langue et le thème sont des props de l'hôte plutôt que des paramètres d'Options. Figez-les avec
les props de langue et de thème de votre liaison (`defaultLocale` / `locale`,
`theme` / `defaultThemeKey`, voir les guides [Localisation](/fr/guide/localization) et
[Thèmes](/fr/guide/theming)), puis supprimez les sélecteurs :

```ts
const pinned: ViewerCustomization = {
	options: {
		hiddenPages: ['language'], // the display-language picker
		hiddenSections: ['general.appearance'], // the viewer theme picker
	},
};
```

### Supprimer l'IA et la collaboration {#remove-ai-and-collaboration}

```ts
const noCloud: ViewerCustomization = { disabledFeatures: ['ai', 'collaboration'] };
```

Avec `ai` désactivé, l'assistant reste éteint même si une configuration `ai` est transmise,
ce qui permet de livrer une même version à des locataires avec et sans le module complémentaire :

```ts
viewer.setFeatureEnabled('ai', tenant.hasAiAddOn);
```

### Réduire le ruban à un ensemble minimal {#trim-the-ribbon-to-a-minimal-set}

```ts
import { RIBBON_TAB_IDS } from 'pptx-react-viewer';

const keep = new Set(['file', 'home', 'insert']);
const minimal: ViewerCustomization = {
	ribbon: {
		hiddenTabs: RIBBON_TAB_IDS.filter((id) => !keep.has(id)),
		hiddenButtons: ['broadcast', 'record'],
	},
};
```

### Raccourcis d'entreprise {#company-shortcuts}

```ts
const keys: ViewerCustomization = {
	keyboard: {
		disabled: ['newSlide', 'toggleShortcuts'],
		remap: { duplicate: 'Mod+Shift+D', group: ['Mod+G', 'Alt+G'] },
	},
};
```

### Votre propre vue Paramètres {#your-own-settings-view}

Conservez le cadre de la boîte de dialogue Options de la visionneuse mais affichez vos propres paramètres, en lisant et
écrivant le même modèle :

```ts
customElements.define(
	'acme-settings',
	class extends HTMLElement {
		set context(context: ViewerSettingsRegionContext) {
			this.textContent = '';
			const grid = document.createElement('input');
			grid.type = 'checkbox';
			grid.checked = context.options.advanced.showGrid;
			grid.onchange = () => context.setOption('advanced.showGrid', grid.checked);
			const done = document.createElement('button');
			done.textContent = 'Done';
			done.onclick = () => context.close();
			this.append(grid, done);
		}
	},
);

const customization: ViewerCustomization = { regions: { 'dialog.options': 'acme-settings' } };
```

Pour envoyer plutôt les utilisateurs vers la page de paramètres propre à votre application, masquez la
boîte de dialogue (`hiddenDialogs: ['options']`) et ajoutez une page de l'onglet Fichier ou une commande
de complément de ruban qui y mène.

### Un portail en lecture seule {#a-read-only-portal}

```ts
const portal: ViewerCustomization = {
	capabilities: { edit: false, export: false, print: false, share: false, copy: false },
	disabledFeatures: ['ai'],
	hiddenPanels: ['inspector'],
};
```

### Construire votre propre écran d'administration {#build-your-own-admin-screen}

Chaque liste d'identifiants est exportée sous forme de tableau d'exécution, à côté des types :
`RIBBON_TAB_IDS`, `TOOLBAR_BUTTON_IDS`, `OPTIONS_PAGE_IDS`,
`OPTIONS_SECTION_IDS`, `OPTIONS_SETTING_IDS`, `BACKSTAGE_PAGE_IDS`,
`BACKSTAGE_CARD_IDS`, `ELEMENT_CONTEXT_MENU_COMMAND_IDS`,
`CANVAS_CONTEXT_MENU_COMMAND_IDS`, `EDITOR_SHORTCUT_ACTION_IDS`,
`VIEWER_PANEL_IDS`, `VIEWER_FEATURE_IDS`, `VIEWER_DIALOG_IDS`,
`VIEWER_EXPORT_FORMAT_IDS`. `VIEWER_CAPABILITY_IDS` et `VIEWER_REGION_IDS` sont exportés depuis `ooxml-ui/pptx`. Affichez des cases à cocher à partir d'eux, stockez l'objet
obtenu par locataire, puis renvoyez-le via `setCustomization`.

## Ce qui n'est pas encore personnalisable {#what-is-not-customisable-yet}

- **Les contrôles à l'intérieur d'un menu déroulant ou d'une galerie** (une seule entrée de la
  bibliothèque Puces, une vignette de Styles de formes) ne sont pas adressables ; masquez
  plutôt le contrôle qui ouvre le menu.
- **Les cartes de touches du diaporama, du trieur de diapositives et du mode Présentateur.** `keyboard` couvre
  la carte de touches de l'éditeur. La seule touche de diaporama qu'il affecte est F5 / Maj+F5, via la
  fonctionnalité `presentMode`.
- **La référence des raccourcis clavier** (la superposition `?` et Options > Personnaliser le
  ruban > Raccourcis clavier) liste les accords intégrés, pas vos remappages. Masquez-la
  avec `keyboard.disabled: ['toggleShortcuts']` et
  `options.hiddenSections: ['ribbon.shortcutReference']` si cela importe.
- **Les sections de l'inspecteur** et le menu contextuel propre au rail de diapositives ne sont pas
  adressables individuellement ; masquez toute la région avec `hiddenPanels`, ou
  remplacez tout l'inspecteur avec `regions.inspector`.
- **Les régions remplaçables** sont celles listées sous
  [Régions](#regions). Le ruban, la barre de titre, la bande Accès rapide et les autres
  boîtes de dialogue peuvent être masqués mais pas remplacés ; ajoutez plutôt votre propre onglet de ruban avec
  `ribbonAddIns`.
- **Les emplacements natifs des frameworks** (props de rendu React, slots Vue, templates Angular,
  snippets Svelte) ne sont pas proposés ; chaque liaison accepte la même fonction de montage
  ou le même élément personnalisé, qui peut afficher un composant de n'importe quel framework
  (voir [Monter un composant de framework](#mounting-a-framework-component)).
- **Les mises en page mobiles** respectent la personnalisation du ruban, des menus, des boîtes de dialogue et des fonctionnalités,
  mais les feuilles inférieures mobiles n'ont pas d'identifiants de panneaux propres, et certains
  boutons de la barre inférieure mobile (Diapositives, Notes, Format) restent visibles lorsque leur
  panneau est masqué (les toucher ne fait rien).
- **Les commandes d'accès rapide qu'un utilisateur a ajoutées** (par exemple Imprimer) restent dans la bande
  lorsque leur boîte de dialogue est supprimée ; elles sont inertes plutôt que masquées.
- **`presentMode`** supprime l'onglet Diaporama et F5 / Maj+F5, mais pas toutes les
  fonctions secondaires de « présentation » (par exemple l'option Présenter d'un sélecteur
  de vue dans certaines liaisons).
- **Vanilla** n'a pas de `update(options)`, de sorte que son option `customization` n'est que la
  valeur initiale ; modifiez-la à l'exécution avec `setCustomization` et les
  autres aides. Une modification reconstruit le chrome (comme `setLocale`), ce
  qui ramène le ruban à son premier onglet.
- **La composition headless `useViewerBuildingBlocks` de React** n'accepte pas de
  `customization` ; utilisez le composant `PowerPointViewer`.

## Référence {#reference}

Générée à partir des catalogues d'identifiants partagés (`bun run docs:customization`) ; un
test unitaire échoue si un identifiant manque ici.

Le menu Organiser d'Accueil a été déplacé dans Dessin. Les paramètres existants `hiddenGroups: ['home.arrange']`
masquent toujours le menu et ses commandes. Utilisez `home.drawing.arrange` pour ne masquer que le déclencheur du menu.
Utilisez `home.arrange.align-left` et les autres identifiants de lignes d'alignement et de répartition ci-dessous pour masquer
des lignes individuelles. L'ancien identifiant `home.arrange.align` masque les huit lignes dans Dessin et le
contrôle d'alignement dans les onglets contextuels. Utilisez `shapeFormat.arrange` ou `pictureFormat.arrange` pour
masquer un groupe contextuel.
Dupliquer et Supprimer sont disponibles depuis le menu contextuel et leurs raccourcis clavier.
Reproduire la mise en forme utilise `home.clipboard.formatPainter`. Format SmartArt conserve
`smartArtFormat.arrange.align` pour son menu Aligner et ses identifiants de contrôles Organiser existants.

<!-- customization-reference:start -->

### Onglets du ruban (`ribbon.hiddenTabs`) {#ribbon-tabs-ribbon-hiddentabs}

| Id               | Onglet                 |
| ---------------- | ---------------------- |
| `file`           | Fichier                |
| `home`           | Accueil                |
| `insert`         | Insertion              |
| `draw`           | Dessin                 |
| `design`         | Création               |
| `transitions`    | Transitions            |
| `animations`     | Animations             |
| `slideShow`      | Diaporama              |
| `record`         | Enregistrement         |
| `review`         | Révision               |
| `view`           | Affichage              |
| `help`           | Aide                   |
| `shapeFormat`    | Format de la forme     |
| `pictureFormat`  | Format de l'image      |
| `tableDesign`    | Création de tableau    |
| `tableLayout`    | Disposition du tableau |
| `chartDesign`    | Création de graphique  |
| `chartFormat`    | Format du graphique    |
| `smartArtDesign` | Création SmartArt      |
| `videoFormat`    | Format de la vidéo     |
| `audioFormat`    | Format audio           |
| `playback`       | Lecture                |
| `smartArtFormat` | Format SmartArt        |

### Groupes du ruban (`ribbon.hiddenGroups`) {#ribbon-groups-ribbon-hiddengroups}

| Id                                  | Groupe                             |
| ----------------------------------- | ---------------------------------- |
| `home.clipboard`                    | Presse-papiers                     |
| `home.slides`                       | Diapositives                       |
| `home.font`                         | Police                             |
| `home.paragraph`                    | Paragraphe                         |
| `home.drawing`                      | Dessin                             |
| `home.arrange`                      | Organiser (alias de groupe hérité) |
| `home.editing`                      | Édition                            |
| `home.addIns`                       | Compléments                        |
| `insert.slides`                     | Diapositives                       |
| `insert.tables`                     | Tableaux                           |
| `insert.images`                     | Images                             |
| `insert.camera`                     | Caméra                             |
| `insert.illustrations`              | Illustrations                      |
| `insert.forms`                      | Formulaires                        |
| `insert.addIns`                     | Compléments                        |
| `insert.links`                      | Liens                              |
| `insert.comments`                   | Commentaires                       |
| `insert.text`                       | Texte                              |
| `insert.symbols`                    | Symboles                           |
| `insert.media`                      | Média                              |
| `draw.tools`                        | Outils de dessin                   |
| `draw.selection`                    | Sélectionner                       |
| `draw.pens`                         | Préréglages de stylo               |
| `draw.convert`                      | Convertir                          |
| `draw.guides`                       | Repères                            |
| `draw.replay`                       | Relecture de l'encre               |
| `design.themes`                     | Thèmes                             |
| `design.variants`                   | Variantes                          |
| `design.customize`                  | Personnaliser                      |
| `design.designer`                   | Concepteur                         |
| `transitions.preview`               | Aperçu                             |
| `transitions.transitionToThisSlide` | Transition vers cette diapositive  |
| `transitions.timing`                | Minutage                           |
| `animations.preview`                | Aperçu                             |
| `animations.animation`              | Animation                          |
| `animations.motionPath`             | Trajectoires                       |
| `animations.advancedAnimation`      | Animation avancée                  |
| `animations.timing`                 | Minutage                           |
| `slideShow.startSlideShow`          | Démarrer le diaporama              |
| `slideShow.present`                 | Présenter                          |
| `slideShow.setUp`                   | Configurer                         |
| `slideShow.captions`                | Légendes et sous-titres            |
| `record.camera`                     | Caméra                             |
| `record.record`                     | Enregistrement                     |
| `record.manage`                     | Gérer                              |
| `record.help`                       | Aide                               |
| `review.proofing`                   | Vérification                       |
| `review.accessibility`              | Accessibilité                      |
| `review.language`                   | Langue                             |
| `review.comments`                   | Commentaires                       |
| `review.compare`                    | Comparer                           |
| `review.protect`                    | Protéger                           |
| `review.ink`                        | Encre                              |
| `view.presentationViews`            | Modes de présentation              |
| `view.masterViews`                  | Modes Masque                       |
| `view.show`                         | Afficher                           |
| `view.colorGrayscale`               | Couleur/Niveaux de gris            |
| `view.zoom`                         | Zoom                               |
| `view.window`                       | Fenêtre                            |
| `help.help`                         | Aide                               |
| `shapeFormat.shapeStyles`           | Styles de formes                   |
| `shapeFormat.wordArtStyles`         | Styles WordArt                     |
| `shapeFormat.arrange`               | Organiser                          |
| `pictureFormat.adjust`              | Ajuster                            |
| `pictureFormat.pictureStyles`       | Styles d'image                     |
| `pictureFormat.size`                | Taille                             |
| `pictureFormat.accessibility`       | Texte de remplacement              |
| `pictureFormat.arrange`             | Organiser                          |
| `tableDesign.tableStyles`           | Styles de tableau                  |
| `tableDesign.drawBorders`           | Traçage des bordures               |
| `tableLayout.table`                 | Tableau                            |
| `tableLayout.rowsColumns`           | Lignes et colonnes                 |
| `tableLayout.merge`                 | Fusionner                          |
| `tableLayout.cellSize`              | Taille de cellule                  |
| `tableLayout.alignment`             | Alignement                         |
| `tableLayout.tableSize`             | Taille du tableau                  |
| `tableLayout.arrange`               | Organiser                          |
| `chartDesign.chartLayouts`          | Dispositions du graphique          |
| `chartDesign.chartStyles`           | Styles de graphique                |
| `chartDesign.data`                  | Données                            |
| `chartDesign.type`                  | Type                               |
| `chartFormat.currentSelection`      | Sélection active                   |
| `smartArtDesign.createGraphic`      | Créer un graphique                 |
| `smartArtDesign.layouts`            | Dispositions                       |
| `smartArtDesign.smartArtStyles`     | Styles SmartArt                    |
| `smartArtDesign.reset`              | Réinitialiser                      |
| `videoFormat.poster`                | Image d'affiche                    |
| `videoFormat.adjust`                | Ajuster                            |
| `videoFormat.pictureStyles`         | Styles de vidéo                    |
| `videoFormat.arrange`               | Organiser                          |
| `videoFormat.size`                  | Taille                             |
| `audioFormat.adjust`                | Ajuster                            |
| `audioFormat.pictureStyles`         | Styles d'image                     |
| `audioFormat.arrange`               | Organiser                          |
| `audioFormat.size`                  | Taille                             |
| `playback.bookmarks`                | Signets                            |
| `playback.editing`                  | Édition                            |
| `playback.options`                  | Lecture                            |
| `smartArtFormat.shapes`             | Formes                             |
| `smartArtFormat.shapeStyles`        | Styles de formes                   |
| `smartArtFormat.wordArtStyles`      | Styles WordArt                     |
| `smartArtFormat.arrange`            | Organiser                          |
| `smartArtFormat.size`               | Taille                             |

### Contrôles du ruban (`ribbon.hiddenButtons`) {#ribbon-controls-ribbon-hiddenbuttons}

| Id                                                | Contrôle                                                                                   |
| ------------------------------------------------- | ------------------------------------------------------------------------------------------ |
| `home.clipboard.paste`                            | Coller                                                                                     |
| `home.clipboard.cut`                              | Couper                                                                                     |
| `home.clipboard.copy`                             | Copier                                                                                     |
| `home.clipboard.formatPainter`                    | Reproduire la mise en forme                                                                |
| `home.slides.newSlide`                            | Nouvelle diapositive                                                                       |
| `home.slides.layout`                              | Disposition                                                                                |
| `home.slides.reset`                               | Réinitialiser                                                                              |
| `home.slides.section`                             | Section                                                                                    |
| `home.slides.slideTemplates`                      | Modèles de diapositives (entrée du menu Nouvelle diapositive)                              |
| `home.font.fontFamily`                            | Police                                                                                     |
| `home.font.fontSize`                              | Taille de police                                                                           |
| `home.font.increaseFontSize`                      | Augmenter la taille de police                                                              |
| `home.font.decreaseFontSize`                      | Réduire la taille de police                                                                |
| `home.font.clearFormatting`                       | Effacer toute la mise en forme                                                             |
| `home.font.bold`                                  | Gras                                                                                       |
| `home.font.italic`                                | Italique                                                                                   |
| `home.font.underline`                             | Souligné                                                                                   |
| `home.font.strikethrough`                         | Barré                                                                                      |
| `home.font.shadow`                                | Ombre du texte                                                                             |
| `home.font.characterSpacing`                      | Espacement des caractères                                                                  |
| `home.font.changeCase`                            | Modifier la casse                                                                          |
| `home.font.fontColor`                             | Couleur de police                                                                          |
| `home.font.highlightColor`                        | Couleur de surbrillance du texte                                                           |
| `home.font.superscript`                           | Exposant                                                                                   |
| `home.font.subscript`                             | Indice                                                                                     |
| `home.paragraph.bullets`                          | Puces (bascule et galerie)                                                                 |
| `home.paragraph.numbering`                        | Numérotation (bascule et galerie)                                                          |
| `home.paragraph.decreaseIndent`                   | Diminuer le niveau de liste                                                                |
| `home.paragraph.increaseIndent`                   | Augmenter le niveau de liste                                                               |
| `home.paragraph.lineSpacing`                      | Interligne                                                                                 |
| `home.paragraph.alignLeft`                        | Aligner à gauche                                                                           |
| `home.paragraph.alignCenter`                      | Centrer                                                                                    |
| `home.paragraph.alignRight`                       | Aligner à droite                                                                           |
| `home.paragraph.justify`                          | Justifier                                                                                  |
| `home.paragraph.columns`                          | Colonnes                                                                                   |
| `home.paragraph.textDirection`                    | Orientation du texte                                                                       |
| `home.paragraph.alignText`                        | Aligner le texte                                                                           |
| `home.paragraph.convertToSmartArt`                | Convertir en SmartArt                                                                      |
| `home.drawing.shapes`                             | Formes                                                                                     |
| `home.drawing.arrange`                            | Organiser                                                                                  |
| `home.drawing.positionSize`                       | Position et taille                                                                         |
| `home.drawing.selectionPane`                      | Volet Sélection                                                                            |
| `home.drawing.quickStyles`                        | Galerie Styles rapides                                                                     |
| `home.drawing.shapeFill`                          | Remplissage de forme                                                                       |
| `home.drawing.shapeOutline`                       | Contour de forme                                                                           |
| `home.drawing.shapeEffects`                       | Galerie Effets de forme                                                                    |
| `home.drawing.rotateRight`                        | Rotation à droite de 90°                                                                   |
| `home.drawing.rotateLeft`                         | Rotation à gauche de 90°                                                                   |
| `home.arrange.bringForward`                       | Avancer                                                                                    |
| `home.arrange.sendBackward`                       | Reculer                                                                                    |
| `home.arrange.bringToFront`                       | Premier plan                                                                               |
| `home.arrange.sendToBack`                         | Arrière-plan                                                                               |
| `home.arrange.flipHorizontal`                     | Retourner horizontalement                                                                  |
| `home.arrange.flipVertical`                       | Retourner verticalement                                                                    |
| `home.arrange.group`                              | Grouper                                                                                    |
| `home.arrange.ungroup`                            | Dissocier                                                                                  |
| `home.arrange.align`                              | Aligner et répartir (alias)                                                                |
| `home.arrange.mergeShapes`                        | Fusionner les formes                                                                       |
| `home.arrange.crop`                               | Rogner                                                                                     |
| `home.arrange.outlineWidth`                       | Épaisseur du contour                                                                       |
| `home.arrange.duplicate`                          | Dupliquer                                                                                  |
| `home.arrange.delete`                             | Supprimer                                                                                  |
| `home.arrange.align-left`                         | Aligner à gauche                                                                           |
| `home.arrange.align-center`                       | Aligner au centre                                                                          |
| `home.arrange.align-right`                        | Aligner à droite                                                                           |
| `home.arrange.align-top`                          | Aligner en haut                                                                            |
| `home.arrange.align-middle`                       | Aligner au milieu                                                                          |
| `home.arrange.align-bottom`                       | Aligner en bas                                                                             |
| `home.arrange.distribute-horizontal`              | Répartir horizontalement                                                                   |
| `home.arrange.distribute-vertical`                | Répartir verticalement                                                                     |
| `home.editing.find`                               | Rechercher                                                                                 |
| `home.editing.replace`                            | Remplacer                                                                                  |
| `home.editing.select`                             | Sélectionner                                                                               |
| `home.addIns.addIns`                              | Compléments                                                                                |
| `insert.slides.newSlide`                          | Nouvelle diapositive                                                                       |
| `insert.slides.reuseSlides`                       | Réutiliser des diapositives                                                                |
| `insert.tables.table`                             | Tableau                                                                                    |
| `insert.images.pictures`                          | Images                                                                                     |
| `insert.images.screenshot`                        | Capture d'écran                                                                            |
| `insert.images.photoAlbum`                        | Album photo                                                                                |
| `insert.camera.cameo`                             | Cameo                                                                                      |
| `insert.illustrations.shapes`                     | Formes                                                                                     |
| `insert.illustrations.icons`                      | Icônes                                                                                     |
| `insert.illustrations.threeDModels`               | Modèles 3D                                                                                 |
| `insert.illustrations.smartArt`                   | SmartArt                                                                                   |
| `insert.illustrations.chart`                      | Graphique                                                                                  |
| `insert.forms.forms`                              | Formulaires                                                                                |
| `insert.addIns.getAddIns`                         | Obtenir des compléments                                                                    |
| `insert.addIns.myAddIns`                          | Mes compléments                                                                            |
| `insert.links.zoom`                               | Zoom                                                                                       |
| `insert.links.link`                               | Lien                                                                                       |
| `insert.links.action`                             | Bouton d'action                                                                            |
| `insert.comments.comment`                         | Commentaire                                                                                |
| `insert.text.textBox`                             | Zone de texte                                                                              |
| `insert.text.headerFooter`                        | En-tête et pied de page                                                                    |
| `insert.text.wordArt`                             | WordArt                                                                                    |
| `insert.text.dateTime`                            | Date et heure                                                                              |
| `insert.text.slideNumber`                         | Numéro de diapositive                                                                      |
| `insert.text.object`                              | Objet                                                                                      |
| `insert.text.field`                               | Date et heure et Numéro de diapositive (alias obsolète : utilisez dateTime et slideNumber) |
| `insert.symbols.equation`                         | Équation                                                                                   |
| `insert.symbols.symbol`                           | Symbole                                                                                    |
| `insert.media.media`                              | Vidéo                                                                                      |
| `insert.media.audio`                              | Audio                                                                                      |
| `insert.media.screenRecording`                    | Enregistrement de l'écran                                                                  |
| `draw.tools.select`                               | Sélectionner                                                                               |
| `draw.tools.pen`                                  | Stylo                                                                                      |
| `draw.tools.highlighter`                          | Surligneur                                                                                 |
| `draw.tools.freeform`                             | Forme libre                                                                                |
| `draw.tools.eraser`                               | Gomme                                                                                      |
| `draw.tools.penColor`                             | Couleur du stylo                                                                           |
| `draw.tools.penWidth`                             | Épaisseur du stylo                                                                         |
| `draw.selection.lasso`                            | Sélection au lasso                                                                         |
| `draw.pens.type`                                  | Type de stylo                                                                              |
| `draw.pens.add`                                   | Ajouter un stylo                                                                           |
| `draw.pens.presets`                               | Préréglages de stylo                                                                       |
| `draw.pens.remove`                                | Supprimer le préréglage                                                                    |
| `draw.convert.inkToShape`                         | Encre en forme                                                                             |
| `draw.convert.inkToMath`                          | Encre en formule mathématique                                                              |
| `draw.guides.ruler`                               | Règle                                                                                      |
| `draw.guides.angle`                               | Angle de la règle                                                                          |
| `draw.replay.start`                               | Relecture de l'encre                                                                       |
| `draw.replay.play`                                | Lecture ou pause                                                                           |
| `draw.replay.seek`                                | Position de relecture                                                                      |
| `draw.replay.close`                               | Fermer la relecture                                                                        |
| `design.themes.gallery`                           | Thèmes (galerie en ligne)                                                                  |
| `design.themes.browseThemes`                      | Galerie Thèmes                                                                             |
| `design.themes.editTheme`                         | Modifier le thème                                                                          |
| `design.variants.gallery`                         | Variantes (galerie en ligne)                                                               |
| `design.variants.colors`                          | Variantes : galerie Couleurs                                                               |
| `design.variants.fonts`                           | Variantes : galerie Polices                                                                |
| `design.variants.effects`                         | Variantes : galerie Effets                                                                 |
| `design.variants.backgroundStyles`                | Variantes : galerie Styles d'arrière-plan                                                  |
| `design.customize.slideSize`                      | Taille des diapositives                                                                    |
| `design.customize.formatBackground`               | Format de l'arrière-plan                                                                   |
| `design.designer.designIdeas`                     | Idées de conception                                                                        |
| `transitions.preview.preview`                     | Aperçu                                                                                     |
| `transitions.transitionToThisSlide.gallery`       | Galerie de transitions                                                                     |
| `transitions.transitionToThisSlide.effectOptions` | Options d'effet                                                                            |
| `transitions.timing.sound`                        | Son                                                                                        |
| `transitions.timing.duration`                     | Durée                                                                                      |
| `transitions.timing.applyToAll`                   | Appliquer partout                                                                          |
| `transitions.timing.advanceOnClick`               | Au clic de souris                                                                          |
| `transitions.timing.advanceAfter`                 | Après                                                                                      |
| `animations.preview.preview`                      | Aperçu                                                                                     |
| `animations.animation.gallery`                    | Galerie d'animations                                                                       |
| `animations.animation.effectOptions`              | Options d'effet                                                                            |
| `animations.motionPath.gallery`                   | Galerie de trajectoires                                                                    |
| `animations.advancedAnimation.addAnimation`       | Ajouter une animation                                                                      |
| `animations.advancedAnimation.animationPane`      | Volet Animation                                                                            |
| `animations.advancedAnimation.trigger`            | Déclencheur                                                                                |
| `animations.advancedAnimation.animationPainter`   | Reproduire l'animation                                                                     |
| `animations.advancedAnimation.remove`             | Supprimer l'animation                                                                      |
| `animations.timing.start`                         | Démarrer                                                                                   |
| `animations.timing.duration`                      | Durée                                                                                      |
| `animations.timing.delay`                         | Délai                                                                                      |
| `animations.timing.reorder`                       | Réorganiser                                                                                |
| `slideShow.startSlideShow.fromBeginning`          | Depuis le début                                                                            |
| `slideShow.startSlideShow.fromCurrent`            | À partir de la diapositive actuelle                                                        |
| `slideShow.startSlideShow.customShow`             | Diaporama personnalisé                                                                     |
| `slideShow.present.presenterView`                 | Mode Présentateur                                                                          |
| `slideShow.present.broadcast`                     | Présenter en ligne                                                                         |
| `slideShow.setUp.setUpSlideShow`                  | Configurer le diaporama                                                                    |
| `slideShow.setUp.hideSlide`                       | Masquer la diapositive                                                                     |
| `slideShow.setUp.rehearseTimings`                 | Enregistrer le minutage                                                                    |
| `slideShow.setUp.record`                          | Enregistrement                                                                             |
| `slideShow.setUp.rehearseWithCoach`               | Répéter avec le Coach                                                                      |
| `slideShow.captions.subtitles`                    | Toujours utiliser les sous-titres                                                          |
| `slideShow.captions.subtitleSettings`             | Paramètres des sous-titres                                                                 |
| `record.camera.cameo`                             | Cameo                                                                                      |
| `record.record.fromBeginning`                     | Depuis le début                                                                            |
| `record.record.fromCurrent`                       | À partir de la diapositive actuelle                                                        |
| `record.manage.clear`                             | Effacer                                                                                    |
| `record.manage.reset`                             | Réinitialiser le Cameo                                                                     |
| `record.help.learnMore`                           | En savoir plus                                                                             |
| `review.proofing.spelling`                        | Orthographe                                                                                |
| `review.proofing.thesaurus`                       | Synonymes                                                                                  |
| `review.accessibility.check`                      | Vérifier l'accessibilité                                                                   |
| `review.language.translate`                       | Traduire                                                                                   |
| `review.language.language`                        | Langue                                                                                     |
| `review.comments.newComment`                      | Nouveau commentaire                                                                        |
| `review.comments.delete`                          | Supprimer                                                                                  |
| `review.comments.deleteSlide`                     | Supprimer les commentaires de la diapositive                                               |
| `review.comments.deleteAll`                       | Supprimer tous les commentaires                                                            |
| `review.comments.previous`                        | Précédent                                                                                  |
| `review.comments.next`                            | Suivant                                                                                    |
| `review.comments.showComments`                    | Afficher les commentaires                                                                  |
| `review.compare.compare`                          | Comparer                                                                                   |
| `review.compare.markAllRead`                      | Tout marquer comme lu                                                                      |
| `review.compare.showChanges`                      | Afficher les modifications                                                                 |
| `review.protect.readOnly`                         | Lecture seule                                                                              |
| `review.protect.restrictPermission`               | Restreindre les autorisations                                                              |
| `review.ink.hideInk`                              | Masquer l'encre                                                                            |
| `review.ink.deleteSlide`                          | Supprimer toutes les entrées manuscrites de la diapositive (menu)                          |
| `review.ink.deleteAll`                            | Supprimer toutes les entrées manuscrites de la présentation (menu)                         |
| `view.presentationViews.normal`                   | Normal                                                                                     |
| `view.presentationViews.outline`                  | Mode Plan                                                                                  |
| `view.presentationViews.slideSorter`              | Trieuse de diapositives                                                                    |
| `view.presentationViews.notesPage`                | Pages de notes                                                                             |
| `view.presentationViews.readingView`              | Mode Lecture                                                                               |
| `view.masterViews.slideMaster`                    | Masque des diapositives                                                                    |
| `view.masterViews.handoutMaster`                  | Masque du document                                                                         |
| `view.masterViews.notesMaster`                    | Masque des notes                                                                           |
| `view.show.ruler`                                 | Règle                                                                                      |
| `view.show.gridlines`                             | Quadrillage                                                                                |
| `view.show.guides`                                | Repères                                                                                    |
| `view.show.snapToGrid`                            | Aligner sur la grille                                                                      |
| `view.show.snapToShape`                           | Aligner sur la forme                                                                       |
| `view.show.addGuide`                              | Ajouter un repère horizontal / vertical                                                    |
| `view.show.selectionPane`                         | Volet Sélection                                                                            |
| `view.show.eyedropper`                            | Pipette                                                                                    |
| `view.show.notes`                                 | Notes                                                                                      |
| `view.colorGrayscale.color`                       | Couleur                                                                                    |
| `view.colorGrayscale.grayscale`                   | Niveaux de gris                                                                            |
| `view.colorGrayscale.blackAndWhite`               | Noir et blanc                                                                              |
| `view.zoom.zoom`                                  | Zoom                                                                                       |
| `view.zoom.fitToWindow`                           | Ajuster à la fenêtre                                                                       |
| `view.window.templateEditing`                     | Modifier les éléments du modèle                                                            |
| `view.window.macros`                              | Macros                                                                                     |
| `help.help.options`                               | Options                                                                                    |
| `help.help.keyboardShortcuts`                     | Raccourcis clavier                                                                         |
| `help.help.accessibility`                         | Vérificateur d'accessibilité                                                               |
| `shapeFormat.shapeStyles.gallery`                 | Galerie Styles de formes                                                                   |
| `shapeFormat.shapeStyles.shapeEffects`            | Galerie Effets de forme                                                                    |
| `shapeFormat.wordArtStyles.gallery`               | Galerie Styles WordArt                                                                     |
| `shapeFormat.arrange.rotateRight`                 | Rotation à droite de 90°                                                                   |
| `shapeFormat.arrange.rotateLeft`                  | Rotation à gauche de 90°                                                                   |
| `shapeFormat.arrange.selectionPane`               | Volet Sélection                                                                            |
| `pictureFormat.adjust.corrections`                | Galerie Corrections                                                                        |
| `pictureFormat.adjust.color`                      | Galerie Couleur                                                                            |
| `pictureFormat.adjust.artisticEffects`            | Galerie Effets artistiques                                                                 |
| `pictureFormat.adjust.removeBackground`           | Supprimer l'arrière-plan                                                                   |
| `pictureFormat.adjust.compress`                   | Compresser les images                                                                      |
| `pictureFormat.adjust.changePicture`              | Changer l'image                                                                            |
| `pictureFormat.adjust.resetPicture`               | Réinitialiser l'image                                                                      |
| `pictureFormat.adjust.resetSize`                  | Réinitialiser l'image et la taille                                                         |
| `pictureFormat.pictureStyles.gallery`             | Galerie Styles d'image                                                                     |
| `pictureFormat.pictureStyles.pictureEffects`      | Galerie Effets d'image                                                                     |
| `pictureFormat.pictureStyles.graphicsFill`        | Galerie Remplissage des graphiques                                                         |
| `pictureFormat.pictureStyles.border`              | Bordure de l'image                                                                         |
| `pictureFormat.pictureStyles.layout`              | Disposition de l'image                                                                     |
| `pictureFormat.size.crop`                         | Rogner                                                                                     |
| `pictureFormat.size.cropToShape`                  | Rogner selon la forme                                                                      |
| `pictureFormat.accessibility.altText`             | Texte de remplacement                                                                      |
| `pictureFormat.arrange.rotateRight`               | Rotation à droite de 90°                                                                   |
| `pictureFormat.arrange.rotateLeft`                | Rotation à gauche de 90°                                                                   |
| `pictureFormat.arrange.selectionPane`             | Volet Sélection                                                                            |
| `tableDesign.tableStyles.gallery`                 | Galerie Styles de tableau                                                                  |
| `tableDesign.tableStyles.shading`                 | Trame de fond                                                                              |
| `tableDesign.tableStyles.borders`                 | Bordures                                                                                   |
| `tableDesign.tableStyles.effects`                 | Effets                                                                                     |
| `tableDesign.drawBorders.penStyle`                | Style du stylet                                                                            |
| `tableDesign.drawBorders.penWeight`               | Épaisseur du stylet                                                                        |
| `tableDesign.drawBorders.penColor`                | Couleur du stylet                                                                          |
| `tableDesign.drawBorders.drawTable`               | Dessiner un tableau                                                                        |
| `tableDesign.drawBorders.eraser`                  | Gomme                                                                                      |
| `tableLayout.table.select`                        | Sélectionner                                                                               |
| `tableLayout.table.viewGridlines`                 | Afficher le quadrillage                                                                    |
| `tableLayout.rowsColumns.deleteRows`              | Supprimer les lignes                                                                       |
| `tableLayout.rowsColumns.deleteColumns`           | Supprimer les colonnes                                                                     |
| `tableLayout.rowsColumns.insertAbove`             | Insérer au-dessus                                                                          |
| `tableLayout.rowsColumns.insertBelow`             | Insérer en dessous                                                                         |
| `tableLayout.rowsColumns.insertLeft`              | Insérer à gauche                                                                           |
| `tableLayout.rowsColumns.insertRight`             | Insérer à droite                                                                           |
| `tableLayout.merge.mergeCells`                    | Fusionner les cellules                                                                     |
| `tableLayout.merge.splitCells`                    | Fractionner les cellules                                                                   |
| `tableLayout.cellSize.distributeRows`             | Répartir les lignes                                                                        |
| `tableLayout.cellSize.distributeColumns`          | Répartir les colonnes                                                                      |
| `tableLayout.alignment.alignLeft`                 | Aligner à gauche                                                                           |
| `tableLayout.alignment.alignCenter`               | Centrer                                                                                    |
| `tableLayout.alignment.alignRight`                | Aligner à droite                                                                           |
| `tableLayout.alignment.alignTop`                  | Aligner en haut                                                                            |
| `tableLayout.alignment.alignMiddle`               | Centrer verticalement                                                                      |
| `tableLayout.alignment.alignBottom`               | Aligner en bas                                                                             |
| `tableLayout.alignment.textDirection`             | Orientation du texte                                                                       |
| `tableLayout.alignment.cellMargins`               | Marges de cellule                                                                          |
| `tableLayout.tableSize.size`                      | Taille du tableau                                                                          |
| `tableLayout.tableSize.height`                    | Hauteur                                                                                    |
| `tableLayout.tableSize.width`                     | Largeur                                                                                    |
| `tableLayout.tableSize.lockAspectRatio`           | Verrouiller les proportions                                                                |
| `tableLayout.arrange.arrange`                     | Organiser                                                                                  |
| `tableLayout.arrange.selectionPane`               | Volet Sélection                                                                            |
| `chartDesign.chartLayouts.addChartElement`        | Ajouter un élément de graphique                                                            |
| `chartDesign.chartLayouts.quickLayout`            | Galerie Disposition rapide                                                                 |
| `chartDesign.chartStyles.changeColors`            | Galerie Modifier les couleurs                                                              |
| `chartDesign.chartStyles.gallery`                 | Galerie Styles de graphique                                                                |
| `chartDesign.data.selectData`                     | Sélectionner des données                                                                   |
| `chartDesign.data.editData`                       | Modifier les données                                                                       |
| `chartDesign.type.changeChartType`                | Modifier le type de graphique                                                              |
| `chartFormat.currentSelection.chartElements`      | Éléments de graphique                                                                      |
| `chartFormat.currentSelection.formatSelection`    | Mise en forme de la sélection                                                              |
| `chartFormat.currentSelection.resetToMatchStyle`  | Rétablir le style correspondant                                                            |
| `smartArtDesign.createGraphic.addShape`           | Ajouter une forme                                                                          |
| `smartArtDesign.createGraphic.addShapeBefore`     | Ajouter une forme avant                                                                    |
| `smartArtDesign.createGraphic.addShapeAbove`      | Ajouter une forme au-dessus                                                                |
| `smartArtDesign.createGraphic.addBullet`          | Ajouter une puce                                                                           |
| `smartArtDesign.createGraphic.textPane`           | Volet Texte                                                                                |
| `smartArtDesign.createGraphic.promote`            | Promouvoir                                                                                 |
| `smartArtDesign.createGraphic.demote`             | Abaisser                                                                                   |
| `smartArtDesign.createGraphic.rightToLeft`        | De droite à gauche                                                                         |
| `smartArtDesign.createGraphic.moveUp`             | Monter                                                                                     |
| `smartArtDesign.createGraphic.moveDown`           | Descendre                                                                                  |
| `smartArtDesign.layouts.gallery`                  | Galerie Dispositions                                                                       |
| `smartArtDesign.smartArtStyles.changeColors`      | Galerie Modifier les couleurs                                                              |
| `smartArtDesign.smartArtStyles.gallery`           | Galerie Styles SmartArt                                                                    |
| `smartArtDesign.reset.resetGraphic`               | Réinitialiser le graphique                                                                 |
| `smartArtDesign.reset.convert`                    | Convertir                                                                                  |
| `videoFormat.poster.current`                      | Image actuelle                                                                             |
| `videoFormat.poster.file`                         | Image à partir d'un fichier                                                                |
| `videoFormat.poster.reset`                        | Réinitialiser l'image d'affiche                                                            |
| `videoFormat.adjust.corrections`                  | Corrections                                                                                |
| `videoFormat.adjust.color`                        | Couleur                                                                                    |
| `videoFormat.pictureStyles.gallery`               | Styles de vidéo                                                                            |
| `videoFormat.pictureStyles.shape`                 | Forme de la vidéo                                                                          |
| `videoFormat.pictureStyles.border`                | Bordure de la vidéo                                                                        |
| `videoFormat.pictureStyles.effects`               | Effets de la vidéo                                                                         |
| `videoFormat.arrange.rotateRight`                 | Rotation à droite de 90°                                                                   |
| `videoFormat.size.width`                          | Largeur                                                                                    |
| `videoFormat.size.height`                         | Hauteur                                                                                    |
| `videoFormat.size.crop`                           | Rogner                                                                                     |
| `audioFormat.adjust.corrections`                  | Corrections                                                                                |
| `audioFormat.adjust.color`                        | Couleur                                                                                    |
| `audioFormat.pictureStyles.gallery`               | Styles d'image                                                                             |
| `audioFormat.pictureStyles.shape`                 | Forme                                                                                      |
| `audioFormat.pictureStyles.border`                | Bordure                                                                                    |
| `audioFormat.pictureStyles.effects`               | Effets d'image                                                                             |
| `audioFormat.arrange.rotateRight`                 | Rotation à droite de 90°                                                                   |
| `audioFormat.size.width`                          | Largeur                                                                                    |
| `audioFormat.size.height`                         | Hauteur                                                                                    |
| `playback.bookmarks.add`                          | Ajouter un signet                                                                          |
| `playback.bookmarks.remove`                       | Supprimer le signet                                                                        |
| `playback.editing.trim`                           | Découper                                                                                   |
| `playback.editing.fadeIn`                         | Fondu à l'ouverture                                                                        |
| `playback.editing.fadeOut`                        | Fondu à la fermeture                                                                       |
| `playback.options.volume`                         | Volume                                                                                     |
| `playback.options.start`                          | Démarrer                                                                                   |
| `playback.options.fullScreen`                     | Lire en plein écran                                                                        |
| `playback.options.hide`                           | Masquer hors lecture                                                                       |
| `playback.options.loop`                           | Répéter jusqu'à l'arrêt                                                                    |
| `playback.options.rewind`                         | Rembobiner après la lecture                                                                |
| `playback.options.across`                         | Lire sur plusieurs diapositives                                                            |
| `smartArtFormat.shapes.shape`                     | Modifier la forme                                                                          |
| `smartArtFormat.shapes.larger`                    | Agrandir                                                                                   |
| `smartArtFormat.shapes.smaller`                   | Réduire                                                                                    |
| `smartArtFormat.shapeStyles.gallery`              | Styles de formes                                                                           |
| `smartArtFormat.shapeStyles.fill`                 | Remplissage de forme                                                                       |
| `smartArtFormat.shapeStyles.border`               | Contour de forme                                                                           |
| `smartArtFormat.wordArtStyles.gallery`            | Styles WordArt                                                                             |
| `smartArtFormat.wordArtStyles.color`              | Remplissage du texte                                                                       |
| `smartArtFormat.wordArtStyles.bold`               | Gras                                                                                       |
| `smartArtFormat.wordArtStyles.italic`             | Italique                                                                                   |
| `smartArtFormat.arrange.bringForward`             | Avancer                                                                                    |
| `smartArtFormat.arrange.sendBackward`             | Reculer                                                                                    |
| `smartArtFormat.arrange.bringToFront`             | Premier plan                                                                               |
| `smartArtFormat.arrange.sendToBack`               | Arrière-plan                                                                               |
| `smartArtFormat.arrange.flipHorizontal`           | Retourner horizontalement                                                                  |
| `smartArtFormat.arrange.flipVertical`             | Retourner verticalement                                                                    |
| `smartArtFormat.arrange.group`                    | Grouper                                                                                    |
| `smartArtFormat.arrange.ungroup`                  | Dissocier                                                                                  |
| `smartArtFormat.arrange.align`                    | Aligner                                                                                    |
| `smartArtFormat.arrange.mergeShapes`              | Fusionner les formes                                                                       |
| `smartArtFormat.arrange.crop`                     | Rogner                                                                                     |
| `smartArtFormat.arrange.outlineWidth`             | Épaisseur du contour                                                                       |
| `smartArtFormat.size.width`                       | Largeur                                                                                    |
| `smartArtFormat.size.height`                      | Hauteur                                                                                    |

### Boutons de la barre d'outils (`ribbon.hiddenButtons`) {#toolbar-buttons-ribbon-hiddenbuttons}

| Id            | Ce qu'il supprime                                                                                                                           |
| ------------- | ------------------------------------------------------------------------------------------------------------------------------------------- |
| `share`       | Bouton Partager / collaboration dans la rangée d'onglets et la barre d'outils mobile.                                                       |
| `broadcast`   | Bouton Diffuser (présenter en ligne).                                                                                                       |
| `export`      | Bouton Exporter et page Fichier > Exporter.                                                                                                 |
| `undo`        | Bouton Annuler dans la bande d'accès rapide.                                                                                                |
| `redo`        | Bouton Rétablir dans la bande d'accès rapide.                                                                                               |
| `record`      | Bouton Enregistrer et onglet de ruban Enregistrement.                                                                                       |
| `notes`       | Bascule Notes dans la barre d'état.                                                                                                         |
| `fullscreen`  | Bascule du plein écran.                                                                                                                     |
| `zoom`        | Le groupe de zoom (zoom avant, zoom arrière, ajuster).                                                                                      |
| `navigation`  | Le groupe diapositive précédente / suivante.                                                                                                |
| `mergeShapes` | La liste déroulante Fusionner les formes (Union, Combiner, Fragmenter, Intersecter, Soustraire) du groupe Organiser de l'onglet Accueil.    |
| `crop`        | Les deux boutons Rogner de l'image (mode de rognage, rapport d'aspect, Remplir, Ajuster) : Accueil > Organiser, Format de l'image > Taille. |

### Pages d'Options (`options.hiddenPages`) {#options-pages-options-hiddenpages}

| Id              | Page                                    |
| --------------- | --------------------------------------- |
| `general`       | Général                                 |
| `proofing`      | Vérification                            |
| `save`          | Enregistrer                             |
| `language`      | Langue                                  |
| `accessibility` | Accessibilité                           |
| `advanced`      | Avancé                                  |
| `ribbon`        | Personnaliser le ruban                  |
| `quickAccess`   | Barre d'outils Accès rapide             |
| `addIns`        | Compléments                             |
| `trust`         | Centre de gestion de la confidentialité |
| `ai`            | IA                                      |

### Sections d'Options (`options.hiddenSections`) {#options-sections-options-hiddensections}

| Id                               | Section                                                  |
| -------------------------------- | -------------------------------------------------------- |
| `general.userInterface`          | Options de l'interface utilisateur                       |
| `general.personalize`            | Personnaliser votre copie de la visionneuse              |
| `general.appearance`             | Thème de la visionneuse                                  |
| `general.fonts`                  | Polices                                                  |
| `general.startup`                | Options de démarrage                                     |
| `proofing.autoCorrect`           | Options de correction automatique                        |
| `proofing.spellingOffice`        | Lors de la correction orthographique                     |
| `proofing.spellingViewer`        | Lors de la correction orthographique dans la visionneuse |
| `save.savePresentations`         | Enregistrer les présentations                            |
| `save.cache`                     | Paramètres du cache                                      |
| `accessibility.assistant`        | Rendre votre document accessible aux autres              |
| `accessibility.feedback`         | Options de retour d'information                          |
| `accessibility.display`          | Options d'affichage de l'application                     |
| `advanced.editing`               | Options d'édition                                        |
| `advanced.cutCopyPaste`          | Couper, copier et coller                                 |
| `advanced.imageQuality`          | Taille et qualité de l'image                             |
| `advanced.chart`                 | Graphique                                                |
| `advanced.display`               | Affichage                                                |
| `advanced.comments`              | Commentaires                                             |
| `advanced.slideShow`             | Diaporama                                                |
| `advanced.print`                 | Imprimer                                                 |
| `advanced.pdf`                   | Enregistrer au format PDF                                |
| `ribbon.shortcutReference`       | Raccourcis clavier                                       |
| `quickAccess.quickAccessOptions` | Options de la barre d'outils Accès rapide                |
| `trust.trustSettings`            | Paramètres de sécurité                                   |

### Paramètres (`options.hiddenSettings`, `options.locked`, `options.defaults`) {#settings-options-hiddensettings-options-locked-options-defaults}

| Id                                           | Type    | Valeur par défaut intégrée | Libellé                                                                              |
| -------------------------------------------- | ------- | -------------------------- | ------------------------------------------------------------------------------------ |
| `general.displayOptimization`                | string  | `'appearance'`             | Lors de l'utilisation de plusieurs écrans                                            |
| `general.showMiniToolbar`                    | boolean | `true`                     | Afficher la mini barre d'outils lors de la sélection                                 |
| `general.enableLivePreview`                  | boolean | `true`                     | Activer l'aperçu instantané                                                          |
| `general.collapseRibbonAutomatically`        | boolean | `false`                    | Réduire automatiquement le ruban                                                     |
| `general.collapseSearchByDefault`            | boolean | `false`                    | Réduire la zone de recherche par défaut                                              |
| `general.screenTipStyle`                     | string  | `'descriptions'`           | Style des info-bulles                                                                |
| `general.userName`                           | string  | `''`                       | Nom d'utilisateur                                                                    |
| `general.userInitials`                       | string  | `''`                       | Initiales                                                                            |
| `general.showStartScreen`                    | boolean | `true`                     | Afficher l'écran de démarrage au lancement de cette application                      |
| `general.enableCustomFontUpload`             | boolean | `false`                    | Me permettre d'ajouter des fichiers de police à cette session                        |
| `proofing.autoCorrectTwoInitialCapitals`     | boolean | `true`                     | Corriger les DEux INitiales en majuscules                                            |
| `proofing.autoCorrectCapitalizeFirstLetter`  | boolean | `true`                     | Mettre en majuscule la première lettre des phrases                                   |
| `proofing.autoCorrectCapitalizeDayNames`     | boolean | `true`                     | Mettre en majuscule les noms des jours                                               |
| `proofing.autoCorrectSmartQuotes`            | boolean | `true`                     | Remplacer les guillemets droits par des guillemets typographiques                    |
| `proofing.autoCorrectHyphensToDash`          | boolean | `true`                     | Remplacer les traits d'union (--) par un tiret                                       |
| `proofing.autoCorrectFractions`              | boolean | `true`                     | Remplacer les fractions (1/2) par des caractères de fraction (½)                     |
| `proofing.autoCorrectOrdinals`               | boolean | `true`                     | Remplacer les ordinaux (1st) par des exposants                                       |
| `proofing.ignoreUppercase`                   | boolean | `true`                     | Ignorer les mots en MAJUSCULES                                                       |
| `proofing.ignoreWordsWithNumbers`            | boolean | `true`                     | Ignorer les mots contenant des chiffres                                              |
| `proofing.ignoreInternetAddresses`           | boolean | `true`                     | Ignorer les adresses Internet et de fichiers                                         |
| `proofing.flagRepeatedWords`                 | boolean | `true`                     | Signaler les mots répétés                                                            |
| `proofing.checkSpellingAsYouType`            | boolean | `false`                    | Vérifier l'orthographe au cours de la frappe                                         |
| `proofing.hideSpellingErrors`                | boolean | `false`                    | Masquer les erreurs d'orthographe                                                    |
| `save.autoSave`                              | boolean | `true`                     | Enregistrer automatiquement les modifications (enregistrement automatique)           |
| `save.autoRecoverIntervalMinutes`            | number  | `2`                        | Enregistrer les informations de récupération automatique toutes les                  |
| `save.keepLastAutoRecoveredVersion`          | boolean | `true`                     | Conserver la dernière version récupérée automatiquement si je ferme sans enregistrer |
| `save.defaultExportFormat`                   | string  | `'pptx'`                   | Enregistrer les fichiers dans ce format                                              |
| `save.cacheRetentionDays`                    | number  | `14`                       | Nombre de jours de conservation des fichiers dans le cache local de documents        |
| `save.clearCacheOnClose`                     | boolean | `false`                    | Supprimer les fichiers du cache local de documents à leur fermeture                  |
| `accessibility.subtitleLanguage`             | string  | `'auto'`                   | (non affiché dans la boîte de dialogue)                                              |
| `accessibility.showAccessibilityStatus`      | boolean | `true`                     | Afficher l'état d'accessibilité dans la barre d'état                                 |
| `accessibility.feedbackWithSound`            | boolean | `false`                    | Fournir un retour sonore                                                             |
| `accessibility.soundScheme`                  | string  | `'modern'`                 | Modèle sonore                                                                        |
| `accessibility.showShortcutKeysInScreenTips` | boolean | `true`                     | Afficher les raccourcis clavier dans les info-bulles                                 |
| `accessibility.reducedMotion`                | boolean | `false`                    | Mouvement réduit                                                                     |
| `advanced.autoSelectEntireWord`              | boolean | `true`                     | Lors de la sélection, sélectionner automatiquement le mot entier                     |
| `advanced.allowTextDragAndDrop`              | boolean | `true`                     | Autoriser le glisser-déplacer du texte                                               |
| `advanced.maximumUndoSteps`                  | number  | `100`                      | Nombre maximal d'annulations                                                         |
| `advanced.useSmartCutAndPaste`               | boolean | `true`                     | Utiliser le couper-coller intelligent                                                |
| `advanced.showPasteOptionsButton`            | boolean | `true`                     | Afficher le bouton Options de collage lors du collage de contenu                     |
| `advanced.imageDefaultResolution`            | string  | `'highFidelity'`           | Résolution par défaut                                                                |
| `advanced.doNotCompressImages`               | boolean | `false`                    | Ne pas compresser les images du fichier                                              |
| `advanced.chartPropertiesFollowDataPoint`    | boolean | `true`                     | Les propriétés suivent le point de données du graphique                              |
| `advanced.recentPresentationsCount`          | number  | `50`                       | Afficher ce nombre de présentations récentes                                         |
| `advanced.showVerticalRuler`                 | boolean | `false`                    | Afficher les règles                                                                  |
| `advanced.showGrid`                          | boolean | `false`                    | Afficher la grille                                                                   |
| `advanced.snapToGrid`                        | boolean | `false`                    | Aligner sur la grille                                                                |
| `advanced.disableHardwareAcceleration`       | boolean | `false`                    | Désactiver l'accélération graphique matérielle                                       |
| `advanced.disable3DRendering`                | boolean | `false`                    | Désactiver le rendu 3D (pour les performances)                                       |
| `advanced.pixelateMosaicAnimation`           | boolean | `false`                    | Afficher un effet de mosaïque pour les transitions Pixellisation                     |
| `advanced.openDocumentsView`                 | string  | `'savedView'`              | Ouvrir tous les documents avec ce mode d'affichage                                   |
| `advanced.slideShowShowMenuOnRightClick`     | boolean | `true`                     | Afficher le menu au clic droit                                                       |
| `advanced.slideShowShowPopupToolbar`         | boolean | `true`                     | Afficher la barre d'outils contextuelle                                              |
| `advanced.slideShowPromptKeepInkAnnotations` | boolean | `true`                     | Proposer de conserver les annotations manuscrites à la sortie                        |
| `advanced.slideShowEndWithBlackSlide`        | boolean | `true`                     | Terminer par une diapositive noire                                                   |
| `advanced.slideShowKeepUpdated`              | boolean | `true`                     | Maintenir les diapositives à jour                                                    |
| `advanced.printInBackground`                 | boolean | `true`                     | Imprimer en arrière-plan                                                             |
| `advanced.printHighQuality`                  | boolean | `false`                    | Haute qualité                                                                        |
| `advanced.printUseMostRecentSettings`        | boolean | `true`                     | Utiliser les derniers paramètres d'impression utilisés                               |
| `advanced.printWhat`                         | string  | `'slides'`                 | Imprimer                                                                             |
| `advanced.printColorMode`                    | string  | `'color'`                  | Couleur/niveaux de gris                                                              |
| `advanced.printHiddenSlides`                 | boolean | `false`                    | Imprimer les diapositives masquées                                                   |
| `advanced.printScaleToFit`                   | boolean | `false`                    | Mettre à l'échelle selon le papier                                                   |
| `advanced.printFrameSlides`                  | boolean | `false`                    | Encadrer les diapositives                                                            |
| `advanced.pdfIncludeHiddenSlides`            | boolean | `false`                    | Inclure les diapositives masquées                                                    |
| `advanced.pdfSlidesAsPictures`               | boolean | `false`                    | Enregistrer les diapositives sous forme d'images                                     |
| `advanced.showUnreadComments`                | boolean | `true`                     | Signaler les commentaires non lus                                                    |
| `advanced.commentReadTrigger`                | string  | `'slide'`                  | Marquer un commentaire comme lu                                                      |
| `advanced.rememberReadComments`              | boolean | `true`                     | Mémoriser sur cet appareil les commentaires que j’ai lus                             |
| `quickAccess.visible`                        | boolean | `true`                     | Afficher la barre d'outils Accès rapide                                              |
| `quickAccess.position`                       | string  | `'above'`                  | Position de la barre d'outils                                                        |
| `quickAccess.showCommandLabels`              | boolean | `false`                    | Toujours afficher les libellés des commandes                                         |
| `trust.openInProtectedView`                  | boolean | `false`                    | Ouvrir les présentations en mode protégé                                             |
| `trust.allowExternalContent`                 | boolean | `false`                    | Autoriser le contenu externe (images et médias distants)                             |
| `trust.allowFontDownloads`                   | boolean | `true`                     | Télécharger les polices non installées ou non incorporées (Google Fonts)             |
| `trust.confirmExternalHyperlinks`            | boolean | `true`                     | Confirmer avant d'ouvrir les liens hypertextes externes                              |

### Pages de l'onglet Fichier (`backstage.hiddenPages`) {#file-tab-pages-backstage-hiddenpages}

| Id        | Page             |
| --------- | ---------------- |
| `home`    | Accueil          |
| `new`     | Nouveau          |
| `open`    | Ouvrir           |
| `info`    | Informations     |
| `save`    | Enregistrer      |
| `saveAs`  | Enregistrer sous |
| `print`   | Imprimer         |
| `share`   | Partager         |
| `export`  | Exporter         |
| `close`   | Fermer           |
| `account` | Compte           |
| `options` | Options          |

### Cartes de l'onglet Fichier (`backstage.hiddenCards`) {#file-tab-cards-backstage-hiddencards}

| Id               | Carte                             |
| ---------------- | --------------------------------- |
| `protect`        | Protéger la présentation          |
| `inspect`        | Inspecter la présentation         |
| `embedFonts`     | Incorporer les polices            |
| `signatures`     | Signatures numériques             |
| `versionHistory` | Historique des versions           |
| `saveAsPptx`     | Présentation PowerPoint           |
| `saveAsPpsx`     | Diaporama PowerPoint              |
| `saveAsPptm`     | Présentation avec macros activées |
| `saveAsPpt`      | Présentation PowerPoint 97-2003   |
| `pdf`            | Créer un PDF                      |
| `png`            | Exporter la diapositive actuelle  |
| `video`          | Créer une vidéo                   |
| `gif`            | Créer un GIF animé                |
| `json`           | Exporter au format JSON           |
| `copyImage`      | Copier comme image                |
| `print`          | Imprimer la présentation          |
| `share`          | Partager avec des personnes       |

### Commandes de menu contextuel de l'hôte {#host-context-menu-commands}

Les cinq liaisons acceptent `contextMenu.extraElementCommands` et `contextMenu.extraCanvasCommands`. Ces tableaux contiennent des commandes `{ id, label, group?, disabled?, onSelect }`. Les libellés sont du texte brut fourni par l'hôte. `group` vaut `"top"` (valeur par défaut) ou `"bottom"`, séparé des commandes intégrées. Les identifiants sont isolés des identifiants intégrés ; en cas de doublon d'identifiants de l'hôte, la première entrée est conservée.

Les rappels d'élément reçoivent `{ slideIndex, elementIds }` ; les rappels de canevas reçoivent `{ slideIndex }`. `slideIndex` est indexé à partir de zéro. Le contexte est un instantané immuable de la sélection effective au moment où la commande a été proposée. `disabled` accepte un booléen ou un prédicat recevant ce contexte. Une commande désactivée ne peut pas s'exécuter. Le menu se ferme avant l'exécution de `onSelect`.

```ts
viewer.setCustomization({
	contextMenu: {
		extraElementCommands: [
			{
				id: 'send-to-chat',
				label: 'Send to chat',
				disabled: ({ elementIds }) => elementIds.length === 0,
				onSelect: ({ slideIndex, elementIds }) => sendToChat(slideIndex, elementIds),
			},
		],
		extraCanvasCommands: [
			{
				id: 'send-slide',
				label: 'Send slide',
				group: 'bottom',
				onSelect: ({ slideIndex }) => sendSlide(slideIndex),
			},
		],
	},
});
```

Utilisez la prop/entrée/option customization ou `setCustomization` / `updateCustomization` pour remplacer des commandes en direct. Les rappels restent en mémoire et ne sont pas persistés dans les paramètres de la visionneuse. Désactiver le menu correspondant supprime aussi les commandes de l'hôte.

### Menu contextuel d'un élément (`contextMenu.hiddenElementCommands`) {#element-context-menu-contextmenu-hiddenelementcommands}

| Id                       | Entrée                               |
| ------------------------ | ------------------------------------ |
| `copy`                   | Copier                               |
| `cut`                    | Couper                               |
| `paste`                  | Coller                               |
| `duplicate`              | Dupliquer                            |
| `edit-text`              | Modifier le texte                    |
| `edit-points`            | Modifier les points                  |
| `edit-object`            | Modifier l’objet                     |
| `bring-forward`          | Avancer                              |
| `send-backward`          | Reculer                              |
| `bring-front`            | Premier plan                         |
| `send-back`              | Arrière-plan                         |
| `ai-ask`                 | Demander à l'IA à ce sujet           |
| `ai-fix`                 | Corriger avec l'IA                   |
| `comment`                | Ajouter un commentaire               |
| `hyperlink`              | Modifier le lien hypertexte          |
| `table-insert-row-above` | Insérer une ligne au-dessus          |
| `table-insert-row-below` | Insérer une ligne en dessous         |
| `table-delete-row`       | Supprimer la ligne                   |
| `table-insert-col-left`  | Insérer une colonne à gauche         |
| `table-insert-col-right` | Insérer une colonne à droite         |
| `table-delete-col`       | Supprimer la colonne                 |
| `table-merge-selected`   | Fusionner les cellules sélectionnées |
| `table-merge-right`      | Fusionner vers la droite             |
| `table-merge-down`       | Fusionner vers le bas                |
| `table-split`            | Fractionner la cellule               |
| `group`                  | Grouper                              |
| `ungroup`                | Dissocier                            |
| `crop`                   | Rogner                               |
| `merge-union`            | Union de formes                      |
| `merge-combine`          | Combiner les formes                  |
| `merge-fragment`         | Fragmenter les formes                |
| `merge-intersect`        | Intersecter les formes               |
| `merge-subtract`         | Soustraire les formes                |
| `save-as-picture`        | Enregistrer comme image...           |
| `edit-alt-text`          | Modifier le texte de remplacement... |
| `size-and-position`      | Taille et position...                |
| `format-shape`           | Format de la forme...                |
| `format-chart-element`   | Format de la zone de graphique...    |
| `delete`                 | Supprimer                            |

### Menu contextuel du canevas vide (`contextMenu.hiddenCanvasCommands`) {#empty-canvas-context-menu-contextmenu-hiddencanvascommands}

| Id                  | Entrée                       |
| ------------------- | ---------------------------- |
| `paste`             | Coller                       |
| `layout`            | Disposition                  |
| `reset-slide`       | Réinitialiser la diapositive |
| `format-background` | Format de l'arrière-plan...  |
| `grid-and-guides`   | Grille et repères            |
| `ruler`             | Règle                        |

### Menu Modifier les points (`contextMenu.hiddenEditPointsCommands`) {#edit-points-menu-contextmenu-hiddeneditpointscommands}

| Id                 | Entrée                      |
| ------------------ | --------------------------- |
| `add-point`        | Ajouter un point            |
| `delete-point`     | Supprimer le point          |
| `delete-segment`   | Supprimer le segment        |
| `open-path`        | Ouvrir le tracé             |
| `close-path`       | Fermer le tracé             |
| `smooth-point`     | Point lisse                 |
| `straight-point`   | Point droit                 |
| `corner-point`     | Point d'angle               |
| `straight-segment` | Segment droit               |
| `curved-segment`   | Segment courbe              |
| `exit`             | Quitter Modifier les points |

### Raccourcis de l'éditeur (`keyboard.disabled`, `keyboard.remap`) {#editor-shortcuts-keyboard-disabled-keyboard-remap}

| Id                   | Commande                                                                                     |
| -------------------- | -------------------------------------------------------------------------------------------- |
| `undo`               | Annuler (Ctrl/Cmd+Z).                                                                        |
| `redo`               | Rétablir (Ctrl/Cmd+Y, Ctrl/Cmd+Maj+Z).                                                       |
| `copy`               | Copier la sélection (Ctrl/Cmd+C).                                                            |
| `cut`                | Couper la sélection (Ctrl/Cmd+X).                                                            |
| `paste`              | Coller (Ctrl/Cmd+V).                                                                         |
| `duplicate`          | Dupliquer la sélection (Ctrl/Cmd+D).                                                         |
| `delete`             | Supprimer la sélection (Suppr, Retour arrière).                                              |
| `selectAll`          | Sélectionner tous les éléments de la diapositive (Ctrl/Cmd+A).                               |
| `group`              | Grouper la sélection (Ctrl/Cmd+G).                                                           |
| `ungroup`            | Dissocier (Ctrl/Cmd+Maj+G).                                                                  |
| `nudge`              | Déplacer la sélection avec les touches fléchées (désactivation uniquement ; non remappable). |
| `prevSlide`          | Diapositive précédente (ArrowLeft sans sélection).                                           |
| `nextSlide`          | Diapositive suivante (ArrowRight sans sélection).                                            |
| `escape`             | Échap : quitter le mode actuel (désactivation uniquement ; non remappable).                  |
| `find`               | Rechercher (Ctrl/Cmd+F).                                                                     |
| `findReplace`        | Rechercher et remplacer (Ctrl/Cmd+H).                                                        |
| `toggleShortcuts`    | Référence des raccourcis clavier (?, Ctrl/Cmd+/).                                            |
| `alignLeft`          | Aligner le texte à gauche (Ctrl/Cmd+L).                                                      |
| `alignCenter`        | Centrer le texte (Ctrl/Cmd+E).                                                               |
| `alignRight`         | Aligner le texte à droite (Ctrl/Cmd+R).                                                      |
| `alignJustify`       | Justifier le texte (Ctrl/Cmd+J).                                                             |
| `increaseFontSize`   | Augmenter la taille de police (Ctrl/Cmd+Maj+>).                                              |
| `decreaseFontSize`   | Réduire la taille de police (Ctrl/Cmd+Maj+<).                                                |
| `copyFormat`         | Copier la mise en forme (Ctrl/Cmd+Maj+C).                                                    |
| `pasteFormat`        | Coller la mise en forme (Ctrl/Cmd+Maj+V).                                                    |
| `newSlide`           | Nouvelle diapositive (Ctrl/Cmd+M).                                                           |
| `hyperlink`          | Insérer ou modifier un lien hypertexte (Ctrl/Cmd+K).                                         |
| `clearFormatting`    | Effacer la mise en forme des caractères (Ctrl/Cmd+Espace).                                   |
| `cycleSelectionNext` | Sélectionner l'élément suivant (Tab, dans la diapositive).                                   |
| `cycleSelectionPrev` | Sélectionner l'élément précédent (Maj+Tab, dans la diapositive).                             |
| `editText`           | Modifier le texte de l'objet sélectionné (Entrée, dans la diapositive).                      |
| `pasteSpecial`       | Collage spécial (Ctrl/Cmd+Alt+V).                                                            |

### Panneaux (`hiddenPanels`) {#panels-hiddenpanels}

| Id                   | Région                                                                                                                  |
| -------------------- | ----------------------------------------------------------------------------------------------------------------------- |
| `statusBar`          | La barre d'état sous le canevas (compteur de diapositives, zoom, boutons d'affichage).                                  |
| `slidesPane`         | Le rail des miniatures de diapositives à gauche.                                                                        |
| `inspector`          | L'inspecteur de format / propriétés à droite.                                                                           |
| `notes`              | Le panneau des notes du présentateur sous le canevas.                                                                   |
| `quickAccessToolbar` | La bande d'accès rapide de la barre de titre (enregistrer, annuler, rétablir, ...).                                     |
| `titleBar`           | La barre de titre au-dessus du ruban (nom du fichier, accès rapide, compte).                                            |
| `primaryToolbar`     | La ligne au-dessus des onglets du ruban (affichage des diapositives et de l’inspecteur, Présenter, paramètres, plus).   |
| `selectionPane`      | Le Volet Sélection et Affichage > Volet Sélection.                                                                      |
| `findReplace`        | Le panneau Rechercher et remplacer, Accueil > Rechercher / Remplacer et leurs raccourcis.                               |
| `accessibilityPane`  | Le panneau du vérificateur d'accessibilité, Révision > Vérifier l'accessibilité et Aide > Vérificateur d'accessibilité, ainsi que le résultat d'accessibilité dans la barre d'état. |
| `comparePane`        | Le panneau Comparer et Révision > Comparer.                                                                             |

### Fonctionnalités (`disabledFeatures`) {#features-disabledfeatures}

| Id              | Ce qu'il désactive                                                                                                        |
| --------------- | ------------------------------------------------------------------------------------------------------------------------- |
| `ai`            | L'assistant IA : bascule de la barre d'outils, panneau de discussion, entrées IA des menus contextuels, page Options IA.  |
| `collaboration` | Collaboration en temps réel : boutons, boîtes de dialogue et pages Fichier Partager et Diffuser.                          |
| `comments`      | Commentaires : l'entrée Ajouter un commentaire du menu contextuel et les groupes Commentaires d'Insertion et de Révision. |
| `presentMode`   | Points d'entrée du diaporama : l'onglet de ruban Diaporama.                                                               |
| `editPoints`    | Modifier les points : l'entrée Modifier les points du menu contextuel et le mode d'édition de points qu'elle ouvre.       |

### Boîtes de dialogue (`hiddenDialogs`) {#dialogs-hiddendialogs}

| Id                   | Ce qu'il supprime                                                                                           |
| -------------------- | ----------------------------------------------------------------------------------------------------------- |
| `options`            | Fichier > Options (la boîte de dialogue Paramètres) et l'entrée de l'onglet Fichier qui l'ouvre.            |
| `share`              | La boîte de dialogue Partager, son bouton de barre d'outils, la page et la carte Fichier > Partager.        |
| `broadcast`          | La boîte de dialogue Diffuser et son bouton.                                                                |
| `print`              | La boîte de dialogue Imprimer, la page et la carte Fichier > Imprimer.                                      |
| `export`             | La page Fichier > Exporter, ses cartes et le bouton Exporter.                                               |
| `hyperlink`          | La boîte de dialogue Insérer un lien hypertexte : Insertion > Lien, l'entrée de menu Lien et son raccourci. |
| `equation`           | L'éditeur d'équations et Insertion > Équation.                                                              |
| `pasteSpecial`       | La boîte de dialogue Collage spécial et son raccourci.                                                      |
| `slideTemplates`     | La galerie de modèles de diapositives et son entrée à la fin du menu Accueil > Nouvelle diapositive.        |
| `passwordProtection` | La boîte de dialogue de protection par mot de passe et la carte Protéger de Fichier > Informations.         |
| `signatures`         | La boîte de dialogue des signatures numériques et la carte Signatures de Fichier > Informations.            |

### Formats d'exportation (`hiddenExportFormats`) {#export-formats-hiddenexportformats}

| Id          | Format                                                                      |
| ----------- | --------------------------------------------------------------------------- |
| `pdf`       | Exportation au format PDF.                                                  |
| `png`       | Exportation de la diapositive actuelle au format PNG.                       |
| `video`     | Exportation de la présentation sous forme de vidéo.                         |
| `gif`       | Exportation de la présentation sous forme de GIF animé.                     |
| `json`      | Exportation de la présentation analysée au format JSON.                     |
| `copyImage` | Copie de la diapositive actuelle dans le presse-papiers sous forme d'image. |

### Capacités (`capabilities`) {#capabilities-capabilities}

| Id        | Ce que `false` supprime                                                                                              |
| --------- | -------------------------------------------------------------------------------------------------------------------- |
| `edit`    | Édition. `false` ouvre la présentation en lecture seule quelle que soit la prop d'édition.                           |
| `export`  | Exportation : équivaut à masquer la boîte de dialogue `export`.                                                      |
| `print`   | Impression : équivaut à masquer la boîte de dialogue `print`.                                                        |
| `share`   | Partage : masque les boîtes de dialogue `share` et `broadcast`.                                                      |
| `copy`    | Copie du contenu vers l'extérieur : Copier, Couper, Enregistrer comme image, leurs raccourcis et Copier comme image. |
| `present` | Présentation : équivaut à désactiver la fonctionnalité `presentMode`.                                                |
| `comment` | Commentaires : équivaut à désactiver la fonctionnalité `comments`.                                                   |

### Régions remplaçables (`regions`) {#replaceable-regions-regions}

| Id                  | Région                                                                                                                      |
| ------------------- | --------------------------------------------------------------------------------------------------------------------------- |
| `inspector`         | La colonne de l'inspecteur à droite (le volet, pas son état ouvert/fermé).                                                  |
| `slidesPane`        | Le rail des miniatures de diapositives à gauche.                                                                            |
| `notes`             | Le panneau des notes du présentateur sous le canevas.                                                                       |
| `statusBar`         | La barre d'état sous le canevas.                                                                                            |
| `dialog.options`    | Le corps de Fichier > Options (la boîte de dialogue Paramètres). Le contexte ajoute `options`, `setOption`, `resetOptions`. |
| `dialog.share`      | Le corps de la boîte de dialogue Partager.                                                                                  |
| `dialog.broadcast`  | Le corps de la boîte de dialogue Diffuser.                                                                                  |
| `dialog.print`      | Le corps de la boîte de dialogue Imprimer.                                                                                  |
| `backstage.home`    | Le corps de Fichier > Accueil.                                                                                              |
| `backstage.new`     | Le corps de Fichier > Nouveau.                                                                                              |
| `backstage.open`    | Le corps de Fichier > Ouvrir.                                                                                               |
| `backstage.info`    | Le corps de Fichier > Informations.                                                                                         |
| `backstage.save`    | Le corps de Fichier > Enregistrer.                                                                                          |
| `backstage.saveAs`  | Le corps de Fichier > Enregistrer sous.                                                                                     |
| `backstage.print`   | Le corps de Fichier > Imprimer.                                                                                             |
| `backstage.share`   | Le corps de Fichier > Partager.                                                                                             |
| `backstage.export`  | Le corps de Fichier > Exporter.                                                                                             |
| `backstage.close`   | Le corps de Fichier > Fermer.                                                                                               |
| `backstage.account` | Le corps de Fichier > Compte.                                                                                               |
| `backstage.options` | Le corps de Fichier > Options.                                                                                              |

### Outils de dessin (`hiddenDrawingTools`) {#drawing-tools-hiddendrawingtools}

| Id              | Outil               |
| --------------- | ------------------- |
| `freeformShape` | Forme libre : forme |
| `curve`         | Courbe              |

<!-- customization-reference:end -->
