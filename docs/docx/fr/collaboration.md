# Protocole de collaboration

Le composant web prend en charge deux modes de collaboration exclusifs : des étapes ProseMirror ordonnées par une autorité, et la fusion Yjs en option via une `CollabSession` détenue par l'application. Les deux utilisent le même éditeur et les six adaptateurs de frameworks. L'hôte gère le transport, l'authentification, la persistance et le moment de l'export.

## Démo en direct : deux fenêtres, n'importe quel framework

Une session n'est qu'un nom. Les deux volets ci-dessous sont des applications de démo distinctes, construites à partir de différents adaptateurs de frameworks (React et Vue), qui rejoignent la session `docs-collab` : le premier volet ouvre le document d'exemple et héberge la session, le second la rejoint par son nom et reçoit le document, chaque modification et le curseur de l'autre personne. Saisissez du texte dans l'un ou l'autre.

<iframe
	src="/ooxml/docx/demo/?sample=1&room=docs-collab&name=Ada"
	title="Hôte de session docx-viewer (React)"
	loading="lazy"
	style="width: 100%; height: 640px; border: 1px solid var(--vp-c-divider); border-radius: 8px"
></iframe>

<iframe
	src="/ooxml/docx/demo-vue/?room=docs-collab&name=Grace"
	title="Invité de session docx-viewer (Vue)"
	loading="lazy"
	style="width: 100%; height: 640px; border: 1px solid var(--vp-c-divider); border-radius: 8px; margin-top: 1rem"
></iframe>

### Associer deux frameworks quelconques

Chaque démo accepte `?room=<session>`. La fenêtre qui demande aussi `sample=1` héberge la session ; toute autre fenêtre avec le même `room` la rejoint, quel que soit le framework avec lequel elle a été construite. La [démo en direct](/fr/#live-demo) de la page d'accueil propose un sélecteur de framework pour chaque fenêtre, et dans deux onglets vous pouvez ouvrir, par exemple, `/demo-angular/?sample=1&room=my-room` et `/demo-svelte/?room=my-room`.

### Comment la démo procède, et pourquoi elle ne fonctionne que dans un seul navigateur

Le protocole de l'éditeur est neutre vis-à-vis du transport ; la démo fournit donc le transport : un `BroadcastChannel` nommé d'après la session. La fenêtre hôte exécute l'autorité de référence en mémoire (`createCollaborationAuthority`), ordonne les lots d'étapes de tous les participants et diffuse ceux qui sont acceptés ; un invité part du document initial de l'hôte et rejoue les lots acceptés, de sorte que le framework de chaque fenêtre n'a pas d'importance. Un `BroadcastChannel` relie les fenêtres, onglets et cadres d'un même profil de navigateur, et rien d'autre ; la session prend fin à la fermeture de la fenêtre hôte, et rien n'est persisté. Pour des personnes sur des machines différentes, votre application doit fournir le transport, l'autorité, l'identité et le stockage (voir plus bas).

Il existe aussi une [démo sur une seule page](/demo/collaboration.html){target="_self"} avec deux éditeurs dans la même page et un bouton **Pause delivery** pour essayer des modifications concurrentes ; ajoutez `?guest=vue` pour exécuter son second éditeur dans un autre framework.

## Ce qui est pris en charge, et ce qui ne l'est pas

| Pris en charge                                                                                           | Non pris en charge                                                                                                          |
| -------------------------------------------------------------------------------------------------------- | --------------------------------------------------------------------------------------------------------------------------- |
| Lots d'étapes ProseMirror ordonnés et validés par une autorité                                           | Un serveur hébergé, le réseau, l'authentification ou la persistance (l'hôte en est chargé)                                  |
| Fusion Yjs du texte et de la mise en forme, curseurs relatifs, fils de commentaires et annulation locale | Édition concurrente d'un même style ; fusion d'une même note, d'un même en-tête ou pied de page avec une version antérieure |
| Notes, en-têtes, pieds de page, mise en page, sauts de section et nouvelles listes, un par un            | Fusionner, fractionner, déplacer et répartir des cellules ; publipostage, thèmes et tables de référence                     |
| Une autorité de référence en mémoire pour les tests et la démo locale                                    |                                                                                                                             |

## Mode Yjs {#yjs-mode}

Chargez le même paquet DOCX source dans chaque éditeur, avec ses médias, styles, commentaires, notes et parties opaques. L'hôte fournit un `documentId` stable pour ce paquet et désigne exactement un créateur de salle. Cet identifiant est un contrat de l'hôte, pas un jeton d'authentification ni une somme de contrôle automatique du paquet.

```ts
import { createCollabSession, transportProvider } from 'ooxml-core/collab';

const session = createCollabSession({
	roomId,
	provider: transportProvider({ transport }), // Application-owned transport
	user: { name: 'Ada', role: 'collaborator' },
});
if (!session.synced) {
	await new Promise<void>((resolve) => {
		const off = session.on('synced', (synced) => {
			if (synced) {
				off();
				resolve();
			}
		});
	});
}
editor.startYjsCollaboration(session, {
	documentId: sourcePackageId,
	initializeIfEmpty: designatedCreator,
});
editor.publishPresence({ name: 'Ada', color: '#2563eb' });
```

Attendez la véritable synchronisation initiale du fournisseur, et non la barrière d'écriture à délai de grâce, avant de rejoindre la salle. Le créateur alimente une salle vide ; les autres participants adoptent le corps existant et les attributs de page et de section au lieu de les écraser par un instantané local. Un identifiant de document ou un format de salle qui ne correspond pas fait rejeter l'adhésion.

Lorsque la jonction lève une erreur, pour cette raison ou une autre, l'éditeur n'est dans aucune salle et a le document qu'il avait, avec son historique d'annulation : il peut rejoindre à nouveau ou ouvrir un autre document. La salle est alors telle qu'avant, ou elle a le document entier de son créateur, dont le prochain essai rejoint ce document. Rejoindre remplace le document qui était ouvert. La personne qui l'avait modifié en est [avertie](#notices) à ce moment-là, mais l'éditeur ne conserve pas les modifications : un hôte qui veut proposer une copie consulte `dirty` et appelle `save()` avant de rejoindre. Ce qui compte comme modification :

- Sont comparés le texte et son apparence, les images et les tableaux, la mise en page et la couleur de page, les en-têtes, pieds de page et notes de bas de page, l'activation du suivi des modifications, les commentaires avec leurs auteurs et leur état de résolution, et les listes par leurs niveaux, quels que soient leurs numéros.
- N'est pas comparé ce que la jonction ne remplace pas, comme les propriétés du document, le publipostage et le catalogue de styles.
- Rien n'est signalé quand le document est tel qu'il a été ouvert ou enregistré en dernier, y compris après une modification annulée, ou quand la salle dit la même chose. Le contenu que l'hôte ou l'assistant insère avec `replaceContent` est une modification.
- Pour une salle quittée, le document compte tel qu'il était alors, si la salle a tout ce qui y a été saisi et supprimé jusque-là. Ce qui a été saisi ou supprimé hors de portée de la salle, et n'y est jamais arrivé, est signalé, sauf si le document a été enregistré après avoir quitté la salle.
- Les documents sont comparés en entier. Si la salle a la même modification et davantage, l'avertissement est donné alors que rien n'est perdu. Il en va de même quand les deux ont suivi la même modification, chacune ayant son propre auteur et son propre horodatage.

`stopCollaboration()` quitte toujours la salle ; si le contenu de la salle ne peut plus être lu, un `document-error` le signale et le document affiché reste.
Une session d'autorité et une session Yjs ne peuvent pas piloter simultanément le même éditeur.

Le schéma Word partagé actuel initialise des salles `word-yjs-v3`. Chaque propriété directe modélisée d'une image, d'une référence de note, d'un marqueur de champ ou d'un saut possède un attribut indépendant au-dessus de sa base de propriétés importée. Les changements concurrents de propriétés différentes fusionnent, y compris la suppression d'une propriété ; l'annulation locale conserve les changements de l'autre auteur. Les conflits sur une même propriété suivent l'ordonnancement de Yjs. L'historique de mise en forme ne conserve encore qu'un instantané et qu'un auteur antérieurs par séquence de texte ; l'attribution complète des révisions concurrentes de plusieurs auteurs reste à terminer.

Ceci modifie la compatibilité des salles : la visionneuse mise à jour rejette les salles v1 et v2, et les anciens clients rejettent les salles v3. Les consommateurs du cœur qui utilisent d'anciens schémas peuvent encore employer des salles v1/v2 correspondantes, avec la seule rédaction de commentaires textuels. Pour mettre à niveau une salle persistée, exportez son DOCX actuel avec l'ancien client correspondant, chargez ce paquet dans les clients mis à jour et laissez le créateur désigné initialiser une nouvelle salle v3 vide. Maintenez tous les participants sur le schéma correspondant. L'adaptateur ne réécrit pas une salle active et ne migre pas automatiquement la persistance du fournisseur.

Le mode Yjs utilise la liaison stable pour Yjs 13, `y-prosemirror` 1.3.7. Les attributs racine du document disposent d'un mappage distinct, car la liaison ne les synchronise pas. Le texte, la mise en forme et les marques de révision suivies circulent dans le fragment du corps. Les parties d'images PNG, JPEG, GIF, BMP et SVG nouvellement insérées utilisent le routage d'actifs partagé du cœur avec des charges binaires brutes ; les noms sont uniques par client et les parties sont immuables. Les octets des images restent disponibles pour l'annulation/rétablissement et les exports après l'arrêt de la collaboration. Les actifs existants du paquet restent dans la source chargée correspondante de chaque éditeur. L'hôte contrôle toujours la synchronisation des exports et la persistance de la salle ; cela ne coordonne pas les enregistrements simultanés et ne prouve pas un export sans perte.

Le paramètre d'enregistrement du suivi des modifications circule lui aussi dans les transactions du document. Le basculer met à jour les pairs, participe à l'annulation/rétablissement local et s'exporte sous la forme `w:trackRevisions`. Rejoindre une salle compatible qui n'a pas ce paramètre conserve la valeur du paquet chargé jusqu'à ce qu'un participant la modifie. Les marques de révision conservent le nom de l'auteur de la modification et l'horodatage UTC de la transaction d'enregistrement. Les pairs conservent ces valeurs au lieu de réattribuer les modifications distantes ; les noms et horloges fournis par les clients n'authentifient ni l'auteur ni l'heure.

Ctrl/Cmd+Z et l'annulation du ruban utilisent l'historique Yjs local. L'édition ordinaire conserve aussi les enregistrements de fils et les ancrages dans des transactions annulables ; les instantanés locaux de fils sont exclus des attributs de document Yjs. Après l'arrêt de Yjs, ses fils actuels deviennent l'instantané de l'historique ordinaire. L'historique survit au détachement et au remontage de l'éditeur ; les vues déconnectées adoptent les changements au remontage. La présence (awareness) utilise des positions relatives pour le mappage des curseurs et des sélections, avec l'interface de curseur localisée existante. `publishPresence` met à jour le profil de présence et renvoie `null` en mode Yjs ; `leavePresence` efface le curseur. Le fournisseur transporte directement la présence, de sorte que `presence-send` et `receivePresence` restent des API du mode autorité.

`reconnectCollaboration()` redémarre le fournisseur Yjs en conservant le document partagé. `resyncCollaboration()` demande un échange d'état et renvoie `false` lorsque le fournisseur ne peut pas le faire. L'hôte peut aussi utiliser `session.connect()`, `disconnect()`, `peers()`, les abonnements d'état/synchronisation/erreur et `destroy()`. `stopCollaboration()` détache la liaison Word et conserve son contenu actuel et les nouveaux actifs d'images, y compris lorsqu'elle est démontée ; elle ne détruit pas la session détenue par l'hôte. Détruisez cette session lorsque l'hôte quitte la salle.

Les éditeurs en lecture seule et les rôles de lecteur reçoivent les mises à jour distantes tout en bloquant les écritures locales dans le document. Les rôles des clients sont indicatifs : appliquez aussi l'autorisation dans le serveur ou le fournisseur. Un amorçage complet du paquet reste à terminer.

### En-têtes, pieds de page, mise en page et tableaux {#headers-footers-page-setup-and-tables}

Les deux modes partagent les en-têtes, pieds de page et la mise en page entrée par entrée : le texte de chaque en-tête ou pied de page, celui qu'affiche une section, chaque saut de section et chaque réglage d'une section. La taille et l'orientation d'une page comptent pour un seul réglage, de même que la numérotation des lignes. Les modifications d'entrées différentes sont toutes conservées. De deux modifications simultanées d'une même entrée, une seule reste, la même pour tous, sauf dans le texte d'un en-tête, d'un pied de page ou d'une note : ce que plusieurs personnes y écrivent en même temps est assemblé lettre par lettre, avec la mise en forme et les cellules de tableau, comme dans le corps. Un en-tête utilisé par plusieurs sections a un seul texte dans toutes. Une nouvelle partie d'en-tête ou de pied de page reçoit un nom aléatoire (`word/header1839201746.xml`), de sorte que les parties créées en même temps restent distinctes. L'annulation ne reprend que ses propres modifications : d'un nouveau paragraphe dans une note ou un en-tête, ce que d'autres y ont écrit reste. Quand une personne modifie les lignes ou colonnes d'un tableau d'un en-tête, d'un pied de page ou d'une note pendant qu'une autre y écrit, les deux sont conservés ; de deux qui modifient les lignes en même temps, une disposition l'emporte, et le texte des nouvelles cellules de l'autre se trouve dans la dernière cellule. Un en-tête, pied de page ou note ouvert reste ouvert et montre ce qu'un coauteur y a changé.

Dans un tableau sans cellules fusionnées, chacun peut ajouter ou supprimer des lignes et des
colonnes pendant que les autres modifient le tableau. Le texte des cellules restantes est conservé.
Si une personne écrit dans une cellule pendant qu'une autre la supprime, annuler la suppression
rétablit le texte que voyait la personne qui l'a supprimée.

Dans une salle Yjs, lorsqu'une personne ajoute une ligne pendant qu'une autre ajoute ou supprime
une colonne, tout éditeur disposant de droits d'écriture peut compléter la ligne. Une cellule
vide en trop reste dans la salle pour recevoir les modifications tardives. Elle disparaît de
l'affichage et du fichier tant qu'elle reste vide. Dans une session par étapes, c'est l'éditeur
qui a ajouté la ligne qui la corrige.

Avant d'annuler l'ajout d'une ligne, d'une colonne ou d'un tableau où un coauteur a écrit,
l'éditeur demande confirmation. Il ne peut détecter que le texte déjà reçu. Avec le suivi
des modifications activé, les insertions et suppressions de lignes ainsi que les insertions
de colonnes sont enregistrées comme dans un document à un seul auteur.

Dans une salle Yjs, si deux personnes suppriment chacune l'une des deux dernières lignes ou
colonnes d'un tableau du corps du document, le tableau disparaît de l'éditeur et du fichier
enregistré. Chacune peut choisir **Annuler** pour récupérer ses cellules et leur texte.
Si les deux annulent, les lignes ou colonnes reprennent leur ordre initial. Tous les participants
doivent utiliser un éditeur à jour. Une version antérieure peut supprimer de la salle un tableau
sans lignes avant que quiconque puisse annuler.

Si les plages supprimées se chevauchent, la première annulation rétablit aussi leur partie
commune. Par exemple, si vous supprimez les lignes 1 et 2 pendant qu'un coauteur supprime
les lignes 2 et 3, votre annulation rétablit les lignes 1 et 2. Si le coauteur annule aussi,
la ligne 3 revient et la ligne 2 n'apparaît qu'une fois. Si vous modifiez chacun votre copie
de la ligne 2 hors ligne, l'éditeur conserve les deux versions lorsqu'elles diffèrent.

Vous pouvez insérer une ligne ou une colonne à côté de celle que vous avez rétablie
avant de vous reconnecter. L'ajout reste en place. Si vous et un coauteur apportez des
modifications différentes à une colonne rétablie hors ligne, l'éditeur conserve les deux
colonnes entières. Les cellules inchangées de cette colonne apparaissent deux fois pour
que les colonnes à leur droite restent alignées.

L'éditeur met à jour la grille du tableau juste après l'annulation. Si votre code lance une
commande de colonne aussitôt après avoir annulé une suppression de colonne en mode collaboratif,
attendez d'abord une microtâche (`await Promise.resolve()`). Sinon, l'éditeur peut refuser la
commande. Les clics et les frappes distincts laissent déjà le temps à cette mise à jour.

La fusion, le fractionnement et le déplacement de cellules restent désactivés, avec leur motif, comme les commandes de lignes et de colonnes d'un tableau à cellules fusionnées. La fusion déplace du texte d'une cellule à une autre, et ce qu'un coauteur saisirait entre-temps dans la première serait perdu. Le fractionnement laisse des cellules de largeurs différentes, dont les lignes et colonnes ne concordent plus quand deux personnes les modifient en même temps.

Un éditeur d'une version antérieure dans la même session a chaque en-tête, pied de page et note en entier. Ce qui y est écrit pendant qu'il écrit dans le même peut ne conserver qu'une version, comme avant ; ce qu'il écrit après avoir le texte des autres est conservé, et tout le monde voit la même chose.

### Listes {#lists}

Dans une salle Yjs, une liste créée par un collage, les boutons de liste, la saisie de `1. ` ou un bloc de construction est partagée avec sa définition : tous voient ses numéros ou puces et peuvent l'enregistrer. Chacune de ces listes a un identifiant tiré au hasard entre 2^30 et 2^31 - 1 (tiré à nouveau tant que la salle ou le fichier ouvert l'a déjà), de sorte que deux personnes qui commencent des listes en même temps en obtiennent deux. La liste conserve cet identifiant tant que le document est ouvert : dans le texte, les notes, les en-têtes, pieds de page et zones de texte, dans la mise en forme suivie, à travers l'annulation, et dans ce qui est copié et collé au sein de la salle.

Un fichier a, lui, de petits numéros. L'enregistrement, l'export PDF, `documentModel` et `document-change` donnent à ces listes les numéros suivant ceux du fichier ouvert, dans l'ordre de leurs identifiants. Ainsi les fichiers de tous ceux qui ont les mêmes listes ont les mêmes numéros. Une liste qui n'a pas pu être partagée ne figure que dans le fichier de son auteur et y décale les numéros ; et quand une salle en contient plus de 4 000 (les éditeurs n'en mettent pas autant, sauf s'ils étaient séparés), qui a lesquelles dépend de ce qui leur est parvenu en premier. Un numéro peut être différent dans le fichier suivant quand quelqu'un ajoute une liste entre-temps. Une liste d'un tel modèle indique aussi son identifiant, sous `roomId` dans `numberingCatalog.nums`. Laissez-le en modifiant le modèle et rendez-le avec `applyDocumentModel` après la session : la liste reste alors la même. Un hôte qui enregistre lui-même un tel modèle utilise le `LoadedDocument` que la session a ouvert, et non celui d'un fichier enregistré entre-temps : la même liste peut y avoir un autre numéro, et l'enregistrement refuse un modèle qui modifie une définition de son fichier.

Tout le monde dans une salle ouvre le même fichier, ou reçoit le même `documentModel`. Un fichier enregistré pendant la session n'est pas le même : il lui manque les images supprimées d'ici là, et si l'une revient par Annuler, la personne qui a ouvert ce fichier pour rejoindre ne peut pas enregistrer. Les listes qu'il a alors ne sont pas envoyées et conservent leurs numéros. Une liste que le créateur de la salle a faite depuis est transmise aux autres. Quiconque rejoint une salle prend ses listes : une liste créée avant de rejoindre et absente du document ouvert est laissée de côté, ainsi que le texte pour lequel elle a été créée. Un bloc de construction fait à partir d'un tel texte omet sa liste à l'insertion, et l'éditeur signale qu'il manque quelque chose. La personne qui crée une liste qui ne peut pas être partagée, parce que la salle a atteint son maximum de listes ou que la liste est trop grande, en est [avertie](#notices). Les autres aussi, qui voient ces paragraphes sans numéros ni puces et dont les fichiers ne les rangent dans aucune liste.

Il en va de même de tout paragraphe dont personne n'a défini la liste. Il est enregistré avec le numéro 0, qui n'est aucune liste, car une autre liste pourrait obtenir son numéro dans le fichier. Seul ce que le fichier ouvert lui-même nomme sans définition est enregistré tel quel, et aucune liste de la salle ne reçoit ce numéro. La seule exception est un fichier que la version 3.0.0 a enregistré depuis cette salle : ce qu'il nomme est une liste que la salle définit, affichée et enregistrée comme telle. Le collage de texte laisse de côté une liste non définie ici, même s'il a été coupé dans le même document. Un paragraphe glissé dans le corps, ou dans un en-tête, un pied de page ou une note, reste dans sa liste.

Une définition ne change plus une fois dans la salle : une entrée des données partagées (`docx:lists`) porte la définition entière dans sa clé. Supprimer une entrée, ce qu'aucun éditeur ne fait, ne change rien pour ceux qui ont la liste. Qui rejoint ensuite ne voit ni numéros ni puces dans ces paragraphes et les enregistre comme paragraphes sans liste. Un éditeur défectueux ou malveillant peut donner une seconde définition pour un identifiant, de même que deux personnes séparées qui ont tiré le même, avec une chance sur un milliard. Tous les éditeurs utilisent alors celle dont la clé est triée en premier, y compris ceux qui rejoignent plus tard, et aucun paragraphe n'est modifié. Si cette entrée est à nouveau supprimée, les présents la conservent et les suivants obtiennent l'autre.

Les versions d'`ooxml-core` jusqu'à 3.0.0 ne connaissent pas les listes partagées, mais peuvent être dans la même salle. La personne qui en utilise une voit les listes des autres comme des paragraphes sans numéros ni puces. Un fichier qu'elle enregistre nomme ces listes par leurs longs identifiants, sans définition ; ils tiennent dans un entier signé de 32 bits. Une liste qu'elle crée a un petit numéro et une définition dans son seul éditeur : les autres n'y voient ni numéros ni puces et enregistrent les paragraphes sans liste. Pour les listes d'une salle, tout le monde a besoin de la version actuelle.

Chaque titre suit pour tous la liste choisie pour lui en dernier. Les titres qu'une nouvelle liste ne numérote pas gardent la leur, de sorte que deux titres peuvent avoir deux listes. Quand deux personnes choisissent en même temps des listes pour les mêmes titres, l'une des deux l'emporte pour tous. Un style de liste, comme Liste numérotée, garde la première liste reçue.

Une puce image parvient aux autres sous la forme du caractère qui l'accompagne. Annuler la liste laisse sa définition dans la salle. Une définition venant de l'éditeur d'un coauteur est vérifiée (champs connus, dans les limites, au plus 2 000 listes) et écartée quand elle n'en est pas une. En mode d'étapes d'autorité, les définitions ne sont pas partagées : une liste qui y est créée n'affiche son marqueur que dans l'éditeur qui l'a faite. Les autres enregistrent ses paragraphes sans liste, ou dans une liste à eux ayant le même numéro.

### Paragraphes déplacés {#moved-paragraphs}

Un paragraphe glissé dans une salle Yjs est retiré puis réinséré, comme avec couper-coller. Ce que d'autres saisissent en même temps dans les paragraphes voisins reste où ils l'ont saisi. Ce qu'ils saisissent dans le paragraphe déplacé lui-même avant que le déplacement leur parvienne est perdu. Un paragraphe que deux personnes déplacent en même temps existe deux fois, en entier. Celui qu'une personne déplace pendant qu'une autre le supprime reste, à sa nouvelle place. Le tri replace la plupart des paragraphes sélectionnés, il compte donc comme un déplacement ; monter ou descendre un titre en mode Plan déplace, des deux parties qui échangent leurs places, celle qui a le moins de paragraphes. Une copie laisse sa source telle quelle, où qu'elle soit placée. Dans une cellule de tableau, un paragraphe glissé est encore écrit comme une modification du texte à sa place : deux personnes qui le font en même temps peuvent mélanger les lettres de deux paragraphes.

### Avertissements {#notices}

Quand quelque chose dans un document partagé n'est pas ce qu'on attendrait, l'éditeur le dit dans une barre sous le ruban et déclenche `document-warning`. L'événement est annulable : `event.preventDefault()` empêche la barre, pour un hôte qui affiche le texte lui-même. Voici les avertissements, par les constantes qu'`ooxml-core/collab` exporte pour leur texte anglais :

| Constante                   | Adressé à                                                                                                                            | Quand                                                                                                                           |
| --------------------------- | ------------------------------------------------------------------------------------------------------------------------------------ | ------------------------------------------------------------------------------------------------------------------------------- |
| `LEFT_OUT_MESSAGE`          | Tous ceux dont l'éditeur a écarté du contenu d'un coauteur                                                                           | Une fois par session, et une fois de plus quand le fichier est enregistré sans lui                                              |
| `DRAWINGS_AS_TEXT_MESSAGE`  | La personne qui enregistre un fichier qui ne peut pas contenir le dessin d'un coauteur                                               | Une fois par fichier                                                                                                            |
| `LIST_NOT_SHARED_MESSAGE`   | La personne qui a créé une liste qui ne peut pas être partagée                                                                       | Une fois par session                                                                                                            |
| `LIST_NOT_RECEIVED_MESSAGE` | Les autres, qui ont des paragraphes dans une liste sans sa définition                                                                | Une fois par session, après 10 à 20 secondes dans une salle joignable. Une définition arrivée tard ne donne aucun avertissement |
| `CHANGES_REPLACED_MESSAGE`  | La personne qui rejoint avec des modifications que le document de la salle n'a pas ; ce qui compte est décrit [ci-dessus](#yjs-mode) | Immédiatement à la jonction, aussi quand un créateur réessaie et rejoint la salle du premier essai                              |

Le détail de l'événement est le texte dans la langue de l'éditeur ; un enregistrement peut énoncer les deux premiers en un seul événement. Pour réagir à l'un d'eux :

```ts
import { CHANGES_REPLACED_MESSAGE } from 'ooxml-core/collab';
import { translateCollabText } from 'ooxml-core/i18n';

editor.addEventListener('document-warning', (event) => {
	if (event.detail !== translateCollabText(CHANGES_REPLACED_MESSAGE, editor.locale)) return;
	event.preventDefault();
	offerEarlierVersion(event.detail); // Yours.
});
```

### Valeurs vérifiées {#values-that-are-checked}

Ce qu'envoie l'éditeur d'un coauteur est vérifié, dans le corps comme dans une note, un en-tête, un pied de page ou la mise en page. Une valeur que le document ne peut pas contenir est écartée du modèle, et donc de ce que vous enregistrez ou imprimez, et l'éditeur [le signale](#notices). La valeur elle-même reste dans le document partagé. Les thèmes, styles, réglages de publipostage et la mise en page sont vérifiés de la même façon : ce qui n'est pas une couleur, une police, un format ou un réglage reste tel que le document l'avait avant, un saut de section qui se termine sur un tableau est écarté, et un document garde toujours une section. Un en-tête ou pied de page dont la partie porte un nom qu'aucune partie d'un fichier ne peut avoir, ou que porte une autre partie, est enregistré avec son texte sous un nom libre. Une image dont les données n'arrivent jamais est enregistrée sous forme de son texte.

La forme, la zone de texte et l'apparence d'un dessin sont également vérifiées avant que la page ne les dessine. Un dessin est tracé sans remplissage, trait, effet, tracé ou membre de groupe illisible, une image sans bordure, effet, rognage, contour ou rotation illisible, et un WordArt hérité sans un texte plus long qu'un fichier ne peut en contenir. Un dessin dont la forme n'en est pas une n'est ni dessiné ni enregistré, pas plus que de l'encre sans traits. Les données d'un graphique et d'un SmartArt ne sont pas vérifiées champ par champ : si elles bloquaient un enregistrement, le dessin est écrit sous forme de son texte.

Les éditeurs d'une version antérieure peuvent rester dans la salle, mais ne connaissent ces listes qu'entières. Ce qu'un tel éditeur modifie dans l'une remplace toute la liste telle qu'il l'a vue en dernier : une modification faite au même moment par quelqu'un d'autre sur une autre entrée peut être perdue. Utilisez une seule version dans une salle pour conserver les deux.

Les nouvelles salles Yjs partagent aussi les ancrages de commentaires, les réponses, la résolution et la suppression via le volet de révision existant. Le créateur alimente les commentaires chargés. Chaque commentaire possède des attributs de texte indépendants, des plages relatives à l'élément et un enregistrement ; les réponses concurrentes conservent leurs propres identifiants. La résolution utilise l'ordonnancement des conflits des cartes Yjs. Supprimer une racine masque ses réponses, y compris celles écrites en même temps hors ligne. L'annulation restaure ensemble la racine et son ancrage et révèle les réponses survivantes ; l'annulation de chaque auteur conserve les opérations des autres. L'export capture les derniers fils partagés même lorsque l'éditeur est détaché.

Les salles v3 portent une capacité de commentaire `inline-relative-v1` dans leur table d'identités Word. Les images, sauts, références de notes et marqueurs de champs conservent des ancrages indépendants malgré les ajouts et suppressions concurrents, les modifications du texte voisin et l'annulation locale. Les ancrages importés alimentent ces plages lors de la création d'une nouvelle salle. Commenter le résultat ou un marqueur d'un champ complexe équilibré couvre le champ entier, conformément au comportement natif de Word enregistré. Les salles héritées correspondantes conservent leur capacité `independent-v1` limitée au texte.
Les salles compatibles qui en sont dépourvues conservent leurs commentaires chargés et désactivent leur modification. Créez une nouvelle salle à partir d'un instantané canonique enregistré pour effectuer la mise à niveau ; ne changez pas la capacité d'une salle active. Le mode d'étapes d'autorité ne synchronise pas les métadonnées de commentaires, de sorte que la modification des commentaires y reste désactivée. Ces comportements client ne fournissent ni autorisation côté serveur, ni persistance durable, ni notifications, ni attribution de tâches. Une mention (`customization.people`) est le nom de la personne dans le commentaire, avec un lien vers son adresse e-mail quand l'hôte en fournit une : personne n'est notifié.

Essayez la [démo Yjs à deux pairs](/demo/collaboration.html?mode=yjs){target="_self"}. Ses actions Pause delivery, Reconnect providers et Resync providers exercent la récupération en mémoire. Elle ne fournit ni réseau de production ni stockage durable.

## La propriété `collaboration`

Dans le cas courant, `<docx-editor>` accepte le même contrat d'intégration déclaratif que les éditeurs Excel, PowerPoint et Visio (`CollaborationOptions` dans `ooxml-core/collab` ; les alias Word sont `DocxCollaborationOptions` et `DocxCollaborationState`). C'est une fine couche au-dessus du mode Yjs décrit plus haut : vous n'avez ni à créer une session, ni à l'attendre, ni à choisir un `documentId` :

```ts
editor.collaboration = {
	roomId: 'q3-report',
	serverUrl: 'wss://example.com/collab',
	user: { name: 'Ada' },
	intent: 'create',
};
editor.addEventListener('collaboration-change', (event) => render(event.detail)); // { active, roomId, status, synced, people }
editor.collaboration = null; // or editor.stopCollaboration()
```

- Le transport est le premier parmi `session` (la vôtre, jamais détruite par l'éditeur), `provider`, `serverUrl`, sinon un BroadcastChannel entre onglets d'un même navigateur. Une session ouverte par l'éditeur lui-même est détruite quand il la quitte.
- `user.name` vaut par défaut `reviewAuthor` ; un `user.role` égal à `viewer` bloque les modifications locales (à titre indicatif, comme plus haut).
- `collaborationState` et `collaboration-change` rendent compte de toute liaison Yjs, y compris celle démarrée avec `startYjsCollaboration`. `reconnectCollaboration()` relance la connexion. Les échecs arrivent sous forme de `document-error`.
- `stopCollaboration()` sans argument efface aussi la propriété. L'argument `discardPending` du mode autorité est inchangé.
- Charger ou remplacer le document fait d'abord quitter la salle, puis la rejoint ensuite (l'API impérative lève toujours "Stop collaboration before replacing the document."). La jonction attend qu'un document soit monté et qu'il ne soit pas en cours de chargement.

Limites assumées :

- Le nom de la salle est le `documentId` Word. Rien ne vérifie que chaque fenêtre a chargé le même paquet source ; cela reste votre contrat.
- **Deux créateurs entrent en concurrence.** Avec la valeur par défaut `intent: 'create'`, une fenêtre initialise une salle vide. Si plusieurs fenêtres ouvrent une salle vide au même instant, chacune l'initialise et la salle contient finalement les deux corps. Donnez `create` à une seule fenêtre et `intent: 'join'` aux autres ; ce dernier n'initialise jamais et signale `document-error` si la salle est toujours vide après la synchronisation.
- Un créateur attend le premier échange avec la salle, ou l'ouverture de la barrière d'écriture (quelques secondes) lorsqu'il est seul sur un maillage sans serveur ; dans ce second cas, il initialise sans avoir vu la salle, si bien qu'un serveur lent dont le contenu arrive plus tard est initialisé deux fois. Utilisez un serveur ou `join` lorsque cela compte.
- Après avoir quitté puis rejoint la salle autour d'un chargement, une `session` détenue par l'hôte conserve le contenu antérieur de la salle, qui l'emporte sur le document nouvellement chargé ; une session détenue par l'éditeur repart de zéro.
- La couche Yjs n'ajoute ni autorisation côté serveur ni persistance.

## Charger la collaboration uniquement au partage du document {#loading-collaboration-only-when-a-document-is-shared}

La collaboration requiert Yjs, y-prosemirror, `prosemirror-collab` et `ooxml-core/collab`. `ooxml-ui/docx` les charge avec l’éditeur, de sorte que `startCollaboration` et `startYjsCollaboration` sont disponibles immédiatement. Pour ne les charger qu’au partage, importez le même `<docx-editor>` depuis `ooxml-ui/docx/editor`.

```ts
import { prepareDocxCollaboration, registerDocxEditor } from 'ooxml-ui/docx/editor';

registerDocxEditor();
// ... plus tard, lors du partage :
await prepareDocxCollaboration();
editor.startYjsCollaboration(session, { documentId: sourcePackageId });
```

La propriété `collaboration` charge le code avant de rejoindre la salle. Le premier événement `collaboration-change` est émis après le chargement. Avec le point d’entrée allégé, appeler `startCollaboration` ou `startYjsCollaboration` avant la fin de `prepareDocxCollaboration()` déclenche une erreur. Consultez [`ooxml-core/collab/light`](https://github.com/ChristopherVR/ooxml/blob/main/docs/shared/collab.md) pour les fonctions chargées sans Yjs.

## Protocole

Le composant web expose `startCollaboration`, `getPendingCollaboration`, `receiveCollaboration` et `stopCollaboration`. Les hôtes peuvent utiliser `createCollaborationAuthority(model, options)` pour créer l'autorité de référence en mémoire, avec le même schéma et la même conversion de modèle que l'éditeur.

## Flux côté client et côté hôte

Tous les participants qui éditent le même document utilisent le même `sessionId` ; chaque incarnation d'un éditeur utilise un `clientId` unique. Réutiliser un identifiant de client peut amener les pairs à prendre les étapes des autres pour des accusés de réception. Tous les participants doivent utiliser le même schéma et le même document initial. Pour rejoindre une autorité existante, initialisez le client avec sa version actuelle et son document canonique :

```ts
const client = new CollaborationClient({ sessionId, clientId, version: currentVersion });
const state = EditorState.create({ doc: canonicalDoc, plugins: [history(), client.plugin] });
```

Pour l'élément personnalisé, appelez `editor.startCollaboration({ sessionId, clientId, version })` après avoir chargé l'instantané de modèle correspondant. Gardez chaque récepteur monté tant qu'il participe : `receiveCollaboration` s'applique via la vue vivante de l'éditeur. Écoutez `collaboration-send` ; soumettez chaque `StepBatch` à l'autorité et remettez son lot accepté à chaque éditeur avec `receiveCollaboration(batch)`. Les rejets tels que `stale`, `out-of-order` ou `wrong-session` doivent déclencher une récupération au niveau de l'hôte plutôt que d'être ignorés silencieusement.

Après des transactions locales, appelez `client.createPendingBatch(state)`. Elle renvoie `null` s'il n'y a aucune étape non confirmée, et sinon une enveloppe immuable. Réessayez exactement cette enveloppe jusqu'à ce que l'autorité l'accepte ; ne lancez pas une autre requête tant qu'une est en cours. La méthode renvoie la même enveloppe jusqu'à la réception de son lot accepté correspondant, ou jusqu'à ce que plus rien n'y ait sa place dans le document : une autorité rejette un lot dont tout le texte a été saisi dans ce que quelqu'un d'autre a supprimé (`rebase-conflict`), et une fois cette suppression reçue, le client continue avec ce qui a été saisi depuis. D'un lot qui n'a perdu qu'une partie, l'autorité valide le reste.

L'hôte soumet l'enveloppe à son autorité et relaie le `batch` accepté à tous les participants, y compris l'expéditeur. La `version` d'un lot accepté est la version de l'autorité immédiatement avant les étapes du lot. Les participants transmettent l'enveloppe à `client.receive(state, batch)`. Lorsque le statut est `applied`, distribuez la transaction renvoyée par le chemin habituel de mise à jour d'état de l'éditeur. Ainsi, les mises à jour ordinaires du modèle, les événements d'état et le comportement d'enregistrement s'exécutent aussi pour les changements distants. L'application de lots distants ne consulte pas le réglage de lecture seule de la vue ; ce réglage ne bloque que les modifications locales.

Relayez chaque étape telle quelle. Une étape qui définit les commentaires, notes, en-têtes ou pieds de page contient la liste entière, un champ `own` nommant les entrées qu'elle a modifiées et un champ `from` avec le texte qu'avaient auparavant ces notes, en-têtes et pieds de page. Les éditeurs ont besoin de `own` pour rétablir ce que la liste d'un autre auteur, écrite au même moment, a laissé de côté, et de `from` pour assembler ce que deux auteurs ont écrit dans un même texte. Une autorité qui reconstruit les étapes doit conserver les deux (`CollaborationAuthority` le fait). Sans eux, des modifications qui se croisent peuvent encore être perdues.

Le protocole accepte au plus 500 étapes et 1 000 000 de caractères JSON sérialisés par lot. `createPendingBatch` envoie davantage, après une longue période sans connexion, sous forme de plusieurs lots successifs ; une seule étape plus longue à elle seule ne peut pas être envoyée. L'implémentation de référence `CollaborationAuthority` est une implémentation d'ordonnancement et de rebasage en mémoire. Elle accepte les requêtes de la version courante et fait passer les requêtes périmées à travers les étapes acceptées intermédiaires. Son historique par défaut conserve 2 000 étapes, et elle met en cache 5 000 accusés de réception de requêtes pour les nouvelles tentatives. Une requête périmée plus ancienne que l'historique conservé est rejetée ; une version future est rejetée comme hors séquence. Le client mémorise les 1 000 derniers identifiants de lots reçus pour ignorer les doublons. Les hôtes doivent prévoir un rattrapage ou un rechargement depuis leur instantané canonique après un trou, une version expirée ou un lot trop volumineux rejeté.

## Présence

`PresenceClient` fournit un canal transitoire distinct pour les noms, couleurs, curseurs et sélections des pairs. Il n'utilise ni ne modifie le flux d'étapes du document. Ajoutez son `.plugin` à côté du plugin de collaboration. `publish(state, { name, color })` renvoie un message pour le transport de l'hôte, ou `null` tant que des étapes locales du document attendent un accusé de réception. `leave(state)` renvoie un message de retrait. Après la réception d'un message, distribuez la transaction issue de `receive(state, message)` lorsque son statut est `applied` ; ignorez `duplicate` et récupérez après `stale`, `out-of-order` ou `wrong-session` selon la politique de l'hôte.

Les messages de présence portent l'identifiant de session partagé, l'identifiant du client expéditeur, la version de collaboration validée et une séquence strictement croissante par expéditeur. Relayez les messages dans l'ordre et republiez après l'accusé de réception d'une modification ; les positions sont définies par rapport à la version validée du message. Le plugin fait suivre aux curseurs et sélections existants les transactions ultérieures du document, y compris les modifications reçues pendant que l'éditeur est en lecture seule. Il accepte des noms de 80 caractères imprimables au plus, des couleurs issues de `PRESENCE_PALETTE` et au plus 100 pairs visibles. Les hôtes doivent limiter le débit et faire expirer les pairs déconnectés dans leur couche de transport. La présence n'est ni persistée, ni authentifiée, ni incluse dans l'export DOCX.

## Identités stables

Pour l'élément personnalisé partagé, la présence est activée par `startCollaboration` :

```ts
import { PRESENCE_PALETTE } from 'docx-vanilla-viewer';

editor.addEventListener('presence-send', (event) => {
	transport.sendPresence(event.detail); // Application-owned transport
});
editor.publishPresence({ name: 'Ada', color: PRESENCE_PALETTE[0] });
// Incoming messages: editor.receivePresence(message)
// Explicit departure: editor.leavePresence()
```

L'élément republie son profil enregistré après les changements de sélection et les accusés de réception de modifications. Il renvoie `out-of-order` pour les positions de sélection entrantes tant que des modifications locales sont en attente ; l'hôte peut demander une présence à jour après la synchronisation. Les messages de départ ne contiennent aucune position et peuvent retirer un pair à une autre version du document, tout en appliquant les contrôles de session et de séquence de l'expéditeur.

Les identifiants de paragraphes et de tableaux font partie du contenu du document et circulent dans les étapes ProseMirror. Pour les transactions locales, utilisez `repairCollaborativeDocumentIds(state, clientId, idGenerator)` plutôt que l'utilitaire de réparation d'identifiants non collaboratif. Créez `idGenerator` une seule fois avec `createCollaborationIdGenerator(clientId)` et réutilisez-le pendant toute la durée de vie de cet éditeur ; cela évite la réutilisation d'identifiants après suppression et place dans un espace de noms les identifiants de tableaux, de cellules et de paragraphes insérés localement. L'hôte doit attribuer un identifiant de client distinct à chaque incarnation active d'un éditeur ; l'identifiant de session et l'identifiant de client sont des identifiants de protocole, pas des justificatifs d'identité.

`stopCollaboration()` exige que les modifications en attente soient acquittées. Si l'hôte les abandonne volontairement, appelez `stopCollaboration(true)` pour ignorer explicitement la file de transport locale. Une déconnexion ou un démontage ne doit pas être considéré comme un accusé de réception ; conservez l'instantané et la version canoniques, puis reprenez ou récupérez selon la politique de transport de l'hôte.

## Responsabilités de l'autorité et limites

L'application hôte gère le transport, l'authentification et l'autorisation, le stockage durable, la distribution des instantanés, l'identité des clients, la politique de reconnexion et le moment de l'export. L'autorité en mémoire est utile pour les tests et une démo locale, pas comme serveur multiprocessus ou de production. L'export DOCX doit utiliser un modèle canonique suffisamment synchronisé si l'application a besoin de sémantiques d'enregistrement partagé ; cette bibliothèque ne coordonne ni les verrous de fichiers ni les exports simultanés. Un hôte qui enregistre un modèle qu'il a lui-même construit à partir de `CollaborationAuthority.doc` ou de `WordYjsCollaboration` le fait d'abord passer par `withOwnMarkup(model, ownMarkup(startingModel))` d'`ooxml-core/docx/ui`, comme le fait l'éditeur : le balisage que l'enregistrement recopie tel quel ne reste que là où le document de départ l'avait. Ainsi, une personne qui rejoint un document que son hôte a créé avec Comparer enregistre sous forme de texte les SmartArt et objets inconnus apportés par la comparaison, de même qu'une équation contenant plus qu'une formule, comme un lien ; le fichier de l'hôte les conserve. Les pairs distants ne reçoivent que des étapes ProseMirror prises en charge par le schéma, et l'autorité valide ces étapes avant de les accepter. Parmi les commandes structurelles de tableau, seul l'ajout d'une ligne fonctionne pendant la collaboration, car les autres remplacent le tableau en bloc ; des transactions granulaires au niveau des cellules sont nécessaires avant de les activer en toute sécurité.

Les liens pris en charge vers des images en ligne, des sauts et des notes sont portés par des attributs de séquence de texte, de sorte que leur import ou leur modification ne dépend pas de marques d'élément que Yjs abandonne. La boîte de dialogue Lien lit et modifie ces cibles via les mêmes commandes du cœur que pour les liens de texte ordinaires. Le changement de cible et la suppression sont synchronisés et prennent en charge l'annulation locale par l'auteur ; les médias d'images partagés restent disponibles dans les exports DOCX. Les liens d'équations et l'attribution des révisions de liens hypertexte restent hors de cette prise en charge.
