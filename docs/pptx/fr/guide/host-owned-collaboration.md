---
title: Collaboration gérée par l'hôte
description: Fournir un document Yjs, une conscience et un état de synchronisation existants, sans donner à la visionneuse la propriété du transport.
---

# Collaboration gérée par l'hôte

Utilisez `collaboration.externalSession` lorsque votre application gère déjà l'authentification, un fournisseur Yjs, le stockage hors ligne ou une connexion partagée. React, Vue, Angular, Svelte et Vanilla acceptent le même contrat. La visionneuse gère son schéma de diapositives et la présence ; l'hôte gère la connexion, la reconnexion, l'autorisation et la durée de vie des ressources.

```ts
import type { CollaborationConfig, ExternalCollaborationSession } from 'pptx-react-viewer';

// These resources and the store belong to your application, not to a viewer mount.
const session: ExternalCollaborationSession = {
	doc: hostDocument,
	awareness: hostAwareness,
	getSnapshot: () => connectionStore.getSnapshot(),
	subscribe: (listener) => connectionStore.subscribe(listener),
};

const collaboration: CollaborationConfig = {
	roomId: 'presentation-123',
	serverUrl: '', // Required by the shared config, but unused for an external session.
	userName: 'Alice',
	sessionIntent: 'join',
	externalSession: session,
};
```

Importez les types depuis le package de votre framework. Passez `collaboration` à sa prop ou option habituelle de visionneuse. Le document doit être un véritable `Y.Doc` ; la conscience (awareness) doit appartenir à ce document. Gardez l'objet de session stable et notifiez les abonnés lorsque `status` ou `synced` changent. Un abonnement renvoie une fonction de désabonnement.

L'hôte et la visionneuse doivent résoudre le même runtime Yjs. La visionneuse laisse Yjs en dehors de son bundle et le déclare comme peer optionnelle. Installez `yjs` dans l'application pour la collaboration intégrée comme pour la collaboration gérée par l'hôte :

```sh
npm install yjs
```

La visualisation et l'édition ordinaires sans collaboration ne nécessitent pas cette peer. L'hôte installe aussi le fournisseur et l'implémentation de conscience de son choix. Dédoublonnez Yjs si votre arbre de dépendances contient plusieurs versions : les types issus de copies d'exécution distinctes ne peuvent pas être mélangés en toute sécurité.

## Vérifier les modifications non publiées avant l'enregistrement {#checking-unpublished-edits-before-saving}

Importez `tryRebaseSlides` depuis `ooxml-core/pptx/editor/render/collaboration-reconcile` pour vérifier les modifications de diapositives et de formes existantes. Transmettez, dans cet ordre, les diapositives que vous avez lues, votre copie modifiée et les diapositives actuelles de la salle. Contrairement à `rebaseSlides`, cette vérification ne renvoie pas de présentation lorsqu'elle ne peut pas confirmer les deux modifications.

- `status: 'merged'` fournit `slides`, y compris lorsqu'il n'y a aucun changement. Des champs distincts peuvent changer indépendamment. Dans un même segment de texte dont la mise en forme est inchangée, des modifications de mots indépendantes peuvent aussi être fusionnées.
- `status: 'conflict'` indique le premier `slideId` à examiner, avec `elementId` et `field` facultatifs. Les champs imbriqués et les changements portant sur plusieurs segments de texte enrichi sont vérifiés comme des champs entiers : même des changements compatibles peuvent donc nécessiter un examen.
- `status: 'unsupported'` signifie que l'identité ou l'ordre est ambigu, qu'un élément a changé de type ou que les entrées n'ont pas pu être lues. Les identifiants de l'éditeur peuvent être réutilisés selon la position après un rechargement. Chaque diapositive doit aussi avoir un `slideId` natif unique, et chaque forme de premier niveau un `shapeId` natif unique dans sa diapositive. Les deux ensembles d'identifiants doivent correspondre dans le même ordre dans les trois instantanés. Si de nouveaux objets n'ont pas d'identifiant natif, enregistrez puis rouvrez avant de prendre l'instantané de base.

Cette vérification porte sur les données des diapositives, pas sur les parties du paquet ni sur l'historique Yjs. Utilisez des instantanés de la même présentation. Avant d'écrire, vérifiez que la salle n'a pas changé depuis la lecture ; si elle a changé, relancez la vérification avec la salle la plus récente. La fonction ne verrouille pas la salle et n'y écrit rien.

## Conserver les images d'origine dans le PPTX {#keeping-original-pictures-in-the-pptx}

Si chaque participant dispose d'une copie du paquet d'origine, importez `createPackageCollaboration` depuis `ooxml-core/pptx/editor/render/collaboration-sync`. Créez une instance par chargement avec `createPackageCollaboration(fileBytes, path => handler.getImageData(path))`, en utilisant le gestionnaire qui a chargé ces octets. C'est une alternative facultative à l'envoi des images matricielles d'origine dans la salle. Elle ne nécessite pas de superposition sur une base immuable.

1. Avant d'initialiser une salle **vide**, appelez `media.prepareSeed(slides, budgetBytes)` sur les diapositives chargées, modifiées ou non. Transmettez les diapositives renvoyées à `writeSlidesToYDoc`. Les images et les arrière-plans non modifiés, y compris une image de disposition ou de masque affichée par de nombreuses diapositives, sont partagés par leur chemin dans le paquet. Si le résultat est `'unsupported-media'` ou `'size-limit'`, n'initialisez pas la salle. Le budget couvre chaque image que les diapositives préparées portent en ligne, qu'il s'agisse d'URL de données conservées ou d'URL locales converties, mais pas le reste du document encodé. Vérifiez séparément la limite de votre transport.
2. Dans React, Vue, Svelte, Angular et Vanilla, passez `packageBackedMedia: true` avec `externalSession`. La visionneuse attend l'initialisation par l'hôte et dessine sur le canevas et dans le volet des diapositives les images et les arrière-plans qui n'ont qu'un chemin. Passez le même PPTX d'origine comme `content` ou `source` de l'hôte lorsque vous créez, rejoignez ou restaurez la salle. En Vanilla, chargez-le avant `startCollaboration`, ou attendez `startCollaboration` puis joignez-le avec `loadFile` ou `loadUrl`. Tant que cette session est active, ces méthodes chargent le paquet d'origine sans remplacer ni publier ses diapositives. Conservez le fichier d'origine séparé des exports ultérieurs. Quittez la salle avant d'ouvrir une autre présentation.
3. Pour un rendu personnalisé en dehors des surfaces intégrées, appelez `await media.resolveDisplay(roomSlides)`, ou créez un `media.bindDisplay(render)` par surface. Appelez `show(roomSlides)` sur la liaison lorsque le modèle change et `dispose()` au rechargement ou au démontage ; elle ignore les résultats obsolètes. Les surfaces d'une même instance partagent les lectures en cours et les absences du cache. `media.project(roomSlides)` est synchrone et n'utilise que les résultats déjà en cache ; il ne lance jamais de lecture. Continuez à modifier et à enregistrer les diapositives d'origine de la salle.

N'utilisez cette méthode que si tous les clients prennent en charge cette convention. Un client qui rejoint la salle a besoin des mêmes parties multimédias aux chemins d'origine, dans n'importe quel dossier du paquet. Dans les diapositives de la salle, `backgroundImagePath` remplace l'image d'arrière-plan. Le chargement inscrit `packageFingerprint` sur toutes les diapositives et sur chaque élément dont il définit les chemins d'image : un condensé des noms, des valeurs CRC-32 et des tailles des parties image du paquet. Ce sont des données simples, que les modifications, l'annulation, `structuredClone`, les messages vers un worker et JSON conservent. Un chemin n'est fiable que si l'empreinte qui l'accompagne correspond à `fileBytes` et que la partie existe. Un enregistrement laisse l'empreinte valide, sauf s'il ajoute, retire ou réécrit une partie image. Supprimer la dernière image qui affiche une partie retire cette partie du fichier enregistré. Après un tel enregistrement, initialisez avec le fichier chargé ou chargez à nouveau le fichier enregistré. Les images d'une autre présentation, comme celles des diapositives que `mergePresentation` ajoute ou les éléments collés, gardent l'empreinte de cette présentation. Elles conservent leurs données en ligne, et `preparePackageSlides` renvoie `'unsupported-media'` lorsqu'une telle image n'a qu'un chemin ou une URL locale à la page. Comme le répertoire ZIP, l'empreinte distingue les parties par CRC-32 et par taille, et non par un condensé cryptographique de leurs octets. Un chemin qui correspond est accepté tel quel, donc une modification doit le supprimer. Modifiez les arrière-plans avec `mergeSlidePatch` de `ooxml-core/pptx/editor/render/slide-background-patch` ou les correctifs d'arrière-plan intégrés, qui suppriment le chemin quand l'image est remplacée ou retirée. Remplacez une image avec `replacePicturePatch` de `ooxml-core/pptx`, qui supprime ses chemins et définit `imageDataEdited`. Après une suppression puis un enregistrement, l'annulation dans la présentation encore ouverte reconnecte les images ordinaires des diapositives : elle conserve leurs parties, que le fichier enregistré n'inclut pas. Elle ne restaure ni les images d'une partie de notes supprimée ni les données multimédias manquantes. Les puces d'image locales nécessitent un envoi asynchrone et renvoient `'unsupported-media'`. Pour l'export PDF, transmettez les diapositives de la salle et `loadImage: path => handler.getMediaArrayBuffer(path)`, y compris pour les pages de notes et les arrière-plans. Le moteur d'impression a besoin d'octets, pas d'URL d'affichage.

## Partager uniquement les modifications d’un PPTX immuable {#sharing-only-changes-to-an-immutable-pptx}

Si tous les participants disposent du même fichier original, importez `openPptxOverlay` depuis `ooxml-core/pptx/editor/render/collaboration-overlay`. Réservez `initialize: true` à la création exclusive d’une salle vide. Restaurez et synchronisez la salle avant de la rejoindre. Utilisez une seule couche active par objet `room` pour éviter que deux éditeurs partagent le même identifiant client Yjs.

Après l’appel à `await openPptxOverlay({ source, room, initialize, onError })`, transmettez `room` et `overlay.awareness` au fournisseur. Configurez la visionneuse avec `externalSession: overlay.session(connectionStore)` et `sessionIntent: 'join'`.

Enregistrez `room` séparément de l’original immuable `source` (`Uint8Array`). Ne remplacez pas l’original par un export. Le journal ne fait que croître : coordonnez le passage à une nouvelle base et une nouvelle salle avant d’atteindre la limite. Vérifiez `overlay.error` avant de confirmer l’enregistrement. En cas d’erreur, arrêtez la modification et proposez de récupérer les changements locaux. Appelez `overlay.destroy()` après avoir démonté la visionneuse, enregistré les modifications et déconnecté le fournisseur. Le paquet et l'état initial sérialisé doivent correspondre exactement ; figez la version d'import et refusez la session en cas de divergence. Les images et les arrière-plans sont décodés en URL de données dans l'état initial local, et non en URL d'objet locales à la page. Ils comptent dans la limite de 32 Mio de l'état initial sérialisé, pas dans le budget de modification de la salle. Cela ne change pas la façon dont les médias nouvellement insérés sont partagés. Si l'ouverture échoue, ne basculez pas silencieusement une salle active vers la modification de fichiers. Une seule opération (comme déplacer une diapositive complexe) peut encore être volumineuse.

Chaque client enregistre les copies de graphiques dans son propre package. Si un collaborateur supprime la diapositive source pendant qu’un autre colle son graphique, l’enregistrement suivant peut encore résoudre le graphique à partir de la présentation d’origine. Utilisez le même fichier de base pour tous les participants. La salle seule ne peut pas fournir un graphique source ou un objet incorporé manquant.

## Utiliser le contrat de collaboration partagé {#using-the-shared-collaboration-contract}

Word, Excel et Visio acceptent une seule forme d'option `collaboration` provenant de `ooxml-core/collab` (`CollaborationOptions` : `roomId`, `serverUrl`, `provider`, `session`, `user`, `intent`). PowerPoint accepte la même forme dans sa prop `collaboration`, aux côtés de son propre `CollaborationConfig`, afin qu'un hôte qui intègre plusieurs produits puisse leur donner une seule session commune :

```ts
import { createCollabSession, transportProvider } from 'ooxml-core/collab';

const session = createCollabSession({ roomId, provider: transportProvider({ transport }), user });
// <PowerPointViewer collaboration={{ session, user: { name: 'Ada' }, intent: 'join' }} />
```

- `session` est empruntée : elle devient le `externalSession`, et la visionneuse ne la détruit jamais. L'hôte la crée, la connecte et la détruit. `roomId` vaut par défaut la salle de la session.
- `user.name`, `color`, `avatar` et `role` correspondent respectivement à `userName`, `userColor`, `userAvatar` et `role` ; `intent` correspond à `sessionIntent`. Lorsque les deux sont renseignés, les champs explicites hérités l'emportent.
- Chaque binding exécute le même `resolveCollaborationConfig` (depuis `ooxml-ui/pptx`) à l'endroit où il lit la prop : ils se comportent donc de façon identique. Un `CollaborationConfig` hérité est renvoyé sans modification.

Sans `session`, les mêmes options couvrent aussi les cas pour lesquels un hôte ne souhaite pas construire de session :

```ts
// Your own transport: the viewer opens and destroys the session around it.
collaboration = { roomId, provider: transportProvider({ transport }), user: { name: 'Ada' } };
// No server: tabs and windows of this browser share over a BroadcastChannel.
collaboration = { roomId, user: { name: 'Ada' } };
```

Le transport est choisi dans l'ordre partagé : `session` (empruntée, jamais détruite) > `provider` > `serverUrl` > BroadcastChannel. Pour `provider` et la salle BroadcastChannel, la visionneuse appelle `openCollaborationSession` (le runtime `ooxml-core/collab` n'est importé qu'à ce moment-là, en partageant l'unique copie de Yjs), présente la session par le même chemin de session empruntée qu'une `session` fournie par l'hôte, et la détruit à l'arrêt, au démontage ou lorsque la configuration change. La session devient modifiable une fois synchronisée, ou après le délai de grâce accordé à un pair seul sur un maillage ; `intent: 'join'` attend toujours la présentation de la salle, et `role: 'viewer'` reste en lecture seule. L'état passe à `connecting` pendant l'ouverture de la session, et à `error` pour un nom de salle invalide ou un navigateur sans BroadcastChannel.

Un `CollaborationConfig` hérité conserve ses transports : `serverUrl` sélectionne y-websocket, et `transport: 'webrtc'` ou un `serverUrl` vide sélectionne y-webrtc sans serveur (qui synchronise aussi les onglets du même navigateur). Seule une entrée du contrat partagé qui ne nomme ni `serverUrl` ni `transport` utilise la salle BroadcastChannel. La présence de la visionneuse et le battement de cœur d'identité de la session partagent le champ `presence` de la conscience ; la visionneuse conserve sa charge utile de diapositive et de curseur à travers les battements, de sorte que les curseurs distants restent affichés.

## Signaler l'état partagé {#reporting-the-shared-state}

Chaque binding signale le même `CollaborationState` que Word, Excel et Visio (`active`, `roomId`, `status`, `synced`, `people`, la personne locale marquée `self` ; le type provient de `ooxml-core/collab` et est aussi réexporté par chaque package). Il se déclenche lorsqu'une session démarre ou s'arrête (état désactivé, `status: 'off'`) et lorsque le statut, l'indicateur de synchronisation ou les personnes changent, pour les sessions gérées par l'hôte comme pour celles gérées par la visionneuse, et ne répète jamais un état inchangé :

| Binding | Notification                                                |
| ------- | ----------------------------------------------------------- |
| React   | prop `onCollaborationChange`                                |
| Vue     | événement `collaboration-change`                            |
| Angular | sortie `collaborationChange`                                |
| Svelte  | prop de rappel `oncollaborationchange`                      |
| Vanilla | option `onCollaborationChange` et `getCollaborationState()` |

Vanilla conserve `onCollaborationStatus` et `getCollaborationStatus()` pour le statut brut de la connexion.

## La disponibilité relève de la décision de l'hôte {#readiness-is-the-host-s-decision}

`getSnapshot()` renvoie `{ status, synced }`. Le statut est `connecting`, `connected`, `disconnected` ou `error`. `synced` signifie que le document faisant autorité est disponible et que la visionneuse peut publier des modifications. Il est indépendant de l'état du réseau :

- Gardez `synced: false` pendant le chargement ou l'hydratation du document partagé. Aucun délai d'attente n'autorise les écritures à la place de l'hôte.
- Passez `synced: true` après la synchronisation initiale. Les diapositives existantes de la salle sont adoptées avant qu'une présentation de démarrage locale puisse être publiée.
- Gardez-le à true pendant une période hors ligne si les modifications peuvent être mises en file d'attente dans le fournisseur Yjs de l'hôte.
- Passez-le à false pour rendre l'éditeur en lecture seule et suspendre l'écriture différée durable pendant une nouvelle synchronisation. L'édition reprend une fois l'état authentique de la salle adopté.

Le texte en ligne accepté et les aperçus de gestes sont écrits de façon synchrone dans le document emprunté ; un changement ultérieur de disponibilité ne peut donc pas effacer une dernière frappe mise en file. Le fournisseur de l'hôte peut toujours regrouper le trafic réseau. Une modification de texte active se ferme lorsque la disponibilité est retirée ; la reprise adopte la salle faisant autorité au lieu de rejouer un brouillon local périmé.

Utilisez `sessionIntent: 'create'` pour le participant autorisé à amorcer une salle vide, et `'join'` pour les participants dont la présentation de démarrage ne doit pas l'amorcer. Dans une salle adossée au paquet, l'hôte prépare l'état initial quelle que soit l'intention. Fichier > Ouvrir est un remplacement intentionnel du document, et non un moyen de joindre le paquet d'origine. Suivez les étapes de chargement de l'hôte décrites [ci-dessus](#keeping-original-pictures-in-the-pptx). Coordonnez la création de la salle dans l'hôte : il ne s'agit pas d'une autorisation côté serveur ni d'un protocole d'élection.

## Propriété et persistance {#ownership-and-persistence}

La visionneuse ne crée jamais un second fournisseur, ne déconnecte jamais le fournisseur de l'hôte et ne détruit jamais le document ou la conscience fournis. Au démontage, elle retire ses écouteurs et ne restaure que le champ de présence qu'elle possède encore. Les champs de conscience non liés et les écritures ultérieures de l'hôte sont préservés. Utilisez un seul rédacteur actif de présence de diapositive par instance de conscience.

L'hôte peut persister directement les mises à jour Yjs. Sinon, désignez un participant avec `role: 'owner'` et `onWriteBack(bytes)` pour recevoir des instantanés PPTX à débit limité, en utilisant les mêmes PPTX source et options d'enregistrement que l'éditeur. Les instantanés en attente et en cours sont annulés si la session quitte ou si l'hôte retire la disponibilité. La désignation du rédacteur reste de la responsabilité de l'hôte. Renvoyez une promesse depuis `onWriteBack` pour accuser réception du stockage : la visionneuse signale `saving`, `saved` ou `failed` dans `collaborationState.writeBack` (propriétaires uniquement), sérialise les écritures (une seule en cours, les changements ultérieurs fusionnent en un seul suivi) et réessaie un rejet selon `writeBackRetry` (`{ attempts, baseDelayMs?, maxDelayMs? }`) ; un simple retour compte immédiatement comme accusé. Une écriture différée en attente est vidée sur `pagehide` et lorsque la page passe à l'état masqué. Les navigateurs n'attendent pas les travaux asynchrones lors du déchargement d'une page : une écriture qui nécessite un aller-retour réseau peut donc encore être perdue à la fermeture. Un hôte dont l'écriture `write` doit survivre à une fermeture doit envoyer les octets avec `navigator.sendBeacon(url, bytes)` ou `fetch(url, { method: 'PUT', body: bytes, keepalive: true })`, que le navigateur termine après le départ de la page (les corps keepalive sont plafonnés à environ 64 KiB, un document volumineux peut donc encore ne pas aboutir).
Une session active avec `role: 'viewer'` rend l'éditeur en lecture seule et bloque la publication, pour la collaboration intégrée comme pour celle gérée par l'hôte. Le serveur doit appliquer lui-même le contrôle d'accès.

## Limites d'intégration {#integration-boundaries}

La visionneuse gère `pptx:slides`, `pptx:assets` et `pptx:media` et leurs types Yjs imbriqués. La salle transmet les images et médias incorporés par `pptx:media` (16 Mio par salle, ou 128 Kio en pair à pair). Fournissez le même PPTX source à tous pour les masques, les dispositions et le thème. Réservez des clés Yjs distinctes aux données de l’application. Évitez de réconcilier les instantanés complets depuis l’hôte.

Les fichiers insérés pendant la session, et ce qu'apporte un élément collé depuis une autre présentation (le classeur d'un graphique, par exemple), comptent dans le même budget. Un fichier qui ne tient plus reste chez la personne qui l'a ajouté : la diapositive y porte l'avertissement `COLLABORATION_MEDIA_UNSENT`, et `COLLABORATION_MEDIA_WITHHELD` chez les autres, et la visionneuse le signale. Un collage depuis une autre présentation laisse de côté pour tous ce qui ne tient pas, et son avis le nomme. Avec `storeMedia`, seul compte ce que la salle contient elle-même : un fichier conservé dans votre stockage est une référence et ne coûte rien, mais les parties d'un élément collé restent dans la salle et ne sont jamais transmises à `storeMedia`. Le style personnalisé d'un tableau collé ne fait pas partie de la salle : seule la personne qui l'a collé le possède, et un avis le signale.

Vérifiez les limites de messages et de persistance de l'hôte sur des présentations représentatives, y compris la mise à jour initiale du document et `Y.encodeStateAsUpdate(doc)` après modification. La taille d'un fichier PPTX compressé n'est pas la taille de son instantané Yjs : le schéma partagé transporte aussi le XML analysé, les métadonnées de formes et de groupes et les charges utiles des ressources. Sortir les images du document ne suffit peut-être pas. Cette API de session n'ajoute ni découpage de transport ni modification des limites de l'hôte.

Elle n'ajoute pas d'intégration au backend de commentaires, de nouvelle implémentation d'annulation locale seule, ni de synchronisation de chaque champ au niveau de la présentation. Validez séparément ces flux de travail avant de les exposer dans un produit collaboratif. Une réouverture native dans PowerPoint est aussi une vérification de fidélité distincte de la convergence entre deux pairs de navigateur.

### Versions différentes dans une salle {#mixed-versions}

Mettez à jour tous les participants avant que l'on colle d'une présentation à l'autre. Une image, un graphique, un SmartArt, un clip ou un objet incorporé collé depuis une autre présentation apporte ses propres parties dans la salle. La version 3.0.0 ne les connaît pas : un participant qui l'utilise encore ne peut pas enregistrer tant qu'un tel élément se trouve sur une diapositive. L'enregistrement fonctionne de nouveau une fois l'élément supprimé ou la nouvelle version installée. Il en va de même pour un owner dont `onWriteBack` stocke la présentation : mettez ce client à jour en premier.

### Médias dans le stockage de l'hôte {#host-stored-media}

Un hôte qui stocke déjà des fichiers peut garder les nouvelles images et médias hors de la salle. Configurez le document de la salle avant que la visionneuse n'y écrive :

```ts
import { configureCollaborationMedia } from 'ooxml-core/pptx/editor/render/collaboration-sync';

configureCollaborationMedia(doc, {
	// Appelée une fois pour chaque nouveau fichier que cette page partage. Renvoyez la référence à conserver, ou undefined pour mettre les octets dans la salle comme auparavant.
	storeMedia: async ({ bytes, type }) => (await uploadFile(bytes, type)).id,
	// Appelée sur chaque participant qui affiche le fichier. Tout participant peut écrire n'importe quelle référence dans la salle : vérifiez que le fichier a été stocké pour cette salle ou ce document, et que cet utilisateur peut le lire.
	loadMedia: async (reference) =>
		new Uint8Array(await (await downloadFile(reference)).arrayBuffer()),
	// Facultatif : afficher les médias de la salle via des URL data: plutôt que des URL blob:.
	preferDataUrls: true,
});
```

La salle contient alors `{ t: <type MIME>, r: <référence>, n: <taille> }` pour chaque nouveau fichier au lieu de ses octets, et la référence ne compte pas dans le budget média de la salle. Avec `storeMedia` défini, une image insérée depuis une URL `data:` est aussi partagée comme jeton média, au lieu de son texte base64 sur la diapositive. Une URL `data:` que la salle contient déjà sous forme de texte reste telle quelle.

Un participant dessine le fichier une fois que son `loadMedia` renvoie les octets ; jusque-là, la diapositive conserve le jeton et ne dessine rien. Quelques fichiers sont lus à la fois, donc `loadMedia` doit toujours aboutir. Lorsqu'une lecture échoue, ou qu'un participant n'a pas de `loadMedia`, la diapositive porte un avertissement `COLLABORATION_MEDIA_UNREADABLE` et la visionneuse indique que le fichier n'a pas pu être lu. Configurez une nouvelle fonction `loadMedia` pour réessayer ces fichiers. Un participant avec une version plus ancienne signale le fichier comme retenu (`COLLABORATION_MEDIA_WITHHELD`). Donnez le même `loadMedia` à tous les participants.

::: warning Vérifiez à quoi appartient une référence
« Cet utilisateur peut lire le fichier » ne suffit pas. Un participant peut écrire dans la salle la référence du fichier privé d'un autre utilisateur, et la visionneuse d'un utilisateur qui peut le lire l'afficherait là. La visionneuse ne remet jamais dans la salle ni dans `storeMedia` les octets obtenus de `loadMedia`, mais seule votre vérification empêche les fichiers d'autres présentations d'entrer dans celle-ci.
:::

Si `storeMedia` rejette ou ne renvoie rien, les octets entrent dans la salle comme auparavant. Pendant son exécution, la diapositive contient déjà le jeton du fichier : si la page se ferme avant la fin de `storeMedia`, aucun participant ne peut afficher ce fichier. Attendez la fin des envois en cours avant de fermer la visionneuse.

Pour les intégrations qui préparent les modifications avant de les écrire, utilisez `storage: 'host-only'` avec `storeMedia` et `loadMedia`. Avant d'appeler `writeSlidesToYDoc` ou `reconcileSlidesInYDoc`, attendez `prepareSlidesForHostMedia(candidateSlides, doc, signal)`. Cette fonction envoie les nouveaux médias mais n'écrit rien dans le document partagé. Vérifiez après le `await` que la modification est toujours d'actualité. Écrivez le même candidat par le chemin d'écriture synchrone habituel ; les nouvelles références de médias et les diapositives sont alors validées ensemble. Les écritures non préparées sont rejetées sans remplacer les anciennes diapositives. Il n'y a pas de repli sur des données en ligne en cas d'échec d'envoi. `storeMedia` ne doit se résoudre qu'une fois la référence durable et lisible par les autres participants autorisés.

Gardez hors de la salle les modifications échouées ou annulées. Réessayez en préparant de nouveau la modification, et non en écrivant un candidat périmé par-dessus les modifications arrivées entre-temps. Un abandon arrête la publication, pas un envoi déjà en cours dans le stockage de l'hôte. Les médias en ligne existants dans la salle restent lisibles et ne sont pas migrés.

Pour une visionneuse intégrée avec une session empruntée, définissez `hostMedia` dans la configuration `collaboration` de la visionneuse au lieu de préparer vous-même chaque commande :

```ts
const collaboration = {
	...roomConfig,
	externalSession,
	hostMedia: { storeMedia, loadMedia, onWriteError: showSaveError },
};
```

La visionneuse prépare les nouveaux médias à l'insertion, au collage et au remplacement. Si le stockage rejette, la salle conserve ses dernières diapositives acceptées et `onWriteError` reçoit l'erreur. La modification reste à l'écran, et la modification locale suivante réessaie. Si la salle change entre-temps, la modification est fusionnée avec les diapositives modifiées et publiée avec l'envoi déjà effectué, ou retentée quelques secondes après un échec. La fermeture de la session ou la perte de disponibilité annule la publication en attente. Le détachement libère les rappels de la visionneuse sans effacer une éventuelle politique de médias installée séparément par l'hôte dans le cœur.

Utilisez `packageBackedMedia` et `hostMedia` ensemble pour conserver les médias d'origine dans le PPTX joint et stocker par l'hôte les médias nouvellement ajoutés ou remplacés. La visionneuse ne renvoie pas les médias déjà présents dans le paquet. Gardez le PPTX d'origine correspondant joint pour l'enregistrement.

`hostMedia.preferDataUrls` reste utilisable avec une politique de contenu pour les URL de données. Les URL d'affichage des jetons de médias dans le texte enrichi et les données imbriquées des diapositives (comme les cellules de tableau et le contenu des groupes) sont propres à la salle, même lorsque les octets correspondent à un média en ligne ou à un autre jeton. Conservez ces URL inchangées lors d'une modification ou d'une copie dans la même salle. La division d'un segment de texte ou le réordonnancement de contenu imbriqué conserve sa source de média. Utilisez l'instantané d'export pour des données incorporées autonomes.

L'enregistrement PowerPoint sérialise un instantané des diapositives partagées complété par les données, et refuse de le faire tant qu'une modification locale de média est en attente ou a échoué, ou tant qu'un fichier référencé ne peut pas être lu. Réutiliser des diapositives et coller un paquet de diapositives exigent aussi une destination dont les médias sont prêts. Ils conservent les références de médias existantes de la destination et ne préparent que les médias des diapositives importées. Si une lecture est en attente ou qu'un envoi échoue, la commande est rejetée sans changer la présentation ouverte ni la salle. Réessayez une fois la lecture terminée ou le stockage disponible. Chaque participant a besoin d'une implémentation de `loadMedia` qui vérifie à la fois que la référence appartient à la salle et que le participant est autorisé à la lire.

Une salle partage les diapositives, pas les styles de tableau ni les polices incorporées d'une présentation. Les diapositives qui en apportent les conservent dans la copie de la personne qui les a insérées, et la visionneuse le signale par un avis.

Une fois les modifications locales en attente validées, utilisez `readSlidesForExport(doc)` pour un export par l'hôte de la salle actuelle. Les médias partagés sont transmis à l'écrivain PPTX sous forme de données incorporées, quel que soit le réglage des URL d'affichage. L'export signale les médias non résolus au lieu d'enregistrer des images vides. Si une lecture de l'hôte est encore en attente, réessayez une fois que l'observateur de médias a signalé son arrivée.

## Essayer les démonstrations {#trying-the-demos}

Démarrez le relais de démonstration (`bun run collab`) et une démonstration de framework, puis ouvrez :

```text
/?externalSession=1&room=example&sample=1&server=ws://localhost:1234
```

Un second participant utilise la même salle sans `sample=1`. La bande de l'hôte expose les commandes de disponibilité et de montage de l'éditeur tout en conservant le document et le fournisseur. La démonstration désactive BroadcastChannel afin que la synchronisation utilise le relais WebSocket.

Ajoutez `&headless=1` pour essayer une interface personnalisée dans l'une des cinq démonstrations. Ces exemples utilisent les blocs de construction publics du binding sans monter une visionneuse complète et cachée. Leur bouton Enregistrer géré par l'hôte appelle le chemin public de sérialisation ; le sélecteur de zoom permet de vérifier les curseurs distants et les contours de sélection à différentes échelles.

Voir [Hooks React](/react/hooks), [Collaboration Vue](/vue/collaboration), [Collaboration Angular](/angular/collaboration), [Collaboration Svelte](/svelte/collaboration) et [Interfaces personnalisées Vanilla](/vanilla/api#custom-shell-collaboration) pour chaque composition.

Pour une application complète autour de cette option (comptes, relais avec contrôle des autorisations, modifications d'accès en direct, versions du propriétaire et route IA contrôlée), voir [Relecture dans votre application](/fr/guide/review-workflow).
