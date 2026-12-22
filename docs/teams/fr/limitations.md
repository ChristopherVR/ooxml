# Limites

OpenTeams est en bêta. Cette page énumère ce qu’il ne fait pas, afin que vous
puissiez décider avant de vous y fier.

## Pas Microsoft Teams

OpenTeams n’est pas Microsoft Teams, n’est pas affilié à Microsoft et ne prétend à aucune
équivalence fonctionnelle. Il implémente :

- des canaux, des messages avec réponses et volets de fils, des réactions, la modification et la suppression
  réservées à l’auteur, la recherche et des compteurs de non-lus ;
- des discussions 1:1 et de groupe, chacune dans sa propre salle que seuls ses membres peuvent rejoindre ;
- un fil d’activité et des notifications dans l’application (message, notification du navigateur tant que l’onglet est ouvert, son) ;
- un calendrier avec réunions, répétitions, rappels et export `.ics` ;
- la présence : qui est en ligne, qui écrit, et un statut que vous définissez (disponible, occupé, ne pas déranger, de retour bientôt, absent, hors ligne) avec une heure de réinitialisation facultative, un message de statut et le passage automatique en absent en cas d’inactivité ;
- messages épinglés affichés dans une barre en haut du canal (tout membre peut épingler ou désépingler) ;
- des réunions dans un canal : audio, vidéo, partage d’écran et main levée, avec un écran de
  pré-connexion ;
- des fichiers partagés dans la conversation sous forme de liens, les fichiers Word, Excel,
  PowerPoint et Visio étant reconnus par leur nom.

Appuyez sur Ctrl+Alt+E lorsque le focus est dans l’espace de travail pour accéder à la recherche de messages. Utilisez Haut et Bas pour
passer d’un résultat à l’autre, puis appuyez sur Entrée pour ouvrir la conversation et placer le focus sur la publication ou la réponse correspondante.
Appuyez sur Échap dans la zone de recherche ou sur un résultat pour effacer la recherche et rendre le focus à la zone.
Lorsqu’aucun message ne correspond, l’état de la recherche l’annonce sans déplacer le focus.
La recherche porte sur le texte des messages, les noms des expéditeurs ou les noms des fichiers partagés. Elle ne lit pas le contenu des fichiers.
Appuyez sur Alt+Maj+R pour placer le focus sur la zone de saisie de la conversation ou du fil visible, conformément au
[raccourci Microsoft Teams pour le web](https://support.microsoft.com/en-us/accessibility/teams/keyboard-shortcuts-for-microsoft-teams).
Le raccourci ne sort pas le focus d’un champ de texte ou d’une boîte de dialogue et laisse le brouillon inchangé.
Si quelqu’un part alors que les suggestions de @mention sont ouvertes, les options restantes conservent une
sélection au clavier valide sans sortir le focus du brouillon.
Confirmer un caractère avec un éditeur de méthode de saisie ne publie pas de message d’état du profil.
Échap pendant la composition ne ferme ni l’éditeur d’état du profil ni les Paramètres de l’espace de travail.
Dans la recherche des Paramètres, Échap efface une requête non vide sans déplacer le focus ; un second Échap ferme les Paramètres.
Avec le focus dans le sélecteur d’émojis, Échap le ferme et rend le focus à Émoji sans fermer le fil ni modifier le brouillon.
La réouverture de Nouveau chat repart avec une recherche vide et aucune personne sélectionnée.
Les boutons Rejoindre de l’agenda du calendrier incluent l’heure de la réunion pour distinguer les réunions de même titre.
La liste des Appels identifie le canal dans le nom accessible de chaque bouton Réunion immédiate et Rejoindre.
Modifier ou annuler une réunion récurrente place le focus sur le choix de l’occurrence ; Retour revient à l’action qui l’a ouvert.
Lorsque F6 ou Maj+F6 entre dans un volet de messages, le focus se place sur son dernier message. Haut et Bas
passent ensuite d’un message à l’autre sans quitter cette conversation ou ce fil. Un anneau de focus suit le
message ou l’avis système ciblé, y compris en contraste élevé. Les touches fléchées sur les boutons de message
gardent leur comportement habituel.
Les boutons de réaction rapide indiquent si vous avez ajouté cette réaction, indépendamment des autres personnes.
Dans la barre d’onglets d’un canal, Gauche et Droite déplacent le focus, Début et Fin vont aux extrémités,
et Entrée ou Espace ouvre l’onglet ciblé.
Supprimer l’onglet partagé actif rend le focus clavier à Publications.
Dans Ajouter un onglet, Retour rend le focus clavier à l’application choisie.
Archiver le canal actif place le focus sur le titre du canal sélectionné à sa place.
Dans la liste développée des messages épinglés, Échap ferme la liste et rend le focus au nombre d’épinglés.
Désépingler au clavier rend le focus au nombre lorsqu’il reste d’autres épingles, sans fermer la liste.
Les boutons lu et non lu d’Activité décrivent la notification sur laquelle ils agissent.
Les boutons de désépinglage identifient l’auteur et l’aperçu du message, ou le nom du fichier pour une publication contenant uniquement un fichier.
Dans Activité, Ctrl+Alt+U affiche les éléments non lus, Ctrl+Alt+M affiche les @mentions et Ctrl+Alt+K marque tous
les éléments comme lus. Ces raccourcis ne s’exécutent pas lors de la saisie dans un champ ou de l’interaction avec une boîte de dialogue.
Le calendrier signale aujourd’hui comme la date actuelle aux technologies d’assistance lorsqu’il est visible.
Dans Fils suivis, une publication sans texte est identifiée par le nom du fichier de sa première pièce jointe.
Les boutons de lecture et d’arrêt de suivi donnent aux technologies d’assistance le canal et l’aperçu de la publication comme contexte.
Lorsque l’arrêt du suivi ou le marquage d’un fil comme lu supprime une ligne, le focus passe à un fil restant
ou revient au titre Fils suivis si la liste est vide.
Les brouillons sans texte de message affichent le nom du fichier de la première pièce jointe. Les noms de fichier survivent à un rechargement, mais
les fichiers doivent être rattachés à nouveau ou abandonnés avant l’envoi. Le bouton d’abandon donne aux technologies d’assistance
sa conversation et son aperçu comme contexte. Après l’abandon d’un brouillon, le focus passe au brouillon suivant
(ou au précédent si vous avez abandonné la dernière ligne). Lorsqu’il ne reste aucun brouillon, le focus passe au
titre Brouillons.

Il n’implémente **pas** l’enregistrement, le flou d’arrière-plan, les sous-titres en direct, les notifications push ou par e-mail
(les notifications ne fonctionnent que lorsque l’application est ouverte), les invitations hors de l’espace de travail ni les réponses (RSVP).

## Espace de contenu

Word s’affiche en lecture seule ; Excel permet l’édition locale et l’enregistrement de nouvelles
copies dans le canal lorsque le stockage est configuré ; Visio utilise sa visionneuse existante.
Il n’y a ni co-édition, ni écrasement, ni réenregistrement versionné. PowerPoint s’ouvre dans un
aperçu natif ; un hôte peut aussi fournir une page de visionneuse intégrée. Les intégrations manquantes sont signalées dans le
volet. L’ouverture d’un fichier dans l’aperçu de l’espace de travail principal place le focus sur son nom de fichier. Le chargement du contenu ne déplace plus le focus.
Fermer un aperçu ouvert depuis Partagés ou Fichiers rend le focus à la ligne de son fichier, ou à la Recherche si la ligne n’existe plus.
Dans l’aperçu d’une présentation, atteindre la première ou la dernière diapositive garde le focus sur le contrôle de navigation.
La lecture de texte est limitée à 2 Mio et celle des fichiers Office natifs à 32 Mio. L’interface existe en anglais, allemand, espagnol, français, chinois simplifié, japonais et coréen (propriété `locale`) ; le texte écrit par les personnes n’est jamais traduit.

Les vues Fichiers permettent l’envoi direct, la création d’un classeur Excel vierge et la recherche
dans les métadonnées lorsque le stockage est configuré. Dans Partagés, la colonne de tri actuelle expose son sens aux technologies d’assistance.
Les envois affichent un état d’occupation et permettent d’annuler et de réessayer, sans progression en octets.
Dans Partagés, une recherche sans fichier correspondant l’annonce sans déplacer le focus.
Réessayer depuis le même volet Partagés réutilise les fichiers dont l’envoi était déjà terminé.
Un lot abandonné ou un envoi qui se termine sans confirmation peut laisser des fichiers qu’aucun message ne référence ; le serveur de
référence supprime ses envois partiels et laisse la personne qui a envoyé le fichier ou un modérateur supprimer le reste
(`DELETE /files/<scope>/<name>`), mais ne le fait pas de lui-même. Le serveur de référence limite les fichiers des chats
privés à leurs membres et compte le stockage par espace de travail ; les fichiers de canal sont lisibles par tout
utilisateur connecté du serveur. Les dossiers, l'indexation du contenu des documents et l'historique des versions de
fichiers ne sont pas implémentés.

Markdown prend en charge les titres, les puces, les listes numérotées plates, les citations, le code délimité, l’emphase de base,
les liens web, les listes de tâches plates, les tableaux de premier niveau et les liens web relatifs au fichier. Il n’implémente pas CommonMark/GFM complet,
les structures imbriquées ni les liens de référence. Le HTML brut est affiché comme du texte.

Les sites web et les pièces jointes HTML utilisent un bac à sable sans permission de même origine,
de fenêtre contextuelle ni de navigation de niveau supérieur. Certains sites bloquent l’intégration
ou exigent des permissions que ce bac à sable n’accorde pas. L’ouverture externe reste disponible.
Les définitions d’onglets de fichiers et de sites web peuvent être partagées dans les canaux ; la
plateforme d’applications intégrées, l’authentification et les permissions de Microsoft Teams ne
sont pas implémentées. Les contrôles du créateur d’un onglet s’exécutent dans le client et exigent
une autorisation côté serveur pour devenir applicables.

## Sécurité et confidentialité

- **Pas de chiffrement de bout en bout.** Les discussions transitent sous forme de mises à jour Yjs
  par votre serveur, qui peut les lire et les stocke. Les fichiers envoyés sont stockés tels
  quels. Le flux média des appels est en DTLS-SRTP entre pairs (un relais TURN ne peut pas le
  déchiffrer).
- **L’autorisation est l’affaire du serveur.** Avec des comptes, le serveur de référence vérifie [l’auteur et le rôle de modérateur](https://github.com/ChristopherVR/ooxml/blob/main/viewers/teams/server/README.md#authorship-and-moderators) lors de chaque mise à jour. Sans comptes, l’identité est déclarative et les contrôles se font côté client. Un client hostile peut écrire tout ce que le serveur accepte.
- **L’authentification est obligatoire par défaut.** Le serveur de référence refuse de démarrer sans comptes, sans fonction `authenticate` ni `authorizeSync` ; `--insecure-dev` active un mode de développement ouvert, avec un avertissement. Avec des comptes, il signe des sessions pour des utilisateurs configurés (ou votre fonction `authenticate`) et prend l’identifiant d’utilisateur dans la session, et `authorizeSync` peut décider de l’accès par salle. Un `TEAMS_TOKEN` partagé seul est un secret unique conservé dans le navigateur, non une authentification par utilisateur, et les identifiants d’utilisateur sont des déclarations. Il n’y a ni SSO, ni réinitialisation de mot de passe, ni contrôle d’accès par équipe et par canal. Voir [ce que le serveur de référence ne fait pas](/fr/server#ce-que-le-serveur-de-reference-ne-fait-pas). Un serveur configuré uniquement avec `authorizeSync` offre la synchronisation sans connexion, fichiers ni appels.
- **La présence est indicative et non authentifiée**, comme toute awareness Yjs : un client peut
  revendiquer n’importe quel nom.
- Tout ce qu’envoie un pair est revalidé à la relecture et affiché comme du texte, jamais comme du
  balisage.

## Échelle

- **Les appels en maillage** connectent chaque participant à tous les autres. Cela ne nécessite
  aucun serveur média et convient à une poignée de personnes (le plafond par défaut est de 12),
  pas à un webinaire.
- **L’historique grossit.** Le serveur de référence conserve un instantané par salle et le
  compacte au chargement de la salle et toutes les 6 heures par défaut (`TEAMS_COMPACT_INTERVAL_MIN`).
- **Un seul processus serveur.** Le serveur de référence garde les salles en mémoire et ne passe
  pas à l’échelle horizontalement.

## Mode local et démos en direct

`mode: 'local'` utilise `BroadcastChannel`, donc seuls les onglets d’un même navigateur sur le même
site se voient. Rien n’est envoyé à un serveur, les fichiers ne sont partagés que par leur nom (il
n’y a nulle part où les envoyer), et le document partagé est conservé dans le `localStorage` de ce
navigateur. Les [démos en direct](/fr/demos) fonctionnent ainsi parce que GitHub Pages ne peut pas
héberger de serveur.

## Appels entre réseaux

Un STUN public fonctionne sur les réseaux ouverts. Derrière un NAT symétrique ou des pare-feu
stricts, vous avez besoin de votre propre serveur TURN ; sans lui, certains appels n’aboutiront
pas. Les caméras et les microphones exigent `localhost` ou HTTPS.
