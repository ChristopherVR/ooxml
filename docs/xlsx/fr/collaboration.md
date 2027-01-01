# Collaboration

Plusieurs personnes peuvent modifier un même classeur en même temps. L’éditeur associe le classeur à un document Yjs via `ooxml-core/xlsx/collab` et rejoint une salle grâce à la session partagée `ooxml-core/collab` (la même session et les mêmes fournisseurs que les éditeurs Word et Visio). Chaque modification est envoyée au fil de l’eau, les modifications simultanées de cellules différentes fusionnent, et chacun voit où se trouvent les autres.

## Démarrer le partage

Depuis l’éditeur : le bouton Partager à l’extrémité droite de la rangée d’onglets du ruban (ou **Fichier > Partager > Partager avec des personnes**) ouvre la boîte de dialogue Partager qu’utilisent tous les éditeurs Office : démarrez une session (nom de session, votre nom et un serveur facultatif) ou rejoignez-en une à partir d’un lien d’invitation ou d’un nom de session, puis copiez le lien d’invitation, voyez qui participe à la session et arrêtez le partage. Une autre fenêtre ou un autre onglet qui a un classeur ouvert et démarre ou rejoint la même session la rejoint. Sans serveur, rien ne quitte le navigateur : la session passe par un `BroadcastChannel`. Le bouton Partager est d’abord annoncé comme le `file-command` `share`, de sorte qu’un hôte doté de son propre partage peut l’annuler.

Depuis le code, définissez la propriété `collaboration` (ou la prop, dans chaque liaison) :

```ts
editor.newWorkbook(); // a window joining an existing room still needs a workbook open
editor.collaboration = {
	roomId: 'budget-2026',
	serverUrl: 'wss://collab.example.com/rooms', // y-websocket compatible; omit for same-browser only
	user: { name: 'Ada', color: '#2563eb' },
};
editor.addEventListener('collaboration-change', (event) => console.log(event.detail));
```

| Option      | Remarques                                                                                                                                                                                |
| ----------- | ---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `roomId`    | 1 à 128 lettres, chiffres, tirets ou tirets bas.                                                                                                                                         |
| `serverUrl` | URL de base d’un serveur compatible y-websocket ; l’identifiant de salle y est ajouté.                                                                                                   |
| `authToken` | Envoyé comme paramètre de requête `token` vers `serverUrl`, et comme mot de passe de salle sur WebRTC.                                                                                   |
| `provider`  | Une fabrique de fournisseur de votre cru (n’importe quel transport, ou un fournisseur Yjs existant enveloppé avec `adaptYjsProvider` depuis `ooxml-core/collab`). Prime sur `serverUrl`. |
| `webrtc`    | Synchronisation pair à pair via le `y-webrtc` de l’hôte, construit avec `webrtcProvider` depuis `ooxml-core/collab`.                                                                     |
| `session`   | Une `CollabSession` existante créée avec `sanitizePayload: sanitizeXlsxPresence`. L’éditeur ne détruit jamais une session qu’on lui a fournie.                                           |
| `user`      | `name` (par défaut `authorName`), `color` (par défaut une couleur de la palette), `role` (`viewer` met l’éditeur en lecture seule).                                                      |

Tant que `collaboration` est définie, un classeur ouvert ensuite rejoint la même salle ; quand la salle contient déjà un classeur, son contenu remplace celui qui a été ouvert. La définir à `null` quitte la salle. Les formes impératives sont `startCollaboration(options)` (se résout une fois la salle rejointe), `stopCollaboration()`, `reconnectCollaboration()`, `collaborationState` et `share()` (ouvre la boîte de dialogue Partager). Chaque liaison transmet `collaboration`, signale `collaboration-change` (`onCollaborationChange`, Vue `collaboration-change`, Angular `collaborationChange`, Svelte `oncollaborationchange`) et expose `share()` sur son handle ; démonter l’éditeur quitte la salle.

## Ce qui est partagé

- Les valeurs des cellules, les formules (avec leurs valeurs en cache), les formats numériques et la mise en forme des cellules.
- Les feuilles : ajout, renommage, déplacement, suppression, masquage et couleur d’onglet.
- Les hauteurs de ligne, largeurs de colonne, lignes et colonnes masquées, cellules fusionnées et noms définis.
- Les filtres et leurs critères, le tri enregistré, les volets figés, les tailles d’un fractionnement et les options d’affichage (quadrillage, en-têtes, valeurs zéro, de droite à gauche, formules), la mise en page, les options d’impression et la protection de la feuille, chaque paramètre séparément ; les propriétés du document et la protection de la structure du classeur.
- Les notes et réponses, les liens hypertexte, les mises en forme conditionnelles, les validations de données, les tableaux, les graphiques, l’encre, les tableaux croisés dynamiques et les images (flottantes et dans les cellules), chaque élément séparément.
- Les formes, zones de texte, WordArt, lignes et connecteurs, et les groupes de ceux-ci avec les images et graphiques qu’ils contiennent ; ainsi que l’ordre dans lequel tous les dessins se superposent. La position d’une forme et ce qu’elle est fusionnent séparément, de sorte qu’une personne peut déplacer une zone de texte pendant qu’une autre y écrit.
- Les contrôles de formulaire : une case à cocher, un bouton d’option, une liste, une zone de nombre ou une barre de défilement qu’une personne actionne change pour tout le monde, avec sa cellule liée.
- SmartArt avec ses textes, sa disposition, ses couleurs et son style.
- Le thème (couleurs, polices et effets), les styles de cellule nommés, le calcul manuel ou automatique et les itérations, la présence du résumé des plans, l’image d’arrière-plan d’une feuille, les images des en-têtes et pieds de page, et les affichages personnalisés.
- La sélection de chaque personne, dessinée dans la grille des autres sous forme de contour à sa couleur avec son nom, et les personnes de la session sous forme d’avatars dans la barre de titre.

Annuler (Ctrl+Z, le ruban et la barre d’outils Accès rapide) n’annule que vos propres modifications tant que le classeur est partagé ; le travail d’un collaborateur n’est jamais annulé. Quand la connexion tombe, l’éditeur le signale et conserve vos modifications ; elles sont envoyées au retour de la connexion, et un second avis confirme la reconnexion.

Les fichiers XLSX, DOCX, PPTX et VSDX incorporés sont partagés en entier, même sous forme d’icône. Déplacer un objet pendant qu’une autre personne modifie son contenu conserve les deux changements. Chaque fichier peut atteindre 16 Mo et son aperçu PNG, JPEG ou GIF, 4 Mo. Chaque éditeur lit au plus 512 fichiers et 32 Mo par feuille. Les anciennes versions peuvent rester dans la session après une modification ou une suppression.

Pendant le transfert de la nouvelle version du fichier, vous pouvez déplacer ou supprimer l'objet. Attendez la fin du transfert pour modifier son contenu. Si deux personnes utilisent la dernière place en même temps, l'une d'elles peut voir un objet de plus en attendant qu'une place se libère pour le partager.

## Ce qui n’est pas partagé

Quand deux personnes modifient en même temps le même élément ou le même paramètre, la dernière modification l’emporte, de la même façon dans chaque fenêtre. Le zoom, les affichages Normal et Mise en page, la position de défilement et la sélection sont propres à chaque personne. Les contrôles ActiveX, objets incorporés non pris en charge, SmartArt dont la disposition n’est pas l’une de celles d’Office, et les images de plus de 4 Mo ou dans un format autre que PNG, JPEG ou GIF restent propres à chaque fenêtre et sont enregistrés depuis celle-ci (insérer une telle image ou un objet non pris en charge pendant le partage signale que l’élément se trouve uniquement sur cet appareil). La macro d’une forme ou d’un bouton, le lien hypertexte d’une forme, l’élément auquel un connecteur est rattaché et la mise en forme de textes isolés dans SmartArt ne sont jamais envoyés : ils restent dans le fichier qui les contient. Les graphiques et les images ne peuvent pas être groupés ou dissociés tant qu’une personne du classeur utilise une version plus ancienne. Les insertions et suppressions de lignes et de colonnes circulent sous forme des cellules qu’elles déplacent ; une modification simultanée d’une cellule déplacée atterrit donc à son ancienne adresse. Une formule saisie par un collaborateur avec le nom d’une feuille renommée au même moment conserve l’ancien nom. Les règles de résolution des conflits sont décrites dans le dépôt `ooxml` (`docs/shared/collab.md`).

## Ce que l’hôte prend en charge

L’éditeur ne fournit aucun serveur. Votre application gère le transport (l’URL du serveur ou le fournisseur), l’authentification et l’autorisation (les rôles sont indicatifs côté client), la persistance des salles, ainsi que le moment et la fenêtre depuis lesquels le classeur est enregistré : l’éditeur ne coordonne pas les enregistrements simultanés. Ce n’est pas la co-édition d’Excel et il ne prétend pas à la parité avec elle.
