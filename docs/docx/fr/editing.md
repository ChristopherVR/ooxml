# Édition du texte

**Insertion > Pages** propose Page de garde, Page vierge et Saut de page. Le saut de colonne se
trouve dans **Mise en page > Sauts**. **Insertion > Commentaire** ouvre le même éditeur de
commentaires ancrés que **Révision > Nouveau commentaire**. Sous Windows, **Ctrl+Alt+M** l'ouvre depuis le corps du document actif. Ouvrez un en-tête ou pied de page pour
utiliser **Lier au précédent** dans son onglet contextuel. **Insertion > Symboles** contient Équation
et Symbole. La commande Vidéo en ligne n’apparaît dans **Insertion > Média** que lorsque l’hôte indique les sites vidéo qu’elle peut incorporer (`onlineVideoHosts`) ; sans eux, la commande est masquée.

Chaque framework monte le même éditeur en composant web. Les commandes, les raccourcis clavier, la recherche, les métadonnées de langue et la conversion de documents n'ont qu'une seule implémentation.
Utilisez **Ctrl+]** ou **Ctrl+[** pour augmenter ou diminuer la taille de police d'un point. Chaque séquence de texte sélectionnée conserve sa propre taille relative et, avec une sélection vide, seul le prochain texte saisi change.

Sous Windows, appuyez sur **Ctrl+Maj+Espace** dans l'éditeur pour insérer une espace insécable et garder les mots voisins sur une même ligne.
Appuyez sur **Ctrl+Maj+Entrée** sous Windows ou **Commande+Maj+Retour** sur Mac pour insérer un saut de colonne.
Appuyez sur **Ctrl+Maj+K** sous Windows ou **Commande+Maj+K** sur Mac pour appliquer les petites majuscules sans modifier le texte. Si votre navigateur capture le raccourci (par exemple, Edge sous Windows duplique l'onglet courant), utilisez l'option **Petites majuscules** de la boîte de dialogue Police.

## Rechercher et remplacer

Utilisez **Rechercher et remplacer** ou **Ctrl+F** (**Commande+F** sur macOS) lorsque l'éditeur a le focus. Saisissez une expression, puis utilisez **Suivant** ou **Précédent** pour parcourir les correspondances. **Respecter la casse** contrôle la distinction entre majuscules et minuscules. **Plus >>** affiche les autres options : **Mot entier**, **Utiliser les caractères génériques**, **Respecter le préfixe**, **Respecter le suffixe**, **Ignorer les signes de ponctuation** et **Ignorer les espaces**. **Caractères spéciaux** insère les codes de Word (par exemple `^p` pour une marque de paragraphe, `^t` pour une tabulation (qui accepte aussi `^9`) ou `^?` pour un caractère quelconque) dans le champ actif. La touche Échap ferme le panneau et rend le focus au document. Dans une recherche simple, Espace blanc (`^w`) correspond à une suite d'espaces, d'espaces insécables et de tabulations. Il n'est pas disponible avec **Utiliser les caractères génériques**.

Une correspondance dans un commentaire ouvre le volet Commentaires et met en évidence le texte trouvé dans ce commentaire.

Les caractères génériques suivent la syntaxe de Word (`?`, `*`, `@`, `<`, `>`, `[abc]`, `[a-z]`, `[!x]`, `{n,m}`, groupes `( )` et échappements avec `\`). Lorsqu'ils sont activés, les options de mot entier, de préfixe, de suffixe et d'ignorance des caractères sont désactivées, comme dans Word. Dans **Remplacer par**, `\1` à `\9` insèrent les groupes du motif et `^&` insère le texte trouvé.

La recherche couvre les séquences de texte mises en forme adjacentes. Une recherche simple ne trouve pas de correspondance à cheval sur plusieurs paragraphes, cellules de tableau ou sauts de ligne forcés ; `^p` permet de rechercher à travers une marque de paragraphe. Elle évite les correspondances qui scinderaient un graphème Unicode, par exemple une partie d'une séquence combinante ou d'un emoji composé. Les critères de mise en forme (Format > Police, Paragraphe et Style) sont disponibles dans Rechercher et remplacer, seuls ou avec du texte.

La recherche parcourt le corps du document, puis les en-têtes et pieds de page (et les zones de texte qu'ils contiennent), les notes de bas de page et de fin (et leurs zones de texte), les commentaires et les zones de texte du corps. Une correspondance dans un en-tête, un pied de page ou une note ouvre son éditeur ; une correspondance dans un commentaire ouvre le volet Commentaires sur son fil. **Rechercher dans** limite la recherche à l'une de ces parties : Document principal, En-têtes et pieds de page, Commentaires, Notes de bas de page, Notes de fin ou Zones de texte, et ne liste que celles que le document contient. La zone de recherche du volet de navigation liste chaque correspondance dans **Résultats**, avec sa partie et les mots qui l'entourent ; choisissez-en une pour y aller. Appuyez sur **Échap** dans le volet pour le fermer et rendre le focus clavier au document.

**Sélectionner toutes les correspondances** sélectionne ensemble toutes les correspondances du texte du document principal, pour modifier leur mise en forme, les copier (chacune dans son propre paragraphe) ou les supprimer en une seule étape. Les commandes qui exigent un seul emplacement, comme l'insertion d'un commentaire, utilisent la première correspondance. Les correspondances d'autres parties ne font pas partie de la sélection.

**Remplacer** modifie la correspondance courante ; **Tout remplacer** modifie toutes les correspondances du document en une seule opération annulable, dans toutes les parties du document. Un commentaire n'est modifié que si vous pouvez le modifier vous-même (le vôtre, sauf s'il contient des champs, des modifications suivies, des liens ou des zones de texte). Le texte de remplacement reprend la mise en forme du premier caractère trouvé. Le texte situé hors de la correspondance conserve sa mise en forme. La recherche fonctionne en lecture seule ; le remplacement y est désactivé. Les contrôles de préservation DOCX existants s'appliquent toujours à l'export de modifications effectuées autour d'un contenu source non pris en charge.

## Modification des commentaires {#editing-comments}

**Modifier** sur votre propre commentaire ouvre son texte avec des boutons gras, italique, souligné et barré (Ctrl+B, Ctrl+I et Ctrl+U fonctionnent aussi) et affiche le texte mis en forme sous la zone. Le texte d'un lien peut être modifié et mis en forme ; le lien conserve sa cible. **Lien** donne une adresse au texte sélectionné et, avec le curseur dans un lien, modifie ou retire celui-ci : les adresses web, e-mail, téléphoniques et FTP sont acceptées. Un nouveau commentaire ou une réponse est d'abord écrit en texte brut.

## Commentaires avec images et tableaux {#comments-with-pictures-and-tables}

Le volet Commentaires affiche les images, graphiques, SmartArt, formes et tableaux d'un commentaire et y met en évidence une correspondance de recherche. **Modifier** sur votre propre commentaire change le texte autour d'eux. Une ligne supprimée reste vide, et une modification qui réunit deux paragraphes est refusée en conservant votre brouillon. Un commentaire avec des champs, des modifications suivies, des contrôles de contenu ou des zones de texte reste en lecture seule.

## Copier du texte vers un autre document {#copy-text-to-another-document}

Le texte que vous copiez dans un document et collez dans un autre, sur la même page ou dans un autre onglet ou une autre fenêtre du navigateur, emporte ce qui lui appartient :

| Dans le texte copié                      | Dans l'autre document                                                                                                                              |
| ---------------------------------------- | -------------------------------------------------------------------------------------------------------------------------------------------------- |
| Notes de bas de page et de fin           | De nouvelles notes avec le même texte, la même mise en forme, les liens, images et tableaux. Les notes existantes restent.                         |
| Commentaires                             | Un nouveau commentaire avec ses réponses, son auteur et sa date, quand tout le texte commenté a été copié. Sinon, le commentaire reste en arrière. |
| Signets                                  | Le signet, quand il a été copié en entier et que le document n'en a aucun de ce nom.                                                               |
| Styles                                   | Le style propre au document portant ce nom. Un style qu'il n'a pas est ajouté, avec ceux sur lesquels il est basé.                                 |
| Listes                                   | Une nouvelle liste pour tous les éléments collés, avec le même format de numérotation.                                                             |
| Modifications suivies, contrôles de bloc | Les mêmes, avec leurs propres identifiants.                                                                                                        |
| Formes, zones de texte et graphiques     | Les mêmes, toujours modifiables. Un graphique reçoit un nouveau classeur avec les valeurs affichées.                                               |

Dans le même document, la copie d'une note est une nouvelle note, et le texte coupé puis collé conserve sa note. Un en-tête, un pied de page, une note et une zone de texte ne peuvent pas contenir de notes, les numéros y sont donc omis, comme dans Word. **Conserver uniquement le texte** colle le numéro d'une note sous forme de texte.

Un saut de section n'est pas copié, seul le texte qui l'entoure l'est. Une liste ne se joint jamais à une liste de l'autre document, une puce image devient un caractère et un contrôle perd sa liaison avec les données stockées dans son fichier d'origine. Pendant que plusieurs personnes modifient un document, un style absent n'est pas ajouté et son texte reste sans mise en forme. Un tableau dont le document n'a pas le style de tableau ne conserve que la mise en forme de ses propres cellules.

SmartArt, une zone avec ombre et un groupe contenant une image ou un graphique peuvent être collés dans le même document, dans un autre et dans un autre onglet. Le lien d'un tel dessin n'est pas copié. Un WordArt enregistré par Word 2003 n'est pas collé dans un autre document. Pendant que plusieurs personnes modifient un document, aucun de ces objets ne peut y être collé depuis un autre, et SmartArt ne peut pas être copié. Un message le signale. Pour copier SmartArt, utilisez Copier et Coller, pas le glissement avec Ctrl. Les notes de bas de page, les notes de fin et les zones de texte acceptent les images, les graphiques et SmartArt, mais pas les formes, les zones de texte, les groupes ni l'encre, comme dans Word.

Entre onglets ou après rechargement de la page, **Coller** dans le ruban ou le menu contextuel conserve les notes, les commentaires, les signets et les listes lorsque le navigateur fournit le format de presse-papiers de l'éditeur. Certains navigateurs transmettent l'intégralité du contenu copié avec Ctrl+C uniquement avec Ctrl+V. Si seul le numéro d'une note apparaît, annulez le collage et appuyez sur Ctrl+V (Commande+V sur Mac).

Les données supplémentaires sont omises si elles dépassent environ 32 millions de caractères, images comprises. Les images autres que PNG, JPEG et SVG, et les dessins qui nomment un fichier de votre appareil, ne passent pas dans un autre onglet. Une application qui intègre l'éditeur peut désactiver cela avec [`copyBetweenWindows`](./api.md).

## Champs dans le texte collé et glissé {#fields-in-pasted-and-dragged-text}

Un champ qui lit un fichier, nomme l'utilisateur ou exécute une macro (tel qu'INCLUDETEXT, INCLUDEPICTURE, LINK, USERNAME ou MACROBUTTON) ainsi que le champ EMBED d'un objet incorporé deviennent du texte brut avec leur dernier résultat au collage, car n'importe quelle page web peut mettre un tel champ dans le presse-papiers. Les autres champs, comme PAGE ou REF, restent des champs.

Les champs que vous copiez, coupez ou faites glisser dans le document ouvert restent des champs quand vous les y remettez. L'éditeur mémorise leurs instructions exactes jusqu'à la fermeture ou au rechargement du document ; le texte d'un autre document ou programme n'en apporte jamais un qui n'en fait pas partie. Le corps, un en-tête, un pied de page et une note sont ici séparés : un champ déplacé de l'un à l'autre laisse son résultat sous forme de texte. Il en va de même d'un champ dont l'instruction dépasse 65 536 caractères ou imbrique des champs sur plus de huit niveaux, et des plus anciens après 10 000 champs ou un million de caractères.

## Vérifier l'accessibilité {#check-accessibility}

**Révision > Vérifier l'accessibilité** ouvre le volet Accessibilité. Il vérifie le corps, les en-têtes, pieds de page, notes de bas de page, notes de fin et zones de texte selon les règles que Microsoft publie pour Word : les objets sans texte de remplacement ou avec un nom de fichier à la place, les tableaux sans ligne d'en-tête et les contrôles de contenu sans titre sont des erreurs ; les tableaux à cellules fusionnées, fractionnées ou imbriquées et le texte difficile à lire sur son fond (en dessous de 4,5:1) sont des avertissements ; un document sans styles de titre ni table des matières reçoit un conseil. Choisissez un résultat pour y accéder. Un bouton à côté ouvre le texte de remplacement ou les propriétés du contrôle, active la ligne d'en-tête du tableau ou donne au texte une couleur lisible. Le volet revérifie pendant que vous modifiez, après une pause plus longue pour un document long à vérifier. Un résultat hors du corps nomme son emplacement ; le choisir ouvre l'en-tête, le pied de page, la note ou la zone de texte en mode Brouillon. Une zone de texte qui ne peut pas être modifiée sur place est sélectionnée.

**Texte de remplacement** (Mise en page, Format de l'image, Format de la forme et le menu contextuel) décrit les images, formes, graphiques, SmartArt et encres. Son option **Marquer comme décoratif** indique aux lecteurs d'écran d'ignorer l'objet, et le vérificateur l'ignore aussi ; la description est conservée dans le fichier. Les objets enregistrés dans l'ancien format VML n'ont pas d'emplacement pour la marque.

Les commentaires ne sont pas vérifiés, ni le contraste du texte sur une image, un dégradé ou une forme sans remplissage propre. La structure de tableau n'a pas de correction dans le volet, pas plus que les tableaux des en-têtes, pieds de page et notes. Les résultats à l'intérieur d'une zone de texte n'en ont pas quand la zone ne contient que du texte brut, partage son texte avec des zones liées, contient un WordArt ou se trouve dans un en-tête, un pied de page ou une note. La règle publiée sur l'accès restreint concerne les fichiers protégés par la gestion des droits, qui sont chiffrés et ne peuvent pas être ouverts ici. Les hôtes peuvent appeler `checkDocumentAccessibility(model)` depuis `ooxml-core/docx` pour obtenir le même rapport, et masquer la commande avec l'identifiant d'action `check-accessibility`.

## Documents multilingues

La direction d'un paragraphe et la langue du texte sont des propriétés distinctes. Utilisez **Direction du paragraphe** pour une mise en page de gauche à droite ou de droite à gauche, et **Direction du texte** pour forcer explicitement une direction au sein d'un paragraphe. Les commandes de langue enregistrent les balises de langue de Word pour l'écriture standard, l'Asie orientale et les écritures complexes. Les métadonnées de langue ne traduisent pas le texte et n'installent pas de correcteur orthographique.

### Marques d'orthographe et de grammaire {#spelling-and-grammar-marks}

Sans service de vérification fourni par l'hôte, le correcteur du navigateur marque les mots mal orthographiés. Quand l'hôte en connecte un et active la vérification pendant la frappe, Word marque ce que ce service trouve : une ligne ondulée rouge pour l'orthographe, un double trait bleu pour la grammaire. Le mot en cours de saisie n'est pas touché tant que vous ne l'avez pas quitté.

- Faites un clic droit sur un mot marqué, ou placez-y le curseur et appuyez sur **Maj+F10**, pour obtenir des suggestions, **Ignorer une fois**, **Ignorer tout** et, quand le service tient un dictionnaire, **Ajouter au dictionnaire**. Une suggestion constitue une étape d'annulation, et une modification suivie quand le suivi des modifications est activé.
- **Alt+F7** va à l'erreur marquée suivante et ouvre ce menu. Les lecteurs d'écran annoncent les marques comme des fautes d'orthographe ou de grammaire.
- **Fichier > Options > Vérification** propose **Vérifier l'orthographe au cours de la frappe**, et masque les marques de ce seul document.

Les marques ne sont jamais enregistrées, imprimées, copiées ni partagées avec les coauteurs. Les séquences avec **Ne pas vérifier l'orthographe ou la grammaire**, les suppressions suivies et les documents protégés ou finaux ne sont pas vérifiés.

L'éditeur préserve le texte Unicode, y compris l'arabe, l'hébreu, le CJK, les caractères combinants et les emoji. Les polices du navigateur, la mise en forme des glyphes et la disposition bidirectionnelle déterminent l'apparence à l'écran. Ces commandes n'établissent ni une typographie des écritures complexes équivalente à celle de Word, ni sa pagination, ni le comportement des méthodes de saisie (IME) du système d'exploitation.

Le décompte des mots utilise la segmentation Unicode des mots du navigateur, y compris la segmentation par dictionnaire pour les écritures sans espaces lorsqu'elle est disponible. Les décomptes peuvent différer selon les versions d'ICU et par rapport à Microsoft Word. Les navigateurs plus anciens utilisent une solution de repli moins précise.

## Intégration de la co-édition

Le [guide de collaboration](/fr/collaboration) décrit le protocole d'édition versionné et la façon dont une application relie l'éditeur partagé à son autorité. Il s'agit d'une API d'intégration, pas d'un service de collaboration hébergé. Le contrôle d'accès, le réseau, le stockage et la politique de reconnexion relèvent de l'application.

## Langue de l'interface

Définissez la propriété `locale` de l'éditeur partagé (ou la prop `locale` de l'adaptateur) sur `en`, `fr`, `de`, `es`, `zh-CN`, `ja` ou `ko`. Les variantes régionales et d'écriture se résolvent vers la langue prise en charge la plus proche (`fr-CA`, `de-DE`, `es-MX`, `zh-Hans`, `zh-SG`) ; les locales non prises en charge, dont le chinois traditionnel (`zh-TW`, `zh-Hant`), reviennent à l'anglais. `EDITOR_LOCALES` liste les codes et `normalizeEditorLocale()` y ramène n'importe quelle balise. Chaque locale définit toutes les clés de chaînes (vérifié à la compilation et par des tests). Les chaînes allemandes, espagnoles et en chinois simplifié n'ont pas été relues par des locuteurs natifs. Les chaînes japonaises et coréennes ont été lues en entier et leurs termes comparés à ceux publiés par Microsoft (24/12/2026), mais aucun locuteur natif ne les a lues ; voir [Termes japonais et coréens](https://github.com/ChristopherVR/ooxml/blob/main/docs/shared/japanese-korean-terms.md). Changer la langue de l'interface préserve le document courant, la sélection, l'historique d'annulation et les métadonnées de langue du document.

## Créer et modifier des styles

Le sélecteur de styles de l'onglet Accueil du ruban liste les styles de paragraphe du DOCX chargé. L'éditeur résout l'alignement, la direction, l'espacement et le retrait pris en charge à travers les valeurs par défaut du document et la chaîne d'héritage du style sélectionné. La mise en forme directe du paragraphe reste prioritaire. Choisir un style modifie sa référence, sans aplatir les propriétés héritées dans chaque paragraphe.

Ouvrez la galerie ou le volet **Styles**, puis choisissez **Créer un style** pour partir de la mise
en forme de la sélection. Vous pouvez créer un style de paragraphe, de caractère, lié ou de tableau.
**Modifier le style** permet de changer son nom, le style de base et celui du paragraphe suivant,
ainsi que la mise en forme de base du texte. L'annulation et le rétablissement couvrent la définition
du style et son application à la sélection.

L'enregistrement écrit les définitions dans le DOCX et conserve les éléments d'origine que le
modèle ne représente pas. La création de styles est disponible dans les documents locaux non
protégés. Un nouveau style de tableau s'applique au tableau sélectionné si sa structure est
modifiable. Sa mise en forme de paragraphe est enregistrée, même si l'éditeur peut l'afficher autrement.
