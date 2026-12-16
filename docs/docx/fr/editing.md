# Édition du texte

**Insertion > Pages** propose Page de garde, Page vierge et Saut de page. Le saut de colonne se
trouve dans **Mise en page > Sauts**. **Insertion > Commentaire** ouvre le même éditeur de
commentaires ancrés que **Révision > Nouveau commentaire**. Sous Windows, **Ctrl+Alt+M** l'ouvre depuis le corps du document actif. Ouvrez un en-tête ou pied de page pour
utiliser **Lier au précédent** dans son onglet contextuel. **Insertion > Symboles** contient Équation
et Symbole. La commande Vidéo en ligne n’apparaît dans **Insertion > Média** que lorsque l’hôte indique les sites vidéo qu’elle peut incorporer (`onlineVideoHosts`) ; sans eux, la commande est masquée.

Chaque framework monte le même éditeur en composant web. Les commandes, les raccourcis clavier, la recherche, les métadonnées de langue et la conversion de documents n'ont qu'une seule implémentation.
Utilisez **Ctrl+]** ou **Ctrl+[** pour augmenter ou diminuer la taille de police d'un point. Chaque séquence de texte sélectionnée conserve sa propre taille relative et, avec une sélection vide, seul le prochain texte saisi change.

Sous Windows, appuyez sur **Ctrl+Maj+Espace** dans l'éditeur pour insérer une espace insécable et garder les mots voisins sur une même ligne.
Appuyez sur **Ctrl+Maj+Entrée** dans l'éditeur Windows pour insérer un saut de colonne.

## Rechercher et remplacer

Utilisez **Rechercher et remplacer** ou **Ctrl+F** (**Commande+F** sur macOS) lorsque l'éditeur a le focus. Saisissez une expression, puis utilisez **Suivant** ou **Précédent** pour parcourir les correspondances. **Respecter la casse** contrôle la distinction entre majuscules et minuscules. **Plus >>** affiche les autres options : **Mot entier**, **Utiliser les caractères génériques**, **Respecter le préfixe**, **Respecter le suffixe**, **Ignorer les signes de ponctuation** et **Ignorer les espaces**. **Caractères spéciaux** insère les codes de Word (par exemple `^p` pour une marque de paragraphe, `^t` pour une tabulation (qui accepte aussi `^9`) ou `^?` pour un caractère quelconque) dans le champ actif. La touche Échap ferme le panneau et rend le focus au document. Dans une recherche simple, Espace blanc (`^w`) correspond à une suite d'espaces, d'espaces insécables et de tabulations. Il n'est pas disponible avec **Utiliser les caractères génériques**.

Les caractères génériques suivent la syntaxe de Word (`?`, `*`, `@`, `<`, `>`, `[abc]`, `[a-z]`, `[!x]`, `{n,m}`, groupes `( )` et échappements avec `\`). Lorsqu'ils sont activés, les options de mot entier, de préfixe, de suffixe et d'ignorance des caractères sont désactivées, comme dans Word. Dans **Remplacer par**, `\1` à `\9` insèrent les groupes du motif et `^&` insère le texte trouvé.

La recherche couvre les séquences de texte mises en forme adjacentes. Une recherche simple ne trouve pas de correspondance à cheval sur plusieurs paragraphes, cellules de tableau ou sauts de ligne forcés ; `^p` permet de rechercher à travers une marque de paragraphe. Elle évite les correspondances qui scinderaient un graphème Unicode, par exemple une partie d'une séquence combinante ou d'un emoji composé. Les critères de mise en forme (Format > Police, Paragraphe et Style) sont disponibles dans Rechercher et remplacer, seuls ou avec du texte.

**Remplacer** modifie la correspondance courante ; **Tout remplacer** modifie toutes les correspondances du document en une seule opération annulable. Le texte de remplacement reprend la mise en forme du premier caractère trouvé. Le texte situé hors de la correspondance conserve sa mise en forme. La recherche fonctionne en lecture seule ; le remplacement y est désactivé. Les contrôles de préservation DOCX existants s'appliquent toujours à l'export de modifications effectuées autour d'un contenu source non pris en charge.

## Documents multilingues

La direction d'un paragraphe et la langue du texte sont des propriétés distinctes. Utilisez **Direction du paragraphe** pour une mise en page de gauche à droite ou de droite à gauche, et **Direction du texte** pour forcer explicitement une direction au sein d'un paragraphe. Les commandes de langue enregistrent les balises de langue de Word pour l'écriture standard, l'Asie orientale et les écritures complexes. Les métadonnées de langue ne traduisent pas le texte et n'installent pas de correcteur orthographique.

L'éditeur préserve le texte Unicode, y compris l'arabe, l'hébreu, le CJK, les caractères combinants et les emoji. Les polices du navigateur, la mise en forme des glyphes et la disposition bidirectionnelle déterminent l'apparence à l'écran. Ces commandes n'établissent ni une typographie des écritures complexes équivalente à celle de Word, ni sa pagination, ni le comportement des méthodes de saisie (IME) du système d'exploitation.

Le décompte des mots utilise la segmentation Unicode des mots du navigateur, y compris la segmentation par dictionnaire pour les écritures sans espaces lorsqu'elle est disponible. Les décomptes peuvent différer selon les versions d'ICU et par rapport à Microsoft Word. Les navigateurs plus anciens utilisent une solution de repli moins précise.

## Intégration de la co-édition

Le [guide de collaboration](/fr/collaboration) décrit le protocole d'édition versionné et la façon dont une application relie l'éditeur partagé à son autorité. Il s'agit d'une API d'intégration, pas d'un service de collaboration hébergé. Le contrôle d'accès, le réseau, le stockage et la politique de reconnexion relèvent de l'application.

## Langue de l'interface

Définissez la propriété `locale` de l'éditeur partagé (ou la prop `locale` de l'adaptateur) sur `en`, `fr`, `de`, `es` ou `zh-CN`. Les variantes régionales et d'écriture se résolvent vers la langue prise en charge la plus proche (`fr-CA`, `de-DE`, `es-MX`, `zh-Hans`, `zh-SG`) ; les locales non prises en charge, dont le chinois traditionnel (`zh-TW`, `zh-Hant`), reviennent à l'anglais. `EDITOR_LOCALES` liste les codes et `normalizeEditorLocale()` y ramène n'importe quelle balise. Chaque locale définit toutes les clés de chaînes (vérifié à la compilation et par des tests). Les chaînes allemandes, espagnoles et en chinois simplifié n'ont pas été relues par des locuteurs natifs. Changer la langue de l'interface préserve le document courant, la sélection, l'historique d'annulation et les métadonnées de langue du document.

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
