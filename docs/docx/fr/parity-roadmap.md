# Jalons de parité avec Word

État vérifié le 2026-10-03 par rapport au modèle actuel, à l'éditeur partagé et aux tests de
non-régression. Revu le 2026-10-15 pour la continuation des notes de bas de page, les tableaux imbriqués, Mettre à jour les champs,
le dessin des graphiques et les pages modifiables en Mise en page à l’impression. L'équivalence avec Microsoft Word est l'objectif, et non une fonctionnalité revendiquée pour
cette version. L'import, la mise en page visuelle, la modification, l'export, la préservation et l'accessibilité
doivent chacun être démontrés séparément. Conserver le XML ne prouve pas qu'il s'affiche
ou se recalcule correctement.

## Base actuelle

Un seul `<docx-editor>` implémente l'interface pour six adaptateurs de cycle de vie : React, Vue,
Angular, Svelte, Solid et Vanilla. Toute la logique du document appartient à `ooxml-core/docx`
et à ses sous-chemins de mise en page et de chargement ; `docx-core` en est une simple réexportation. La logique partagée de dessin,
de diagramme, de mathématiques et de collaboration appartient aux zones correspondantes du cœur.
`ole2` gère les anciens codecs binaires. Corrigez un comportement une seule fois dans l'éditeur partagé,
puis vérifiez-le à travers chaque adaptateur.

Le sous-ensemble actuellement implémenté comprend :

| Domaine                 | Comportement disponible                                                                                                                                                                                                                                                                         | Preuves et limites restantes                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                 |
| ----------------------- | ----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- | ---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| Texte et mise en forme  | Modification, annuler/rétablir, styles de paragraphe et de caractère, polices et couleurs du thème, mise en forme directe, métadonnées de direction et de langue, échelle, espacement, position et crénage de la police, ligatures                                                              | `editor.spec.ts`, `advanced-font-preservation.spec.ts`, `font-advanced-controls.spec.ts`, tests du cœur sur les styles, le thème et les bascules. La mise en forme des glyphes du navigateur et les métriques de Word peuvent différer.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                      |
| Listes                  | Puces, numérotation, définitions à plusieurs niveaux, plans liés aux titres, règles de redémarrage et alignement des marqueurs                                                                                                                                                                  | `numbering-restart.spec.ts`, `heading-numbering.spec.ts`, `multilevel-list-dialog.spec.ts`, tests de numérotation du cœur. Quelques numérotations liées au style ou personnalisées restent limitées.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                         |
| Tableaux                | Commandes de lignes et de colonnes sur des tableaux rectangulaires, propriétés de hauteur, de répétition et de fractionnement des lignes, marges par défaut et des cellules sélectionnées, bordures de cellule et trame unie de cellule ou de tableau                                           | `table-properties.spec.ts`, `table-borders.spec.ts`, `table-shading.spec.ts`, `table-cell-margins.spec.ts`, tests de préservation des tableaux du cœur. Les tableaux fusionnés et imbriqués acceptent les commandes de lignes, de colonnes, de fusion et de fractionnement (voir [préservation](/fr/preservation)) ; l'insertion d'une colonne à gauche d'une cellule fusionnée ou à travers elle est encore refusée ; les tableaux comportant des décalages de lignes, des modifications de ligne suivies ou du balisage en ligne dans les cellules restent protégés. Pas de stylet de bordure par côté ni d'éditeur de remplissage à motif.                                                                                                                                                                                                                                                                                                                                                                                |
| Sections et récits      | Mise en page et sauts par section, en-têtes, pieds de page et notes modifiables, variantes première page/paire/par défaut, Lier au précédent, champs de numéro de page                                                                                                                          | Contrats de navigateur pour le contexte des en-têtes et pieds de page, les variantes, la liaison et l'historique, tests du cœur sur la création et la modification des récits. Les galeries décoratives et la mise en page complète des récits de Word manquent encore.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                      |
| Références et révision  | Résultats de champ modifiables, table des matières et table des illustrations, légendes et renvois, Mettre à jour les champs explicite, commentaires et commandes de suivi des modifications                                                                                                    | `fields.spec.ts` et tests de l'éditeur partagé et du cœur sur les champs, légendes, commentaires et révisions. Les commutateurs de champ non pris en charge et le recalcul automatique restent limités.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                      |
| Images et objets        | Images, disposition des images flottantes prises en charge, liens hypertextes et signets, zones de texte simples en ligne, affichage, insertion et modification des nœuds, du texte, de la disposition, du style et des couleurs des SmartArt, modification des graphiques et des ChartEx admis | Les tests de graphique et de diagramme du cœur partagé et les tests de navigateur du produit couvrent l'historique et l'enregistrement puis la réouverture dans les six liaisons. Le volet Format expose les effets pris en charge, la 3D de forme, le texte, le remplissage à motif, l'analyse, les marqueurs et les titres d'axe ; l'allocation des médias d'image, d'autres cas combinés et la fidélité native de la typographie et des effets restent limités. Les SmartArt utilisent l'interpréteur neutre avec une solution de repli explicite et des caches 2D générés de façon prudente ; Styles et Modifier les couleurs conservent les remplacements par nœud. Des styles natifs plus variés, la création 3D et de texte enrichi complexe et les dessins dans les récits de page restent incomplets. Les vérifications sémantiques de réouverture dans Word et Excel natifs sont délimitées dans le [registre de livraison partagé](https://github.com/ChristopherVR/ooxml/blob/main/docs/project/parity-done.md). |
| Fichier et préférences  | Accueil du menu Fichier, Informations et propriétés, Nouveau, Ouvrir, Enregistrer, Enregistrer sous, Exporter, Imprimer ; langue d'affichage, thème, auteur de révision, préférences d'orthographe, de règle, de marques et de miniatures                                                       | `file-tab.spec.ts`, `document-properties.spec.ts`, tests du mode Backstage et de l'habillage. Les préférences s'appliquent à la session de l'éditeur ; les fichiers récents et le partage par compte ou cloud manquent. Les protections des formulaires, en lecture seule, des commentaires seuls et des modifications suivies seulement sont appliquées (`form-fields.spec.ts`) ; la liste des styles autorisés des restrictions de mise en forme est conservée mais non appliquée.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                         |
| Recherche et co-édition | Rechercher et remplacer tenant compte d'Unicode, avec caractères génériques et critères de mise en forme, synchronisation des étapes fondée sur une autorité et curseurs des pairs                                                                                                              | Tests de recherche, du contrôleur et de collaboration, plus la démo locale de co-édition. La recherche couvre le corps et les autres récits, mais pas encore les commentaires, les zones de texte dans les récits ni la boîte de dialogue Rechercher de l'hôte (corps seulement). Le réseau, les autorisations, la persistance et la coordination de l'enregistrement partagé relèvent de l'hôte.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                            |

Les graphiques placés dans des groupes de dessins apparaissent dans l'éditeur, en Mise en page à l’impression et dans les PDF exportés.

Sept langues d'affichage sont disponibles : anglais, français, allemand, espagnol,
chinois simplifié, japonais et coréen. Il s'agit de la localisation de l'interface, distincte de la langue
du document et de l'orthographe. L'orthographe utilise le service du navigateur ; aucun moteur de
grammaire ou de vérification linguistique équivalent à celui de Word n'est fourni.

Les équations importées, en ligne ou en affichage, s'affichent désormais en MathML natif grâce à
`ooxml-core/math`. **Insertion > Équation** ajoute de nouvelles équations depuis LaTeX ou la galerie, et
l'équation sélectionnée peut être modifiée. Une équation importée qui n'est pas modifiée conserve son OMML
d'origine lorsque le texte qui l'entoure est modifié et enregistré. Les aperçus d'équations non prises en charge affichent un
avertissement visible. Mise en page à l’impression dessine les équations en SVG à partir du modèle de boîtes partagé de `ooxml-core/math`
(l'espace réservé `[Equation]` n'apparaît que lorsqu'aucun objet dessiné n'est disponible) ; cela ne
reproduit pas la mise en page des équations de Word.

Mise en page à l’impression et le PDF dessinent aussi les champs EQ hérités sans résultat enregistré. Ils
prennent en charge les barrés superposés et utilisent le moteur de rendu d'équations partagé pour les fractions, les racines
carrées et indexées, les tableaux centrés, les crochets par défaut et les encadrés. Ces structures peuvent
s'imbriquer. L'enregistrement conserve les codes de champ. L'espacement et l'alignement personnalisés des tableaux,
les barrés superposés imbriqués, la mise en forme mixte des opérandes et d'autres commutateurs restent limités.

Les guides phonétiques de Word (`w:ruby`) composés de texte seul restent groupés lors de la modification du paragraphe.
L'API `editRubyText` met à jour la lecture ou la base à travers des séquences mises en forme. Mise en page à
l’impression et PDF respectent l'élévation de la lecture et les cinq alignements horizontaux, et répartissent
les caractères sur le niveau le plus étroit lorsque c'est demandé. Les lectures latérales (`rightVertical`)
s’affichent à droite de la base. Les kana et le bopomofo restent droits et le texte latin pivote
dans le sens des aiguilles d’une montre. Les guides contenant des champs ou des dessins restent
non pris en charge. Mise en page à l’impression combine aussi
et fait pivoter les séquences d'Asie orientale, ajuste le texte groupé à une largeur donnée et réserve
de la place aux marques d'emphase.

Mise en page à l’impression pagine déjà avec `ooxml-core/docx/layout`, y compris
les sections et colonnes, les règles d'enchaînement, la fragmentation des lignes de tableau, la répétition des en-têtes de tableau,
les notes de bas de page, les en-têtes et pieds de page, les champs de page et les images flottantes prises en charge. La surface
de modification principale reste continue, et les pages de Mise en page à l’impression sont aussi modifiables : le curseur,
la sélection et l'IME passent par la saisie ProseMirror de l'éditeur et sont dessinés sur les pages
(`print-editing.spec.ts`, `print-cursor.spec.ts`). Les en-têtes, pieds de page, notes de bas de page et notes de fin
sont modifiés sur place sur les pages (double-cliquez sur un en-tête ou un pied de page ; appuyez sur le texte d'une note),
et les images flottantes y sont sélectionnables (voir la [liste de la parité réalisée](https://github.com/ChristopherVR/ooxml/blob/main/docs/project/parity-done.md)). Les fusions horizontales et verticales acceptent les modifications, y compris dans les en-têtes de tableau répétés et dans les cellules qui se poursuivent sur la page suivante (`print-table-editing.spec.ts`). Le placement du curseur aux limites de ligne et de page est heuristique. La pagination est approximative.

Création de tableau et Disposition du tableau apparaissent lorsque la sélection entre dans un tableau. Sur les tableaux
rectangulaires du corps, ces onglets proposent les styles intégrés, les styles du document, les options d'apparence du style,
la trame et les bordures des cellules, le dimensionnement des lignes et des colonnes, l'ajustement automatique, l'alignement des cellules, les marges,
la répétition des en-têtes, les formules positionnelles, le tri textuel et numérique, et la conversion en texte.
Les aperçus des styles imitent approximativement la galerie de Word. Reproduire les bordures applique le stylet aux
bords existants. Dessiner un tableau à main levée et la Gomme ne sont pas disponibles. Les résultats des formules
sont mis en cache à l'insertion. Voir `table-tabs.spec.ts`,
`table-cell-alignment.spec.ts` et les tests de modification des tableaux du cœur.

Dans une [salle Yjs](/fr/collaboration), quand deux personnes suppriment des lignes ou des
colonnes différentes au point de vider le tableau, chacune peut annuler sa propre suppression.
Tous les participants doivent utiliser un éditeur à jour. Voir `collaboration-table-deletions.test.ts`.

Mise en page à l'impression et PDF appliquent les règles d'ajustement automatique de Word aux espaces de début et de fin (twips, pourcentages et espaces sans largeur), aux cellules fusionnées dont la largeur préférée diffère de celle de leurs colonnes et aux colonnes en pourcentage à côté d'autres. Un tableau automatique aligné à gauche en mode de compatibilité 15 peut utiliser l'espace supplémentaire d'un retrait négatif. Les colonnes automatiques et en pourcentage d'un tableau imbriqué dans un tableau fixe demandent encore du travail. L'espacement des cellules (`w:tblCellSpacing`) est dimensionné et dessiné comme Word l'enregistre et l'exporte, et se règle dans les Propriétés du tableau.

Les commandes de presse-papiers de la barre d'outils et du menu contextuel conservent la mise en forme HTML et les tableaux pris en charge dans le corps et les récits (`formatted-clipboard.spec.ts`) ; les API de navigateur limitées au texte brut fonctionnent toujours. Le HTML externe ne garantit pas la préservation des propriétés ou objets OOXML non pris en charge. Un tableau collé conserve ses bordures, largeurs de colonnes, hauteurs de lignes, marges de cellules, espacement, trame de fond et alignement, qu'il vienne de cet éditeur, de Word, d'une page web ou d'un tableur ; un motif devient une couleur unie et une position flottante n'est pas reprise. Après un collage depuis Word, Ctrl puis K, M ou T rétablit la mise en forme d'origine, fusionne la mise en forme ou ne garde que le texte. Collage spécial peut aussi utiliser le RTF. Word 16 a rouvert des échantillons du navigateur avec les styles de paragraphe sélectionnés, une note de bas de page et une image incorporée (`word-paste.spec.ts`). Un champ Word entier reste un champ ; les champs qui récupèrent des fichiers ou exécutent des commandes, les champs de formulaire et les champs coupés par la sélection collent leur résultat. Un champ INCLUDETEXT, USERNAME, MACROBUTTON ou EMBED copié ou glissé dans le document ouvert y reste un champ ; entre le corps et un en-tête, un pied de page ou une note, il laisse son résultat sous forme de texte. Fusionner la mise en forme suit la description de Microsoft : l'emphase portée par une partie du texte est conservée et la mise en forme précédant le curseur est reprise. Le texte copié dans un document emporte ses notes, commentaires, signets, styles, listes et dessins dans un autre, y compris dans un autre onglet du navigateur (`copied-notes.spec.ts`, `copied-between-windows.spec.ts` et [Copier du texte vers un autre document](/fr/editing#copy-text-to-another-document) pour les limites). Les en-têtes, pieds de page et notes reprennent aussi les styles et les images ; les notes du HTML propre à Word y restent du texte, et celles d'un texte copié dans cet éditeur sont omises, comme dans Word. Collage spécial propose une image PNG ou SVG copiée. Les images que Word ne référence que par un chemin local ne peuvent pas être récupérées.

## Prochaines priorités d'implémentation

Ceci est la seule liste à jour du travail restant. La [liste de la parité réalisée](https://github.com/ChristopherVR/ooxml/blob/main/docs/project/parity-done.md) consigne le
détail et les limites de chaque fonctionnalité déjà réalisée.

1. **Mise en page fiable.** Les pages de Mise en page à l’impression sont modifiables (curseur, sélection, IME et
   récits). Il reste à traiter le placement du curseur aux limites de ligne et de page, la césure (`autoHyphenation` est lu mais jamais appliqué), le texte entre plusieurs images sur une même ligne, l'ajustement automatique des tableaux, les objets flottants dans les cellules de tableau,
   la mise en page des zones de texte, le texte vertical et d'Asie orientale, les écritures complexes et la substitution de polices
   comparés à des références rendues par Word.
2. **Préservation du document lors de modifications plus riches.** La fusion et le fractionnement de cellules ainsi que les commandes de lignes et
   de colonnes existent. Propriétés du tableau définit l'alignement à gauche, centré et à droite du tableau et modifie le retrait gauche des tableaux rectangulaires alignés à gauche. Il reste à traiter la mise en forme contextuelle des tableaux fusionnés ou imbriqués, et les révisions de structure de tableau modélisées (`cellIns`, `cellDel`,
   `cellMerge`, `tblPrChange`, `trPrChange`, `tcPrChange`), les tableaux qui restent
   refusés (`gridBefore`/`gridAfter`, `hMerge`, SDT de ligne, balisage en ligne dans les cellules),
   l'annulation tenant compte de l'identité et les tests d'enregistrement puis de réouverture, et la couverture du presse-papiers mis en forme à travers
   les paragraphes, les cellules et les récits. L'import des anciens fichiers `.doc` se limite au texte du corps principal et doit prendre en charge
   les tableaux, les en-têtes, les images, les champs et la mise en forme.
3. **Dessins et objets incorporés.** Les SmartArt, les graphiques classiques et la modification des ChartEx admis
   reposent sur le cœur indépendant du format et sur les éléments partagés de `ooxml-ui`. Les galeries de styles et de couleurs des SmartArt
   et les caches 2D générés admis sont implémentés. Viennent ensuite des styles natifs plus variés, la typographie et la 3D
   complexes, la création des relations d'image et les formes au-delà des géométries prédéfinies. N'ajoutez chacun d'eux qu'après que les contrats du modèle, de l'analyseur, de la mise en page et
   de l'écrivain préservent le paquet source. Gardez les commandes d'interface dans `ooxml-ui`
   et les adaptateurs de framework dans la visionneuse.
4. **Étendue de la création dans Word.** Word peut créer et modifier des styles depuis l'onglet Accueil du ruban, et
   l'export DOCX écrit les catalogues de styles, les styles latents et les modifications du thème. Création propose un
   catalogue partagé des noms de thèmes actuels et historiques, des jeux de couleurs et de polices personnalisés nommés avec
   une réutilisation gérée par l'hôte, des commandes d'espacement des paragraphes et des valeurs par défaut pour les nouveaux documents vierges. Rechercher
   des thèmes importe les palettes, polices et matrices de styles autonomes des fichiers `.thmx`, y compris les fichiers
   enregistrés par PowerPoint 16. PowerPoint 16 a appliqué un export Enregistrer le thème actif par COM et
   a renvoyé la couleur d'accentuation attendue.
   La galerie Effets affiche les styles d'effet DrawingML, et les formes Word dessinent les ombres extérieures et
   intérieures ordinaires, les lumières et les bords adoucis. Les valeurs exactes des thèmes historiques, les variantes de thème et les ressources
   associées, ainsi que le rendu de la réflexion, des graphes d'effets (DAG) et des styles 3D restent à faire. Les noms intégrés
   suivent la [galerie Création de Word](https://support.microsoft.com/en-gb/word/training/design-and-edit-in-word)
   et le [catalogue historique documenté](https://learn.microsoft.com/en-us/answers/questions/4838663/office-2013-themes-missing).
   Publipostage prend en charge les lettres, les répertoires, les enveloppes et les planches d'étiquettes prédéfinies, les destinataires
   locaux ou fournis par l'hôte, les champs natifs d'adresse et de formule d'appel, les invites de fusion interactives, la sortie DOCX et
   l'impression, ainsi que les brouillons de courrier électronique ou l'envoi fourni par l'hôte. Les étiquettes personnalisées, les réglages
   d'alimentation des enveloppes propres à l'imprimante et les formats régionaux complets d'adresse et de formule d'appel restent à faire.
   **Révision > Comparer** compare deux fichiers DOCX, ou le document actif et un fichier, affiche un aperçu des modifications
   et exporte une copie distincte avec suivi des modifications. Word 16 et les six bindings acceptent et rejettent ses
   révisions (`e2e/docx/compare-documents.spec.ts`). Combiner des documents et les limites exactes des modifications
   au niveau du caractère restent à faire.
   Références peut générer un index, des citations, une bibliographie et une table des références juridiques à partir
   des champs Word et des sources du document. Le fichier de test de navigateur de Références se rouvre dans Word 16 et conserve
   le même texte de résultat visible après `Fields.Update`. Word ajoute des délimiteurs de paragraphe et de section
   lorsqu'il régénère les champs de bloc. D'autres formats de bibliographie, les sources partagées, les extrémités exactes des signets,
   la mise en forme mixte des références juridiques et les commutateurs de champ moins courants restent à faire.
   Disposition, Format de l’image et Format de la forme proposent les commandes Organiser pour les images et les formes.
   Format de l’image applique les 28 styles d'image, définit une bordure et des effets individuels, règle la luminosité,
   le contraste, la couleur et la transparence, réinitialise l'image et la redimensionne proportionnellement.
   Les modifications enregistrées par le navigateur se rouvrent dans Word 16 (`e2e/docx/picture-drop-wrap.spec.ts`).
   La suppression de l'arrière-plan, les galeries complètes d'effets artistiques et de couleurs, la compression, le remplacement,
   la disposition de l'image et la mise en forme directe des images VML restent à faire. Le recadrage complet (poignées de recadrage de Word, Recadrer selon la forme, recadrage en pourcentage ou en longueur) reste aussi à faire.
   Les positions prédéfinies fonctionnent en Brouillon, en Web et en Mise en page à l’impression. Aligner, Grouper et le passage
   entre ancres fixes et mobiles nécessitent encore Mise en page à l’impression. Le
   regroupement d'images ou d'objets mis en forme, les cellules de tableau à disposition verticale en Mise en page
   à l’impression et en PDF, et une meilleure couverture des objets ancrés à la page restent à faire.
   Les autres travaux restants comprennent le recalcul des champs IF, `=`, DOCPROPERTY et INCLUDE, la recherche et le remplacement
   dans les commentaires, les zones de texte des récits et la boîte de dialogue Rechercher de l'hôte, et l'inspection de l'accessibilité. Le contenu importé non pris en charge doit
   rester visible ou être explicitement signalé et préservé.
5. **Revue de production et intégration.** Ajouter les services de vérification linguistique, la comparaison et la protection
   ainsi que la persistance applicative sous forme de contrats explicites. Compléter la couverture multinavigateur,
   clavier et lecteur d'écran, grands documents et modification simultanée avant
   d'annoncer une fiabilité de niveau remplacement.

## Affichages du document

L'onglet Affichage et la barre d'état proposent Brouillon, Mise en page à l’impression, Web, Mode Lecture,
Plan et Concentration. Web fait s'écouler le contenu sur toute la largeur de l'éditeur et affiche la
couleur de page du document. Brouillon et Web appliquent les règles d'alignement vertical de Mise en page à l’impression aux images et formes flottantes, en estimant les limites de page d'après la hauteur du texte déroulé. Mode Lecture fait s'écouler le corps sur une ou deux colonnes par
écran, avec des boutons de page et une navigation au clavier. Échap revient à
l'affichage précédent de l'éditeur. Concentration masque le ruban et les volets environnants tout en
gardant la mise en page actuelle modifiable.

Plan affiche les titres de premier niveau et les blocs du corps. Il prend en charge le filtrage par niveau,
le développement et la réduction des branches, la mise en forme du texte et l'affichage de la première ligne, les modifications
annulables du niveau hiérarchique, et le déplacement de branches de titres adjacentes au sein d'une section.
Les modifications de niveau conservent le style existant du paragraphe. Les commandes de structure du plan
ne sont pas disponibles pendant le suivi des modifications, la collaboration ou la modification d'un document
restreint. Mode Lecture utilise la disposition en colonnes du navigateur et affiche le corps principal.

## Critères d'acceptation de l'équivalence avec Word

Constituer un corpus versionné de fichiers DOCX créés dans Word, avec des pages de référence rendues par Word
et des attentes sémantiques. Y inclure des documents professionnels ordinaires et des cas
difficiles : sections multiples, tableaux complexes, récits liés, suivi des modifications, champs,
dessins flottants, SmartArt, graphiques et équations, RTL et CJK, substitutions de polices et fichiers
volumineux. Recouper avec un autre moteur de rendu lorsque c'est utile, mais Word reste la référence
principale pour l'objectif annoncé.

Pour chaque fonctionnalité prise en charge, exiger :

- Les diagnostics d'import et le modèle et le texte attendus, y compris le contenu non pris en charge.
- La modification dans l'interface, annuler/rétablir, la sélection et le comportement au clavier dans les six liaisons.
- La validation de l'export, la réouverture dans Word et dans cet éditeur, et des vérifications que les
  parties, relations et types de contenu non concernés ainsi que le XML source opaque restent intacts.
- Le nombre de pages, les positions des lignes et des formes et des comparaisons visuelles avec des
  tolérances consignées. Un test d'écrivain réussi n'établit pas la parité visuelle.
- La couverture de l'accessibilité, du presse-papiers et de l'IME ; les versions du navigateur et des polices consignées
  avec les références visuelles afin de pouvoir analyser les différences.

Le corpus de référence Word, la façon de le régénérer et ses résultats actuels figurent dans
[vérification](/verification) (anglais).

Les vérifications Word COM existantes documentées dans la [liste de la parité réalisée](https://github.com/ChristopherVR/ooxml/blob/main/docs/project/parity-done.md)
valident des propriétés exportées précises. Elles constituent des preuves utiles pour ces cas,
mais ni un corpus complet de comparaison de documents rendus, ni une preuve de parité complète.

## Conditions de publication

Exécuter les vérifications CI du dépôt, les contrats de navigateur des frameworks et les vérifications indépendantes
des consommateurs empaquetés. Consommer une version publiée du cœur, rétablir toute dépendance `file:`
temporaire avant de valider, et refuser toute copie de la logique du cœur ou des codecs binaires. Aucune fonctionnalité
non prise en charge ne doit disparaître sans avertissement. Consigner les approximations connues dans l'interface et la documentation et
exiger des preuves pour chaque fonctionnalité revendiquée.

La [liste de la parité réalisée](https://github.com/ChristopherVR/ooxml/blob/main/docs/project/parity-done.md) consigne le comportement implémenté et ses
limites. [Édition du texte](/fr/editing) et [collaboration](/fr/collaboration) décrivent les
contrats d'intégration actuels.
