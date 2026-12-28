# Registre des capacités de Visio {#visio-capability-ledger}

## Listes ordonnées {#ordered-lists}

Insertion > Container propose Horizontal list et Vertical list pour les formes ordinaires de premier niveau.
La sélection est triée le long de l'axe de la liste, les éléments sont centrés en travers de l'axe et des
espacements d'un quart de pouce sont ajoutés. Les déplacements et le nouveau cadre forment une seule
étape d'annulation. Une liste se déplace avec ses membres. Déposer une forme dans la liste ou en dehors met à jour
les relations ordonnées et les liens inverses. Lock Container empêche les changements d'appartenance. Le
glisser libre laisse toujours les éléments là où ils ont été déposés. Les listes restreintes par catégorie et
les listes de couloirs ou de phases restent hors de l'éditeur de listes ordinaire.

Visio 16 a ouvert les exemples à trois rectangles de `edit-ordered-list.test.ts`.
`ContainerProperties.GetListMembers()` a renvoyé 1, 2, 3 pour la direction 0 et 3, 2, 1 pour
la direction 2. Les deux avaient `User.msvSDListSpacing` à 0.25 pouce et `MemberOfContainers` à 4 sur
chaque élément. Leurs `Relationships` utilisaient `DEPENDSON` de genre 2 sur la liste et 5 sur chaque élément.
Pour les mêmes formes dans un conteneur simple, `GetMemberShapes` a renvoyé 1, 2, 3 et Visio
a signalé respectivement les genres 1 et 4. La galerie, l'annulation, le rétablissement et la réouverture du fichier sont couverts
par `e2e/visio/diagram-parts.spec.ts`.

## Limites de paragraphe du texte brut dans les anciens VSD {#legacy-vsd-plain-text-paragraph-boundaries}

Visio natif enregistre un saut de ligne structurel à la fin du texte de forme binaire non vide.
L'aperçu masque ce marqueur, mais conserve les sauts finaux délibérés, les sauts initiaux,
les tabulations et les espaces. Enregistrer dans un VSD distinct une modification de texte autorisée de même longueur
conserve le marqueur d'origine et refuse toujours un texte périmé ou des modifications de ses caractères
de contrôle. Le fichier d'origine n'est pas modifié.

Générez les entrées de test natives avec
`scripts/office/visio/record-visio-vsd-text.ps1`, puis définissez
`VISIO_NATIVE_VSD_TEXT_DIR` sur ce répertoire de sortie. Cette vérification ne couvre pas les
champs de texte des anciens fichiers ni les caractères de contrôle non résolus.

## Edit Master dans les formes groupées {#edit-master-in-grouped-shapes}

Edit Master peut cibler un groupe ou une forme individuelle dans le Document Stencil d'un dessin ou dans un
fichier de gabarit modifiable. Le `shapeId` de `edit-document-master`
désigne une forme du maître. L'éditeur suit le chemin `MasterShape` correspondant
sur chaque page pour mettre à jour la mise en forme héritée et conserve les remplacements locaux.
Il refuse de réécrire une partie de maître partagée par d'autres entrées. Les changements de largeur et de hauteur
s'appliquent au groupe dans son ensemble. Le redimensionnement des membres individuels, le dessin de
géométrie dans le maître et les comparaisons de réouverture native restent ouverts.

## Saturation et luminosité RVB bornées de ShapeSheet {#bounded-shapesheet-rgb-saturation-and-luminosity}

[SAT](https://learn.microsoft.com/en-us/office/client-developer/visio/sat-function)
et [LUM](https://learn.microsoft.com/en-us/office/client-developer/visio/lum-function)
renvoient des valeurs natives de 0 à 240 pour une expression RVB explicite contenant des canaux
entiers de 0 à 255. Une modification de forme actualise les résultats numériques sans changer
les formules ni la palette du document. Les références à la palette, l'entrée TSL et les
conversions de couleur arbitraires restent non prises en charge.

## Formats de longueur bornés de FORMATEX dans ShapeSheet {#bounded-shapesheet-formatex-length-pictures}

Les formules ShapeSheet peuvent utiliser [FORMATEX](https://learn.microsoft.com/en-us/office/client-developer/visio/formatex-function)
dans des consommateurs de texte tels que STRSAME et FIND. Les formats numériques simples complétés par des zéros,
comme 0.00 et #,##0.00, prennent en charge les littéraux in, inch, cm, mm, ft et m. Indiquez les deux
unités pour convertir un nombre simple (par exemple, 5.5 cm en 0.18 ft), ou seulement une
destination pour une longueur qui a déjà une unité. Le redimensionnement de la forme actualise
les caches dépendants sans changer les formules.

L'éditeur ne devine pas les unités d'affichage manquantes et ne prend pas en charge les conversions régionales, les formats
de pourcentage, les suffixes d'unité localisés, les formats de calendrier ni les opérandes de texte.

## Équations Word intégrées, vérifiées par rapport à Visio 16, 2026-11-26 {#embedded-word-equations-checked-against-visio-16-2026-11-26}

Visio 16 avait désactivé `DoCmd(1646)` (`visCmdMSOInsertEquation`). `InsertObject` a rejeté les
ProgID `Equation.3` et `Equation.DSMT4`. `InsertFromFile` a intégré un document Word contenant Office
Math sous la forme d'une forme `ForeignType="Object"`. La page renvoie à un DOCX dans `visio/embeddings` et le
paquet contient une relation EMF distincte, mise en cache. Le visualiseur dessine un aperçu en lecture seule d'Office
Math à partir de ce DOCX et conserve l'intégration complète, ses relations et son EMF lors de la
modification du dessin. L'aperçu couvre les équations qui respectent les limites configurées. La mise en page Word,
les anciennes charges utiles d'équation, la modification des équations et l'insertion native d'équations restent à faire.
Visio 16 a rouvert le dessin exporté par COM, l'objet OLE intact et la nouvelle
position horizontale conservée.
[Commandes Visio](https://learn.microsoft.com/en-us/office/vba/visio/concepts/docmd-docmd-commands)
[ForeignData](https://learn.microsoft.com/en-us/openspecs/sharepoint_protocols/ms-vsdx/c5a5df0c-02e6-4e72-9042-d5766f614cf5)

## Liaison de l'organigramme, Shape Data et redimensionnement, vérifiés par rapport à Visio 16, 2026-10-31 {#org-chart-glue-shape-data-and-resize-checked-against-visio-16-2026-10-31}

- **Forme de la liaison.** Un organigramme généré par le noyau (le modèle Organization Chart) a été ouvert dans
  Visio 16 par COM. Visio lit nos lignes `ToCell="Connections.X4"` / `Connections.X1` avec
  `ToPart` 103 / 100 comme `Connections.Bottom.X` / `Connections.Top.X` (ses propres noms pour les
  lignes Connection des masters Belt : Top, Left, Right, Bottom, Float), chaque connecteur garde ses deux
  extrémités sur ces points, et le déplacement d'une position par COM (PinX + 1.5) maintient la ligne sur le
  point Top, EndX/EndY suivant le mouvement. La forme numérotée est donc écrite telle quelle. L'échange de
  Belt lit désormais aussi la forme nommée (`Connections.Bottom.X`) lorsqu'un organigramme l'enregistre ainsi.
- **La promotion transporte tout le Shape Data.** `visioOrgSwapMaster` copie chaque ligne Prop de la
  position (libellé, invite, type, format, valeur, masqué) vers le Manager Belt, et pas seulement les cinq
  lignes de l'organigramme. Seules les lignes de durée et de devise (types 6 et 7), que l'éditeur ne sait pas écrire,
  sont laissées à celles du master.
- **PinY du cadre photo.** L'écart de 0.0035 in noté le 2026-10-31 ne s'est pas reproduit : un
  Position Belt redimensionné à 2 x 1.2, 1.8 x 1.0, 2.4 x 1.5 et 1.625 x 1.1 in a les mêmes
  PinX, PinY, Width et Height sur ses deux sous-formes directes que ceux donnés par Visio 16 après le même
  redimensionnement par COM (égaux à 8 chiffres ; le PinY du cadre vaut 0.6338172572 à 2 x 1.2). Un test
  unitaire fige cette valeur. Le chiffre précédent venait probablement d'un organigramme dont l'épaisseur de ligne était
  mise en cache différemment ; aucune modification de formule n'a été nécessaire.
- **Un Manager qui perd son dernier subordonné : pas de changement.** Les masters Belt de Visio portent
  `User.ShapeType` (Executive 0, Manager 1, Position 2), `User.HasSubordinates` (un simple 0)
  et `User.msvReplaceClass = "visOrgChart"`, de sorte que le type est changé par le remplacement du complément
  d'organigramme, et non par une formule, et le complément n'est pas exécuté par une application COM
  invisible (`Addons` liste Organization Chart, mais aucune commande Subordinate ou Delete n'est
  accessible sans l'interface). Rien de ce qui a été observé n'indique si Visio rétablit un Manager Belt ni
  ce qu'il fait pour une forme collée sous un Position Belt ; ni l'un ni l'autre n'est donc implémenté.

## Alignement des taquets de tabulation et l'éditeur Tabulations, vérifié par rapport à Visio 16, 2026-10-31 {#tab-stop-alignment-and-the-tabs-editor-checked-against-visio-16-2026-10-31}

Mesuré dans Visio 16 (installé, par COM) : des formes dont les lignes Tabs avaient été injectées dans le XML
de la page (les paires `Position<n>`/`Alignment<n>` de l'entrée ci-dessous), ouvertes, puis la page exportée avec
`Page.Export` en SVG, dont les décalages `dx` donnent les positions du texte (Calibri 12 pt, marge gauche 0).
Les codes d'alignement sont 0 gauche, 1 centré, 2 droite et 3 décimal : un 12.50 placé après une tabulation était centré
(`dx` 4.281em), terminait (3.142em) ou avait sa virgule (4.408em) sur le taquet de 1 in, et sur 0 il commençait
à cet endroit (5.421em). Un taquet décimal sur un texte sans séparateur décimal termine le texte sur le taquet, comme
le fait un taquet droit. Sans taquets, les tabulations avancent jusqu'au multiple suivant de 0.5 in ; après le dernier
taquet, les mêmes pas de 0.5 in se poursuivent à partir de ce taquet ; une tabulation va toujours vers un taquet situé strictement à droite
du texte précédent ; un texte qui ne peut pas tenir avant un taquet droit suit directement le texte précédent.
Les taquets sont mesurés depuis le bord gauche du bloc de texte à l'intérieur de la marge (une marge de 0.25 in a déplacé
le taquet avec elle). Dans un paragraphe centré ou aligné à droite, la ligne est composée à partir de son propre début
puis la ligne entière est déplacée vers son ancre, si bien que les taquets sont mesurés depuis ce début.

Visio 16 a ignoré l'alignement d'une ligne Tabs qui ne contenait qu'une seule paire Position/Alignment dans le XML
injecté (le taquet fonctionnait comme un taquet gauche, et la ligne réenregistrée contenait la valeur d'alignement comme seconde
position) ; avec une seconde paire, même une paire `0`/`0`, chaque code était respecté. L'éditeur écrit donc
toujours au moins deux paires, complétées par la paire 0/0 que Visio ajoute lui-même lors d'un réenregistrement.

Modifié : `visioTabStarts` gérait déjà les quatre alignements et dispose désormais de tests unitaires construits à partir de
ces positions (`tab-stops-visio.test.ts`) ; le moteur de rendu (et l'export PDF, qui dessine ses
lignes) compose désormais les lignes centrées et alignées à droite avec des tabulations au lieu de conserver un seul passage. L'onglet Tabs
de la boîte de dialogue Texte écrit les taquets (`tabStops` sur `format-text`, une liste telle que
`36, 108 center, 180 decimal` en points), couvert par `edit-text-tabs.test.ts` et
`e2e/visio/text-tab-stops.spec.ts`. Les champs de la boîte de dialogue ne sont qu'en anglais, comme le sont aujourd'hui les autres
champs de la boîte de dialogue.

Les lignes justifiées et distribuées avec des tabulations, ainsi que celles de droite à gauche, suivent depuis le 2026-12-28
(`mixed-direction-native.test.ts`). Reste à faire : les taquets sont mesurés depuis la marge du bloc de texte, et non depuis le retrait gauche d'un paragraphe (non vérifié) ;
l'éditeur écrit la ligne Tabs 0 pour toute la forme, si bien qu'un texte dont les marqueurs `tp` pointent vers d'autres
lignes Tabs conserve ces lignes ; la liste raccourcie met à zéro les paires en trop au lieu de supprimer des cellules ;
le fichier que Visio écrirait lui-même pour un seul taquet est inconnu.

## Graphiques de données comme masters de graphiques de données Visio, 2026-10-31 (vague 6) {#data-graphics-as-visio-data-graphic-masters-2026-10-31-wave-6}

**Comment l'échantillon a été obtenu.** La vague 5 n'avait pas pu lier un graphique par `Visio.InvisibleApp`.
`Visio.Application` avec `Visible = $false` le lie, mais seulement pour une forme liée à
une ligne de données : lier une forme à un jeu d'enregistrements (`DataRecordsets.AddFromXML` avec une chaîne XML ADO,
puis `Shape.LinkToData`), ouvrir un stencil avec `Documents.OpenEx(DVCALL_U.VSSX, 64)` et affecter
`Shape.DataGraphic = Masters.ItemU("Data Table 1")`. Visio a alors construit son propre graphique pour les
colonnes (`Data - Test`, une barre de progression et un jeu d'icônes Flags) et l'a enregistré ; la relecture de
`Shape.DataGraphic` le nomme. La structure enregistrée par Visio (consignée dans le scratchpad, non
validée) : le propriétaire reste la forme 1 mais devient `Type="Group"`, en gardant sa propre géométrie et son texte
(`DisplayMode` 1 le dessine derrière les membres) ; sa section User gagne
`visDGDisplayFormat` (`F="USE({UniqueID of the graphic})"`), `msvLayoutIncludeSubshapes` et
`visDGDefaultPos` ; ses Controls gagnent `msvDGPosition` ; la page gagne un calque `Data Graphic` et
`User.msvDGCalloutGap` ; la feuille du document gagne `User.msvLastAppliedDataGraphic`. Chaque légende
est une instance enfant du master de légende dont `Prop.msvCalloutField` est une formule portant sur la ligne Shape Data du propriétaire
(`Sheet.1!Prop._VisDM_Sales`), dont `visDGDefaultPos` est un point PNT et dont le
pivot est une formule de ce point et de la taille du propriétaire. Le graphique lui-même est un master masqué
de type 2 dont la feuille de page contient `visDGNextItemID` et `msvDGCalloutGap` et dont les formes énumèrent les
éléments (`visDGUseMaster` = `USE("Progress bar")`, `visDGField0` = `{Sales}`). Les seuls
fichiers livrés avec des instances de graphique de données sont les modèles de style PivotDiagram (PBASLN, PCRTSK, PCSHFL,
PRSAVL, PRSSTS, PTSKST et SOCIAL_DISTANCING) ; aucun exemple ni autre modèle n'en contient.

**Ce qui est écrit (`data-graphic-masters.ts`, `data-graphic-instance.ts`,
`edit-data-graphic.ts`).** Une nouvelle modification `set-data-graphic` fait du graphique d'une forme locale exactement une
liste d'éléments (texte, barre ou icône sur une ligne Shape Data, avec une position et une plage) ; une liste vide
le supprime. Elle ajoute les propres masters de légende de ce paquet, rédigés comme l'ont été les masters CFF de la vague 5 :
les noms de Visio (`Text callout`, `Data bar 1`, `Status icons`), ses cellules `msvCalloutType`,
`msvCalloutField` et `visDG*`, et des formes dessinées ici (un champ de texte bordé, un cadre avec un
second tracé aussi large que la part de la plage, un cercle dont le remplissage est une formule de la part :
rouge, orange, vert). Les masters DVCALL de Microsoft ne sont pas copiés. Le master masqué de graphique de données
porte les éléments ; le `visDGDisplayFormat` du propriétaire le désigne par GUID. Le propriétaire devient un groupe,
les légendes sont des enfants dont les cellules de valeur sont des formules sur la ligne du propriétaire, et chacune met en cache
ce que Visio calculerait. Les positions sont les huit de la galerie Position, stockées sous forme de
points `visDGDefaultPos` (`PNT(5,5)` : au-delà du bord éloigné sur chaque axe, `-1` au-delà du bord proche,
2 centré) ; les éléments à une même position s'empilent selon `visDGStackHeight`. La lecture, Position,
Auto Space, Configure et la liste Advanced Data Graphics fonctionnent à partir de ces cellules
(`ui/data-graphic-native.ts`) ; une forme locale avec géométrie et sans parties marquées
prend le graphique natif, toute autre conserve les formes marquées.

**Ce qui le maintient exact.** Les cellules de valeur des légendes sont des formules, mais le fichier les met aussi en cache,
et le visualiseur dessine le cache. Après des modifications de Shape Data, d'actualisation des données, de liaison, de suppression de liaison ou de redimensionnement, chaque
graphique natif des pages touchées est réécrit à partir de ses propres cellules avec les mêmes identifiants de forme
(`edit-data-graphic-refresh.ts`). Le redimensionnement, la suppression et la duplication du propriétaire s'exécutent avec le
graphique retiré puis réécrit ensuite (les modifications de groupe refusent les membres de stencil
qui portent leurs propres formules de pose) : un redimensionnement dispose les légendes pour la nouvelle taille, une copie a son
propre graphique. La mise en forme d'un propriétaire met en forme les cellules de la forme elle-même et non les légendes.
Trois petites modifications du code partagé ont été nécessaires : l'analyseur de formules lit un GUID entre accolades comme du texte, `USE` est une
fonction qui ne lit aucune cellule, et une modification de Shape Data ne refuse plus parce qu'une légende lit la
ligne.

**Vérifié dans Visio 16 par COM (`Visio.InvisibleApp`, un fichier issu de `set-data-graphic`).** Le
`DataGraphic` de la forme indique `Data Graphic` ; les trois légendes signalent `IsDataGraphicCallout`
True et nomment leurs masters ; leurs pivots sont en dessous, en dessous et au-dessus à droite de la forme, comme
écrit. Définir `Prop.Sales` à 10 et `Prop.Region` à `South` par COM change le champ de la
légende de texte en `South`, le `Prop.msvCalloutField` de la barre et de l'icône en 10, leur
`PercentFilled` en 0.2 et le remplissage de l'icône en rouge, et la page exportée indique `Region: South`.
Les légendes suivent donc les données dans Visio lui-même, et pas seulement dans notre visualiseur.

**Non fait.** Une instance de master de stencil (chaque forme de Data Visualizer) et un groupe ordinaire
reçoivent encore les formes marquées : Visio y crée un groupe contenant une copie héritante, et les règles de membres et de
formules de pose des modifications de groupe la refusent. Les masters de légende sont les nôtres : la
galerie des styles de barres de données, jeux d'icônes et formes de légende de Visio (DVCALL) n'est pas proposée, et un
graphique que Visio a construit avec eux se relit mais se modifie avec les mêmes trois types. La
poignée `msvDGPosition`, le calque `Data Graphic`, `msvDGCalloutGap` sur la page et
`msvLastAppliedDataGraphic` ne sont pas écrits (l'écart est un 0.05 in littéral dans les formules). La boîte de dialogue
Edit Data Graphic de Visio n'a pas été ouverte sur notre fichier (COM ne peut pas piloter une boîte de dialogue) ; une légende de barre et une
légende d'icône sont dessinées ici, mais leur aspect a été vérifié dans le visualiseur, non comparé pixel à
pixel avec celui de Visio. Grouper un propriétaire, le dissocier et lui appliquer change-shape ne sont pas pris en charge.

## Cellules de taquets de tabulation, vérifiées par rapport à Visio 16, 2026-10-31 {#tab-stop-cells-checked-against-visio-16-2026-10-31}

Visio 16 enregistre les taquets de tabulation d'un paragraphe dans une seule ligne Tabs (celle qu'un marqueur `tp` sélectionne, la ligne 0 par
défaut) sous forme de paires de cellules numérotées à partir de 0 : `Position0` en pouces avec `Alignment0`, puis
`Position1` et `Alignment1`. Les masters de stencil que Microsoft livre le montrent (Entity dans
ENTITY_M.VSSX : 0.25 et 0.75 in, gauche ; Pivot Node dans DRILLD_M.VSSX : 1 in, alignement 2), et une forme
de page que Visio 16 a réenregistrée après l'injection d'un taquet conserve les mêmes noms avec `U="IN"`. Notre
lecteur lisait déjà ces noms, aucun code n'a donc changé ; les tests utilisent désormais le XML enregistré par Visio
(`tab-stops.test.ts`). L'échantillon enregistré par Visio est consigné par `scripts/office/visio/record-visio-tab-stops.ps1`.

Non clos : COM ne peut pas ajouter de taquets de tabulation. La section Tabs refuse `AddRow` (« Operation not allowed
for this row type ») et les écritures de cellules sur une forme de texte ne sont pas conservées à l'enregistrement ni à la réouverture, si bien qu'aucun taquet
n'a été écrit par Visio lui-même. Les codes d'alignement 1 à 3 (centré, droite, décimal) suivent l'ordre
documenté et ne sont pas comparés à la mise en page du texte de Visio, que COM n'expose pas.
Les taquets d'une ligne supérieure à 0 ne se voient dans aucun stencil ni fichier enregistré.

## Passe de terminologie des paramètres régionaux, 2026-10-31 {#locale-terminology-pass-2026-10-31}

Les chaînes de, es, fr et zh-CN ajoutées pour les onglets Picture Format, Container Format, Org Chart,
Data Visualizer, Data Graphic Fields, Bevel et 3-D Rotation, Cross-Functional Flowchart et pour
le backstage Fichier ont été vérifiées pour la cohérence terminologique, et non par un locuteur natif. Modifications :
de Bevel `Abschrägung` (en accord avec « No Bevel »), `Container-Format` et `Container-Formatvorlagen`,
« Swimlanes » et « Verbindungslinien » du backstage, et `.vsdx-Datei` dans les chaînes de texte ; es : formulation du
message de redimensionnement de conteneur ; fr Crop `Recadrer` (en accord avec Crop to Square et Reset Crop) ; zh-CN
Add Comment `添加批注` (en accord avec Comments). Les noms de Picture Format (de, es, fr, zh-CN) correspondaient déjà
aux termes attendus. Les chaînes doivent encore être relues par un locuteur natif.

## Actualisation de Data Visualizer et libellés de connecteurs, 2026-10-31 {#data-visualizer-refresh-and-connector-labels-2026-10-31}

- **Les libellés de connecteurs sont le texte propre du connecteur.** `create-line` accepte un `text` facultatif ;
  la ligne reçoit un bloc de texte (`TxtPinX` à `Width*0.5`, `TxtAngle` de `-Angle` pour que le libellé reste horizontal)
  et un élément `Text`, de sorte qu'un libellé se déplace, se réachemine et est supprimé avec son connecteur. Visio 16 a ouvert
  un fichier Data Visualizer par COM et a lu `Yes` et `No` comme le `Text` des connecteurs. Les fichiers dessinés par
  la version précédente conservent leurs zones de texte de libellé séparées jusqu'à la prochaine actualisation, qui les
  supprime.
- **Une actualisation conserve les formes dont la clé de ligne correspond.** Une étape dont le Process Step ID et le Shape Type
  sont inchangés conserve son identifiant de forme, sa mise en forme et ses connecteurs collés : seuls son texte, son Shape Data et
  (dans un organigramme interfonctionnel, quand sa Function a changé) son couloir sont mis à jour. Un connecteur dont la
  clé `from>to` subsiste et dont les extrémités ont été conservées garde son identifiant et seul le texte de son libellé est mis à jour.
  Les étapes dont le Shape Type a changé, les nouvelles lignes et les nouveaux liens sont dessinés ; les lignes et liens absents de
  la table sont supprimés. Les formes ajoutées par l'utilisateur ne sont pas touchées.
- **Une seule étape d'annulation.** Un dessin ou une actualisation est un seul appel `applyEdits`. Une instance de stencil ne peut être
  supprimée que dans une transaction composée uniquement de suppressions, si bien que `delete-shape` accepte `deferred: true` : l'éditeur
  exécute ces suppressions après le reste du lot dans une transaction à part, toujours en un seul appel pour
  l'appelant. (Mise à jour 2026-12-29 : les autres lots qui suppriment un groupe ou une forme de gabarit parmi d'autres
  modifications s'exécutent dans l'ordre donné, `edit-delete-runs.ts`.)
- **Reste à faire : les masters de graphiques de données.** Les graphiques de données restent des formes marquées séparées. Constats pour
  qui poursuivra : `Shape.DataGraphic = master` par l'`InvisibleApp` de Visio 16 importe les masters du
  graphique dans le document mais ne le lie pas à la forme (la relecture de `DataGraphic` est
  vide et la page ne reçoit aucune légende), si bien que l'application d'un graphique n'a pas pu être capturée par COM ici.
  Ce que Visio écrit lui-même a été lu dans ses modèles PivotDiagram livrés : le propriétaire devient un
  `Group` dont les enfants comprennent une copie héritante de la forme d'origine (`MasterShape`) et une
  instance par élément de légende (`Border rectangle`, `Text callout`, ...), chacune étant une instance de master de stencil
  dont les cellules sont des formules sur les lignes `Prop` du propriétaire (`visDGCalloutItem`,
  `visDGDefaultPos`, `visDGMinBorderSize`, lignes User `visDGCBVFill`), plus un contrôle `msvDGPosition`
  sur le propriétaire, un calque `Data Graphic`, et le graphique lui-même sous forme de master masqué du
  type graphique de données portant `visDGNextItemID` et `msvDGCalloutGap`. L'écrire exige les masters d'éléments de
  légende (ceux de Microsoft, issus du stencil `DVCALL`) et une conversion propriétaire vers groupe, ce qui n'a
  pas été tenté. Data Visualizer n'utilise toujours pas le service de modèles en ligne de Visio.

## Poignées de contrôle, actions de forme, cellules User et Scratch et taquets de tabulation, 2026-10-30 {#control-handles-shape-actions-user-and-scratch-cells-and-tab-stops-2026-10-30}

Le modèle porte désormais les lignes Controls de chaque forme (`controls` : position locale, invite, axes sur lesquels un
glissement peut agir et pourquoi pas), les lignes Actions (`actions` : texte de menu, coché, désactivé, invisible,
clé de tri et indication que l'éditeur l'exécute), les cellules User (`userCells`), les lignes Scratch (`scratch`) et
les taquets de tabulation de chaque paragraphe (`tabs`), le tout fusionné avec les lignes du master. Une forme sélectionnée
dessine un carré jaune par contrôle (gris quand il ne peut pas bouger). Le faire glisser sur un axe libre (XCon ou
YCon à 0 et une formule X ou Y qui est un rapport de la taille, éventuellement dans `BOUND(...)`)
valide une modification `set-control` : la cellule devient `Width*r` ou `Height*r` dans ses propres limites BOUND,
comme Visio l'écrit, la valeur est bornée par ces limites, et chaque cache de géométrie, de point de connexion et
de bloc de texte qui en dépend est recalculé par l'évaluateur d'instances (les instances de stencil
écrivent des caches `F="Inh"`, les formes locales mettent à jour leurs valeurs en cache). Une formule que l'évaluateur ne sait pas
recalculer, un axe verrouillé ou une formule qui n'est pas un rapport refuse le glissement en indiquant la raison et
n'écrit rien. Vérifié par rapport à Visio 16 par COM (`scripts/office/visio/record-visio-controls.ps1`, test
facultatif `edit-control-native.test.ts`) : faire glisser l'axe libre des formes Basic Shapes Can,
Parallelogram, Trapezoid, Chevron, Cube et Cone à 30 % enregistre les mêmes cellules, unités et formules
et la même géométrie analysée (la limite du Cone est une autre cellule de géométrie). Cross et Drop
ont été déposés sans première poignée libre lors de cette exécution et ne sont pas comparés. La géométrie est mise à jour
au relâchement ; rien n'est recalculé en direct pendant le glissement.

Le menu contextuel de la forme liste les lignes Actions (coché et désactivé conservés, ordre SortKey, la
raison comme info-bulle d'une entrée désactivée). Une action s'exécute quand sa formule est
`SETF(GetRef(cell), value)`, seule ou additionnée, sur une cellule de la forme elle-même ; la valeur est
évaluée, écrite comme une valeur simple, les dépendants sont recalculés et les textes de Menu qui sont
`IF(..., "a", "b")` sont actualisés. Vérifié par rapport à Visio 16 (`scripts/office/visio/record-visio-actions.ps1`,
`edit-action-native.test.ts`) pour l'action `Show Box` de Annotations Callout : la page enregistrée correspond
cellule par cellule (à l'ordre des sections près). Les autres fonctions sont désactivées avec leur nom.

Les taquets de tabulation sont disposés pour le texte aligné à gauche à partir de la marge gauche du bloc de texte : taquets gauche, centré,
droite et décimal, puis pas de 0.5 in. Aucun fichier créé par Visio avec des taquets de tabulation explicites n'a pu
être produit (l'automatisation de Visio n'ajoute pas de taquets) ; les noms de cellules Tabs (`Position<n>`,
`Alignment<n>`) suivent donc la documentation, le défaut de 0.5 in est supposé, et les lignes centrées,
alignées à droite et justifiées conservent l'ancienne disposition en un seul passage. Les cellules User et Scratch n'ont pas encore
d'éditeur.

## Indications de redimensionnement et embellissement du thème, 2026-10-30 {#resize-hints-and-theme-embellishment-2026-10-30}

Le redimensionnement aimante désormais le point de la poignée en mouvement aux bords et aux centres des autres formes visibles
(Dynamic Grid) et aux repères affichés, en utilisant le seuil du déplacement ; le glissement aimanté est recalculé
à partir du pointeur, et Alt exclut l'aimantation pendant le glissement. Chaque axe aimanté est dessiné comme une
ligne d'alignement, et une forme proche dont la largeur ou la hauteur est égale à celle du résultat est entourée
(`src/core/visio/ui/resize-snap.ts`). Ctrl redimensionne autour du centre, aussi bien pour une forme que pour
une sélection ; Maj conserve les proportions. Les détails du geste ne sont pas vérifiés par rapport à Visio :
COM ne peut pas piloter le pointeur, si bien que Ctrl et Alt suivent le comportement clavier que nous connaissons, et le
style du contour est le nôtre.

Création > Variantes > Plus > Embellishment propose Low, Medium et High. Chacun écrit la cellule
`EmbellishmentIndex` de la page (Low 1, Medium 2, High 3, les valeurs étant dans
`VISIO_EMBELLISHMENT_INDEX`), seule dans sa propre modification. Visio 16 accepte la cellule et la conserve
à l'enregistrement. La correspondance entre niveau et index n'est pas vérifiée par rapport à la galerie de Visio, et la
géométrie d'embellissement n'est pas dessinée.

## Ajustement d'image, rognage et options de conteneur, 2026-10-30 {#picture-adjust-crop-and-container-options-2026-10-30}

Picture Format > Adjust définit désormais Brightness et Contrast à partir des préréglages de -40 % à +40 % de Visio.
Visio 16 stocke les deux comme des cellules de forme simples (`Brightness`, `Contrast`, de 0 à 1, 0.5 neutre), et non
dans une section Image ; le visualiseur les dessine avec un transfert de couleur SVG. Depuis le 2026-12-27, ce transfert
est celui qu'utilise Visio 16, Gamma est aussi dessiné, et Blur, Sharpen et Denoise modifient les pixels comme
dans Visio (`src/core/visio/__fixtures__/picture-adjust-native.md`). Un worker s'en charge quand la page est
peinte, jusqu'à 40 millions de pixels par page ; l'image simple s'affiche tant que le résultat n'est pas prêt, et un avis
indique là où elle reste telle quelle. Denoise laisse inchangé un PNG ou GIF opaque à palette,
que Visio modifie un peu. Crop to Square et Reset
Crop écrivent `Width`, `Height`, `PinX/Y`, `ImgOffsetX/Y` et `ImgWidth/Height` et conservent l'échelle de
l'image, pour les métafichiers aussi. Depuis le 2026-12-28, les quatre dernières sont des proportions du cadre, comme Visio les écrit
pour une image importée, de sorte qu'une image rognée grandit avec son cadre. Le rognage par glissement libre n'est pas proposé.
Format Picture règle les sept ajustements dans une seule boîte de dialogue.

Pour un PNG, JPEG, GIF ou TIFF incorporé, **Auto Balance** mesure la luminance du rognage visible en pondérant les
pixels par leur opacité. Il ajuste la plage du 1er au 99e centile aux commandes de luminosité et de contraste
du visualiseur et écrit les deux cellules. L'image d'origine reste disponible pour des ajustements manuels.
Cette approximation n'a pas de mesure indépendante par rapport à Auto Balance de Visio.

**Compression** propose 330, 220, 150 et 96 ppp à la taille affichée complète de l'image, en tenant compte
de l'échelle du dessin. Il conserve le format d'origine, la transparence PNG et les zones rognées.
Il refuse les parties de média partagées et les remplacements qui ne réduiraient pas la taille de l'image. Les autres
formats d'image sont hors de ces deux commandes. `edit-picture-raster.test.ts` vérifie les modifications du paquet et
`e2e/visio/picture-adjustments.spec.ts` vérifie les deux commandes avec annulation, rétablissement et réouverture dans
les six démos.

Container Format : Margins écrit `User.msvSDContainerMargin` (en pouces), Automatic Resize écrit
`User.msvSDContainerResize` (0 aucun redimensionnement automatique, 1 agrandir au besoin, 2 toujours ajuster au contenu),
et Lock Container écrit `User.msvSDContainerLocked` (BOOL). Visio 16 rapporte les mêmes cellules
par `ContainerProperties` (`ResizeAsNeeded`, `LockMembership`, `FitToContents`). Un conteneur
verrouillé refuse les changements d'appartenance, et les formes qui y entrent ou en sortent par déplacement le laissent tel quel.
Fit to Contents prend désormais le cadre des membres quel que soit le mode de redimensionnement, si bien qu'il réduit un conteneur
qui s'agrandit au besoin ; la marge et l'espace du titre correspondent à l'ajustement agrandi.

Les zones Width et Height du groupe Size (Shape, Picture et Container Format) valident par
le même redimensionnement du noyau que Size & Position.

Non vérifié par rapport à la galerie de Visio : les pourcentages des préréglages et les libellés de Margins (None,
Narrow, Normal, Wide) sont le choix de l'éditeur, et le rognage de l'image a été vérifié uniquement par aller-retour de cellules,
et non par rendu. Les chaînes de/es/fr/zh-CN n'ont pas été relues.

## Redimensionnement de groupe et de sélection, 2026-10-30 {#group-and-selection-resize-2026-10-30}

- **Le redimensionnement de groupe** met à l'échelle les groupes imbriqués (récursivement, chaque groupe par rapport à sa propre nouvelle taille) et
  les membres pivotés ou retournés. Visio 16, piloté par COM sur un groupe composé d'un rectangle simple, d'un rectangle à 30 degrés, d'un
  rectangle à 90 degrés et d'un rectangle FlipY (une paire dans un groupe imbriqué), calcule la taille locale d'un membre comme
  `W' = W(cos^2 sx + sin^2 sy)` et `H' = H(sin^2 sx + cos^2 sy)` avec des pivots mis à l'échelle par `sx` et `sy` ;
  il les enregistre sous forme de formules `Sheet.N!Width*a+Sheet.N!Height*b`. Le noyau écrit les mêmes formules
  et conserve celles déjà rédigées qui suivent déjà la pose. `edit-group-resize-native.test.ts` vérifie
  chaque cellule de membre relue par Visio (`__fixtures__/group-nested-rotated.*`).
- **Le redimensionnement de sélection** prend en charge les groupes, les formes pivotées et retournées (la même règle du cosinus au carré sur les
  axes de la page, à partir de la transformation enregistrée ; angles inchangés), les formes avec connecteurs collés (le noyau
  les réachemine à chaque commande) et les formes en calque sur des calques déverrouillés (`edit.ts` refuse un calque verrouillé
  pour tout appelant). Cette règle pour une multi-sélection libre est la règle de groupe de Visio appliquée par analogie ; elle
  n'a pas été mesurée séparément.
- **Toujours refusé :** voir « Glue through groups and stencil members, 2026-10-31 » ci-dessous.

## Espacement des connecteurs parallèles {#parallel-connector-spacing}

Mise en page > Layout and Routing enregistre Separate (LineAdjustFrom) ainsi que les espacements de ligne horizontal et
vertical (LineToLineX et LineToLineY, en pouces du dessin). Le prochain tracé ou
rerouteage les utilise. Sélectionnez **All lines** pour séparer les connecteurs qui partagent la même forme.
La valeur par défaut à angle droit sépare les lignes sans rapport.

La liaison à une forme entière peut glisser le long d'un côté aligné sur la page sans franchir un coin ni
un obstacle. Un tronçon unique a besoin de place aux deux extrémités. Chaque segment d'un coude peut se déplacer
indépendamment. Les extrémités libres, la liaison fixe, les formes pivotées et les cibles avec points de connexion explicites ne bougent pas.
Le routeur essaie jusqu'à six espacements dans chaque sens et laisse un tronçon en place s'il
n'y a pas de place. Il ne redistribue pas les lignes existantes lors de l'insertion. Cela approxime le placement de
Visio. Les autres valeurs par défaut de routage et LineAdjustTo restent ouvertes.

`edit-connector-spacing.test.ts` vérifie les chemins et les liaisons enregistrés après le tracé de trois lignes
parallèles, compare les aperçus de glissement aux résultats du déplacement et couvre les coudes, les lignes verticales et les quatre
politiques. `viewer-page-setup.test.ts` vérifie l'annulation et le rétablissement. Le test navigateur de Layout and Routing
enregistre et rouvre les paramètres.

## Liaison à travers les groupes et les membres de stencil, 2026-10-31 {#glue-through-groups-and-stencil-members-2026-10-31}

- **Liaison imbriquée.** Visio 16 (COM) sur un groupe de deux rectangles avec un connecteur Dynamic collé à
  l'un des membres : PinX du groupe +3 place le début du connecteur à (5.5, 4) ; Width x1.5 et Height x2 autour du
  pivot central à (5.0, 4.5) ; Angle 0.5 rad à (5.1836, 3.9204) ; l'extrémité libre reste à (8, 6.5). Le
  noyau compose désormais la transformation de la chaîne de groupes pour une cible de liaison à n'importe quelle profondeur, réachemine avec le
  routeur existant et donne les mêmes nombres (`edit-group-glue-native.test.ts`,
  `__fixtures__/group-glued-connector.vsdx`).
- **Liaison à un groupe entier.** Connector et AutoConnect peuvent cibler la boîte d'alignement d'un groupe local.
  Un connecteur collé à PinX ou PinY suit le groupe lors d'un déplacement, d'un redimensionnement ancré et d'une
  rotation. `edit-group-glue-native.test.ts` redirige le connecteur du fixture vers le groupe
  et vérifie l'aperçu, les extrémités enregistrées et les lignes Connect rouvertes par rapport à la géométrie de la boîte.
  Ces cas de liaison directe n'ont pas de mesure Visio indépendante. `ui/auto-connect.test.ts`
  couvre la création d'une nouvelle ligne vers un groupe local et le déplacement de ce groupe.
- **Points fixes sur les groupes locaux.** Un clic sur un membre avec l'outil Connection Point ajoute un
  point au groupe de premier niveau. Le point reste à sa fraction de la largeur et de la hauteur du groupe.
  Le test navigateur de `e2e/visio/connectors.spec.ts` trace jusqu'à ce point et vérifie l'annulation et le
  rétablissement. `edit-group-glue-native.test.ts` redirige le fixture vers un nouveau point et vérifie les
  extrémités enregistrées après un déplacement, un redimensionnement, un quart de tour, une renumérotation et une suppression. Une formule
  distincte lisant le même point bloque toujours le redimensionnement. Ces cas utilisent des attentes calculées.
- **Cibles de liaison pivotées.** COM à 0.5 rad sur une boîte de 1.5 x 2 et sur une boîte de 2 x 0.75 à 30 degrés
  (le cas enregistré plus ancien) montre l'extrémité collée là où la ligne horizontale ou verticale passant par le
  centre coupe le côté qui lui fait face, ou au milieu du côté lorsque cette ligne sort par le côté
  voisin. Le noyau utilise cette règle pour toute forme qui n'est pas sur les axes de la page (il utilisait auparavant le milieu du
  côté pivoté, ce qui ne correspondait qu'au cas à 30 degrés). Non modélisé : à 1.2 rad, Visio a aussi
  fait glisser l'extrémité le long du côté jusqu'à la coordonnée de l'autre extrémité.
- **Membres de groupe issus d'un stencil et en calque.** Visio 16 : un groupe composé d'une instance du Rectangle de stencil et d'un
  rectangle sur le calque L1, redimensionné x1.5 par x2, donne les pivots des membres, les tailles et l'extrémité du connecteur collé
  dans `edit-group-stencil-resize-native.test.ts`. Le noyau écrit PinX, PinY,
  Width et Height du membre de stencil sous forme de formules `Sheet.N!Width*k`, actualise les caches de géométrie hérités
  et de connexion par l'écrivain d'instances, et refuse un calque verrouillé sur n'importe quel membre.
- **Sélections.** Une multi-sélection peut contenir des instances de stencil (chacune redimensionnée et déplacée par le
  chemin d'instance unique ; la pose obtenue est prouvée après coup, non mesurée par rapport à Visio) et
  des connecteurs dont les deux extrémités sont collées à l'intérieur de la sélection (ils se réacheminent avec les formes ; ils ne sont
  pas translatés).
- **Connecteurs dans les groupes.** Un connecteur dynamique attaché à deux frères reste dans le
  groupe. Déplacer le groupe préserve le chemin local. En cas de rotation et de redimensionnement, l'éditeur route
  entre les membres transformés sur la page, puis convertit tous les sommets dans le repère du groupe.
  Une extrémité flottante sur un rectangle pivoté peut rejoindre l'arête adjacente sur le rayon passant par son centre.
  `scripts/office/visio/record-visio-group-connector.ps1` enregistre un dessin réalisé avec AutoConnect.
  Visio 16 a rouvert les fichiers modifiés après une translation, une rotation de 0.5 radian et un redimensionnement centré
  à 7 par 4 pouces. Les trois ont conservé les deux connexions. Les extrémités, le coude et l'épingle du texte correspondaient aux résultats
  natifs à 0.000001 pouce près. `edit-group-connector.test.ts` utilise les relevés de page et de cellules capturés.
  D'autres angles, dispositions d'obstacles et styles de connecteur n'ont pas de telle mesure.
- **Limites restantes.** Group et Ungroup ne peuvent pas rattacher les connecteurs à un autre parent. Les groupes qui contiennent d'autres
  lignes, des extrémités libres, des sources de liaison externes ou des instances de maîtres de groupe peuvent encore bloquer les modifications,
  tout comme les membres de gabarit dont les formules de pose diffèrent de la taille du groupe. Un connecteur dans une
  sélection a toujours besoin que ses deux extrémités soient collées dans la sélection.

## Connexions de données, clés et placement des graphiques, 2026-10-30 {#data-connections-keys-and-graphic-placement-2026-10-30}

- **Connexion de données.** Visio 16 (COM en lecture seule, `DataRecordsets.Add` sur un CSV) écrit
  `visio/data/connections.xml` (`DataConnections`, `DataConnection ID ConnectionString Timeout`),
  lié depuis le document comme `.../relationships/connections` avec le type de contenu
  `application/vnd.ms-visio.connections+xml`, et un `DataRecordSet` porte `ConnectionID`,
  `Command` et `RowOrder`. L'import écrit désormais les mêmes parties (`data-connections.ts`), partageant une seule
  connexion entre des jeux d'enregistrements ayant la même chaîne et la supprimant avec le dernier jeu d'enregistrements. Un
  navigateur ne connaît que le nom du fichier, donc `Data Source` est ce nom (ou `.` pour un dossier de CSV), et non un
  chemin ; il faudrait indiquer le fichier à Visio. L'acceptation de notre connexion par Visio n'est pas
  vérifiée.
- **Clé primaire.** `SetPrimaryKey(2, ["ID"])` dans Visio 16 écrit `<PrimaryKey ColumnNameID="ID"/>`
  après `DataColumns` et supprime `RowOrder`. Custom Import prend une colonne d'identifiant unique et
  écrit la même chose ; l'analyseur la lit.
- **Actualisation par clé.** `matchRefreshedRows` fait correspondre chaque ancienne ligne à une ligne actualisée par le texte de la clé (ou
  par la position lorsqu'il n'y a pas de clé) ; les formes liées suivent leur ligne, mettent à jour leurs valeurs, et une
  forme dont la ligne a disparu conserve ses valeurs et est déliée. `visioRefreshReport` indique à l'utilisateur
  combien de lignes correspondent, quelles formes ont perdu leur ligne et combien de lignes sont nouvelles. Une table actualisée sans
  la colonne de clé est refusée.
- **Link Data.** La commande de l'onglet Data ouvre la fenêtre External Data (la liaison par glissement, par ligne
  sélectionnée et par colonne de clé existait déjà), en important d'abord lorsqu'il n'y a pas de jeu d'enregistrements.
- **Position, Configure, Auto Space.** Les graphiques générés mémorisent leur champ, leur position et leur plage
  résolue dans leur ligne de marqueur (invite et format). Position redessine les graphiques d'un propriétaire à
  l'un des huit emplacements autour de lui, Configure rouvre la boîte de dialogue Data Graphics avec ces valeurs, et
  Auto Space empile les graphiques qui partagent un emplacement. Les graphiques restent des formes marquées distinctes, et non
  des masters de graphiques de données Visio, si bien que leur placement est propre à ce visualiseur.
- **Reste à faire.** Les masters de graphiques de données Visio (voir l'entrée Data Visualizer ci-dessous).

## Data Visualizer, Data Graphic Fields et Advanced Data Graphics, 2026-10-30 {#data-visualizer-data-graphic-fields-and-advanced-data-graphics-2026-10-30}

- **Data Visualizer.** Data > Data Visualizer > Basic Flowchart ou Cross-Functional Flowchart lit
  un CSV ou un classeur local (première feuille, ligne d'en-tête) avec les colonnes Process Step ID, Description,
  Next Step ID, Connector Label, Shape Type et Function (un CSV modèle peut être téléchargé).
  Next Step ID et Connector Label prennent des listes séparées par des virgules, associées par position. Shape Type correspond
  aux masters Basic Flowchart (Process, Start, End, Decision, Subprocess, Data, Document, ...) ;
  les types inconnus sont dessinés comme un Process et signalés. Les étapes sont des instances de stencil avec des
  connecteurs collés et chaque colonne en Shape Data ; la variante interfonctionnelle construit des couloirs à partir de
  Function. Refresh Diagram redessine les formes générées à partir de la table modifiée (les étapes qui restent
  gardent leur position ; les nouvelles étapes se placent sous leur prédécesseur) ; les formes ajoutées par l'utilisateur sont conservées.
  Non vérifié par rapport à la sortie du propre Data Visualizer de Visio, qui est un service en ligne. Les libellés
  de connecteurs sont des zones de texte (un connecteur n'a pas de bloc de texte ici) et ne suivent pas le connecteur.
  Les formes générées sont marquées par une ligne masquée `_ooxmlVisualizer`. Une page sans taille
  explicite n'est pas agrandie pour un diagramme large.
- **Data Graphic Fields.** Un volet liste les champs Shape Data visibles de la forme sélectionnée ; une
  case à cocher affiche le champ sous forme de légende de texte, la décocher supprime cette légende.
- **Advanced Data Graphics.** Edit Data Graphic liste les éléments d'une forme (légende de texte, barre de données,
  jeu d'icônes, Color by Value, chacun avec son champ et sa position) et permet de les ajouter, modifier ou supprimer. Une
  forme peut désormais contenir plusieurs éléments d'un même type pour des champs différents ; les éléments partageant un emplacement s'empilent.
- **Non fait.** Écrire de véritables masters de graphiques de données Visio : non tenté (Visio n'a pas été exécuté pour
  capturer sa sortie), si bien que les graphiques restent des formes marquées distinctes.

## Options d'export PDF et polices intégrées, 2026-10-30 {#pdf-export-options-and-embedded-fonts-2026-10-30}

- **Options de publication.** File > Export > PDF propose Pages (toutes, page courante, plage de pages parmi les
  pages de premier plan) et garde ensuite la page Export ouverte avec le rapport par page : vectoriel ou
  image (et pourquoi), ce que chaque page a perdu, polices intégrées et polices refusées.
- **Dégradés, ombres, lueur.** Les dégradés linéaires et radiaux sont des ombrages PDF axiaux et radiaux
  (fonctions exponentielles assemblées, unités de boîte englobante et `gradientTransform` respectés, peints
  avec `sh` dans le détourage du remplissage). Un ombrage en niveaux de gris correspondant dans un masque de luminosité
  préserve la transparence par palier, y compris la transformation du dégradé (`viewer-pdf.test.ts`).
  Une ombre floue prise en charge est une image à masque doux. Depuis le 2026-12-22 (`pdf-svg-effects.test.ts`), un
  contour en dégradé est un motif d'ombrage le long du trait, vu à travers un masque quand ses arrêts diffèrent en opacité, une lueur est une
  image floutée de la forme élargie, un reflet s'estompe à travers un masque de luminosité (son flou est
  une image), et les bords adoucis sont un masque flouté sur la forme vectorielle. La lueur d'un groupe est aussi une
  image (`pdf-copies.ts`). Ce dont le writer n'a pas les contours (une lueur autour d'une image, ou autour d'un texte dans une
  police standard, un reflet flouté de ceux-ci, et un motif personnalisé avec des bords adoucis), le navigateur
  le peint dans une image du même niveau de détail (200 pixels par pouce pour le motif), pour jusqu'à 200 effets par page (`pdf-effect-pictures.ts`). Au-delà, pour une image voisine d'un texte dans
  une police fournie, et quand le navigateur ne peint rien, l'effet est simplifié et le rapport le signale.
- **Remplissages hachurés.** Le PDF répète la tuile PNG de 8 × 8 de Visio à six points par répétition, y compris
  sa transparence et ses axes alignés sur la page. Les tracés environnants restent vectoriels et le texte reste
  sélectionnable (`render-fill-pattern.test.ts`). Les dégradés de région composés de plusieurs triangles
  et les motifs que l'exportateur ne peut pas décoder nécessitent toujours une page image.
- **Polices intégrées.** L'option `fonts` (chaque binding, et `visio-viewer.fonts`) prend des fichiers de police
  de l'hôte ; les entrées d'octets (et les entrées d'URL `data:`/`blob:`) sont intégrées ici, et
  les mêmes fontes sont enregistrées pour l'affichage avant la première mise en page du texte d'un dessin chargé et
  dans le cadre de File > Print, si bien que l'écran, l'impression et le PDF utilisent une même fonte. L'ancien
  `visio-viewer.pdfFonts` (obsolète, PDF uniquement) ajoute encore des fichiers TrueType après elles. Le texte d'une
  famille correspondante (et tout texte hors WinAnsi qu'une police fournie couvre) est écrit comme une
  police Type0/CIDFontType2 en sous-ensemble avec des CID séquentiels, des largeurs `/W` issues de la police et une CMap
  ToUnicode, ce qui le laisse sélectionnable. Le créateur de sous-ensembles (`core/text/truetype`) renumérote les glyphes, réécrit
  les composants composites et supprime le hinting ; les polices TrueType dont la licence `fsType` est restreinte ou
  interdit le sous-ensemble sont refusées et signalées. Une police OpenType à contours CFF est incorporée
  en entier ; une police adressée par CID (comme beaucoup de polices d'Asie de l'Est), réduite aux glyphes utilisés. Vérifié par extraction de texte `pypdf` et un
  rendu `pymupdf` d'un sous-ensemble d'Arial (latin, signe moins, grec, cyrillique). Rien n'est embarqué.
  Reste à faire : XPS.
- **Flux compressés, 2026-10-30.** Chaque flux que l'écrivain produit est en Flate (`/FlateDecode`) :
  le fichier de police (`/Length1` reste la taille non compressée), ToUnicode, le contenu de page et les
  images brutes. Les images qui portent déjà un filtre (Flate ou JPEG) sont écrites telles quelles. La
  compression deflate est `zlibCompress` dans `ooxml-core/opc` (le `fflate` que le noyau livre déjà).
- **Le backstage Fichier parle la langue d'affichage, 2026-10-30.** Les pages, les vignettes, le panneau
  d'options PDF, le rapport d'export et les messages d'état du backstage passent par les mêmes dictionnaires que
  le ruban (`locales/*-backstage.ts`). Toujours en anglais : les éléments Lit de la navigation rendus en shadow DOM
  (Account, présence, contrôles d'aperçu avant impression) et les notes de dégradation par page que le noyau écrit.

## Modifications de couloirs sur les organigrammes interfonctionnels créés par Visio, 2026-10-30 {#lane-edits-on-visio-built-charts-2026-10-30}

- **Les diagrammes créés par Visio acceptent les modifications de couloirs.** Le cadre, la Swimlane List, la Phase List, les couloirs et
  les séparateurs sont reconnus par leurs masters (CFF Container, Swimlane List, Phase List, Swimlane,
  Separator). Insert Swimlane copie le couloir voisin (nouveaux ID et GUID, même master), Delete
  Swimlane le supprime avec ses connexions, Resize réempile. `cff-recalc.ts` recalcule les
  valeurs en cache des instances de master à partir des formules du master avec l'interpréteur de l'éditeur ; sur la
  fixture native, il reproduit chaque cache écrit par Visio (zéro différence), et il conserve le cache
  de toute cellule qu'il ne sait pas évaluer (thème, couleurs, mesures de texte). La zone de titre que le cadre de Visio
  garde au-dessus des couloirs est préservée. Visio 16 a ouvert le fichier modifié et a signalé le conteneur,
  les deux listes et le nouveau couloir dans l'ordre de la Swimlane List.
- **Départ vertical.** File > New propose Cross-Functional Flowchart (Vertical).
- **Chargement.** Les formes dont le centre se trouve dans un couloir rejoignent les membres de ce couloir dans le modèle ; l'ordre de la liste
  n'est pas touché. Les parties enregistrées sont inchangées.
- **Reste à faire.** Les diagrammes que l'éditeur crée ne sont pas des instances des masters masqués de Visio ; les phases,
  les options et la Direction d'un diagramme créé par Visio sont refusées ; les arcs d'en-tête du master
  (`_ELLIPSE_*`) et les formules `DEPENDSON` au niveau de la page ne sont pas évalués, si bien que leurs caches restent.
  Définir la hauteur d'un couloir par COM sur la fixture bloque le complément CFF de Visio, aucun oracle de
  recalcul en direct autre que les caches enregistrés n'a donc été utilisé.

## Organigrammes interfonctionnels natifs, 2026-10-30 {#native-cross-functional-flowcharts-2026-10-30}

- **Structure de Visio.** `create-swimlanes` écrit désormais ce que Visio 16 construit à partir de son propre modèle
  Cross-Functional (lu par COM) : un cadre CFF Container qui contient une Phase List et
  une Swimlane List (`msvStructureType` List, `msvSDListDirection`, catégories), les couloirs comme membres de liste
  et les séparateurs comme membres de la Phase List, le tout relié par des formules `Relationships`.
  `ContainerProperties` et `GetListMembers` de Visio rapportent le conteneur, les deux listes, l'ordre
  des couloirs et les séparateurs pour nos fichiers. Les listes, couloirs et cadres sont des formes simples avec les
  lignes comme cellules directes : les masters CFF masqués de Visio (et donc son complément, qui insère des couloirs et
  gère les dépôts) ne sont pas écrits, et les couloirs en groupe de master d'un diagramme créé par Visio sont lus et
  planifiés mais refusés par les modifications de couloirs.
- **Numéros de relation corrigés.** Le genre conteneur vers membres est 1 et membre vers conteneur
  est 4 (membres de liste 2 et 5, listes sœurs 11) ; l'éditeur les avait inversés. Les fichiers enregistrés auparavant
  sont toujours lus.
- **Direction, libellés de phase, croissance de la page, une seule étape d'annulation.** Direction > Horizontal ou Vertical
  fait pivoter un diagramme (les couloirs gardent leur taille, les formes sont transportées à l'emplacement symétrique, les barres pivotent) ;
  les séparateurs portent un nom de phase et la Phase List conserve leur ordre ; la page s'agrandit (à droite et
  en haut) avec le cadre dans le même lot ; la suppression d'un couloir contenant des formes de stencil est un seul lot.
  Les organigrammes à conteneur simple sont convertis en listes à leur première modification.
- **Observé.** Au chargement, Visio ajoute les formes situées sous une liste aux membres de cette liste ; sans conséquence pour
  l'ordre de la liste mais ce n'est pas ce que Visio enregistre lui-même.

## Types d'organigramme, liaison aux points de connexion et redimensionnement des Belt, 2026-10-31 {#org-chart-types-connection-point-glue-and-belt-resize-2026-10-31}

- **Changement de type.** Org Chart > Subordinate sur un Position Belt sans subordonnés le
  remplace désormais par une instance du master Manager Belt (`ui/org-chart-belt.ts`) : la nouvelle
  instance est déposée à l'emplacement de l'ancienne, reprend son texte et les cinq lignes Shape Data de l'organigramme,
  chaque connecteur collé à l'ancienne forme est collé à la nouvelle (en conservant son point de
  connexion), l'arbre est disposé avec le nouvel identifiant, et l'ancienne forme est supprimée en dernier, le tout dans
  une seule étape d'annulation. L'identifiant de forme de la position change. Un collègue est toujours un Position Belt (le
  collègue d'un assistant un Assistant Belt) et un assistant ne promeut jamais son responsable.
- **Non vérifié.** Si Visio ramène aussi un Manager Belt en Position Belt lorsque son
  dernier subordonné s'en va : son complément d'organigramme (ORGCHART.DLL) ne s'exécute pas sous COM, si bien que la
  règle ne peut pas être observée par une vérification de fichier. Rien n'est rétabli ici. Lu par COM à la place :
  un Executive Belt déposé depuis ORGCH_M.VSTX et collé à un Position Belt par
  `Shape.CellsSRC(7, row, 0)` conserve les deux noms et enregistre la liaison comme FromCell BeginX ToCell
  `Connections.Bottom.X` et FromCell EndX ToCell `Connections.Top.X` (ShapeRouteStyle 3).
- **Liaison.** Les lignes hiérarchiques se collent désormais au Bottom (ligne Connection 3) du responsable et au
  Top (ligne 0) du subordonné, écrites sous la forme `PAR(PNT(Sheet.N!Connections.X4,...))` avec
  ToCell `Connections.X4` / `Connections.X1`, là où Visio nomme les lignes
  (`Connections.Bottom.X`). Les masters Belt nomment leurs lignes Connection (Top, Left, Right,
  Bottom, Float) et ne leur donnent aucun IX ; le moteur numérote désormais ces lignes par position
  (`edit-stencil-connector.ts`), ce dont la liaison à ces lignes a besoin. Une position déplacée garde sa
  ligne sur les mêmes points (le suivi et réacheminement existant, couvert par un test). La ligne d'un
  assistant se colle toujours à la forme entière, puisqu'elle entre par le côté de l'assistant.
- **Redimensionnement.** Une instance de master Belt peut être redimensionnée. Le recalcul d'instance conserve la valeur
  enregistrée d'une cellule qui mesure le texte propre de la forme (`TEXTHEIGHT(TheText,TxtWidth)`) et la
  passe de taille du texte qui suit la modification la mesure, comme pour les autres formes dimensionnées par leur texte ; une cellule de données
  calculée à partir d'une telle valeur conserve son cache. Trois règles d'unités ont été nécessaires : LineWeight et
  les cellules Img* sont des longueurs, et une cellule User sans balise dont la formule commence par un littéral de
  longueur (`5MM*DropOnPageScale`) est une longueur. Lu par COM : le Position Belt redimensionné
  (2 x 1.2 in) correspond à un Position Belt que Visio 16 a redimensionné de la même façon sur 76 cellules sur 80 (les
  trois autres sont la position et la hauteur du texte, que Visio a mesurées pour une forme
  vide) ; la quatrième, le PinY du cadre photo, diffère de 0.0035 in, parce que l'épaisseur de ligne héritée du style
  est lue depuis le cache enregistré. La police d'une position est celle du thème, que l'
  éditeur ne mesure pas, si bien que la hauteur du texte conserve sa valeur enregistrée (diagnostic
  `edit-text-size-kept`).

## Masters d'organigramme, import et texte des données, 2026-10-30 {#org-chart-masters-import-and-data-text-2026-10-30}

- **Masters.** Une position est une instance du master Executive Belt, Manager Belt, Position Belt ou
  Assistant Belt de Visio et une ligne hiérarchique une instance du connecteur Dynamic du stencil
  Organization Chart. Les cinq masters (avec leurs styles et l'espace réservé à la photo) sont copiés depuis
  ORGCH_M.VSTX dans `org-chart-stencil-data.ts` (`scripts/office/visio/gen-visio-org-stencil.mjs`) et ajoutés aux
  masters du dessin lors du premier dépôt, en conservant chaque UniqueID et BaseID, si bien que le stencil du document
  les liste comme le fait Visio. Lu par COM : Visio 16 a ouvert le modèle, un organigramme avec un
  assistant et un subordonné ajoutés, un autre avec une position supprimée et un import de douze personnes, a listé
  tous les masters avec les UniqueID de Visio, a lu Name, Title et ShapeType sur chaque position (0, 1, 2, 5),
  le texte de chacune et les deux extrémités de chaque connecteur collées (`Connects.Count` 2). Un master qui
  possède une image est copié avec elle (un seul `visio/media/image1.jpeg` partagé). La seule modification des
  masters : `DisplayMode` 2 sur le groupe racine, la valeur que lui donne le style Normal de Visio, si bien que le texte
  d'une position se dessine devant sa photo et sa ceinture dans un dessin dont le style Normal est le nôtre.
- **Assistants.** À côté de la ligne du responsable, dans une bande à part entre la rangée du responsable et
  celle de ses subordonnés (les rangées du dessous font de la place) ; la ligne descend du responsable et entre par le
  côté de l'assistant. La disposition est désormais un arbre ordonné (chaque responsable au-dessus de ses subordonnés, une rangée par
  niveau, les frères conservent leur ordre).
- **Import.** Org Chart > Import Org Chart (aussi dans l'onglet Data) lit un CSV ou une feuille Excel par
  le lecteur de l'onglet Data : colonnes Name, Title et Reports To (le nom du responsable, ou l'ID lorsqu'il y a
  une colonne ID), Department, Telephone, E-Mail et Type (Assistant) facultatives. Les sommets sont des Executive
  Belts, les personnes avec subordonnés des Manager Belts, les autres des Position Belts ; l'organigramme est placé à
  droite de ce que contient la page, la page s'agrandit lorsque rien n'y est collé, une seule étape d'annulation.
- **Texte et données.** Le texte d'une position est son Name, puis son Title ; la boîte de dialogue Define Shape Data
  le réécrit lorsque l'une des deux lignes change.
- **Suppression.** La touche Suppr sur une position isolée est Delete Position : un lot, une étape d'annulation
  (les nouveaux connecteurs sont déposés et collés d'abord, les anciens connecteurs et la position supprimés en dernier).
- **Modifications du moteur nécessaires.** Les instances de groupe s'enregistrent comme cibles de liaison ; le connecteur
  d'organigramme (sans contrôle TextPosition, style de routage 3) est un connecteur Dynamic que l'éditeur dispose,
  joignant le bas du responsable au haut du subordonné ; la photo d'un master de groupe ne
  bloque plus le déplacement du groupe ; les masters avec images sont importés ; les modifications de page d'un lot de dépôt s'exécutent en premier.
- **Non fait.** Le redimensionnement d'une position (la formule de hauteur du texte du master n'est pas évaluée), le changement
  de type lorsqu'une position gagne des subordonnés, l'import d'annuaire, les options de l'assistant ; le
  réacheminement propre à Visio n'est pas exécuté : ses connecteurs se collent aux points de connexion Top et Bottom là où les nôtres se collent à
  la forme entière, si bien que Visio les réachemine lorsqu'une position se déplace.

## Organigramme et vignettes de modèles, 2026-10-30 {#org-chart-and-template-thumbnails-2026-10-30}

- **Données de position.** Les positions d'Organization Chart portent les lignes Shape Data d'organigramme de Visio
  (Department, Telephone, Name, Title, Email libellé E-Mail), les noms et l'ordre de lignes des
  masters Executive, Manager, Position et Assistant Belt lus par COM depuis ORGCH_M.VSTX.
  Visio 16 a ouvert un organigramme généré auquel un subordonné avait été ajouté et a lu les 5 lignes sur chaque
  position, ainsi que les deux extrémités de chaque connecteur collées aux bonnes positions (lecture seule).
- **Onglet Org Chart.** Contextuel, à côté de l'onglet de format tant qu'une position est sélectionnée : Subordinate,
  Coworker et Assistant (un connecteur collé, les lignes Shape Data et une nouvelle disposition de l'arbre en une seule étape
  d'annulation), Delete Position (ses connecteurs disparaissent, ses subordonnés rejoignent son responsable) et Layout (la
  disposition hiérarchique de la zone de géométrie). Les positions étaient alors de simples rectangles ; la section ci-dessus les a remplacées.
- **Vignettes de modèles.** Chaque vignette New montre son modèle dessiné par le moteur de rendu de pages du visualiseur
  (le modèle est construit, analysé et exporté en SVG statique), et non une image stockée.

## Deuxième vague de parité, 2026-10-30 {#parity-wave-two-2026-10-30}

La cible est désormais le Visio Microsoft 365 actuel. Les restes à faire figurent dans `docs/project/parity-checklist.md`.

- **Organigrammes interfonctionnels.** Six modifications de couloirs (`create-swimlanes`, `insert-swimlane`,
  `delete-swimlane`, `resize-swimlane`, `insert-separator`, `set-swimlane-options`) sur une seule fonction
  d'empilement pure (`swimlane-stack.ts`) partagée par le noyau et le planificateur de l'interface, et l'onglet contextuel
  Cross-Functional Flowchart à côté de l'onglet de format. Visio 16 a ouvert le modèle généré et
  un fichier modifié en lecture seule par COM sans réparation et a signalé le cadre et les couloirs comme
  conteneurs. Le propre modèle CFF de Visio (en lecture seule) utilise des masters CFF Container, Swimlane List et
  Phase List masqués avec des relations de liste `DEPENDSON` ; nous écrivons des conteneurs simples, si bien que les commandes de couloirs
  de Visio ne reconnaissent pas les nôtres. Le déplacement d'un membre de conteneur issu d'un stencil ne déclenche plus la
  garde de dépendance de page : une formule Relationships `SUM(DEPENDSON(...))` ne lit aucune cellule de membre.
- **Connecteurs enregistrés par Visio.** Des dessins réalisés dans Visio par COM (liaison, AutoConnect, croisements,
  une extrémité libre) servent de fixtures ; après déplacement de formes, nouvelle liaison et glissement d'extrémités, les
  positions d'extrémité des connecteurs du noyau sont égales à celles de Visio (`edit-connector-visio-native.test.ts`). La liaison
  de forme entière `ToCell="PinY"` d'AutoConnect est désormais acceptée.
- **Onglets contextuels.** Picture Format, Container Format (Fit to Contents, Select Contents, Disband)
  et Chart Design (Edit Chart, Edit Data, Format Chart) partagent un même mécanisme avec Shape Format.
- **Jeux de thème.** Fonts, Effects et Connectors s'appliquent seuls et chaque sous-menu marque le
  jeu actuel. Le texte thématisé utilise la police secondaire du thème, comme Visio 16 pour un thème intégré
  par COM. Les thèmes intégrés portent un identifiant de jeu de polices dans l'extension propre à Visio, et chacun
  définit désormais un effet de thème, si bien que les formes à style rapide d'une page thématisée peuvent l'afficher.
- **PDF vectoriel.** Les pages sont converties à partir de l'export SVG statique : tracés, tirets, pointes de flèche,
  détourages rectangulaires, images et texte en police standard que `pypdf` (strict) analyse et que
  `pdftotext` extrait. Les effets dégradés et les images de repli sont signalés par page.

## Vague de parité, 2026-10-30 {#parity-wave-2026-10-30}

Six incréments ont été livrés ensemble ; le reste à faire de chacun figure dans
`docs/project/parity-checklist.md`.

- **Types de paquets.** `.vsdm`, `.vstx` et `.vstm` s'ouvrent comme des dessins, `.vssm` pour ses masters. Une
  modification conserve octet pour octet un projet VBA déclaré, sa relation et son type de contenu et ne l'exécute jamais ; un modèle est enregistré comme un
  dessin du même type (`TEMPLATE_SAVED_AS_DRAWING`) ; une signature
  standard (`_xmlsignatures/`, relation d'origine racine) est supprimée avec
  `SIGNATURE_REMOVED`. La suppression lit les parties par le lecteur de paquet borné, si bien que les limites d'entrée
  s'appliquent d'abord. Une relation de signature ailleurs, ou un projet VBA non déclaré, refuse toujours
  la modification. Aucune vérification native d'un `.vsdm` modifié.
- **Nouveaux modèles.** Blank Drawing, Basic Flowchart, Cross-Functional Flowchart et Basic
  Organization Chart sont générés avec les écrivains existants et les masters intégrés. Visio 16 a
  ouvert les trois par COM sans invite de réparation, avec le nombre de formes attendu (9, 14,
  11). Les couloirs sont de simples formes dans un conteneur, et non le master de couloir de Visio.
- **Couleurs du thème.** Design > Variants > More > Colors écrit `ColorSchemeIndex` (et les
  caches de variante et de couleur) et laisse les sélections d'effet, de connecteur et de police. Visio 16
  ouvre un dessin Harbor auquel on a donné les couleurs Ember et conserve 1004/1002/1002/1002 ; on n'a pas observé si Visio
  peint ensuite Ember sur les formes à style rapide (l'exemple utilise des remplissages explicites).
- **Onglet Shape Format.** Contextuel, affiché tant que des formes sont sélectionnées, avec Shape Styles, WordArt
  Styles (désactivé avec une raison), Arrange et Size. Ses contrôles sont les constructeurs de Home réutilisés,
  leur état reflétant celui de Home (`viewer-contextual-tabs.ts`). Les specs navigateur qui adressent
  une commande une seule fois se limitent désormais aux onglets non contextuels.
- **Glissement des onglets de page.** Glissement du pointeur avec seuil, repère d'insertion et Échap, par la
  modification `reorder-page` existante (une étape d'annulation) ; les pages d'arrière-plan ne se déplacent qu'entre elles. Le
  glissement est partagé avec les onglets de feuille d'Excel (`src/ui/src/chrome/tab-drag.ts`).
- **InfiniteLine.** Dessinée comme un trait ouvert détouré à la page à travers chaque transformation
  d'ancêtre. Les aperçus de stencil utilisent les propres limites de page du master, ou une boîte de forme locale lorsque les dimensions
  de page manquent. Une fixture Visio 16 synthétique couvre les lignes diagonales, horizontales et verticales ;
  les tests du noyau couvrent aussi les groupes transformés et les limites de master indépendantes, et les six
  bindings navigateur vérifient les aperçus dessinés (`stencil-infinite-line.spec.ts`).

## Redimensionnement proportionnel, 2026-10-30 {#proportional-resizing-2026-10-30}

Faire glisser une poignée d'angle conserve désormais les proportions de la forme, et Maj les conserve
sur chaque poignée, comme le décrit le
[guide de redimensionnement](https://support.microsoft.com/en-us/visio/resize-a-shape) de Microsoft
pour Visio. L'axe qui a le plus changé fixe l'échelle ; un glissement latéral avec Maj agrandit
l'autre axe autour de son centre (ancre 0.5). La même règle s'applique au rectangle englobant
d'une multi-sélection et aux groupes locaux plats. Le rapport survit au minimum de
1/16 de pouce.
Les poignées latérales sans Maj ne modifient toujours qu'une dimension. La règle se trouve dans le noyau
(`visioResizeKeepsProportions`, `visioProportionalSize` dans
`src/core/visio/ui/shape-resize.ts`), si bien que chaque binding l'obtient de l'élément
partagé du visualiseur.

Non établi : une comparaison native du geste lui-même (COM ne peut pas piloter le glissement d'une
poignée, et les frappes dans un Visio visible ne sont pas autorisées ici), Ctrl et
Alt pendant un redimensionnement, ainsi que les indications d'alignement ou de correspondance de taille lors du redimensionnement.

Vérification : les tests de l'interface du noyau Visio (270) et les tests de l'interface Visio (1,329) réussissent, et
les specs navigateur de redimensionnement, de redimensionnement de sélection, de redimensionnement de groupe, de stencil et mobile réussissent dans
les six démos (26 tests).

## Redimensionnement de groupe local plat, 2026-10-28 {#flat-local-group-resizing-2026-10-28}

Un groupe local plat sélectionné dispose désormais de huit poignées de redimensionnement. Ses membres ordinaires,
alignés sur les axes, peuvent être mis à l'échelle avec le groupe ou conserver leur taille tandis que leurs
positions sont mises à l'échelle, selon des valeurs ResizeMode locales constantes (0 hérite, 1
repositionne, 2 met à l'échelle). Le parent peut être pivoté ou réfléchi ; les pivots locaux
hors centre, les membres réfléchis et les échelles de dessin sont préservés. Un geste prévisualise
un cadre sans modifier la source, puis valide une seule transaction annulable.

L'écrivain réutilise la géométrie de redimensionnement ancré et l'évaluateur de formules existants.
Les transformations littérales de membres acquièrent des formules parentes proportionnelles. Les formules rédigées et
protégées ne sont conservées que lorsque l'évaluation prouve la pose finale demandée.
La même preuve vérifie la taille, la position, les verrous de proportions et les caches concernés.
Les vérifications de dépendances de paquet et de style incluent les écritures d'enfants avant même que
les formules de mise à l'échelle n'existent, y compris pour un groupe créé plus tôt dans la même transaction.

Ce sous-ensemble exclut les groupes imbriqués, les membres pivotés, les membres de stencil, la liaison,
l'appartenance à un calque, les formules non prises en charge et un ResizeMode de niveau page non défini par défaut.
Le redimensionnement de groupe non ancré, les retournements de groupe et les groupes dans un redimensionnement de multi-sélection
ne sont toujours pas pris en charge. La sémantique générale des groupes de Visio et l'acceptation native sur ordinateur
restent à faire ; les fixtures générées et les workflows navigateur ne sont pas une preuve de parité.

La [référence ResizeMode](https://learn.microsoft.com/en-us/office/client-developer/visio/resizemode-cell-shape-transform-section) de Microsoft
définit les valeurs de mode utilisées par cette implémentation.

Vérification : 4,256 tests du noyau Visio ont réussi (200 ignorés, facultatifs), et 1,323 tests de l'interface Visio
ont réussi (huit ignorés, facultatifs). Les vérifications de types strictes du noyau, de l'interface et du visualiseur,
les builds du noyau et de l'interface et les contrôles de lint et de format des sources modifiées ont réussi. Douze
workflows navigateur ont réussi avec vanilla, React, Vue, Angular, Svelte et Solid, couvrant
le redimensionnement de groupes et de multi-sélections, l'annulation, l'historique, l'enregistrement et la réouverture, et
le dégroupage. Le test de groupe sélectionne le groupe rouvert par sa cible clavier
parce que le centre de la boîte englobante peut être de l'espace SVG vide. Aucune acceptation Visio native,
aucune nouvelle exécution du consommateur empaqueté ni aucun script `verify` n'a été exécuté pour cet incrément.

## Redimensionnement de multi-sélection, 2026-10-28 {#multi-selection-resize-2026-10-28}

Deux formes locales ordinaires alignées sur les axes, ou davantage, sélectionnées partagent désormais huit poignées de
redimensionnement. Le glissement met à l'échelle leurs tailles et leur espacement ensemble tout en fixant le
bord ou l'angle opposé de la sélection. Les réflexions, les pivots locaux hors centre et les échelles
de dessin sont pris en charge. Le franchissement d'une poignée opposée borne l'échelle commune pour
préserver la taille minimale de chaque membre, sans introduire de retournement. Un glissement produit une seule
transaction source et une seule étape d'annulation ; la sélection persiste à travers l'annulation et le rétablissement.

Le contenu enregistré reste inchangé pendant l'aperçu du cadre. Les gestes annulés ou périmés
abandonnent l'aperçu. Un membre protégé fait rejeter le lot entier, et
le noyau vérifie chaque pose finale promise avant que l'historique n'accepte le résultat :
les formules entre formes ne doivent pas modifier silencieusement un membre précédent après sa commande.

Le plan et la validation de la géométrie se trouvent dans le noyau. L'interface partagée dessine le cadre et
valide le lot pour les six bindings. Cela réutilise la géométrie de redimensionnement partagée existante de PowerPoint
avec des minimums indépendants par axe ; aucun algorithme n'a été copié dans
un visualiseur ou un binding.

Il s'agit d'un sous-ensemble d'édition borné, et non d'une parité native avec Visio. Les sélections mixtes avec
formes pivotées, groupes locaux, instances de stencil, calques ou connecteurs attachés
n'obtiennent pas de poignées de multi-sélection. Le comportement de sélection unique reste disponible
selon ses règles d'admission existantes. Le redimensionnement général de groupes, les modificateurs de redimensionnement et l'aimantation,
ainsi que les comparaisons natives de multi-sélection, restent à faire. Microsoft Visio n'est pas
enregistré sur la machine utilisée pour cet incrément, si bien que les fixtures d'aller-retour générées et
les fixtures navigateur n'établissent pas d'équivalence avec la version de bureau.

Vérification : 6,873 tests de géométrie Visio/partagée ont réussi (200 ignorés, facultatifs), et
1,343 tests d'interface Visio/d'interaction partagée ont réussi (huit ignorés, facultatifs). Les vérifications de types et builds du noyau et de l'interface,
le `check` complet du visualiseur et sa vérification de types finale, specs navigateur comprises,
ont réussi. La suite navigateur principale a réussi 227 tests (715 cas de fixtures facultatifs
ignorés), y compris le nouveau workflow dans les six démos ; les 36
tests navigateur de composants de framework ont aussi réussi. Le nouveau test navigateur a été corrigé
pour tolérer l'arrondi des coordonnées du pointeur, comparer les enregistrements à l'aperçu mesuré,
et attendre le worker d'édition avant d'exporter la source pour inspection.
Les neuf archives tar de l'espace de travail ont réussi les vérifications d'installation chez un consommateur propre, de déclarations et de
worker, et leur consommateur navigateur empaqueté a réussi avec les six
frameworks. Cette dernière étape s'est exécutée par `test:packages:workspace` après régénération de
la fixture du consommateur supprimée par la vérification précédente des paquets du registre.

## Glissement précis des formes et géométrie partagée, 2026-10-28 {#precise-shape-dragging-and-shared-geometry-2026-10-28}

Le déplacement des formes prend désormais en charge Alt pour contourner l'aimantation, Maj pour contraindre le mouvement à
un axe de la page, et Alt+Maj ensemble. Les modificateurs sont lus à chaque aperçu et
de nouveau au relâchement. Un glissement contraint n'affiche des indications que sur son axe de déplacement et
ne peut pas être tiré hors de l'axe par l'aimantation à la grille ou aux formes. L'aimantation à la grille suit Snap &
Glue indépendamment de la visibilité de View > Grid. Cela remplace la limitation de grille masquée
de l'entrée du 2026-10-10 ci-dessous.

Le lot adossé à la source existant gère une ou plusieurs formes sélectionnées, l'historique, la
conservation de la sélection et les échecs de protection. Cet incrément modifie le déplacement du corps des formes ;
les modificateurs des extrémités de connecteurs, du redimensionnement et de la rotation conservent leur comportement précédent.
La correspondance de taille de Dynamic Grid, la couverture complète des cibles d'aimantation et l'équivalence native d'interaction
restent à faire.

L'assistant de contrainte de proportions de PowerPoint et ses tests se trouvent désormais dans la géométrie partagée du noyau,
avec des réexportations compatibles dans l'interface. Cette extraction ne revendique aucune nouvelle capacité de redimensionnement de Visio.
Voir `docs/project/parity-checklist.md` à la racine du dépôt pour les
lacunes ouvertes actuelles sur l'ensemble des produits.

Vérification : 4,209 tests de géométrie Visio/noyau ont réussi (200 ignorés, facultatifs), et
1,359 tests d'interaction partagés interface Visio/PowerPoint ont réussi (huit ignorés, facultatifs).
Les dernières régressions de validation des coordonnées et de modificateurs ont aussi réussi après les
dernières modifications du code. Les vérifications de types strictes du noyau et des deux interfaces, les builds du noyau et de l'interface, les contrôles de lint et de format
des fichiers modifiés et la commande `check` complète du visualiseur ont réussi. La suite
navigateur principale a réussi 221 tests (715 cas facultatifs ignorés), y compris le workflow mis à jour
dans les six démos. Les 36 tests navigateur de composants natifs ont réussi lors d'une dernière exécution
en série ; les exécutions simultanées précédentes avaient provoqué des échecs intermittents de chargement, d'historique et de thème.
Ces composants navigateur sont des contrôles natifs de framework, et non Microsoft Visio lui-même.
Les neuf archives tar de l'espace de travail ont réussi les vérifications d'installation chez un consommateur propre, de déclarations et de
worker ; leur consommateur navigateur empaqueté a monté les six frameworks et
vérifié la sélection, la duplication, les transactions du presse-papiers et les modifications de worker enregistrées.
Aucun nouvel oracle Microsoft Visio de bureau n'a été exécuté pour cet incrément.

## Mise en forme des sauts de connecteur et conservation à l'impression, 2026-10-12 {#connector-jump-formatting-and-print-preservation-2026-10-12}

Page Setup comprend désormais des contrôles Layout and Routing pour le placement des sauts, le style
et la direction horizontale/verticale. Les modifications s'enregistrent en une seule transaction annulable.
Les remplacements enregistrés de style et de direction des connecteurs suivent l'héritage du master et
l'emportent sur les paramètres de la page dans le canevas et la sortie SVG. Les instantanés d'impression conservent désormais
les informations de routage, de liaison et de mise en page nécessaires pour garder ces sauts.

L'énumération native de style de page est corrigée : 0 et 1 sont Arc, 2 est Gap, 3 est Square,
et 4 à 9 sont deux à sept côtés. Le code antérieur les interprétait comme
une liste de styles indexée à partir de zéro et refusait 9. Les correspondances suivent la
[référence LineJumpStyle](https://learn.microsoft.com/en-us/office/client-developer/visio/linejumpstyle-cell-page-layout-section) de Microsoft.

Les tests du noyau couvrent les remplacements mis en cache/hérités, l'enregistrement et la réouverture de la direction de page,
les valeurs de style natives et la direction sous géométrie réfléchie/inversée. Les tests d'interface
couvrent la boîte de dialogue, l'annulation/le rétablissement et les instantanés d'impression, y compris les connecteurs collés
sans métadonnées de routage explicites. Un vrai test Chromium couvre le nouvel onglet,
la valeur native Gap, les directions enregistrées, l'historique et la géométrie d'impression correspondante.

La politique, le style et les directions des sauts de connecteur sont désormais modifiables dans Format Shape.
Le moteur de rendu de la politique correspond à 125 cas SVG mesurés de Visio 16, y compris les conflits
entre remplacements de connecteurs. Visio natif a rouvert les quatre paramètres modifiés.

Les largeurs de saut utilisent désormais les facteurs horizontaux/verticaux enregistrés, l'espacement de routage et
l'échelle du dessin, en accord avec 68 mesures natives de Visio 16. Page Setup expose aussi
les pourcentages de taille. 160 autres observations natives établissent le dimensionnement et la politique selon l'axe prédominant
pour les lignes droites obliques et confirment que les connecteurs courbes omettent
les sauts. Les égalités exactes à 45 degrés et la chronologie de routage restent limitées.

Les connecteurs droits natifs enregistrés mettent en cache les sauts dans les lignes Geometry. Les lignes simples
prises en charge sont désormais actualisées à l'enregistrement comme à l'affichage ; l'acceptation native de réouverture/SVG couvre
les sauts désactivés, les espaces, les arcs plus grands et la direction inversée. La correspondance du balayage ArcTo
à axe y vers le haut est corrigée. Les métadonnées de ligne inconnues et les références de formule de géométrie conservent
leur cache avec un diagnostic, et des paramètres de saut inchangés ne le réécrivent pas.
Voir `scripts/office/visio/visio-line-jump-acceptance.ps1` et les preuves dans
`src/core/visio/__fixtures__/native-line-jumps.md`.

Ces modifications n'établissent pas de parité visuelle native avec Visio. L'entrée ci-dessous consigne l'état antérieur
du 2026-10-10 ; ses contrôles de direction et de style manquants sont remplacés ici.

## Sauts de ligne, Ruler & Grid, Snap & Glue et légende horizontale, 2026-10-10 {#line-jumps-ruler-grid-snap-glue-and-a-horizontal-legend-2026-10-10}

Quatre commandes qui s'affichaient désactivées fonctionnent désormais, chacune comme une modification annulable du
dessin :

- Design > Connectors > Show Line Jumps. Les connecteurs qui se croisent sont dessinés avec
  un saut, selon le LineJumpCode de la page (aucun, lignes horizontales, lignes verticales,
  dernier ou premier affiché) et le LineJumpStyle (arc, espace, carré, deux à sept
  côtés), à l'écran et dans l'export SVG. La bascule écrit LineJumpCode 1 ou 0.
  Une page sans ces cellules saute sur les lignes horizontales avec des arcs, comme enregistré
  depuis Visio 16.
- View > Show > Ruler & Grid (le lanceur du groupe). Subdivisions et
  point zéro de la règle, et espacement de la grille (Fine, Normal, Coarse, Fixed), espacement minimal
  et origine, par axe, enregistrés comme cellules PageSheet. La grille du canevas, Snap
  to Grid et les règles les suivent.
- View > Visual Aids > Snap & Glue (le lanceur du groupe). Indique si l'aimantation et
  la liaison sont actives, ainsi que les listes Snap to et Glue to, enregistrées comme
  DocumentSettings du dessin.
- Data > Insert Legend > Horizontal.

Un dessin écrit avec ces modifications a été ouvert dans Visio 16, qui a relu chaque
cellule et paramètre avec les valeurs enregistrées et a enregistré de nouveau le fichier.

Non reproduit, ou approximatif :

- Seuls les connecteurs routables ou collés avec des segments droits sautent ou sont sautés ;
  les connecteurs courbes et les lignes tracées avec l'outil Line ne le font pas. La largeur du saut
  est une estimation (la taille de base de Visio n'est pas documentée), et « last routed line »
  est traité comme « last displayed ». Les cellules de saut par connecteur (ConLineJumpCode,
  ConLineJumpStyle, ConLineJumpDirX/Y) ne sont pas lues, et la boîte de dialogue Layout & Routing
  n'a toujours pas de page de sauts de ligne.
- Les pas de la grille variable à 100 % (1/4, 1/2 et 1 pouce pour Fine, Normal et
  Coarse) sont relevés dans la fenêtre de Visio. Les règles Normal et Coarse montrent la moitié
  et le quart des subdivisions, ce qui est une règle de cet éditeur.
- Snap & Glue agit sur Snap (grille et repères), Glue et Glue to connection
  points. Les autres choix sont enregistrés pour Visio uniquement, et la boîte de dialogue l'indique.
  La signification des bits suit les énumérations VisSnapSettings et VisGlueSettings de Visio
  et n'a pas été vérifiée par rapport à la boîte de dialogue de Visio case par case. Snap to
  Grid exige toujours View > Grid activé, alors que Visio s'aimante aussi à une grille masquée. View
  > Dynamic Grid reste une bascule propre à chaque visualiseur et n'écrit pas
  > DynamicGridEnabled ; l'onglet Advanced (force d'aimantation, extensions, angles) n'est
  > pas construit.

Toujours désactivés, avec une phrase simple chacun :

- Pas encore construit : Review > Check Accessibility (la façon dont Visio stocke le texte
  de remplacement d'une forme n'a pas été consignée, il n'y a donc pas de véritable modification Alt Text à lui associer),
  l'onglet Tabs de la boîte de dialogue Texte, Data Graphics Position, Configure et Auto Space,
  Data Graphic Fields, Advanced Data Graphics et Link Data.
- Aucune donnée ni aucun codec fourni : Review > Thesaurus et CAD Drawing.
- Impossible dans un éditeur de navigateur : SharePoint Workflow, New Window, Arrange
  All, Cascade, Switch Windows, Macros, Add-Ons et Ink.

## Groupes de gabarits et leurs parties, 2026-10-10 {#stencil-groups-and-their-parts-2026-10-10}

Les formes de gabarit qui sont des groupes (Can, Cube et Pyramid de Visio, la plupart des
formes de réseau et de personnes) se modifient comme les formes de gabarit simples. Ce qui est enregistré
a été relevé dans Visio 16 (`scripts/office/visio/record-visio-group-instance.ps1`) et correspond à celui-ci cellule
par cellule pour Can, Cube et la Pyramid imbriquée ; les fichiers enregistrés ici se rouvrent dans Visio
avec chaque partie toujours liée à son maître.

- Les poignées de redimensionnement, Taille et position, le glissement, le déplacement par pas, la rotation et le retournement fonctionnent sur un
  groupe de gabarit ; ses parties suivent grâce aux formules du maître.
- La mise en forme du remplissage, du trait et du texte d'un groupe atteint chaque partie, comme
  le ruban de Visio. Une partie dont le maître calcule sa propre couleur (les faces ombrées du
  Cube) la conserve.
- Un second clic dans un groupe sélectionné sélectionne une seule partie : elle accepte la mise en forme du remplissage,
  du trait et du texte ainsi que son propre texte. Sa taille et sa position restent liées
  au groupe.
- Un maître comportant plusieurs formes de premier niveau se dépose depuis le Document Stencil comme un seul
  groupe, comme dans Visio.

Toujours refusé, chaque cas avec une phrase claire :

- Redimensionner un groupe dont une partie conserve une taille propre (Visio met
  cette partie à l'échelle ; cette mise à l'échelle n'est pas reproduite). Il se déplace et pivote toujours.
- Un groupe qui contient une image, ou une forme qui lui a été ajoutée sur la page.
- Déplacer ou redimensionner une partie seule ; remplir une partie dont le maître protège
  le remplissage.
- Un maître dont les formes de premier niveau sont pivotées ou retournées n'est pas déposé.
- La mise en forme du texte n'atteint que les parties qui contiennent déjà du texte ; Visio enregistre aussi
  le style sur les parties sans texte.
- Les groupes dessinés sur la page (et non issus d'un gabarit) se déplacent toujours mais ne se redimensionnent pas.

## Formes qui se dimensionnent d'après leur texte, 2026-10-10 {#shapes-that-size-themselves-from-their-text-2026-10-10}

Une forme dont la taille suit son texte la suit désormais aussi ici : une zone de texte dont la
hauteur est `TEXTHEIGHT(TheText, Width)`, une étiquette aussi large que `TEXTWIDTH(TheText)`,
et le Redimensionner avec le texte des formes d'organigramme. Après une modification du texte, un changement de police, de taille ou
de graisse, un changement de bloc de texte ou un redimensionnement, la taille et tout ce qui
en découle (axe, bloc de texte, géométrie, points de connexion, cellules de menu
qui affichent ou masquent Redimensionner avec le texte) sont recalculés, et les connecteurs collés à
la forme sont de nouveau routés. Sur une forme de gabarit, les nouvelles valeurs sont enregistrées comme
caches des formules du maître, qui restent en vigueur.

Relevé dans Visio 16 : TEXTWIDTH est la ligne la plus large, calculée d'après les largeurs d'avance propres à la police,
sans hinting ni crénage, plus l'avance d'une espace et
les marges gauche et droite. TEXTHEIGHT vaut 120 % de la taille de police par ligne
(ou l'interligne propre au paragraphe) plus les marges haute et basse, avec retour à la ligne
à la largeur donnée moins les marges latérales.

Mesuré sur 192 chaînes enregistrées (Calibri, Arial et Segoe UI, normal et
gras, de 8 à 24 pt, avec et sans marges) : chaque largeur est à moins de 0,011 pt de celle de
Visio. Sur 960 hauteurs avec retour à la ligne, 948 sont égales et 12 restent indécises. Pour une
forme Process d'organigramme que Visio a agrandie pour une longue étiquette, la réduire puis
saisir de nouveau l'étiquette écrit les mêmes valeurs en cache que celles écrites par Visio, cellule par
cellule. Quatre dessins enregistrés ici (11 pt, normal et gras) se sont rouverts dans Visio avec
la hauteur que Visio calcule lui-même.

Conservé à la taille enregistrée, avec une note dans les diagnostics de la modification, au lieu
d'écrire une taille douteuse :

- Une police que les mesures ne couvrent pas. Intégrées : Calibri, Calibri Light,
  Arial, Segoe UI et Times New Roman, normal et gras, ASCII imprimable. Dans
  le navigateur, les autres polices installées, les italiques et les autres caractères sont mesurés
  avec les polices du navigateur à une tolérance de 1 % ; une police qui n'est pas installée n'est
  jamais mesurée. Ce chemin du navigateur n'est pas comparé à Visio.
- Une police dont on n'est pas certain : une cellule de police absente, ou une police tirée du
  jeu de polices d'un thème. Une police thématique lorsqu'aucun thème de police n'est sélectionné se résout
  en la police racine No Style, comme dans Visio.
- Une ligne qui tient ou déborde de moins que la tolérance (0,05 % avec les
  tables intégrées).
- Les paragraphes à puces, ainsi que l'exposant et l'indice, dont Visio tire la taille de la
  police. Les petites majuscules, les majuscules et les initiales en majuscule sont mesurées
  telles qu'elles sont dessinées.
- Une formule de taille qui demande plus que de l'arithmétique autour des deux fonctions
  de texte, une autre forme dont les formules lisent la forme redimensionnée, et un
  connecteur collé qui ne peut pas être de nouveau routé.

Les lignes sont celles avec lesquelles le dessin est peint (`layoutVisioText`) : l'espacement des
paragraphes, les retraits, les tabulations et les sauts de ligne suivent donc les relevés Visio 16 de
`scripts/office/visio/record-visio-text-lines.ps1` (`text-lines-native.test.ts`). Pendant la saisie, seul le cadre d'édition grandit (autour du
milieu de la forme, ou en s'éloignant du bord sur lequel le texte est aligné) ; la forme prend
sa nouvelle taille quand le texte est enregistré.

## Le connecteur dynamique de Visio, 2026-10-10 {#visios-dynamic-connector-2026-10-10}

Le connecteur propre à Visio est une forme de gabarit (une instance de maître). Jusqu'ici, chaque
modification de celui-ci, ou d'une forme collée à lui, était refusée. Il est désormais de nouveau routé
comme Visio l'enregistre, relevé dans Visio 16 avec
`scripts/office/visio/record-visio-instance-connector.ps1` et comparé cellule par cellule :

- Une forme collée à un connecteur dynamique peut être déplacée, redimensionnée et pivotée,
  qu'elle soit dessinée ou issue d'un gabarit ; le connecteur la suit. Pour les cas
  relevés (un tracé de niveau, un coude, un tracé d'aplomb, une forme redimensionnée et une forme pivotée,
  une extrémité sur un point de connexion), le connecteur enregistré est égal à celui de Visio.
- Le connecteur accepte Création > Connecteurs (angle droit, droit, courbe),
  peut être déplacé et affiche ses deux poignées d'extrémité : faire glisser une extrémité au loin la décolle
  comme le fait Visio, et la déposer sur une forme ou un point de connexion la colle.
- L'outil Connecteur et AutoConnect se collent aux formes de gabarit, et les formes de gabarit
  constituées d'une seule forme sont des obstacles que contourne un connecteur à angle droit.
- Pendant le glissement, les liens AutoConnect qui utilisent `PinY` suivent la forme comme
  ceux qui utilisent `PinX`. Sans points de connexion sur aucune des deux formes, les extrémités
  flottantes peuvent s'aligner sur la hauteur commune de deux côtés qui se font face.
  `edit-connector-visio-native.test.ts` vérifie l'aperçu par rapport aux extrémités
  AutoConnect enregistrées et `edit-stencil-connector.test.ts` couvre les extrémités flottantes.
- Dans l'exemple Order to delivery, déplacer Pick and pack, son couloir Warehouse ou
  tout le cadre garde attachées les 36 extrémités de connecteur après enregistrement et réouverture.
  Déplacer le cadre emporte les deux listes, les cinq couloirs, les deux séparateurs et les
  étapes, en laissant la légende en place. Le bloc de titre de la page d'arrière-plan
  peut aussi réutiliser un ID de forme référencé sur la page de premier plan lors de la duplication
  du titre. Ce sont des allers-retours de paquet dans `edit-master-sample.test.ts`.
- Le connecteur dynamique du Document Stencil peut être déposé sur la page : un
  connecteur à deux extrémités libres, enregistré comme Visio enregistre un connecteur déposé.
- Le côté que prend chaque extrémité suit Visio pour les positions relevées : en ligne
  droite entre des côtés qui se font face (avec un seul décrochement près de la première forme quand elles
  ne sont pas de niveau), latéralement puis vers le haut ou le bas quand les formes se chevauchent ou
  se rejoignent presque en hauteur, sinon vers le haut ou le bas puis vers l'intérieur depuis le côté.
- Un connecteur Dynamic droit se termine sur le contour de ce à quoi il est collé (mise à jour 2026-12-29) : le premier
  que rencontre la ligne passant par le milieu de la forme ou du groupe, ou le milieu quand elle n'en rencontre aucun.
  Relevé pour 31 types de forme et de groupe dans Visio 16 (`edit-straight-glue-native.test.ts`). Un
  coin arrondi à côté d'une courbe, ou d'un contour avec un `PolylineTo`, compte comme carré, puisqu'il n'est pas
  dessiné arrondi ici.
- Les formes dessinées d'un dessin dont une extrémité est collée à un point de connexion d'une forme de
  gabarit, ou dont un connecteur a une extrémité libre, peuvent de nouveau être modifiées ; les
  contrôles qui protègent les valeurs enregistrées ne s'arrêtent plus sur ces deux formules.

Les fichiers écrits de cette façon ont été rouverts dans Visio 16 : chaque connecteur a conservé
son maître, sa colle et son tracé.

Toujours différent ou refusé :

- Quand le tracé simple est bloqué, le routeur partagé trouve le détour. Visio
  peut finir sur un autre côté de la forme (dans le détour relevé, il finit sur
  le haut de la deuxième forme, cet éditeur sur sa gauche).
- Une extrémité sur un point de connexion est abordée comme un point libre ; Visio tient compte du
  côté sur lequel se trouve le point.
- Les connecteurs dynamiques alignés sur les axes utilisent des extrémités natives sur des côtés qui se font face et des courbes d'angle
  à cinq points de contrôle et deux segments. Dix-sept captures natives couvrent les extrémités, et dix dessins
  modifiés se rouvrent dans Visio. Les six cas d'angle correspondent aussi pour les points de contrôle et les nœuds ;
  le placement du texte concorde à 0,0002 pouce près. Une régression de navigateur couvre l'aperçu de glissement
  à deux segments, l'enregistrement et l'annulation/rétablissement. Les extrémités pivotées ou fixes et les autres tracés conservent
  l'approximation générale par une seule cubique ; les courbes courtes non prises en charge peuvent devenir des tracés droits.
- Les connecteurs dynamiques personnalisés peuvent écrire les mêmes formules de point médian, d'étendue signée et d'épingle
  locale avec des sommes, des différences, un doublement ou une division par deux. Le Document Stencil et l'éditeur
  vérifient les expressions ShapeSheet avec `connector-transform.ts`. Un angle
  neutre local ou un retournement peut rester en place. `edit-stencil-connector.test.ts` déplace une forme collée à travers
  un coude et un tronçon vertical, vérifie le maître inchangé, puis dépose une autre instance.
  Le test utilise un dessin généré. D'autres transformations, plusieurs chemins, des connecteurs couvrant
  différents groupes et des styles de routage non pris en charge peuvent encore empêcher un rerouteage.
- Une forme positionnable (ObjType 1 : une forme de gabarit, ou toute forme à laquelle un connecteur est collé)
  déplacée, redimensionnée ou pivotée sur le tracé enregistré d'un connecteur à angle droit fait désormais
  contourner celle-ci par ce connecteur, dans la même modification et la même étape d'annulation,
  pour les connecteurs dessinés comme pour les instances du connecteur dynamique de Visio (2026-10-15).
  Les connecteurs qui ne peuvent pas être de nouveau routés (une extrémité protégée, une formule
  dépendante) restent tels quels. L'aperçu de glissement ne redessine encore que les
  connecteurs collés aux formes déplacées, si bien que le détour apparaît au dépôt.
  Un connecteur n'est pas redressé quand la forme qui a imposé un détour
  s'éloigne. Les sauts de ligne aux croisements figurent dans la première section ci-dessus.
- Le connecteur déposé n'est pas placé sur le calque Connector que Visio ajoute.
- Dupliquer ou copier un connecteur de gabarit est toujours refusé.

## Commandes sur la forme entière pour les formes de gabarit, 2026-10-10 {#whole-shape-commands-on-stencil-shapes-2026-10-10}

Une forme déposée depuis un gabarit (une instance de maître) accepte désormais les commandes qui
agissent sur la forme entière, et reste une instance de son maître après chacune.
Ce qui est enregistré a été relevé dans Visio 16 (`scripts/office/visio/record-visio-instance-shape.ps1`
dans le noyau) ; la suppression, la duplication, la mise au premier plan, l'affectation à un calque et le remplacement
du maître sont comparés à ces relevés cellule par cellule, et chaque fichier
écrit lors des contrôles s'est rouvert dans Visio 16 avec les maîtres, tailles et
colles attendus.

- Supprimer retire la forme et laisse son maître dans le Document Stencil. Un
  connecteur issu d'un gabarit (le connecteur dynamique de Visio) qui était collé à elle
  garde son extrémité où elle était et perd la colle, comme dans Visio. Supprimer un tel
  connecteur fonctionne aussi.
- Dupliquer (Ctrl+D), Copier, Couper et Coller copient la forme comme instance du
  même maître. Un connecteur collé à l'original reste avec l'original.
- Mettre au premier plan, Mettre en arrière-plan et les formes à un seul niveau fonctionnent sur une forme de gabarit,
  et sur une forme dessinée située parmi des formes de gabarit, des groupes ou des images.
- Affecter à un calque écrit l'appartenance sur la forme de gabarit.
- Grouper accepte les formes de gabarit auxquelles aucun connecteur n'est collé. Le groupe
  peut être déplacé, pivoté et dissocié ; un groupe créé par Visio se dissocie aussi.
- Modifier la forme sur une forme de gabarit liste les autres formes du Document
  Stencil et fait de la forme une instance de celle choisie. Elle conserve sa
  position, sa propre taille si elle en a une, son texte, sa mise en forme et ses calques.
- Déplacer, redimensionner ou pivoter une forme de gabarit située sur un calque verrouillé est refusé
  par le noyau comme par le grisage.

Avant cela, tout dessin réalisé dans Visio refusait purement et simplement Dupliquer, Copier, l'ordre d'empilement,
Grouper et les nouvelles zones de texte, parce que chaque maître de gabarit porte des
formules que l'éditeur jugeait dangereuses (`SETATREF`, `SHAPETEXT`, une recherche de
conteneur). Elles ne sont désormais refusées que pour ce qu'elles peuvent perturber : une fonction que
l'éditeur ne connaît pas, une référence construite à partir de texte, ou une recherche de conteneur quand
la forme concernée est elle-même un conteneur.

Toujours refusé, avec une raison claire :

- Grouper une ligne d'un gabarit dont le maître ne calcule pas la ligne à partir de ses deux extrémités. (Mise à jour
  2026-12-28 : un connecteur collé à une forme à l'intérieur d'un autre groupe est groupé et conserve sa colle, et
  dissocier un groupe détache les connecteurs collés au groupe lui-même, comme dans Visio.) (Mise à jour 2026-12-27 : les autres lignes d'un
  gabarit sont groupées. Leurs extrémités deviennent des points du groupe et le reste est recalculé par les
  formules propres au maître ; le tracé dessiné est comparé avant et après, et une ligne qui se déplacerait est
  refusée. Un groupe que Visio a enregistré avec une telle ligne, dont il lie l'extrémité libre à la taille du groupe, est aussi modifié
  et dissocié.)
- Coller une forme de gabarit dans un autre dessin, ou sur une autre page : le
  presse-papiers exige le même maître et les mêmes paramètres de page.
- Dissocier un groupe auquel un connecteur est collé. (Mise à jour 2026-12-27 : un groupe pivoté ou retourné
  qui contient des connecteurs est dissocié comme le fait Visio 16, mesuré avec
  `scripts/office/visio/record-visio-group-lines.ps1` : un connecteur à angle droit ou courbe conserve son
  tracé, son libellé est droit au milieu du chemin, et une ligne d'un gabarit est dessinée entre
  ses extrémités par les formules de son maître. Toujours refusés dans un tel groupe : un connecteur avec sauts de ligne,
  un connecteur dont les coudes sont inclinés par rapport à la page, et une courbe que cet éditeur ne dessine pas.)
- Modifier la forme quand un connecteur est collé à un point de connexion de la forme,
  quand un connecteur collé devrait suivre une autre taille, ou quand la forme
  a modifié à la main le contour de son maître. Une forme dessinée devient toujours un contour de Formes de base,
  pas un maître ; une forme de gabarit devient un maître, pas
  un contour.
- Dupliquer une forme dessinée à laquelle un connecteur est collé.

Différences avec Visio : Modifier la forme conserve l'ID de feuille de la forme là où Visio
en attribue un nouveau ; une forme de gabarit groupée reçoit une position simple dans le groupe
là où Visio écrit des formules qui la mettent à l'échelle avec le groupe ; un connecteur
détaché conserve son code de routage.

Différent de Visio : Modifier la forme conserve l'ID de feuille de la forme là où Visio
en attribue un nouveau ; une forme de gabarit groupée reçoit une position simple dans le groupe
là où Visio écrit des formules qui la mettent à l'échelle avec le groupe ; un
connecteur libéré conserve son code de routage.

## Formules de couleurs de thème, volet Format de la forme complet et onglet Couleur personnalisée, 2026-10-10 {#theme-colour-formulas-the-full-format-shape-pane-and-the-custom-colour-tab-2026-10-10}

Ce qu'écrit chaque échantillon des galeries Remplissage, Trait et Couleur de police de Visio 16 a été
relevé via UI Automation, et les sélecteurs font désormais de même :

- Un échantillon de Couleurs du thème est enregistré comme la formule de Visio appliquée à la couleur résolue :
  `THEMEGUARD(THEMEVAL("AccentColor"))` pour un échantillon de base,
  `THEMEGUARD(MSOTINT(THEMEVAL("AccentColor"),80))` pour un échantillon plus clair et
  un pourcentage négatif pour un échantillon plus foncé. Appliquer un thème, changer sa variante ou
  l'effacer recalcule ces couleurs sur la page, comme le fait Visio. Les fichiers
  écrits de cette façon se sont ouverts dans Visio 16 avec les formules intactes et les mêmes
  couleurs que celles calculées par Visio.
- La grille a les colonnes de Visio (Blanc, Noir, Clair, Foncé, Accent 1-6) et sa
  rangée de sept couleurs de variante, avec les Clair et Foncé propres au thème de la page. Un
  dessin sans thème affiche les couleurs que Visio y affiche.
- Plus de couleurs est l'onglet Personnalisé d'Office (le `office-ui-color-custom` partagé) : un
  carré de teinte et de saturation, un curseur de luminance, des champs Hex, Rouge/Vert/Bleu et
  Teinte/Sat/Lum.
- Le volet de tâches Format de la forme comporte Remplissage (aucun ou uni, couleur, transparence,
  motif et arrière-plan du motif), Trait (couleur, transparence, largeur, tiret,
  extrémité, arrondi, type et taille des flèches de début et de fin) et Effets (ombre, lueur,
  bords adoucis, reflet). Les extrémités de ligne, l'embout et l'arrondi sont de nouvelles propriétés de `format-shape`,
  enregistrées comme Visio les enregistre. Les boîtes de dialogue Remplissage et trait et Format de la forme
  ont disparu : les commandes Plus d'options et Options des menus et Format de la forme du menu de la forme
  ouvrent le volet à la section correspondante.

Toujours différent de Visio :

- Le remplissage dégradé est listé dans le volet mais désactivé : les dégradés sont dessinés, mais
  il n'y a aucune modification des arrêts, de l'angle ou du type. Les traits composés sont dessinés mais, comme le type de jointure, le biseau
  et la rotation 3D ne sont pas proposés non plus.
- Les types de flèche sont numérotés (Arrow 1 à Arrow 45) sans aperçu, et les motifs de remplissage
  sont numérotés sans échantillon.
- Visio réécrit aussi `FillBkgnd` avec une formule `SHADE` quand une couleur de remplissage est
  choisie ; cet éditeur laisse l'arrière-plan tel qu'il était.
- La rangée Couleurs standard est celle d'Office, pas les dix légèrement différentes de Visio.
- Les couleurs récentes durent le temps de la session d'un visualiseur ; elles ne sont pas enregistrées avec
  le dessin.
- Le Pinceau de mise en forme ne copie toujours pas les pointes de flèche ni l'arrondi.
- Excel (ruban et Format de cellule) et Word utilisent désormais la même grille de couleurs
  partagée. PowerPoint pas encore : chacun de ses cinq bindings de framework a son
  propre composant de grille d'échantillons.

Preuves : `src/core/visio/theme-color-ref.test.ts` (formules et
couleurs relevées, changements de thème), `edit-formatting-line-ends.test.ts`,
`src/ui/src/form/color-custom.test.ts`, `color-grid.test.ts`,
`viewer-color-menus.test.ts`, `viewer-format-pane.test.ts`, et les parcours de navigateur
`color-picker.spec.ts`, `paint-properties.spec.ts` et
`themes-effects.spec.ts`.

## Maîtres dans le paquet, 2026-10-10 {#masters-in-the-package-2026-10-10}

Une forme glissée depuis un gabarit intégré est désormais ce qu'elle est dans Visio : une instance
d'un maître que le dessin porte dans son propre Document Stencil.

- Le premier dépôt d'un maître intégré (Basic Shapes, Basic Flowchart Shapes,
  Miscellaneous Flowchart Shapes, Arrow Shapes) copie le maître dans le
  dessin (`masters.xml`, une partie maître, des relations et des types de contenu,
  créés quand le dessin n'en a pas) ; les dépôts suivants le réutilisent. Un dessin qui
  a déjà un maître de ce nom, comme le Process propre à Visio, reçoit une
  instance de son propre maître plutôt qu'un second.
- Les dépôts et activations depuis la fenêtre Formes, Quick Shapes, AutoConnect et le dessin
  d'exemple ajoutent tous des instances. Modifier la forme sur une forme de gabarit échange son maître
  et, comme relevé dans Visio, conserve la position, la taille, le texte, la mise en forme et
  la colle de la forme entière, et renomme la forme d'après le nouveau maître.
- Une instance déposée est nommée comme Visio la nomme (`Process`, puis `Process.7`),
  rejoint les calques du maître (le calque Flowchart est ajouté à la page pour les
  maîtres d'organigramme) et agrandit une page en Taille automatique.
- Les connecteurs se collent à une instance déposée et la suivent quand elle est déplacée ou
  redimensionnée. Une instance déposée d'une seule forme conserve la taille de son maître à côté de son axe
  comme caches hérités, la forme que Visio enregistre pour les cellules héritées ; une instance
  avec seulement son axe, comme un dépôt Visio neuf, est lue à travers son maître.
- Quick Shapes liste d'abord les maîtres propres au dessin. Un fichier de gabarit que le
  dessin ancre et qui n'a pas d'équivalent intégré est listé par son nom de fichier comme
  indisponible. Le gabarit qu'un dessin ancre est celui qui est affiché ; son Document
  Stencil est listé replié.

Vérifié contre Visio 16 via COM, en mode masqué : l'exemple et les dessins avec
des instances déposées, redimensionnées, restylées, connectées et modifiées s'ouvrent sans
réparation, chaque instance étant liée à son maître, avec les maîtres listés dans le
Document Stencil, les noms, calques et tailles tels qu'écrits ; un fichier que Visio a enregistré de nouveau
se modifie plus avant ici et le dépôt suivant réutilise le maître que Visio a conservé. Visio
réécrit la fin de l'`UniqueID` d'un maître, si bien que les nôtres sont écrits sous cette forme.

Limites :

- Les maîtres sont les contours de cet éditeur dans les styles par défaut du dessin : pas
  d'icône (Visio en dessine une), de points de connexion, de Shape Data ni de poignées de contrôle.
  L'aspect thématique d'un dépôt est enregistré sur l'instance, pas dans le maître.
- Modifier la forme conserve l'ID de la forme (Visio donne à la forme modifiée un
  nouvel ID). Il propose les formes intégrées et les autres maîtres d'une seule forme du
  Document Stencil, par une seule modification du noyau. Il est refusé tant qu'un connecteur est
  collé à l'un des points de connexion de la forme, et pour les groupes. Une forme à laquelle
  des connecteurs sont collés conserve la taille qu'elle affiche.
- Un connecteur ne peut pas être collé à une instance de groupe ; le refus le dit.
- Les zones de l'exemple et les formes ajoutées depuis la fenêtre Formes sont des instances.
  Elles sont supprimées, dupliquées, copiées, ordonnées, groupées, redimensionnées, mises en forme
  et connectées comme des formes dessinées (`sample-drawing-edits.test.ts`) ; les
  limites de ces commandes sur les formes de gabarit figurent dans les sections ci-dessous.
- Les calques ne sont pas affectés aux sous-formes d'un maître de groupe, et un calque de
  page verrouillé laisse le dépôt sur l'appartenance héritée du maître.

## Styles rapides, thèmes et variantes en ligne, 2026-10-10 {#inline-quick-styles-themes-and-variants-2026-10-10}

Accueil > Styles de forme > Styles rapides, Création > Thèmes et Création > Variantes sont des
rangées de vignettes dans le ruban avec un bouton Plus qui ouvre toute la galerie, comme
dans Visio. Ce sont la `office-ui-gallery` partagée en mode en ligne. Une vignette de la
rangée s'applique aussitôt ; la rangée des Thèmes commence au thème de la page quand celui-ci
se trouve au-delà des premières vignettes, et une page sans thème affiche quatre vignettes de Variantes
vides et désactivées.

Le ruban ne replie pas ses groupes, si bien que la largeur du visualiseur fixe le nombre de
vignettes : sept, six et quatre à 1860 px et plus, jusqu'à deux chacune, et les
boutons déroulants avec étiquette de nouveau à 760 px et moins. Non reproduit : la rangée de Visio
défile avec des flèches haut et bas au-dessus du bouton Plus, et sa rangée Styles rapides
affiche les Styles de variante du thème ; cette rangée est la première rangée de Styles de thème.

## Groupes de ruban repliables et fenêtre Données externes, 2026-10-10 {#collapsing-ribbon-groups-and-the-external-data-window-2026-10-10}

Une fenêtre trop étroite pour le ruban ne le fait plus défiler latéralement sous une
barre de défilement. Les groupes se replient chacun en un bouton, en partant de la droite (dans Accueil :
Édition d'abord, Presse-papiers en dernier), et le bouton ouvre les commandes du groupe dans une
fenêtre contextuelle ; Échap, un clic ailleurs ou une commande choisie la ferme. Les onglets de
compléments de l'hôte se replient de la même façon. En dessous de 761 px, la disposition pour téléphone (le volet Outils
déroulant) est utilisée à la place et rien ne se replie. La fenêtre Données externes est
désormais le volet de tâches partagé (titre et bouton de fermeture), avec le sélecteur de jeu d'enregistrements
et les commandes de liaison dans une barre au-dessus de la grille.

Toujours différent de Visio :

- Visio réduit d'abord les grandes commandes en petites et les galeries en moins
  de colonnes avant de replier un groupe entier ; ici un groupe est soit complet, soit un seul
  bouton.
- L'onglet Accueil est plus large que celui de Visio (environ 1620 px contre environ 1180 px), si bien
  qu'Édition se replie déjà sur une fenêtre de 1600 px là où Visio l'affiche encore.
- Les info-bulles de touches n'atteignent pas les commandes d'un groupe replié.
- La fenêtre Données externes est ancrée sous le dessin et ne peut être ni flottante,
  ni redimensionnée, ni ancrée ailleurs.

## Sélecteur de couleurs Office et volet de tâches Format de la forme, 2026-10-10 {#office-colour-picker-and-format-shape-task-pane-2026-10-10}

Accueil > Remplissage, Trait et Couleur de police ouvrent le sélecteur de couleurs d'Office (le
`office-ui-color-grid` partagé) au lieu d'une courte liste fixe : Couleurs du thème (dix
colonnes, chacune une couleur de base au-dessus de cinq variantes plus claires et plus foncées, selon la règle de luminance
d'Office), Couleurs standard, Aucun remplissage ou Aucun trait, Couleurs récentes et Plus de
couleurs. Plus de couleurs est une boîte de dialogue avec un champ hexadécimal et Rouge, Vert et Bleu ; une
couleur personnalisée est ensuite listée sous Couleurs récentes dans chaque sélecteur pour la
session. La couleur actuelle de la sélection est marquée.

Le lanceur Styles de forme ouvre un volet de tâches Format de la forme au lieu d'une boîte de dialogue :
Remplissage (Aucun remplissage ou Remplissage uni, couleur, transparence) et Trait (Aucun trait ou Trait
uni, couleur, transparence, largeur, type de tiret). Il suit la sélection et
chaque modification est appliquée aussitôt, sous forme d'une modification `format-shape` annulable par forme
sélectionnée.

Limites, énoncées clairement :

- Remplacé par la section du haut : les échantillons de thème sont désormais enregistrés comme formules
  de thème, la grille a les colonnes de Visio, Plus de couleurs a l'onglet Personnalisé, et
  le volet a les motifs, les extrémités de ligne, l'embout, l'arrondi et les effets.
- Les Couleurs récentes ne sont enregistrées ni avec le dessin ni entre les sessions, et il n'y
  a pas de couleur de police Automatique.
- Non comparé à Visio pixel pour pixel ; la disposition du volet n'a pas été mesurée
  par rapport à celle de Visio.

Preuves : `src/core/color/theme-palette.test.ts` (règle de variante et couleurs
par rapport aux échantillons d'Office), `src/ui/src/form/color-grid.test.ts`,
`viewer-color-menus.test.ts`, `viewer-format-pane.test.ts`, et le parcours de
navigateur `e2e/visio/color-picker.spec.ts`.

## AutoConnect, 2026-10-10 {#autoconnect-2026-10-10}

Affichage > Aides visuelles > AutoConnect fonctionne et est activé par défaut, comme dans Visio. Avec
l'outil Pointeur, laisser la souris ou le stylet au repos sur une forme bidimensionnelle de premier niveau
affiche une flèche à l'extérieur de chaque côté. Rester sur une flèche ouvre une mini barre d'outils avec
les quatre premières Quick Shapes du gabarit actuel (le gabarit ouvert en dernier dans
la fenêtre Formes, sinon Basic Shapes). En choisir une l'ajoute dans cette direction
et colle un connecteur à angle droit de la source vers elle ; la forme, son style de thème
et le connecteur forment une seule étape d'annulation. Cliquer sur la flèche elle-même connecte
à la forme voisine qu'elle désigne, ou ajoute la première Quick Shape quand aucune
forme n'est là.

L'espacement a été relevé dans Visio 16 via `Shape.AutoConnect` : l'écart entre
les deux côtés qui se font face est l'« espace entre les formes » de la page (0,375 po sur un nouveau
dessin), et un emplacement déjà occupé avance d'une forme et d'un écart (vers
la droite pour le haut et le bas). Le routeur à angle droit du noyau partage désormais l'espace
entre deux côtés proches qui se font face, si bien que le connecteur à travers l'écart est un seul segment.

Différent de Visio :

- L'écart est toujours de 0,375 po ; l'AvenueSizeX/Y propre à la page n'est pas lu.
- Un voisin est la forme connectable la plus proche, à moins de 2 po de ce côté, qui
  chevauche la source dans la direction transversale. La règle de Visio n'est pas documentée et
  n'a pas été mesurée.
- Les flèches s'affichent sans le court délai de survol de Visio, et il n'y a pas d'aperçu en direct
  de la forme avant son ajout.
- Les instances de gabarit (formes liées à un maître), les groupes et les connecteurs n'ont pas de
  flèches, parce que le noyau ne sait pas encore s'y coller.
- Les flèches sont une aide pour la souris et le stylet. Le toucher et le clavier ne les affichent pas ;
  l'outil Connecteur couvre les deux.
- Après l'ajout, la nouvelle forme et son connecteur sont tous deux sélectionnés ; Visio
  ne sélectionne que la nouvelle forme.

Preuves : `src/core/visio/ui/auto-connect.test.ts`,
`src/ui/src/visio/viewer-auto-connect.test.ts` et `e2e/visio/auto-connect.spec.ts`
sur les six démos de framework.

## Document Stencil et gabarits propres au dessin, 2026-10-10 {#document-stencil-and-the-drawings-own-stencils-2026-10-10}

La fenêtre Formes suit désormais le dessin ouvert, comme celle de Visio :

- Un dessin avec des maîtres les liste d'abord comme son Document Stencil, chacun dessiné
  d'après sa propre géométrie de maître (sans texte) et nommé par son Name ou NameU.
  Le glisser sur la page, ou l'activer, ajoute une vraie instance de maître :
  une forme qui nomme le maître et ne porte que son axe, ce que Visio
  écrit pour un dépôt. Un maître de groupe reçoit une sous-forme par sous-forme du maître.
  La page gagne sa relation vers la partie maître quand elle n'en a pas.
- Les gabarits qu'un dessin ancre (les fenêtres Gabarit de `visio/windows.xml`)
  s'ouvrent avec lui : Basic Shapes, Basic Flowchart Shapes et Arrow Shapes tiennent lieu
  des fichiers de gabarit `BASIC`, `BASFLO` et `ARROWS` de Visio. Le premier gabarit
  que le dessin ancre est celui qui est affiché (son Document Stencil quand il n'en ancre
  aucun) ; les autres démarrent repliés. L'organigramme d'exemple ancre Basic
  Flowchart Shapes.
- Basic Flowchart Shapes a les quatorze maîtres de Visio, leurs noms, leur ordre et leurs tailles de
  dépôt (Process, Decision, Subprocess, Start/End, Document, Data, Database,
  External Data, Custom 1 à 4, On-page reference, Off-page reference). Les
  autres contours d'organigramme ont été déplacés vers Miscellaneous Flowchart Shapes.

Vérifié contre Visio 16 via COM, en mode masqué : les noms et tailles des maîtres du gabarit ;
le fait que les dessins avec des instances déposées par cet éditeur (un maître d'une seule forme
et un maître de groupe) se rouvrent avec chaque instance liée à son maître ; et le fait que
l'exemple se rouvre avec `BASFLO_U.vssx` ancré.

Limites :

- Les maîtres de connecteur à racine unique, y compris les connecteurs groupés, peuvent être déposés depuis le
  Document Stencil ou un gabarit ouvert. Les captures de Visio 16 pour les maîtres droits, en angle, courbes,
  en coude et groupés sont dans `src/core/visio/__fixtures__/native-connector-copy-drop.json`. Les maîtres d'image et
  les maîtres pivotés à racines multiples ont toujours des refus de dépôt.
- Une instance déposée n'est pas placée sur les calques du maître et ne reçoit aucun nom
  (Visio la nomme `Process.5`), et la page n'est pas agrandie pour la contenir.

- Les gabarits intégrés utilisent des ShapeSheets originales avec une géométrie relative au redimensionnement,
  quatre points de connexion de contour, une ligne de type Shape Data et une protection explicite.
  Square et Circle conservent leur rapport d'aspect. Un gabarit ancré sans équivalent
  intégré est listé par nom de fichier comme indisponible.
- Les maîtres du Document Stencil du dessin peuvent être copiés dans Mes formes. Modifier le
  gabarit s'applique aux fichiers de gabarit distincts décrits ci-dessous.
- Les aperçus utilisent les 200 premiers maîtres et aucun thème de page.

## Ouvrir un gabarit et Mes formes, 2026-10-15 {#open-stencil-and-my-shapes-2026-10-15}

Plus de formes > Ouvrir un gabarit... ouvre des gabarits `.vssx` et `.vssm` (et
des fichiers `.vstx`, `.vstm`, `.vsdx` et `.vsdm`, lus pour leurs maîtres) depuis un sélecteur de fichiers. Chacun s'ouvre comme une section du
volet Formes, avec les icônes de maîtres dessinées d'après les formes des maîtres. Déposer
ou activer un maître le copie, avec ses feuilles de style (réutilisées par nom, sinon
copiées), dans la partie maîtres du dessin la première fois (retrouvé ensuite par
UniqueID) et enregistre une instance qui le référence, si bien que ses points de connexion
et ses Shape Data viennent du maître. Une seule étape d'annulation ; le dessin enregistré
se rouvre avec l'instance résolue vers son maître. Clic droit sur un maître >
Ajouter à Mes formes le rassemble dans une section Mes formes pour la session.

- Les gabarits ouverts et Mes formes ne durent que le temps de la session (les octets restent en
  mémoire) ; ils ne sont pas retenus d'une visite à l'autre.
- Les fichiers `.vss` et `.vst` hérités et les fichiers endommagés sont refusés. Le VBA d'un `.vssm`
  reste dans une copie enregistrée et n'est jamais exécuté par le visualiseur.
- Un maître qui possède des images ou d'autres parties est refusé au dépôt ; les maîtres de ligne
  et de connecteur d'un fichier de gabarit sont listés désactivés (utilisez l'outil
  Connecteur) ; les refus existants du Document Stencil (groupes pivotés,
  images) s'appliquent aussi.
- Les chaînes du volet Formes suivent le `locale` du visualiseur (en, de, es, fr, zh-CN).

## Création de gabarits {#stencil-authoring}

Plus de formes > Nouveau gabarit crée un gabarit modifiable. Le menu d'actions de la
section du gabarit propose Modifier le gabarit et Enregistrer le gabarit. Ajouter la forme sélectionnée copie
une forme 2D autonome prise en charge, ou le maître d'origine quand la sélection est
une instance. Le menu contextuel d'un maître, également accessible via Maj+F10, propose
Renommer le maître, Supprimer le maître et une modification par défaut en texte brut. Ajouter à Mes formes
copie un maître intégré, ouvert ou du document dans un gabarit de session qui peut
aussi être modifié et téléchargé.

Le writer utilise les parties publiées [Masters] et [Master Contents] avec les paramètres de document
du gabarit. Les nouveaux maîtres reçoivent une icône de 32 pixels, et les icônes existantes
sont préservées. Visio 16.0 a ouvert le gabarit Rectangle généré via
`Documents.OpenEx` en lecture seule. COM a renvoyé un maître, une largeur de 1 po,
quatre lignes de points de connexion, zéro Connects interne et une ligne de Shape Data
(`src/core/scripts/visio-stencil-acceptance.ps1`). Des tests d'aller-retour du paquet
couvrent l'ajout, le renommage, la modification et la suppression de maîtres, la conservation des octets VBA opaques,
et le rejet des entrées de gabarit invalides ou trop volumineuses.

L'éditeur de maître modifie le texte brut par défaut. L'édition de texte enrichi et visuelle de la ShapeSheet,
les comportements natifs complets des maîtres et la persistance automatique de Mes formes
restent ouverts. Certaines courbes utilisent des polylignes. Une instance copiée apporte son
maître d'origine, sans les substitutions de l'instance. Les maîtres qui dépendent d'
autres maîtres exigent leur gabarit d'origine.

[Masters]: https://learn.microsoft.com/en-us/openspecs/sharepoint_protocols/ms-vsdx/ac2cee21-ca0e-459b-85e3-35908a476f70
[Master Contents]: https://learn.microsoft.com/en-us/openspecs/sharepoint_protocols/ms-vsdx/10b28d2f-d32d-4b8c-96f5-dad13d32dd11

## Fonctions ShapeSheet évaluées à la modification, 2026-10-15 {#shapesheet-functions-evaluated-on-edit-2026-10-15}

Un redimensionnement ou un déplacement recalcule désormais les cellules dont les formules utilisent `ROUND` (les chiffres comme
décimales, arrondi à l'écart de zéro), `INT` (partie entière inférieure), `TRUNC`, `POW`, `EXP`,
`LN`, `LOG10`, `ASIN`, `ACOS`, `ATAN`, et les constantes `TRUE` et `FALSE`,
en plus de l'arithmétique, de `IF`, `AND`/`OR`/`NOT`, `MIN`/`MAX`, `ABS`,
`SQRT`, de la trigonométrie, de `BOUND`, `MODULUS`, `CEILING` et `FLOOR` qu'il gérait
auparavant. Avant cela, toute cellule concernée utilisant l'une d'elles refusait la modification
(`EDIT_UNSUPPORTED_FORMULA`). Les unités suivent l'argument (une longueur arrondie reste
une longueur ; `ASIN`/`ACOS`/`ATAN` renvoient des angles). Mise à jour 2026-10-30 : le recalcul ne
refuse plus ce qu'il ne peut pas suivre. Un `INDIRECT` calculé et `EVALCELL` sont résolus pendant l'évaluation
(protégé contre les cycles), `DEPENDSON` nomme ses dépendances, une fonction qu'il ne peut pas exécuter (`SETATREF`, fonctions de champ et
de propriété de document, `FONT`, fonctions inconnues) conserve sa valeur en cache et est signalée par le
diagnostic `FORMULA_STALE` (Visio la recalculerait, elle peut donc être périmée jusqu'à ce qu'il le fasse), et les cellules
de formes groupées, instanciées ou connectées sont lues comme des entrées quand la modification ne les atteint pas. Toujours
refusés : les formules qui ne s'analysent pas, les données `Polyline`/`NURBS`, une modification qui atteint elle-même une cellule groupée ou
héritée, les cellules que seul un maître définit, et les gardes d'admission statiques pour les modifications d'une cellule dynamique. Le sens des chiffres de `ROUND` provient de la
documentation de la fonction et n'a pas encore été vérifié par rapport à Visio.

### Les modifications simples remplacent les formules comme le fait Visio, 2026-12-19 {#plain-edits-replace-formulas-as-visio-does-2026-12-19}

Déplacer une forme ordinaire de la page, ou la redimensionner avec une poignée ou par sa taille, écrit la nouvelle épingle ou
taille à la place de la formule que contenait la cellule, y compris quand cette formule lit d'autres feuilles, appelle une
fonction que l'éditeur ne peut pas exécuter ou contient un `GUARD` à l'intérieur d'une expression plus grande, et recalcule les
cellules qui la lisent, sur les autres pages aussi. Un `GUARD` autour de toute la formule refuse toujours
la modification. Une valeur sous un `BOUND` couvrant toute la formule est maintenue dans ses limites et reste à l'intérieur de la formule,
et la modification d'une cellule `SETATREF` est écrite dans la cellule qu'elle désigne (`edit-formula-writer.ts` énumère les
formes, `edit-replaced-formulas.test.ts` les vérifie). Visio 16 (build 20625) a fait de même avec
`Shape.SetCenter` et `Shape.Resize`, et
les valeurs enregistrées concordent (`scripts/office/visio/record-visio-replaced-formulas.ps1`). Un axe
dont la position ne change pas conserve ici sa formule, comme avec `Selection.Move` dans Visio ;
`SetCenter` la supprime.

Mise à jour 2026-12-28 : `BOUND` et `SETATREF` reçoivent aussi la valeur sur les lignes, les groupes et les formes de gabarit, lors d'un
retournement, sur une extrémité de ligne, ainsi que dans les cellules de mise en forme et les paramètres de page. `SETATREF` la transmet à travers une chaîne de
cellules, à plusieurs cellules, à la page et à une cellule de valeur d'une autre forme. Un redimensionnement par poignée laisse une
épingle limitée s'arrêter à sa limite. Quand une limite retient la taille, une poignée latérale garde le côté opposé en
place et une poignée d'angle non : l'épingle va là où la taille complète la placerait, comme dans Visio
(relevé dans les huit directions, `edit-limits-native.test.ts`). Vérifié par rapport à 63 opérations supplémentaires relevées dans Visio 16
(`scripts/office/visio/record-visio-redirected-values.ps1`, `edit-redirected-values.test.ts`). Restent
refusés : une cible protégée, la position ou le format d'une autre forme comme cible, l'une ou l'autre fonction sur
une épingle locale ou sur le format d'une forme de gabarit, et un déplacement de ligne qu'une limite raccourcirait.

Un redimensionnement avec une poignée et un redimensionnement par la taille partagent un même recalcul. Les lecteurs sur les feuilles de page et
de document et les références calculées avec `INDIRECT` sont suivis, une recherche que l'éditeur ne peut pas exécuter
conserve sa valeur avec l'avis `FORMULA_STALE`, et le redimensionnement est refusé quand on ne peut pas prouver qu'une cellule de taille, d'épingle ou
d'épingle locale qui conserve sa formule reste valable (`edit-resize-paths.test.ts`). Une poignée
remplace aussi une formule d'épingle qui suit la taille, et refuse un champ de texte dont la valeur change ou un
dessin dont les valeurs enregistrées sont déjà en désaccord avec les formules qui suivent la modification.

Une épingle, une taille, une rotation ou une épingle locale avec des limites `BOUND` refuse une modification simple. Visio place la nouvelle
valeur dans le premier argument d'un `BOUND` qui constitue toute la formule et applique les limites
(`BOUND(3 in,0,FALSE,0 in,2.5 in)` donne 2.5 in), et supprime un `BOUND` situé à l'intérieur d'une expression plus grande.

Déplacer une forme de gabarit ne construit plus les cellules effectives de toutes les autres instances : une instance
dont les formules propres, de maître et de style ne lisent aucune autre feuille ne peut pas suivre la modification. Les budgets de preuve
sont inchangés. Un verrou de déplacement ou de taille qu'aucune feuille ne mentionne compte comme désactivé, la valeur par défaut de Visio.

La mise en forme du remplissage, du trait et du texte laisse passer des formules telles que `CONTAINERSHEETREF(1)!User.Style`,
`DEPENDSON(cell)` et `SETF(GetRef(cell), LISTMEMBERCOUNT())`, dont les cellules sont écrites en toutes lettres même
si la feuille est trouvée à l'exécution, sauf si elles nomment une cellule que la modification change ou la prennent à une
fonction de thème (`THEMEVAL` lit les cellules Quick Style sans les nommer). Une forme de gabarit est
refusée dans son ensemble quand une autre de ses parties hérite d'une formule qui lit une cellule mise en forme. Les
parties d'un organigramme interfonctionnel le font avec le remplissage dans les styles autres que 1 à 3, où
Visio change `User.FillForegnd` avec lui et où la valeur enregistrée serait restée telle quelle.

## Les connecteurs à angle droit contournent les formes plaçables, 2026-10-10 {#right-angle-connectors-route-around-placeable-shapes-2026-10-10}

Les connecteurs à angle droit tracés ici évitent désormais les autres formes comme le font ceux de Visio.
Relevé dans Visio 16 (`scripts/office/visio/record-visio-connector-route.ps1`) :

- Visio fait contourner par un connecteur dynamique uniquement les formes plaçables (`ObjType` 1).
  Une forme laissée à `ObjType` 0 reste sur le chemin d'un connecteur, et Visio
  fixe `ObjType` à 1 sur les deux formes quand un connecteur dynamique y est collé.
- Son détour tourne 3/16 de pouce avant la forme et passe 3/16 de pouce au-dessus d'elle.

Implémenté pour correspondre : coller un connecteur marque ses cibles comme plaçables (un
`ObjType` déjà défini, ou calculé par une formule, est laissé tel quel) ; quand un
connecteur à angle droit est tracé, recollé ou remis en page parce qu'une forme collée
a été déplacée ou redimensionnée, le tracé contourne les autres formes plaçables locales
de la page avec le même dégagement de 3/16 de pouce, et l'aperçu du glissement
montre le même tracé. Pour la scène relevée (deux formes avec une forme plaçable de trois pouces de haut
entre elles), le premier virage et la hauteur du détour sont égaux à
ceux de Visio. Un fichier enregistré ainsi s'ouvre dans Visio sans réparation, avec le tracé
et les deux enregistrements de collage intacts.

La recherche est le routeur de connecteurs orthogonaux de PowerPoint, déplacé vers
`ooxml-core/geometry` et partagé par les deux produits.

Ce n'est pas le routeur de Visio, et des différences demeurent :

- Visio choisit les côtés collés en même temps que le tracé ; ici les côtés sont la
  paire la plus proche, choisie en premier. Dans la scène relevée, Visio termine sur le haut de
  la seconde forme et ce tracé se termine sur son côté gauche.
- Seul un connecteur en cours de mise en page est routé. Déposer ou déplacer une forme
  sans rapport sur un connecteur existant ne le reroute pas (Visio le fait).
- Les instances de masque ne sont pas des obstacles, car leur taille et leur `ObjType` peuvent résider
  dans le masque. Au plus les 24 obstacles les plus proches sont pris en compte.
- Aucun espacement entre connecteurs parallèles, pas de Re-Layout. (Les sauts de ligne sont dessinés
  désormais ; voir la section qui leur est consacrée plus haut.)
- Le connecteur dynamique propre à Visio (une instance de masque) ne peut toujours pas être rerouté ni
  recollé ici. L'instance relevée conserve `PinX`, `PinY`, `LocPinX`,
  `LocPinY`, `TxtPinX`, `TxtPinY` et le contrôle TextPosition sous forme de
  formules héritées avec des caches locaux, `Width` et `Height` sous forme de formules `GUARD` dont la
  forme change avec le tracé (`GUARD(0.25 in)` pour un tronçon droit), et sa
  Geometry sous forme de remplacements partiels des lignes du masque. Écrire cette forme exige
  les lignes du masque, la règle de position du texte et davantage de cas relevés ; ce n'est pas
  fait, et de tels connecteurs sont refusés avec un message plutôt que réécrits.

- Pas de sauts de ligne, pas d'espacement entre connecteurs parallèles, pas de Re-Layout.
- Le connecteur dynamique propre à Visio est désormais de nouveau mis en page (voir la section ci-dessus).

## Formes de stencil : déplacer, redimensionner, faire pivoter et mettre en forme, 2026-10-10 {#stencil-shapes-move-resize-rotate-and-format-2026-10-10}

Les formes déposées depuis un stencil (instances de masque) constituées d'une seule forme simple
prennent désormais en charge les poignées de redimensionnement, Size & Position, Rotate et Flip, la poignée de rotation,
le glissement et le déplacement par pas, ainsi que la mise en forme du remplissage, du trait et du texte (ruban, Format Shape,
boîte de dialogue Text, Format Painter, Rotate Text). Auparavant, seul leur texte pouvait changer.

- Enregistré comme l'enregistre Visio, relevé dans Visio 16 : la taille, l'axe, l'angle
  ou la cellule de format modifiés deviennent une valeur locale sur la forme, et chaque cellule héritée
  qui découle d'une nouvelle taille ou position (axe, bloc de texte, géométrie,
  points de connexion) reçoit une valeur actualisée qui conserve la formule du masque. Pour
  les formes de diagramme de flux Process, Decision, Document et Data de Visio, les cellules dessinées
  écrites sont égales à celles de Visio ; des fichiers écrits ainsi ont été rouverts dans Visio 16, qui
  a affiché la nouvelle taille, la position, l'angle et la mise en forme avec les formules du masque
  toujours en place.
- Les formes de stencil se trouvent sur le calque de leur stencil. Cela ne les bloque plus ; un
  calque verrouillé les bloque toujours. Les formes dessinées affectées à un calque restent comme avant.
- Les formes dessinées dans un dessin qui contient aussi des formes de stencil peuvent de nouveau être déplacées
  et mises en forme : les contrôles qui protègent les valeurs enregistrées ne s'arrêtent plus devant
  les formules de menu, de complément et de conteneur que porte chaque forme de stencil Visio.

Non réalisé, chaque cas étant refusé avec un message plutôt qu'avec un résultat erroné :

- Une forme de stencil à laquelle est collé un connecteur de stencil qui n'est pas construit comme
  le connecteur dynamique de Visio ne peut être ni déplacée, ni redimensionnée, ni pivotée. Le connecteur
  dynamique lui-même suit désormais (voir la section ci-dessus).
- Les formes de stencil composées de plusieurs formes (groupes), les lignes et connecteurs de stencil,
  et les formes à l'intérieur d'une instance de groupe.
- Une formule de masque autre que l'arithmétique simple sur les propres cellules de la forme, lorsqu'une
  cellule dessinée en dépend.
- Une forme de stencil dont le masque calcule la taille à partir de son texte ne suit le texte que
  là où le texte peut être mesuré (voir la section sur les formes qui se dimensionnent
  d'après leur texte) ; sinon elle conserve sa taille enregistrée.

## Onglets du ruban comparés à Visio, onglets de compléments, 2026-10-10 {#ribbon-tabs-checked-against-visio-add-in-tabs-2026-10-10}

Les groupes et commandes de chaque onglet ont été lus dans Visio 16 par UI
Automation et comparés à ce ruban. Modifié pour correspondre :

- Home > Paragraph comporte Rotate Text. Comme relevé dans Visio, chaque utilisation ajoute 90
  degrés à `TxtAngle` et laisse intactes la taille et l'axe du bloc de texte ; elle
  exige une forme bidimensionnelle de premier niveau.
- Insert > Pages devient New Page (c'était Blank Page) ; Online Pictures a disparu,
  car Visio n'a pas un tel bouton.
- Data comporte les cinq groupes de Visio : External Data, Data Graphics (avec Position,
  Configure et Auto Space), Display Data, Show/Hide (avec Data Graphic Fields)
  et Advanced Data Linking.
- Process comporte SharePoint Workflow ; Review comporte Accessibility et Ink ; View >
  Show comporte le lanceur Ruler & Grid et l'ordre des cases à cocher de Visio.
- La barre de titre centre le nom du dessin et garde le compte à droite.

Les commandes ajoutées uniquement pour la correspondance sont désactivées et en donnent la raison dans leur infobulle :
Position, Configure, Auto Space, Data Graphic Fields, Link Data, Advanced Data
Graphics, les quatre commandes SharePoint Workflow, Check Accessibility, Ink et
le lanceur Ruler & Grid.

Toujours différent de Visio :

- Les icônes sont les icônes monochromes à trait partagées, et non les icônes colorées de Visio.
- View > Views conserve Full Screen, que Visio n'a pas.
- Un ruban étroit défile ; Visio réduit les groupes en boutons.
- La fenêtre Shapes ouvre le stencil Basic Shapes pour chaque dessin ; Visio
  ouvre les stencils enregistrés avec le dessin (Basic Flowchart Shapes pour un
  diagramme de flux).

Un hôte peut ajouter ses propres onglets après Help (`ribbonAddIns`, voir la page de l'API), comme
le fait un complément dans Visio. Aucun onglet de complément n'est livré avec le visualiseur.

## Commentaires, Shape Reports, Check Diagram et Subprocess, 2026-10-09 {#comments-shape-reports-check-diagram-and-subprocess-2026-10-09}

Les commentaires de révision sont lus depuis `visio/comments.xml` (les `AuthorList` et `CommentList` de Visio 2013 et ultérieur,
reliés depuis la partie du document) dans le modèle,
ainsi que les lignes de section `Annotation` de Visio 2010, qui sont affichées en lecture seule.
Review > New Comment, Comments Pane, les Add
Comment des menus contextuels de forme et de page et File > Info > Add Comment ouvrent le volet de commentaires partagé d'ooxml-ui.
Les commentaires de Visio sont à plat, si bien que les commentaires d'une même forme (ou de la page) se lisent comme
une seule conversation : une réponse ajoute un autre commentaire sur la même forme, Resolve positionne
l'indicateur `Done` de Visio sur tous, et Edit (ses propres commentaires, d'après le
nom de profil partagé) et Delete modifient des entrées individuelles. L'auteur est le nom du profil File >
Account (ou « Anonymous »). Le noyau crée la partie de commentaires, sa
relation et le remplacement de type de contenu quand le dessin n'en a pas ; au plus
10 000 commentaires de 16 384 caractères au maximum sont conservés. Les formes commentées et
la page affichent sur le canevas un marqueur de nombre qui ouvre la conversation. Non
pris en charge : les commentaires en fil de Visio pour le web, les @mentions, le positionnement des commentaires
sur la page, et la réouverture dans Visio natif des commentaires écrits par le noyau (pas
encore vérifiée dans Visio).

Review > Shape Reports liste les formes de la page courante ou de chaque
page de premier plan (page, ID, nom, type, ID du masque, taille, axe, texte et valeurs
visibles de Shape Data ; membres de groupe après leur groupe) avec Export CSV (un
téléchargement local, texte ressemblant à une formule neutralisé) et Copy (texte séparé par des tabulations). Les
définitions de rapport de Visio (`.vrd`), la sortie Excel/XML, les filtres et le regroupement ne sont pas
pris en charge.

Process > Check Diagram exécute les règles génériques propres à ce visualiseur : connecteurs collés
à une seule extrémité, formes nommées comme des connecteurs collées à aucune extrémité, connecteurs
collés à la même forme aux deux extrémités, formes entièrement hors de la page, formes
empilées exactement sur une autre forme, et formes sans texte qui ne dessinent rien,
regroupées en jeux de règles Connectivity, Placement et Content que Rules to Check
active et désactive. La fenêtre Issues les liste ; en choisir une sélectionne la forme.
Les jeux de règles propres au dessin (`visio/validation.xml`) s'exécutent ensuite : RuleFilter et
RuleTest sont évalués, et une règle qui ne peut pas être calculée est signalée comme non vérifiée,
jamais comme respectée. La lecture des expressions et leur exécution sur chaque forme partagent une même limite de travail. Si la vérification elle-même échoue, chaque règle est listée comme non vérifiée, avec la raison. Dans un dessin modifiable, les problèmes trouvés et ce que l'on ignore avec
Ignore This Issue ou Ignore Rule sont enregistrés comme le fait Visio. Les problèmes des règles génériques, et tout problème d'un dessin en lecture seule, sont ignorés pour la session seulement.
La suppression d'une forme ou d'une page, par n'importe quelle commande ou par un collaborateur, retire ses problèmes enregistrés dans la même étape, et l'annulation les rétablit ; une nouvelle forme qui reprend l'identifiant libéré démarre sans eux (`visio/edit-validation-prune.test.ts`, `visio/collab/issue-targets.test.ts`). Dans une salle partagée, l'annulation ne les rétablit pas toujours : lorsqu'une personne supprime une forme signalée, qu'une autre supprime une autre forme signalée, puis que la première annule, la forme revient sans son problème ni son indicateur Ignoré. La fusion de deux copies enregistrées qui ont chacune supprimé une forme signalée différente signale un conflit ; elle ne combine pas leurs problèmes.
Import Rules From copie les jeux
de règles d'un autre dessin. Le jeu Flowchart intégré à Visio n'est pas proposé, et les règles BPMN,
que Visio vérifie par du code, sont signalées comme non vérifiées.

Process > Create New insère une page après la page courante et lie la
forme sélectionnée à celle-ci par un lien hypertexte de page ; Create from Selection déplace les
formes de premier niveau sélectionnées vers une nouvelle page (mêmes positions) et les remplace par
un rectangle étiqueté et lié avec le nom de la page ; Link to Existing lie la
forme sélectionnée à une autre page. Chacune est une transaction et une étape d'annulation.
Create from Selection n'admet que les formes qu'admet le presse-papiers de formes (non collées,
sans calque, feuilles locales sans références extérieures) et refuse les formes avec des champs de texte
ou des formules lisant le numéro, le nombre ou le nom de la page. Le masque de forme de sous-processus de Visio
et sa synchronisation automatique du nom de page ne sont pas reproduits.

## Disposition, calques, sélection, repères et sortie, 2026-10-09 {#layout-layers-selection-guides-and-output-2026-10-09}

- **Design > Re-Layout Page** (galerie : Flowchart top to bottom, Flowchart left to
  right, Hierarchy, Compact Tree, Circular) et le lanceur du groupe **Layout**
  (style, espacement, page courante ou sélection). Le graphe de connecteurs provient des
  lignes Connect de la page (début à fin du connecteur) ; la disposition est un petit placement
  en couches (de type Sugiyama : rupture des cycles, couches par plus long chemin ou en largeur d'abord, ordonnancement
  par barycentre), un arbre indenté ou un cercle par composante connexe, les formes non connectées étant placées dans une grille après elles (`geometry/graph-layout.ts` partagé). Elle est
  appliquée comme un lot de modifications `move-shape` (une étape d'annulation) ; les connecteurs avec le
  collage dynamique propre au visualiseur suivent par le recalcul du collage du noyau. Ce n'est pas le
  moteur de disposition de Visio : pas de styles de routage de connecteurs, pas de redimensionnement de page, pas de prise en compte des conteneurs ou
  des couloirs ; le collage, les masques, les formes verrouillées et protégées enregistrés par Visio sont
  laissés en place (comptés dans le message d'état) ou refusés par l'admission du noyau.
- **Home > Arrange > Position > Auto Align & Space** regroupe les centres des formes en
  lignes et colonnes, aligne chaque groupe sur une ligne centrale commune et espace les lignes et
  les colonnes uniformément (au moins 0,25 in). Il ne suit pas le flux des connecteurs comme le fait la commande
  de Visio.
- **Home > Editing > Layers > Assign to Layer...** écrit `LayerMember` sur les
  formes de premier niveau et peut ajouter de nouveaux calques à la section Layer de la page dans la même
  transaction (`assign-layers`). Les appartenances mixtes restent par forme. Les groupes, les calques
  verrouillés, l'appartenance pilotée par formule et les formules lisant `LayerMember` sont refusés.
  Les formes sur des calques déverrouillés peuvent être déplacées, groupées et dissociées ; la mise en forme, le redimensionnement,
  la duplication et l'ordre des formes en calque dessinées ici sont toujours refusés.
- **Home > Editing > Select > Select by Type...** sélectionne par type de forme (formes,
  groupes, connecteurs et lignes, formes de texte seul, images et objets), par calque
  ou par ID de masque (les noms de masque ne sont pas modélisés ; un nom d'instance étiquette chacun).
- **Home > Paste Special...** : formes Visio (le presse-papiers de formes propre au visualiseur),
  texte non mis en forme (une nouvelle zone de texte) et image (PNG, JPEG ou GIF par la modification
  d'insertion d'image). Exige l'autorisation de lecture du presse-papiers du navigateur ;
  Picture exige `navigator.clipboard.read`. Aucun autre format.
- **View > Guides** : les repères de page (formes `Type="Guide"`) sont dessinés quand ils sont affichés ;
  faites glisser depuis la règle du haut ou de gauche pour en ajouter un, faites-en glisser un pour le déplacer, cliquez et
  appuyez sur Suppr pour le retirer (`create-guide`, `move-guide`, `delete-guide`). Le déplacement des
  formes s'aimante aux repères affichés. Les repères auxquels des formes sont collées sont refusés ;
  les formes ne sont pas collées aux repères ; les repères ne sont ni imprimés ni exportés.
- **View > Dynamic Grid** aimante les formes en mouvement aux bords et centres des autres formes
  avec des indications d'alignement. Ce ne sont pas les indications d'espacement de Visio ni l'aimantation relative à la grille.
- **View > Task Panes > Drawing Explorer** : un arbre en boîte de dialogue des pages, calques, formes
  (avec les membres de groupe) et masques utilisés ; activer un élément navigue ou sélectionne.
  Ce n'est pas un volet ancrable et il ne liste ni les styles, ni les polices, ni les données externes.
- **File > Export > Create PDF/XPS Document** : une page image par page de premier plan
  à la taille de page du dessin (JPEG 150 ppp, plafonné à 4096 px), écrite par
  l'écrivain de pages PDF partagé d'`ooxml-ui`. Le texte n'est pas sélectionnable et rien n'est
  vectoriel ; XPS n'est pas proposé. **Change File Type** ne propose que VSDX, SVG, PDF et PNG.
- **Help** (F1) et **Show Training** ouvrent le guide du visualiseur
  (christophervr.github.io/ooxml/visio/) dans un nouvel onglet avec `noopener` ; il n'y a pas de
  contenu d'aide ou de formation intégré.
- New Window, Arrange All, Cascade et Switch Windows restent désactivés : le visualiseur
  affiche une seule fenêtre de dessin.

## Mode Présentation, 2026-10-09 {#presentation-mode-2026-10-09}

Le mode Présentation (F5, la commande de l'onglet View et le bouton de la barre d'état) affiche la
page de premier plan courante ajustée à l'écran sur un fond sombre, en lecture seule, avec
les pages d'arrière-plan composées dessous comme dans la fenêtre de dessin et la visibilité
des calques du visualiseur appliquée. Droite, Bas, Page suivante, Espace, Entrée et un clic font avancer ;
Gauche, Haut, Page précédente et Retour arrière font reculer ; Début et Fin sautent aux extrémités ;
un numéro de page saisi suivi d'Entrée saute à cette page de premier plan ; Échap quitte. Un
petit indicateur de page avec les boutons précédent, suivant et quitter se trouve dans un coin. Le
diaporama affiche sa propre copie de chaque page, si bien que la page, le zoom et la
sélection de la fenêtre de dessin sont inchangés à la sortie. Il utilise l'API Fullscreen quand le navigateur
l'autorise et couvre sinon l'élément du visualiseur lui-même (dans la suite Office,
c'est la zone de l'éditeur, pas toute la fenêtre). Full Screen a quitté F5 et
reste dans l'onglet View. Non pris en charge : les gestes de balayage tactile de Visio, la navigation
par lien hypertexte et les info-bulles de données de forme pendant la présentation, un stylet ou pointeur
laser, et la présentation sur un second moniteur.

## Thèmes, variantes et autres effets de forme, 2026-10-09 {#themes-variants-and-more-shape-effects-2026-10-09}

Design > Themes est une `office-ui-gallery` partagée avec No Theme et six thèmes intégrés
définis comme données dans le noyau (`theme-builtins.ts`) : Office, dont les accents sont
les couleurs de repli d'Office que Quick Styles utilisait déjà, et cinq thèmes originaux
de ce projet. Ce n'est pas le jeu de thèmes de Microsoft. En appliquer un envoie une
modification `set-page-theme` (sa propre transaction) : le noyau écrit le thème comme une partie DrawingML
`a:theme` par l'écrivain `drawingml` partagé, avec les extensions de thème
Visio 2012 (ID de schéma, couleur d'arrière-plan, quatre schémas de couleurs de variante, schéma de format
de connecteur, styles de police, schémas de style de variante), ajoute sa relation de document
et son type de contenu la première fois, et définit les ThemeIndex, ColorSchemeIndex, EffectSchemeIndex, ConnectorSchemeIndex, FontSchemeIndex,
VariationColorIndex et VariationStyleIndex de la page. Les ID de schéma (1000-1005) et
les URI d'extension sont propres à ce projet ; Microsoft Visio n'a pas rouvert ces
parties, si bien que leur reconnaissance par Visio n'est pas vérifiée. Les formes dont la peinture est
`THEMEVAL()` changent de couleur via les sélecteurs de page quand le dessin est relu ;
les formes locales à style rapide appliqué quand le dessin n'avait pas de thème (y compris les masques
Basic Shapes déposés) portent les couleurs de repli exactes en `RGB()`, qui sont
transformées en `THEMEVAL()` pour suivre le thème. Les masques déposés utilisent désormais
la couleur de variante 1 (couleur de Quick Style 100), si bien que Design > Variants les recolore.
Les formes avec d'autres couleurs, les instances de masque et les formes LockFormat ou LockThemeColors
sont laissées telles quelles. No Theme remet ces cellules de page à 0 et ramène ces formes
à leurs couleurs de repli (ou, quand le document a une racine No Style vérifiée,
laisse s'appliquer les formats racine de Visio) ; la partie de thème reste dans le
paquet. Design > Variants montre les quatre variantes du thème de la page et modifie
VariationColorIndex et VariationStyleIndex. Variants > More liste Colors, Fonts,
Effects, Connectors et Embellishment désactivés avec leurs raisons : les polices de thème sont
écrites mais le texte ne les suit pas, les styles d'effet de thème ne sont pas rendus et les
jeux de couleurs personnalisés ne sont pas écrits. Les thèmes s'appliquent à la page courante uniquement.

Home > Effects > Glow (No Glow, 5/8/11/18 pt dans les Accent 1-6 du thème de la page à
60 % de transparence, Glow Options), Soft Edges (aucun, 1 à 50 pt) et Reflection
(serré, moitié et pleine, contigu ou décalé de 4 ou 8 pt) écrivent GlowColor,
GlowColorTrans, GlowSize, SoftEdgesSize, ReflectionTrans, ReflectionSize,
ReflectionDist et ReflectionBlur par la modification `format-shape`, avec la même
admission que les ombres. L'analyseur les modélise et le moteur de rendu SVG les dessine
avec des filtres : la lueur comme une copie élargie et floutée dans la couleur de lueur sous la
forme, les bords adoucis comme la géométrie masquée par son alpha érodé et flouté, et
le reflet comme tout ce que dessine la forme, reflété sous ses contours et estompé par un
masque en dégradé. Bevel et 3-D Rotation restent désactivés : ils exigent un moteur de rendu 3D.

Depuis le 2026-12-27, la lueur d'un groupe fait une seule fois le tour de tout ce que ses membres
dessinent, et les reflets incluent le texte, les pointes de flèche et les membres et tombent toujours
vers le bas de la page. Les deux ont été comparés à des exports PNG de Visio 16
(`record-visio-group-effects.ps1`, `group-effects-native.md`). Un groupe avec une
ombre de sa propre géométrie projette l'ombre de tout ce qu'il dessine dès qu'il possède l'un de ces effets.
L'ombre d'un groupe contient les reflets de ses membres, les bords adoucis adoucissent aussi
l'ombre, et la lueur d'un groupe tourné en 3D est tournée avec lui, élargie de 0.37
de sa taille et non de 0.45.

La lueur d'un groupe est dessinée comme une seule silhouette de ses membres avec des traits plus larges,
dont le temps de calcul ne croît pas avec la taille de la lueur, et un seul flou. Le texte et les
images qu'elle contient, ainsi que l'intégralité d'un reflet, répètent le dessin par référence. Ce que les
lueurs, reflets et ombres adoucies d'une page peuvent coûter est limité par la surface qu'ils
peignent, pondérée par leur flou : 20 000 pouces carrés, et 20 000 nœuds répétés
(`effect-budget.ts`). Les lueurs et reflets qui l'utilisent entièrement sont peints en une
seconde environ dans Chromium sans carte graphique, et en deux environ à 400 %. Les ombres à bords
adoucis sont plus lentes : une page pleine de grandes ombres prend deux à trois secondes. Les bords adoucis des
formes elles-mêmes ne sont pas limités, si bien que quatre-vingts d'entre eux de huit pouces de côté prennent une douzaine de
secondes. Ce qui ne tient pas est omis, ou dessiné net pour l'ombre de bords adoucis, avec un
avis, et les ombres adoucies en prennent au plus la moitié : vingt lueurs de 180 pt autour de groupes de neuf
pouces ne tiennent pas, trois cents petits groupes avec une lueur, une ombre et un reflet tiennent.
Le filtre d'un groupe compte en fractions de pouce (`applyFilter` dans `render-effects.ts`),
parce que WebKit arrondit à l'unité inférieure ce qu'un tel filtre prend en compte.

Depuis le 2026-12-27, la lueur et les bords adoucis sont ajustés sur des exports PNG de Visio 16 à 300 et
600 pixels par pouce (`record-visio-glow.ps1`). La lueur est le contour de la forme et de ses pointes de
flèche, élargi de 0.45 de GlowSize avec des coins arrondis et flouté avec un écart-type d'un sixième de
cette valeur ; GlowColorTrans la met à l'échelle uniformément. Les bords adoucis rétrécissent la forme de
0.86 de SoftEdgesSize et floutent avec un écart-type d'un tiers de cette valeur, sur tous les contours de
la forme ensemble. Aucun des deux ne dépend de la résolution d'export ni de l'échelle du dessin. Visio
arrondit à des pixels entiers, donc les tailles de quelques points s'en écartent d'un pixel au plus.

Les commandes Options du menu Effects ouvrent la boîte de dialogue Format Shape (`office-ui-dialog`
partagée) avec les sections Fill (couleur, transparence), Line (couleur, largeur, type de
tiret, transparence) et Effects (préréglage d'ombre, lueur, bords adoucis, reflet) ;
seuls les champs modifiés sont envoyés, sous la forme d'une modification `format-shape` annulable par
forme sélectionnée. Les pointes de flèche, les dégradés, le biseau et la rotation 3D n'y figurent pas.
(Depuis le 2026-10-10, le lanceur Shape Styles ouvre le volet de tâches Format Shape.)

Preuves : tests du noyau (partie de thème écrite et relue par les lecteurs de Visio et les lecteurs
partagés, relation et type de contenu une seule fois, sélecteurs de page, recoloration et
variantes par `parseVsdx`, No Theme, rejets ; cellules d'effet, aller-retour,
validation de scène, rejets) et tests de l'interface (galeries Themes et Variants,
préréglages d'effet avec état coché et sortie SVG, boîte de dialogue Format Shape, annulation).

## Quick Styles et ombres extérieures, 2026-10-09 {#quick-styles-and-outer-shadows-2026-10-09}

Home > Shape Styles > Quick Styles est l'`office-ui-gallery` partagée avec la grille de styles
de thème de Visio : sept couleurs (Dark 1 et Accents 1-6) par six matrices de style
(de Subtle à Intense). Un choix envoie une modification `format-shape` avec `quickStyle` ; le noyau
écrit les cellules de couleur QuickStyle Fill/Line/Font/Shadow, les matrices Fill/Line/Effects/Font
et QuickStyleVariation 0, et réinitialise le motif et la transparence du remplissage et du trait
et chaque couleur de caractère pour que le style apparaisse, comme le fait Visio quand
il applique un style. Quand le contexte de thème de la forme se résout (le résolveur propre à l'analyseur, exécuté avant l'écriture), les couleurs de remplissage, de trait et de caractère deviennent
`THEMEVAL()` avec un cache `Themed` et sont rendues d'après le thème du document. Sans
thème (nouveaux dessins, par exemple), elles reçoivent des couleurs fixes issues d'une approximation des
styles de thème Office (`visioFallbackQuickStyle`), écrites en `RGB()` ; ce ne sont pas
les couleurs que Visio choisirait lui-même pour un dessin sans thème. Les vignettes de la galerie
prévisualisent toujours les couleurs de repli. Aucune vignette n'indique quel style est appliqué.

Effects > Shadow propose No Shadow et neuf préréglages d'ombre extérieure décalée. Le noyau écrit
ShdwPattern, ShdwForegnd (noir), ShdwForegndTrans 60 %, ShapeShdwType 1,
ShapeShdwOffsetX/Y (3 pt) et ShapeShdwBlur (4 pt, 8 pt pour Center) sur la forme.
L'analyseur modélise une ombre enregistrée (couleur, opacité, décalage de page, flou, échelle, inclinaison, intérieure)
et le moteur de rendu SVG la dessine comme une copie floutée transformée par la rotation et les
retournements de la forme. Depuis le 2026-12-28, les ombres mises à l'échelle, obliques et intérieures, les ombres de texte sans remplissage,
d'images et de pointes de flèche, la largeur d'un flou et ce que projette un groupe suivent Visio 16, sur la page, en SVG et en
PDF (`shadow-kinds-native.test.ts`). Depuis le 2026-12-27, chaque cellule
d'ombre liée au thème est lue séparément dans le thème, `ShapeShdwShow` est respecté pour les groupes et
leurs membres, et un remplissage transparent ou translucide ne projette pas plus d'ombre qu'il ne couvre
(`fills-shadows-native.test.ts`, relevé dans Visio 16). Les autres cellules thématiques de remplissage, de
trait, de texte et d'effet sont aussi lues une par une (`theme-paint-native.test.ts`). Bevel et 3-D Rotation restent désactivés
avec leurs raisons (Glow, Soft Edges et Reflection : voir plus haut).

Les deux modifications utilisent l'admission existante : uniquement des formes locales, sans calque, non groupées, non masque,
LockFormat et les cellules protégées refusent de façon atomique, et un cache de formule de thème numérique qui deviendrait périmé est refusé avec
`EDIT_UNSUPPORTED_FORMAT_DEPENDENCY` (les caches `Themed` sont exemptés parce que les lecteurs
les résolvent à partir des sélecteurs courants). Annuler/rétablir utilise l'historique de la source.
Preuves : tests du noyau (cellules écrites, aller-retour parseVsdx, couleurs résolues par le thème et
de repli, modèle d'ombre et validation de scène, rejets), tests de l'interface
(routage de la galerie et de l'ombre, activation, préréglage coché, ombre SVG) et une
exécution de la suite de production dans Chromium mettant en style trois Basic Shapes déposées. La réouverture
dans Visio natif et la comparaison de pixels des styles et des ombres n'ont pas été faites.

## Insérer des images, des liens et des ScreenTips, 2026-10-09 {#insert-pictures-links-and-screentips-2026-10-09}

Insert > Pictures et les dépôts de fichiers sur le canevas intègrent des PNG, JPEG, GIF, BMP,
TIFF, SVG statiques et EMF classiques bornés validés, sous forme de formes `Type="Foreign"`. Chacune
a des cellules `ImgWidth`/`ImgHeight`, une partie `visio/media` et une relation
d'image interne. Les images sont centrées à leur taille naturelle à 96 DPI, un EMF à la
taille de son cadre en millimètres, réduites
pour tenir dans 80 % de la page. La sélection, le déplacement, le redimensionnement et la suppression utilisent les
modifications existantes. La suppression laisse le média et la relation dans le paquet.

Les limites d'image sont 8 MiB, 16 mégapixels et 16384 pixels par côté, avec des
limites plus strictes pour SVG et EMF. BMP prend en charge les lignes non compressées et à champs de bits.
TIFF prend en charge une seule image en bandes avec des échantillons pris en charge et des données non compressées,
LZW ou PackBits. Le visualiseur décode le TIFF en PNG pour l'affichage et conserve
le média TIFF à l'enregistrement. SVG accepte un graphisme UTF-8 statique et des références de dégradé
internes. Il rejette les scripts, les feuilles de style, les références externes et les
éléments non pris en charge. Le PNG animé reste non pris en charge.

Une sonde d'automatisation de Visio 16.0 a importé un SVG simple sous forme de formes groupées. Les fichiers VSDX
créés ici se sont rouverts et rendus dans cette version de Visio pour les échantillons BMP,
TIFF LZW et EMF classique testés. Le média SVG s'est rendu dans ce visualiseur et
est apparu vide dans Visio de bureau. Une relation d'image SVG vers PNG est aussi apparue
vide dans Visio de bureau. Microsoft documente cette relation pour les dessins web.
[Images de repli MS-VSDX](https://learn.microsoft.com/en-us/openspecs/sharepoint_protocols/ms-vsdx/df1d23b8-6a30-4991-bfeb-062f265ab5a1)

Insert > Link (Ctrl+K, aussi le menu contextuel de forme) ajoute, modifie ou supprime une
ligne locale de la section Hyperlink (Address, SubAddress comme nom de page, Description).
Ctrl+clic suit le lien par défaut ou le premier lien visible : les adresses http, https et
mailto sûres s'ouvrent dans un nouvel onglet avec `noopener`, et les cibles de page changent de
page ; l'application elle-même n'est jamais redirigée. Insert > ScreenTip définit ou efface la
cellule Comment de la forme, affichée comme l'info-bulle SVG et dans la fenêtre Shape Data.
Les deux refusent les instances de masque (sections héritées), les cellules pilotées par formule et les
dessins dont les formules lisent des cellules `Comment` ou `Hyperlink`. Les ScreenTips et
les champs de lien sont sur une seule ligne (4096 caractères au plus) parce que l'écrivain XML
ne peut pas conserver les sauts de ligne dans les attributs. Insertion > Objet incorpore des
fichiers locaux DOCX, XLSX ou PPTX sans macros de 16 Mio maximum sous forme d’icônes.
L’import DWG/DXF reste désactivé. Insert >
Chart est disponible (voir la section suivante).

## Insert > Chart, 2026-10-17 {#insert--chart-2026-10-17}

Insert > Chart ouvre l'`office-ui-chart-picker` partagé (le même corps que Insert Chart d'Excel :
galerie de types, regroupement, titre, grille de données et aperçu en direct) et intègre
le résultat sous forme d'objet : un classeur Excel contenant les données du graphique plus un aperçu
EMF, de sorte que le graphique puisse ensuite être modifié comme données. Le canevas dessine le graphique
à partir de son propre classeur, si bien qu'il reste net et suit le redimensionnement, et un double-clic
ouvre Edit Chart avec son type, son titre et ses données. L'enregistrement redessine le graphique à partir de
ces données ; la mise en forme faite dans le classeur intégré avec Excel n'est pas conservée. La réouverture
d'un graphique exporté dans Visio n'est pas consignée dans le registre de vérification. Preuves :
`viewer-insert-chart.ts`, `render-embedded-chart.ts` et leurs tests.

## Edit Data et Format Chart de l'objet graphique, 2026-10-23 {#chart-object-edit-data-and-format-chart-2026-10-23}

Le menu contextuel d'un objet graphique ajoute Edit Data et Format Chart (affichés uniquement pour un
objet graphique). Les deux lisent la partie graphique du classeur intégré comme un modèle de graphique
neutre : Edit Data est l'`office-ui-chart-data-sheet` partagé (noms, catégories et
valeurs ; ajout et suppression de séries et de catégories ; collage), Format Chart le
`office-ui-chart-format-pane` partagé (remplissage et contour de la zone de graphique, de la zone de traçage,
du titre, de la légende, des axes, des quadrillages et des séries, options de série et d'axe, options de légende et
d'étiquettes de données), avec un aperçu en direct. OK réécrit la partie graphique par les
opérations de modification de graphique partagées, réécrit le bloc de données en A1 de la feuille du graphique
quand les données ont changé (les références de série le suivent ; les modifications de mise en forme seule
laissent les cellules intactes), et remplace le classeur et l'aperçu EMF de l'objet en une seule
modification annulable. Contrairement à Edit Chart par double-clic, la mise en forme déjà présente dans la partie est
conservée. Mis à jour le 2026-10-26 : les effets pris en charge, la 3D de forme, le texte, les remplissages en motif, les marqueurs,
les courbes de tendance et barres d'erreur et les titres d'axe utilisent désormais des contrôles partagés. L'allocation de médias d'image et
les cas de graphique combiné ou de source non pris en charge restent limités. Un graphique dont les données se trouvaient ailleurs dans son
classeur voit tout de même ces données remplacées par le bloc standard pour ce flux de travail. Preuves : `viewer-chart-editor.ts` et son test,
`core/xlsx/embedded-chart-space.ts` et son test, `e2e/visio/chart-object.spec.ts`.

La validation native du 2026-10-26 a rouvert et réenregistré un classeur de graphique intégré éligible dans
Visio 16, en conservant un titre modifié et la correspondance de couleurs reportée. Le flux de travail avancé de Format Chart dans le navigateur
vérifie aussi la persistance des courbes de tendance et des barres d'erreur. Ces contrôles n'établissent ni l'activation
OLE ni la fidélité en pixels de l'aperçu natif. Les parties au contenu non préservable sont en lecture seule, avec
une raison localisée. Les primitives de diagramme partagées n'ajoutent pas de prise en charge native de SmartArt Visio.

## Boîte de dialogue Text, Text Block, Symbol, Field et vérification, 2026-10-09 {#text-dialog-text-block-symbol-field-and-proofing-2026-10-09}

Les lanceurs de boîte de dialogue Home > Font et Paragraph ouvrent une boîte de dialogue Text (`office-ui-dialog`
partagée) avec les onglets Font (police, style, taille, couleur, transparence, casse,
exposant/indice, soulignement, barré, langue), Character (espacement des
lettres), Paragraph (alignement, retraits, espacement avant/après, interligne en
multiple ou en points exacts), Text Block (alignement vertical, marges, couleur de fond
du texte et transparence) et Bullets (les sept styles intégrés de Visio
ou un caractère personnalisé). Seuls les champs modifiés sont écrits, sous la forme d'une modification
`format-text` annulable sur l'ensemble du texte de chaque forme sélectionnée. L'onglet Tabs est
informatif : les taquets de tabulation ne sont pas écrits parce que la disposition de la section Tabs n'est pas
vérifiée par rapport à un fichier créé par Visio (le moteur de rendu met bien en page les taquets qu'il lit). L'échelle
et les décalages de position des caractères, le double soulignement/barré, la modification par exécution
dans la boîte de dialogue, le surlignement supérieur et la police des puces sont dessinés mais non proposés. Le moteur de rendu dessine désormais l'espacement
des lettres, les capitales/initiales/petites capitales et l'exposant/indice (0.65 de la taille, relevé de
0.477 ou abaissé de 0.14 de celle-ci, comme Visio 16 dessine Arial et Segoe UI). Un arrière-plan de texte
est un seul rectangle derrière toutes les lignes.
Le texte vertical (`TextDirection`) est dessiné et modifié sur place depuis le 2026-12-29, comme relevé dans Visio 16
(`vertical-text-native.md`) ; aucune commande ne le définit pour l'instant.

Home > Tools > Text Block (Ctrl+Maj+4) encadre le bloc de texte de la forme sélectionnée
avec un corps déplaçable, huit poignées de redimensionnement et une poignée de rotation (degrés entiers).
Au relâchement, il écrit TxtPinX/TxtPinY/TxtWidth/TxtHeight sous forme de formules `Width*k`/`Height*k`,
TxtLocPin comme la moitié du bloc et TxtAngle, si bien que le bloc suit les
redimensionnements ultérieurs. Il s'applique uniquement aux formes 2D locales de premier niveau (ni lignes, ni groupes,
ni masques, ni formes en calque). Échap désactive l'outil.

Insert > Symbol ouvre l'`office-ui-symbol-picker` partagé (symboles courants plus
un champ de code de caractère). Quand l'éditeur de texte de la forme détient le point d'insertion, il insère
au point d'insertion comme un brouillon non appliqué ; sinon il ajoute au texte de la forme sélectionnée
par une modification de plage (un texte vide est remplacé) ; l'ajout directement
après un champ final est refusé, parce qu'une modification de plage doit remplacer au moins
un caractère en dehors d'un champ. Insert > Field insère
un `<fld>` et une ligne Field pour Date/Time (actuelle, création, dernier enregistrement, dernière modification,
impression), Document Info (titre, auteur, objet, responsable, société, catégorie,
mots-clés, description), Page Info (nom, numéro, nombre), Geometry (Width,
Height, Angle) ou une formule numérique personnalisée sur les propres cellules de la forme, avec un
sous-ensemble pris en charge de format-picture. Les champs de page, de document et de date sont évalués
à l'ouverture du dessin ; les champs de géométrie suivent le recalcul du redimensionnement. Les champs
sont atomiques dans l'éditeur de texte : les modifications autour d'eux sont enregistrées comme des modifications de plage et
les modifications qui touchent un champ sont refusées avec une raison. La réouverture dans Visio natif de
ces lignes Field (Type, Format pictures, cellules de catégorie d'interface manquantes) n'est pas
vérifiée.

Review > Spelling (F7) sélectionne la première forme de texte de la page (ou celle sélectionnée) et
ouvre l'éditeur de texte de la forme avec la vérification orthographique native du navigateur
(`spellcheck`) ; aucun dictionnaire n'est intégré et les autres formes ne sont pas parcourues
automatiquement. Review > Language marque le texte des formes sélectionnées avec une
langue de vérification (Char.LangID). Review > Thesaurus propose des synonymes lorsque l'application
hôte fournit `customization.proofing.thesaurus` ; sinon la commande reste désactivée, car aucun
dictionnaire de synonymes n'est intégré.

## Remplacement de texte riche et noyau de taille de page fixe, 2026-10-09 {#rich-text-replacement-and-fixed-page-size-core-2026-10-09}

Les remplacements de plage de la source préservent désormais la mise en forme de caractères prise en charge au sein
des paragraphes. Le planificateur délimité existant émet ces commandes, tandis que les sauts
de paragraphe conservent l'écrivain de texte brut. Vingt-quatre sorties natives riches et 18 sorties
simples correspondent et se rouvrent dans Visio 16. Les champs, la suppression de paragraphe riche, les changements de saut
de paragraphe et les limites de marqueurs en conflit continuent de refuser de façon atomique.

La commande de taille de page sélectionne des dimensions de dessin fixes/personnalisées sans déplacer
les formes ni modifier le papier de l'imprimante. Les preuves de comparaison et de réouverture natives couvrent
28 sorties à travers des dimensions fixes, des modes de taille et un document créé par le noyau.
Les dépendances de formule de taille de page affectées ou inconnues sont refusées.

## Mise en page, arrière-plans et sauts de page, 2026-10-09 {#page-setup-backgrounds-and-page-breaks-2026-10-09}

Design > Page Setup fonctionne par des modifications de page du noyau, chacune étant une étape annulable :
Orientation permute la page et écrit PrintPageOrientation ; Size propose Letter,
Tabloid, Legal, Statement, Executive, A3, A4, A5, B4, B5, ANSI C-E et ARCH C-D
dans l'orientation de la page, Fit to Drawing (page redimensionnée à l'étendue des formes de premier niveau
et formes déplaçables décalées dessus en une seule transaction ; les
connecteurs collés suivent ; toute autre forme qui ne peut pas être déplacée refuse l'ajustement) et
More Page Sizes. Auto Size bascule DrawingResizeType (1 activé, 2 désactivé) ; tant qu'il est
activé, une création, un déplacement, un redimensionnement, un collage ou une duplication qui laisse des formes au-delà du
bord droit ou haut agrandit la page par carreaux d'impression entiers (le papier enregistré moins ses
marges au zoom d'impression, sinon la taille de la page). Visio agrandit aussi la page vers la gauche
et vers le bas en déplaçant l'origine de la page ; cela n'est pas fait, et un agrandissement que le noyau
ne peut pas prouver est ignoré avec un diagnostic, tandis que la modification de forme est conservée.

La boîte de dialogue Page Setup (lanceur du groupe, et File > Print > Page Setup) modifie le
papier de l'imprimante (PaperKind) et son orientation, la taille de page (personnalisée, standard,
identique au papier de l'imprimante ou ajustée au contenu du dessin), l'échelle du dessin (PageScale
et DrawingScale en in, ft, mm, cm ou m ; la page physique est conservée et les formes gardent
leurs unités de dessin, si bien que les formules dépendantes telles que ThePage!DrawingScale sont
refusées) et les propriétés de page (nom, type premier plan/arrière-plan avec l'ordre
des onglets de Visio, et l'arrière-plan BackPage). Les marges, le zoom d'impression, l'imprimante et
les listes d'échelles architecturales/techniques prédéfinies ne sont pas modifiés. La table
des papiers ne connaît que les codes DMPAPER courants.

Backgrounds et Borders & Titles sont de petits modèles propres à ce visualiseur (arrière-plans Solid,
Band et Verticals ; bordures Simple, Banner et Underline), et non des masques de stencil de
Visio. Comme Visio, ils créent une page d'arrière-plan nommée
VBackground-n, l'affectent par BackPage et y dessinent de simples rectangles locaux ;
Background Color recolore l'arrière-plan appliqué. Le titre est un texte simple modifiable
initialisé avec le nom de la page : ce n'est pas un champ PAGENAME et il ne
suit pas les renommages ultérieurs. Les formes utilisent des tailles explicites, si bien qu'elles ne se réajustent pas quand
la page est redimensionnée plus tard (appliquez de nouveau le modèle). Une page qui utilise sa propre
page d'arrière-plan autre que VBackground est refusée. No Background et No Border retirent
ces formes ; la page VBackground est supprimée une fois vide et qu'aucune autre page
ne l'utilise.

View > Page Breaks dessine des lignes en tirets là où les feuilles imprimées découpent la page, en pavant
depuis le coin supérieur gauche d'après le papier enregistré, l'orientation, les marges et le zoom
d'impression. Sans PaperKind enregistré, Letter est supposé (l'infobulle de la case à cocher
l'indique). L'origine réelle des carreaux, le centrage et le chevauchement de Visio ne sont pas reproduits, et
rien de tout cela n'a encore été rouvert dans Visio.

## Remplacement délimité et sortie SVG à épaisseur nulle, 2026-10-09 {#scoped-replacement-and-zero-weight-svg-output-2026-10-09}

Les contrôles partagés Find/Replace prennent en charge les occurrences littérales sensibles à la casse,
les portées sélection/page courante/toutes les pages, le remplacement courant et Replace
All atomique. Les jetons de portée survivent à la navigation dans les résultats détenue tout en rejetant une source
périmée ou une intention manuelle. Les six bindings natifs exposent les mêmes opérations de contrôleur
et les mêmes rappels réactifs de document/sélection. Un texte correspondant non pris en charge refuse
tout le lot de la source. La sortie de remplacement du noyau correspond à 18 cas natifs de plage Characters
et se rouvre dans Visio 16 ; le parcours de la boîte de dialogue native, le remplacement de texte riche,
le pliage de casse et la correspondance de mots entiers restent ouverts. Les contrôles de l'interface partagée et l'exécution complète
du navigateur de 861 cas ont réussi (146 actifs, 715 captures natives facultatives ignorées).
Les handles natifs installés exercent les mêmes plans de remplacement et les mêmes hooks réactifs.
Une condition de concurrence supplémentaire reproduite sur la propriété de l'annulation est corrigée et couverte par
41 contrôles ciblés de contrôleur/adaptateur. Les builds de production, les six flux de travail de remplacement
dans le navigateur et le consommateur installé final de neuf archives tar ont de nouveau réussi
après cette correction.

Le SVG statique applique désormais la politique d'épaisseur nulle mesurée sans modifier la largeur
brute de la source : une épaisseur nulle native s'exporte à 0,75 point, tandis que les lignes fines non nulles
restent littérales. Douze cas natifs passent par le noyau et l'exportateur DOM partagé,
y compris les variantes d'extrémité pointillée et les reculs de pointe de flèche remplie. Cela n'établit pas
de parité native pour les lignes très fines en direct, en raster ou à l'impression.

## Motifs de peinture, transparence et tirets natifs, 2026-10-09 {#paint-patterns-transparency-and-native-dashes-2026-10-09}

Le menu Line partagé expose désormais No Line et les motifs intégrés. Fill & Line
fournit les motifs de remplissage 0-24, la couleur d'arrière-plan, les motifs de trait 0-23 et la
transparence du remplissage de premier plan/arrière-plan ainsi que la transparence du trait. Il valide les champs modifiés
en une seule modification de sélection, en préservant les valeurs mixtes non touchées et les octets exacts de l'annulation.
Les six handles natifs utilisent l'API de modification générique existante et les hooks réactifs.

Le noyau préserve les cellules protégées, les styles sans rapport, le texte et la géométrie ; la transparence
utilise l'arrondi natif au demi-pourcent. Les thèmes unis hérités ordinaires sont pris en charge.
Les modifications de transparence/arrière-plan d'un dégradé actif exigent un remplacement explicite de la peinture.
Les preuves natives de modification/réouverture couvrent 54 cas sur trois échelles de dessin. Par ailleurs,
432 cas SVG natifs établissent les longueurs de tiret intégrées et la correspondance des extrémités sur tous les
motifs, trois extrémités, deux épaisseurs de trait et trois échelles. Les points carrés conservent
leur longueur fixe de 0,01 point. L'égalité raster complète, les motifs de trait personnalisés et
tout le comportement d'édition des dégradés restent en dehors de ces preuves. Les régressions noyau/interface,
les contrôles stricts, les bindings natifs, les builds de production et les contrôles de consommateur installé
de neuf archives tar ont réussi. Les six montages natifs installés ont vérifié chaque motif de remplissage
pris en charge, l'opacité brute, No Line suivi du motif 23, les événements du document, la sélection
préservée et l'annulation à l'octet près. Six flux de travail ciblés de propriétés de peinture dans le navigateur ont réussi ;
l'exécution complète en production a réussi 140 contrôles actifs avec 715 cas de capture
native facultatifs ignorés et aucun échec, en 7,4 minutes.

Depuis le 2026-12-27, les motifs qu'un dessin définit lui-même sont dessinés : motifs de ligne, motifs de
remplissage et extrémités de ligne dont la cellule contient 254 et `USE("name")`. Le noyau lit le master
nommé quand un dessin en a un (`custom-patterns.ts`, dans le fragment contenant l'autre code dont seuls
certains dessins ont besoin) et ajoute les répétitions à la géométrie de la forme sous forme de contours,
en suivant les `PatternFlags` du master tels que mesurés dans Visio 16 (`custom-patterns-native.md`) : les
motifs de remplissage partent du coin inférieur gauche du cadre entourant toutes les sections que la forme
affiche, et les motifs de ligne traversent tout droit une interruption de la ligne. Ce que les motifs
peuvent ajouter est limité pour chaque forme, page et dessin. Un motif dépassant une limite laisse la
peinture simple, avec un avis. Les cellules et les masters sont conservés tels quels à l'enregistrement.
Les différences restantes figurent dans la liste de contrôle de parité.

## Outil Texte de taille fixe et texte logique, 2026-10-09 {#fixed-size-text-tool-and-logical-text-2026-10-09}

Home Text Tool et Insert Text Box partagent désormais un brouillon de texte brut sur une zone
de taille fixe tracée par glissement. Un clic sur une forme existante révèle les contrôles de modification du texte. La création de rectangle,
d'ellipse et de ligne partage l'intention capturée, l'acceptation atomique de la source et
l'historique de sélection créée. Les changements de page, de source, de sélection, de zoom, de visibilité et
d'annulation remplacent les brouillons de dessin périmés et la création en attente.
Chaque binding natif reçoit cette interface partagée ; les six handles génériques `applyEdits()`
acceptent aussi la commande `create-text-box` à texte requis.

Le noyau détient la création de la source, les styles de texte par défaut enregistrés, la planification de la géométrie et
l'admission des dépendances/protections. Les nouvelles zones de texte définissent explicitement `FillPattern=0`
et `LinePattern=0` ; la couleur de trait seule ne peut pas activer leur contour. Le remplacement
de texte brut respecte `LockTextEdit` effectif et refuse les dépendances de texte affectées ou inconnues.
Le texte logique VSDX retire un marqueur de paragraphe terminal structurel
tout en conservant les caractères LF finaux intentionnels et les paragraphes vides mis en forme ;
le comportement de l'ancien VSD reste inchangé.

Insert > New Page expose la commande de source de page vierge existante dans l'onglet Insert.
Les preuves natives de texte logique couvrent dix entrées enregistrées et quarante sorties de l'écrivain
du noyau, y compris le réenregistrement et la ré-analyse natifs. Un oracle d'API de zone fixe native distinct de 24 cas
vérifie les styles enregistrés par défaut et personnalisés Text Only/Arial 18 pt à trois
échelles de dessin, la sortie réelle du noyau et la réouverture native. Noyau/interface, contrôles stricts,
bindings natifs, builds de production et flux de travail de paquets installés pour les six
ont réussi. La suite complète du navigateur en production a réussi 134 contrôles actifs avec 715
captures natives facultatives ignorées, y compris les six flux de travail Text Tool et de redimensionnement.
Les valeurs par défaut de l'interface graphique de Text Tool, le dimensionnement automatique,
les valeurs par défaut de modèle/thème plus larges, l'édition de contenu de texte riche, les gestes de rotation
du texte et la mise en page complète du texte de Visio restent non vérifiés. Voir
[la vérification](/verification) pour les preuves bornées.

## Redimensionnement ancré et Size & Position numérique, 2026-10-09 {#anchored-resize-and-numeric-size--position-2026-10-09}

L'outil pointeur partagé expose désormais huit poignées de redimensionnement à sélection unique.
Le noyau calcule l'ancre opposée fixe le long des axes locaux enregistrés pivotés/réfléchis
et prouve les dimensions de source résultantes, les axes locaux proportionnels
et les caches dépendants avant mutation. L'aperçu ne modifie que le cadre de sélection ;
le relâchement est une seule transaction d'historique. Les commandes `resize-shape` existantes sans
ancre conservent leur comportement d'axe de rotation fixe.

View > Task Panes > Size & Position modifie X/Y et les dimensions en pouces de dessin
et l'angle en degrés antihoraires. Entrée ou la perte de focus valide un champ valide ;
la saisie de la valeur courante exacte préserve les octets/formules/historique.
Les brouillons survivent aux nouveaux rendus sans rapport sur la même source/sélection. Une intention plus récente de
source/page/sélection et l'annulation remplacent les modifications en attente. Le même composant partagé
fournit ces contrôles aux six bindings.

L'admission est bornée aux feuilles 2D ordinaires locales, adossées à la source, sans calque et non collées.
Les cellules protégées, les formules non sûres, les axes locaux protégés non proportionnels,
les changements de rotation/retournement dépendant des dimensions et les champs de texte affectés peuvent refuser
de façon atomique. Les groupes, les masques, les objets étrangers, le redimensionnement multi-formes, l'aperçu de redimensionnement
du contenu complet, l'aimantation, les gestes à modificateur de proportions, la saisie numérique de
formule/chaîne d'unité et la modification de la position de l'axe restent ouverts. Les preuves natives de source et de réouverture
sont consignées dans [la vérification](/verification) ; elles n'établissent ni le comportement complet de
Visio ni la parité visuelle. (Mise à jour du 2026-10-30 : le redimensionnement multi-sélection, le redimensionnement ancré
des groupes locaux plats et l'aimantation au déplacement avec contournement par Alt sont livrés ; les membres de groupe imbriqués,
pivotés et de stencil, les gestes à modificateur de proportions et les indications d'alignement au redimensionnement sont
toujours ouverts. Voir `docs/project/parity-checklist.md`.)

## Dessins vierges et gestes du pointeur, 2026-10-09 {#blank-drawings-and-pointer-gestures-2026-10-09}

File > New > Blank Drawing, Ctrl+N et les six handles natifs créent un VSDX modifiable d'une page
par le cycle de vie de chargement partagé. Le noyau détient la génération du paquet,
les valeurs par défaut déclarées de police/style et les dimensions physiques de la page. Visio 16 natif ouvre
et réenregistre des fixtures vierges et rectangle à trois formats de papier. Les modèles, les galeries de thèmes
et les types de nouveaux documents supplémentaires restent ouverts.

L'outil pointeur prévisualise et valide désormais les déplacements de formes 2D locales uniques ou multiples
en une seule étape d'historique. Le glissement sur une page vierge prend en charge le rectangle de sélection à enveloppe complète
avec des modificateurs additifs. Les changements de source/page/sélection annulent les gestes et l'acceptation
de source en attente. Les cibles protégées rejettent le déplacement entier. Les masques, groupes,
calques, objets étrangers et connecteurs collés restent hors du déplacement au pointeur ;
les poignées de redimensionnement disposent désormais de la preuve bornée distincte décrite plus haut ; le routage
reste non pris en charge. (Mise à jour du 2026-10-30 : les connecteurs collés suivent désormais une forme déplacée et
les connecteurs à angle droit sont routés autour des formes placées sur leur chemin
(`edit-connector-follow.ts`, `edit-connector-reroute.ts`), et les instances de masque se déplacent et
se redimensionnent nativement ; les connecteurs des fichiers enregistrés par Visio sont toujours refusés pour les modifications de géométrie.)

Les lots de suppression pure permettent désormais les références entièrement à l'intérieur de l'ensemble retiré.
Les références, métadonnées et enregistrements Connect conservés refusent toujours, toutes les protections de cible
étant vérifiées avant mutation. La suppression native et la réouverture de Cut/Paste du noyau
couvrent neuf cas sur trois échelles de dessin. Les transactions mixtes modification/suppression
conservent la politique séquentielle précédente ; la cicatrisation des connecteurs reste ouverte.

## Presse-papiers de formes, 2026-10-09 {#shape-clipboard-2026-10-09}

Copy, Cut et Paste passent désormais par le composant web partagé et chaque handle de
binding natif. Home, les menus contextuels, Tell me, le clavier et les événements natifs du presse-papiers
utilisent un seul adaptateur DOM. Le noyau capture le XML de la source dans un worker ; le collage
valide la charge utile réelle, alloue de nouveaux ID/noms et sélectionne le résultat
en une seule étape d'historique. Cut ne supprime qu'après une écriture réussie dans le presse-papiers.
Un accès refusé, une suppression protégée et des actions remplacées donnent un retour explicite.
Les champs de saisie de texte conservent le comportement natif du presse-papiers.

Il s'agit d'une prise en charge du presse-papiers de formes du visualiseur, utilisant une charge utile `text/plain`
bornée et versionnée. Ce n'est pas une interopérabilité native avec le presse-papiers de Microsoft Visio. Les
feuilles 2D ordinaires locales non collées capturées survivent aux modifications ou à la suppression de leurs originaux.
Le collage exige des définitions de police/style/thème et des paramètres de page, un ordinal,
un contexte d'arrière-plan et un rapport de dessin concordants. Les groupes, masques, calques, contenus étrangers,
références extérieures à la sélection et formules non prises en charge restent refusés. Paste
Special, l'import de ressources, le placement à échelle différente et la cascade de collage native restent
ouverts. Voir l'[API](/fr/api#shape-clipboard) et le
[registre de vérification](/verification) pour le contrat et les preuves précis.

## Format Painter et Change Case, 2026-10-09 {#format-painter-and-change-case-2026-10-09}

Home > Clipboard > Format Painter copie le remplissage de la forme unique sélectionnée
(couleur unie, motif classique, couleur d'arrière-plan, transparence ou No Fill),
le trait (couleur, épaisseur, motif, transparence) et la mise en forme du texte (police, taille,
couleur, gras, italique, souligné, barré, alignement, retrait gauche et
puces) sous forme des modifications existantes de forme entière `format-shape` et `format-text`.
Un clic s'applique une fois à la sélection suivante (une forme ou une multi-sélection) ;
un double-clic le laisse actif jusqu'à Échap ou un autre clic sur le bouton. Le
bouton affiche son état enfoncé tant qu'il est armé, et chaque application est une transaction atomique
annulable. La mise en forme du texte provient du premier passage et du premier paragraphe et
est appliquée à tout le texte cible, si bien que les différences par passage ne sont pas copiées.
Une cible sans texte ne reçoit que la mise en forme du remplissage et du trait, parce que la modification
de mise en forme du texte du noyau refuse de créer un élément Text.
Les dégradés, pointes de flèche, ombres, arrondis et effets de thème n'ont pas encore de commande de modification
et ne sont pas copiés ; l'annonce et l'infobulle nomment ce qui a été ignoré.
Les sources et les cibles suivent l'admission de mise en forme existante (formes feuilles locales
sans masques, groupes, images étrangères ou calques), et les polices doivent déjà être
déclarées dans le dessin.

Home > Font > Change Case propose Sentence case., lowercase, UPPERCASE, Capitalize
Each Word et tOGGLE cASE. La conversion est le
`changeTextCaseRanges` indépendant du format de `ooxml-core/text` ; la commande Visio émet
des étendues `replace-text-ranges` découpées à chaque limite de passage et de ligne, si bien que les passages riches
conservent leur propre mise en forme et leurs marqueurs au lieu d'être aplatis. Les champs,
les formes sans élément Text local et les autres refus de modification de plage sont
signalés honnêtement. La conversion de casse se fait par point de code avec le contexte de phrase et de mot ;
les exceptions propres à Visio (par exemple sa détection de phrase après
des abréviations) ne sont pas reproduites exactement.

Preuves : `text/change-case.test.ts` du noyau, `visio/ui/change-case.test.ts` et
`visio/ui/format-painter.test.ts` (modification, enregistrement et ré-analyse), et `viewer-format-painter.test.ts` de l'interface partagée.
Pas encore vérifié par un enregistrement/une réouverture dans Visio natif.

## Mise en forme, sélection et disposition dans Accueil, 2026-10-09 {#home-formatting-selection-and-arrangement-2026-10-09}

Le ruban Accueil achemine désormais la famille et la taille de police, l'augmentation et la diminution de la taille, le gras, l'italique,
le soulignement, le barré, la couleur de police, les puces, le retrait, l'alignement
horizontal et vertical du texte (justification comprise), le remplissage uni, la couleur et l'épaisseur du trait, ainsi que Premier
plan/Avancer et Arrière-plan/Reculer par des modifications adossées à la source.
Les six bindings utilisent le même composant web, le même worker, le même historique et le même chemin d'export VSDX.
Les abonnements d'état de React et de Vue suivent aussi le remplacement du visualiseur ; l'état
réactif natif reste disponible dans React, Vue, Angular, Svelte et Solid, avec des abonnements
en vanilla.

La multi-sélection ordonnée est partagée par les six bindings, avec des clics additifs,
Tout sélectionner, Échap, des événements `selection-change` immuables et des hooks d'état natifs.
La mise en forme et la suppression s'appliquent de manière atomique à la sélection. Six actions d'alignement
prennent la première forme sélectionnée comme référence. L'espacement horizontal et vertical
utilise des écarts égaux entre les bords, ordonnés selon les centres des formes, les égalités étant départagées par l'ordre de sélection.
La disposition n'admet pour l'instant que les formes feuilles locales ordinaires avec des épingles enregistrées,
à l'exclusion des groupes, des masters, des formes en calque et des connecteurs collés. Une cible protégée
rejette tout le lot. Les volets de modification à cible unique et les commandes d'ordre d'empilement
restent désactivés pour une sélection multiple.

La mise en forme n'admet pour l'instant que les formes feuilles locales ordinaires. La mise en forme du texte
de la forme entière met à jour les lignes effectives de caractères et de paragraphes tout en préservant les
marqueurs d'exécution mixtes, les bits de style sans rapport et les champs en cache pris en charge. Les opérations sur les caractères,
les paragraphes et la verticale valident leurs propres sections source concernées.
Les pas de taille de police exigent une taille uniforme ; le sélecteur de taille explicite peut mettre en forme
un texte de tailles mixtes. Les polices doivent déjà être déclarées dans le dessin. Les cellules protégées,
les lignes ambiguës, l'héritage non pris en charge et les dépendances de formule concernées
font rejeter la transaction. Les modifications d'ordre d'empilement admettent des frères ordinaires locaux
de premier niveau dans la bande d'affichage zéro ; les calques, masters, groupes, formes étrangères
et dépendances dynamiques ou de conteneur restent hors du périmètre de cette modification. Les charges utiles
du paquet non touchées sont préservées, et les modifications réussies participent à l'annulation et au rétablissement.

Dupliquer est disponible depuis le menu Coller d'Accueil, le menu contextuel de la forme, Tell me,
Ctrl+D et la méthode `duplicateSelection()` de chaque binding natif. Le noyau clone le XML
des formes feuilles 2D locales non collées admises avec de nouveaux ID et de nouveaux noms, préserve l'ordre
d'empilement source et remappe les références prises en charge des formes copiées. Les décalages natifs sont
de 0,33 pouce de dessin vers la droite et vers le bas, indépendamment de l'échelle de la page. Les copies deviennent
la sélection en une seule transaction annulable ; une intention de sélection plus récente de l'utilisateur l'emporte sur le travail
en attente ou sur la restauration de l'historique. Les groupes, masters, calques, formes étrangères
et dépendances de formule non prises en charge restent hors de l'admission à la duplication.

Preuves : `edit-formatting.test.ts` et `edit-shape-order.test.ts` du noyau, `viewer-formatting.test.ts`,
`viewer-arrangement.test.ts` de l'UI partagée, `state-lifecycle.test.ts` des six bindings,
et les workflows navigateur `ribbon-formatting.spec.ts` et
`multi-selection.spec.ts`. Les contrôles d'enregistrement et de réouverture dans Visio 16 natif couvrent les cellules de
mise en forme et les quatre actions d'empilement à trois échelles de dessin, les huit actions de
disposition à trois échelles, et 34 cas de chevauchement et d'égalité de distribution.
Le [dossier de vérification](/verification) décrit le périmètre exact et les bornes numériques.
La compatibilité visuelle et de fichier native générale reste non démontrée.

Grouper et Dissocier sont disponibles depuis Accueil > Organiser > Grouper, le menu contextuel de la forme,
Tell me, Ctrl+Maj+G et Ctrl+Maj+U. La modification `group-shapes` du noyau enveloppe
deux arbres 2D locaux de premier niveau admis, ou plus, dans une nouvelle feuille `Type="Group"` dont
l'épingle, la largeur et la hauteur bornent les boîtes d'alignement pivotées des membres, la place à la
position d'empilement du membre le plus haut et ne réécrit que les épingles des membres en
pouces locaux au groupe. `ungroup-shape` rend les membres directs aux coordonnées de la page par
l'épingle, la rotation et les retournements du groupe (les angles et cellules de retournement sont recomposés exactement) et
convertit les formules de membre natives à mise à l'échelle de groupe, telles que `Sheet.N!Width*0.5`, en leurs
valeurs en cache. La transformation en espace page analysée de chaque membre est inchangée par ces deux
modifications. Un groupe de premier niveau peut être déplacé (glissement du pointeur ou volet Taille et position) comme
une seule feuille ; le premier clic sur un membre sélectionne son groupe le plus externe et un second
clic sous-sélectionne un niveau plus profond, comme dans Visio. Les deux modifications sont des transactions
annulables uniques, et le nouveau groupe, ou les anciens membres, deviennent la sélection.
Les masters, lignes et autres feuilles 1D, objets étrangers, membres en calque,
LockGroup ou autre protection active, formules qui lisent l'épingle d'un membre
(ou, lors du dégroupage, sa rotation et ses retournements), formules de membre dynamiques ou référençant la page, références au groupe supprimé et groupes dotés de leur propre géométrie ou
de leur propre texte sont refusés. Les membres sont écrits avec des valeurs simples plutôt qu'avec les formules
de mise à l'échelle de groupe de Visio ; redimensionner ou retourner un groupe reste donc non pris en charge ici
(mise à jour 2026-10-30 : le redimensionnement ancré et la rotation des groupes plats fonctionnent désormais, `edit-group-resize.ts`
et `edit-group-rotation.ts` ; les retournements et les groupes imbriqués restent non pris en charge)
et le comportement de redimensionnement de groupe de Visio natif pour ces groupes n'est pas vérifié ; Ajouter au
groupe, Retirer du groupe, le comportement des conteneurs et l'acceptation de l'enregistrement et de la réouverture natifs
restent ouverts. Preuves : `edit-group.test.ts` et `ui/shape-group.test.ts` du noyau,
`viewer-grouping.test.ts` de l'UI partagée.

Les fonctionnalités restantes comprennent l'interopérabilité native du presse-papiers, une admission plus large
de la disposition, les substitutions et remplacements de master, le routage et la colle
des connecteurs, la modification de texte par plage de caractères, les polices et effets de thème, les effets de biseau et 3D, les commandes de l'onglet Données, les jeux de règles et la vérification linguistique de Visio, et
les autres capacités marquées comme manquantes ci-dessous.

Le périmètre d'empilement suit les
[bandes DisplayLevel](https://learn.microsoft.com/en-us/office/client-developer/visio/displaylevel-cell-shape-layout-section) documentées par Microsoft
et refuse les recherches de conteneur dynamiques dont les résultats dépendent de
l'[ordre z des conteneurs](https://learn.microsoft.com/en-us/office/client-developer/visio/containersheetref-function).

## Biseau, rotation 3D, Embellishment et pointes de flèche du thème, 2026-10-30 {#bevel-3-d-rotation-embellishment-and-theme-arrowheads-2026-10-30}

Effets > Biseau et Effets > Rotation 3D sont activés et écrivent les cellules de Visio. Les preuves proviennent de
Visio 16 via COM (noms de cellules, plages) et de son export raster (ce que Visio dessine) ; l'export SVG
propre à Visio ignore ces deux effets.

- Le biseau écrit `BevelTopType` (1-12), `BevelTopWidth` et `BevelTopHeight` (6 pt, en points avec l'unité
  `PT`). La numérotation suit l'ordre de la galerie, lu à partir des rendus des types 1-12 : 1 Cercle,
  2 Retrait décontracté, 3 Croix, 4 Pente fraîche, 5 Angle, 6 Arrondi doux, 7 Convexe, 8 Pente, 9 Cratère,
  10 Nervure, 11 Bord dur, 12 Art déco (identifiés à l'œil à partir des rendus ; 1, 2 et 5 sont
  certains, les autres suivent l'ordre de la galerie). Le moteur de rendu l'approxime par une
  superposition d'éclairage diffus SVG (`render-bevel.ts`) : lumière venant du haut à gauche, inversée pour les deux types
  en retrait, profil plus étroit pour les types durs. Il ne reproduit ni les profils, ni les matériaux, ni le
  contour de Visio, ni l'extrusion que Visio dessine lorsqu'un biseau est combiné à une rotation, et l'intensité
  varie légèrement avec le zoom. Un biseau inférieur ou un contour est lu et signalé, mais pas dessiné. Une
  cellule de biseau `Themed` n'est pas lue depuis le thème : les thèmes Visio 16 installés (Thème Office,
  Facette, Organique et autres) ne portent que `a:sp3d` avec des couleurs d'extrusion et de contour, aucun
  `a:bevelT`.
- La rotation 3D écrit `RotationXAngle`, `RotationYAngle`, `RotationZAngle` et `Perspective`
  (radians avec l'unité `DEG`). Les neuf préréglages utilisent nos propres angles, nommés d'après la
  galerie Office ; les angles de préréglage exacts de Visio ne sont pas vérifiés. Le dessin est une projection parallèle autour
  du centre de la forme (`visioRotation3dMatrix`), contrôlée par rapport à l'export raster de Visio : X comprime
  la largeur, Y la hauteur, X avec Y cisaille de sorte que le côté droit descend, Z tourne dans le sens antihoraire, et
  `RotationType` 0 à 2 se dessinent de façon identique. Le raccourcissement en perspective et l'extrusion ne sont pas dessinés (un
  préréglage en perspective est dessiné en parallèle et l'export PDF le signale) ; `KeepTextFlat` garde le texte
  hors de la transformation, et son ombre suit la règle de `flat-text-shadow-native.md`. Les formes enfants d'un groupe ne tournent pas avec lui.
- L'export PDF ignore la superposition de biseau et le signale ; la matrice de rotation est exportée. L'export SVG
  porte les deux approximations.
- Embellishment : `EmbellishmentIndex` est une cellule de page qui ne change aucune cellule de forme résolue dans Visio 16
  (réglée sur 0-4 sur une forme à thème, puis lecture du remplissage, du trait, de l'ombre, du biseau et de la lueur). Dans la partie thème, le
  nombre est un attribut `embellishment` de chaque `vt:variationStyleScheme` (valeurs 1, 2 et 3 sur
  les quatre variantes du Thème Office), de sorte que Faible, Moyen et Élevé comme 1, 2 et 3 est cohérent avec
  le fichier. Aucune géométrie décorative ne peut être dessinée à partir de la cellule ; ce que changent les variantes (indices de style de remplissage,
  de trait et d'effet) est déjà résolu. Ce que fait Visio à `VariationStyleIndex` quand
  sa galerie Embellishment est utilisée n'a pas pu être piloté sans interface.
- Pointes de flèche du thème : les thèmes Visio 16 installés ne portent aucun `a:headEnd` ni `a:tailEnd` dans le
  schéma de connecteur et les cellules de flèche d'un connecteur à thème sont des nombres littéraux. Un
  `BeginArrow` ou `EndArrow` `Themed` prend le code et la taille de `vt:lineEx` du thème, uniquement sur les
  connecteurs routés et pour `QuickStyleType` 3 ; Visio ignore `a:headEnd` et `a:tailEnd` (mesuré le
  2026-12-27, `src/core/visio/__fixtures__/theme-paint-native.md`).

## Perspective, extrusion, contour et biseaux à thème, 2026-10-31 {#perspective-extrusion-contour-and-themed-bevels-2026-10-31}

Les preuves proviennent de Visio 16 via COM (noms de cellules, sémantique des valeurs) et de son export raster. Le rendu
n'est toujours pas identique au pixel près à celui de Visio : les nombres ci-dessous sont des ajustements sur une poignée de rendus.

- Cellules : `BevelDepthSize` (longueur, PT) et `BevelDepthColor` (extrusion), `BevelContourSize` et
  `BevelContourColor`, en plus des cellules de l'entrée précédente. `BevelBottomType/Width/Height` existent
  aussi. `RotationType` 0, 1 et 2 se rendent de façon identique. Visio ne dessine la profondeur et le contour que si
  `BevelTopType` vaut 1-12 (une profondeur sur une forme sans biseau supérieur, ou un contour seul, n'a rien changé
  dans l'export), même avec un biseau de taille nulle, de sorte que le lecteur conserve un biseau de taille nulle comme
  marqueur « plein ». Un biseau inférieur seul, ou avec le biseau supérieur, n'a rien changé sur une forme vue de face.
- Perspective : `Perspective` est un champ de vision, plafonné à 120 degrés. Mesurées sur des formes de 3x2 po, 6x2 po,
  1,5x1 po et 3x6 po à 30, 60 et 100 degrés, les échelles des bords proche et lointain suivent
  `f / (f - z)` avec `f = 6.36 in / tan(fov / 2)`, indépendamment de la taille de la forme, le centre de la forme
  restant fixe. RotationXAngle est une rotation autour de l'axe vertical (positive, elle rapproche le côté droit)
  et RotationYAngle autour de l'axe horizontal (positive, elle rapproche le haut), puis
  RotationZAngle dans le plan de la page. Il s'agit d'une rotation rigide, de sorte que l'ancienne matrice parallèle en est le
  cas `f -> infinity` (testé unitairement). Une forme avec perspective ou extrusion est dessinée à partir de son contour
  projeté et aplati (`solid-3d.ts`, `render-solid.ts`), le contour est donc composé de polylignes.
- Toutes les sections remplies forment une seule zone pair-impair (`hole-effects-native.md`) : un trou a des parois à l'intérieur, et
  les parois changent de côté là où les contours se croisent (`extrusion-walls.ts`, jusqu'à 1 000 arêtes et 4 000 morceaux
  entre croisements par forme, et 250 millions de paires d'arêtes comparées par page ; au-delà, chaque contour
  compte comme plein, avec un avis). Les solides peuvent occuper 50 000 tracés par page, en plus de ses 60 000 autres nœuds.
- Extrusion : elle s'éloigne du spectateur ; le contour arrière est la même forme à `z = -depth`, et les
  faces latérales visibles sont éliminées par face arrière et peintes de la plus lointaine à la plus proche. Les décalages correspondent à Visio aux angles
  mesurés (profondeur 30 pt, 35 degrés : 0,4 po * sin 35 po sur l'image). La luminosité des côtés est un ajustement sur quatre
  rendus (droite sombre, haut légèrement sombre, bas clair), et non l'éclairage de Visio ; Visio ombre les
  faces avec un dégradé et respecte `BevelLightingType`/`BevelMaterialType`, qui ne sont pas lus.
- Contour : dessiné comme la silhouette extrudée tracée à deux fois la taille du contour, sous les faces.
- Biseaux à thème : un `BevelTopType`, `BevelTopWidth`, `BevelTopHeight`, `BevelContourSize`
  ou `BevelContourColor` `Themed` est lu à partir de l'`a:sp3d` du style d'effet sélectionné (les noms de préréglage `bevelT`
  correspondent aux types 1-12 selon l'ordre de la galerie, `contourW`, `contourClr` avec `phClr` comme remplissage de la forme). Les
  thèmes livrés avec Visio 16 (Facette vérifié) ont un `a:sp3d` avec seulement `extrusionClr` et
  `contourClr`, de sorte que rien n'est dessiné pour eux ; un thème avec `bevelT` est testé unitairement sur un thème
  généré, sans preuve sur fichier réel.
- UI : la galerie Rotation 3D gagne Perspective vers le haut, vers le bas, Héroïque gauche et Héroïque droite
  avec nos propres angles (non vérifiés par rapport à la galerie de Visio) ; la section Effets du volet Format de la forme comporte les
  champs de profondeur 3D et de taille du contour (les couleurs peuvent être définies par la modification mais n'ont pas encore de
  contrôle dans le volet).
- L'export PDF dessine le contour projeté, l'extrusion et le contour comme des tracés ordinaires et signale que
  le texte et les images utilisent une projection parallèle ; la superposition d'éclairage du biseau est toujours ignorée
  et signalée.
- Toujours ouvert : profils et éclairage du biseau, matériaux, dégradés des faces latérales, effet d'un biseau
  inférieur (aucun visible de face), rotation des formes enfants avec un groupe, perspective pour le texte
  et les images.

## Profils de biseau, éclairage, galerie de rotation Office et contenu projeté, 2026-10-31 {#bevel-profiles-lighting-the-office-rotation-gallery-and-projected-content-2026-10-31}

Les preuves proviennent de Visio 16 via COM (cellules, export raster) et de PowerPoint via COM (les caméras
prédéfinies d'Office). Le rendu n'est toujours pas identique au pixel près à celui de Visio.

- Galerie Rotation 3D : la galerie de Visio n'est pas accessible via COM, elle suit donc la galerie
  Office. L'objet `ThreeD` de PowerPoint donne chaque `presetCameraType` d'ECMA-376 sous forme de X, Y, Z et d'un
  champ de vision (45 degrés pour les caméras en perspective, 80 pour les héroïques extrêmes, aucun pour
  les parallèles). Le rendu du même triangle dans les deux produits avec les mêmes nombres a montré
  que `RotationXAngle` et `RotationZAngle` de Visio sont les opposés de `RotationX` et
  `RotationZ` de PowerPoint et que `RotationYAngle` est identique ; les préréglages sont donc stockés comme
  (-X, Y, -Z) avec `Perspective` comme champ de vision (`rotation-presets.ts`). La liste est désormais
  Aucune rotation, Isométrique gauche vers le bas, droite vers le haut, haut vers le haut et bas vers le bas, Hors axe 1 et 2 (gauche,
  droite, haut), et l'ensemble Perspective (Dessus, Dessous, Gauche, Droite, Détendu, Modérément détendu,
  Contrasté gauche et droite, Héroïque gauche et droite, Héroïque extrême gauche et droite). Les angles
  inventés auparavant (Hors axe gauche et droite, perspectives de 60 et 90 degrés) ont disparu. Les caméras
  obliques lisent 0, 0, 0 et n'ont aucune forme en cellules de rotation ; elles ne sont donc pas proposées. Non vérifiés : les
  valeurs que Visio écrit quand sa propre galerie est cliquée, et l'ordre exact de la galerie.
- Éclairage du biseau : `BevelLightingType` prend 0 à 16 dans Visio 16 ; 0, 1 et 16 se rendent de façon identique et
  2 à 15 sont les autres éclairages de la galerie. Pour chacun, la face et les quatre facettes d'un biseau Angle
  ont été mesurées par rapport au remplissage non éclairé, et `bevelLight` y ajuste une lumière directionnelle
  et un terme ambiant (`bevel-shading.ts`). Les couleurs des lumières (chaudes, froides) sont ignorées ;
  les entrées qui saturent au blanc dans Visio sont plafonnées. `BevelMaterialType` 7 est plat (sans ombrage),
  9 à 11 éclaircissent la face vers le blanc et adoucissent l'ombrage, 8 se rend en blanc (signalé, dessiné comme
  la valeur par défaut), les autres sont proches de la valeur par défaut. `BevelLightingAngle` n'a pas modifié l'export.
  (Mise à jour 2026-12-27 : il le modifie avec un type d'éclairage de 1 à 15, voir la section suivante.)
- Profils de biseau : chacun des 12 types a un profil de hauteur h(t) façonné à l'œil à partir d'exports d'un
  biseau de 0,3 po (caractères convexe, concave, en gradins, rainuré). Le filtre SVG floute l'alpha de la forme, le fait passer par une table qui annule la
  courbe en S du flou pour obtenir la hauteur du profil
  (`bevelHeightTable`), et l'éclaire avec `feDiffuseLighting` ; seul l'écart par rapport à la
  face est dessiné. Cela remplace la superposition floue fixe. Les coins sont arrondis, pas en onglet, et
  l'intensité dépend encore un peu du zoom (l'éclairage SVG travaille sur les pixels de l'appareil, un nominal de 96 par
  pouce est supposé).
- Texte et images en perspective : une matrice affine ajustée par moindres carrés à la projection
  de la boîte de la forme, ancrée au centre (`projectionMatrix`). Elle suit le raccourcissement et le
  cisaillement mais pas la convergence, de sorte que le contenu peut se trouver légèrement hors du contour projeté
  aux coins. Une rotation parallèle reste exacte. Le rapport PDF le mentionne.
- Groupes : les enfants d'un groupe avec rotation 3D sont enveloppés dans la même matrice ajustée, de sorte qu'ils
  tournent avec lui (exact pour une rotation parallèle, approximatif en perspective). La propre rotation d'un enfant
  se compose à l'intérieur. Les groupes imbriqués se composent par imbrication. (Mise à jour 2026-12-27 : Visio
  ignore la propre rotation de l'enfant, voir la section suivante.)
- L'export PDF ignore toujours l'ombrage du biseau (le rapport mentionne désormais profils et éclairage) et exporte les
  matrices ajustées et les contours projetés.
- Toujours ouvert : les valeurs de la galerie propre à Visio, les préréglages obliques, les profils de biseau exacts et les coins en onglet,
  les couleurs de lumière, le matériau 8, la projection point par point du texte, des images et des enfants de groupe,
  une intensité indépendante du zoom.

## Faces des biseaux, groupes tournés et ordre de profondeur, vérifiés par rapport à Visio 16, 2026-12-27 {#bevel-faces-turned-groups-and-depth-order-checked-against-visio-16-2026-12-27}

Mesuré sur des exports PNG Visio 16 de dessins générés
(`__fixtures__/bevel-scene-native.*`, relevés par `scripts/office/visio/record-visio-bevel-scene.ps1`,
et d'autres pages avec chaque type, éclairage, matériau et taille qui ne sont pas versionnées). Là où cette
section et les précédentes divergent, celle-ci fait foi.

- **Faces noires.** Dans Chromium, la plupart des formes biseautées avaient une face presque noire, ou blanche
  avec les éclairages 5 à 8, 11, 14 et 15. Chromium prend la hauteur d'une lumière SVG à travers la
  transformation de l'élément comme la moyenne des échelles x et y, qui vaut 0 sous le retournement en y de la
  page : la face ne recevait donc aucune lumière, quels que soient le zoom, la taille ou le type ; resvg et
  librsvg dessinaient correctement le même fichier. Il multiplie aussi `surfaceScale` par l'unité utilisateur,
  ce qui rendait les pentes mesurées en pouces 96 fois trop raides : l'anneau noir à l'intérieur du bord, que
  Visio ne dessine pas. Le filtre s'exécute désormais en pixels de page non mis en miroir
  (`bevel-lighting.ts`) et ne dépend donc plus du zoom. Sous l'éclairage par défaut, les faces sont à 7 sur
  255 au plus de Visio pour chaque type dans Chromium (1, 2 et 3 pixels d'appareil), resvg et librsvg. Firefox
  et Safari n'ont pas été testés.
- **Direction de la lumière.** La lumière tourne et se retourne avec la forme et ses groupes.
  `BevelLightingAngle` la fait tourner dans le sens horaire quand `BevelLightingType` vaut 1 à 15 et ne fait
  rien sans cela. Les éclairages qui assombrissent la face le font désormais.
- **Profils.** Les 12 profils de hauteur sont intégrés à partir de la luminosité d'un biseau de 0.5 in. Cross,
  Convex, Slope, Soft Round, Hard Edge, Riblet, Divot et Art Deco avaient auparavant la mauvaise forme. Un
  biseau plus large que la moitié de la forme est coupé au milieu, comme dans Visio. L'export PDF des images
  3D de Word utilise les mêmes profils ; ils n'ont été mesurés que dans Visio.
- **Les groupes tournés forment une seule scène.** Chaque membre est projeté point par point autour du centre
  du groupe avec la caméra du groupe. La propre rotation d'un membre, et celle d'un groupe intérieur, est
  ignorée, de sorte que les panneaux ne sont plus tournés deux fois. `Perspective` seule fait d'un groupe une
  scène. `KeepTextFlat` ne compte que pour le texte propre du groupe (`scene-3d.ts`).
- **Profondeur.** Les membres avec un biseau supérieur conservent leur extrusion dans la scène ; la
  profondeur d'un groupe n'est pas transmise. `DistanceFromGround` soulève une forme vers l'observateur avant
  la rotation et s'additionne à travers les groupes. Quand un solide figure parmi les membres, le plus proche
  couvre le plus éloigné quel que soit l'ordre de dessin ; les membres plats conservent leur ordre, et un
  solide posé sur un membre plat reste dessus. Tourné au-delà de 90 degrés, l'arrière d'un solide est fermé
  par un remplissage plus sombre. Les faces latérales masquées par la perspective sont omises, et leur
  luminosité suit un ajustement sur 16 rotations.
- L'export PDF suit la projection, la profondeur et l'ordre. Il omet toujours la lumière du biseau et le
  signale. Le matériau 7 ne dessine aucun biseau, alors que Visio en ombre encore légèrement le bord.
- Toujours ouvert : la brillance que Visio ajoute sur les bords courbes et les faces qui captent la lumière,
  les couleurs de lumière, les coins en onglet, le matériau 8, les faces latérales sous d'autres éclairages
  que celui par défaut, un dégradé le long des côtés courbes, les solides qui se traversent ou partagent une
  face (les membres sont ordonnés en entier, pas face par face), le contour de l'arrière, et le texte et les
  images qui convergent avec la perspective. Cela exige un vrai moteur de rendu 3D ou un éclairage par pixel.

## Inventaire des capacités {#capability-inventory}

La parité complète avec Microsoft Visio est un objectif, pas une affirmation actuelle. Instantané : rédigé pour la première fois le 2026-10-09 et mis à jour jusqu'au 2026-10-28 (Stencils et légendes 2026-10-15, Modification et historique 2026-10-28 ; Collaboration et commentaires revérifiés le 2026-10-22). Les lignes non nommées n'ont pas été revérifiées après le 2026-10-09.

La fidélité des dégradés reste ouverte : les captures PNG natives montrent que les couleurs à deux arrêts
et les contours suivant le tracé diffèrent de l'export SVG natif. Les comparaisons SVG natives exactes ci-dessous n'établissent pas
la parité raster native. Voir verification.md
pour les captures raster de 68 cas et de 84 cas étendus et le
diagnostic de dégradé raster non vérifié.

L'affichage des dégradés linéaires couvre aussi les lignes natives de hauteur nulle. Les captures le long de la ligne,
perpendiculaires et obliques pivotées respectent les bornes intérieures existantes
sur les six routes, en SVG actif et portable. L'enregistrement et la réanalyse par le noyau préservent leur
peinture lors du déplacement direct d'une ligne droite et pendant qu'un contrôle 2D sans rapport
est déplacé. Les lignes droites natives horizontales, diagonales, verticales et inversées
se déplacent désormais par le chemin partagé de modification et de dépendances, avec des formules de point médian et de
longueur préservées. Les six routes couvrent les contrôles, l'annulation et le rétablissement, le téléchargement et le rechargement.
Les lignes locales non référencées se suppriment aussi par les contrôles partagés LockDelete et de
références, avec suppression native de quatre lignes et comparaisons d'historique, de téléchargement et de rechargement sur les six routes.
Les contrôles de déplacement incluent les verrous d'extrémité locaux et hérités.
Le redimensionnement par la cellule Width admet désormais une Width positive avec une Height nulle sur les lignes
droites locales avérées. Les affectations natives préservent les cellules d'extrémité et les formules de point médian et d'angle
tout en remplaçant Width et en recalculant la géométrie et les épingles locales. Quatre
orientations natives et des comparaisons de contrôles, d'historique, de téléchargement et de rechargement sur les six routes
vérifient les caches et les poses. Les intérieurs de dégradé redimensionnés respectent les bornes PNG natives
existantes sur les six routes actives et d'export. Une Height de ligne non nulle,
des formules de redimensionnement et de déplacement 1D plus larges, le routage et la colle, la peinture des flèches,
les traits à taille en points et l'acceptation de la réouverture native dans Office restent ouverts.

L'API partagée `move-line-endpoint` modifie désormais les coordonnées de début ou de fin sur des lignes droites
locales non collées avérées, avec des formules de transformation dérivées natives. Huit cas
natifs et douze scénarios worker, historique, téléchargement et rechargement sur tous les frameworks vérifient
les caches et les poses. Les poignées d'extrémité au pointeur valident désormais la même commande une seule fois
au relâchement, avec un aperçu, l'annulation et des comparaisons de pose native, d'historique, d'enregistrement et de rechargement sur les six routes.
Les remplacements statiques de Width, les extrémités retournées ou confondues, les formules plus larges
et le routage des connecteurs collés restent ouverts. L'aimantation native de Visio et la manipulation
des extrémités au clavier restent non vérifiées. Les rapports natifs
dessin-page 0,5, 2 et 3 comptent 72 workflows API/pointeur distincts sur six frameworks,
avec les deux extrémités, l'annulation et le rétablissement, le téléchargement et le rechargement. Des mesures SVG natives
indépendantes vérifient les formats de papier physiques et les extrémités enregistrées, et les métadonnées
d'échelle de page sont préservées à l'octet près. Les autres échelles et conventions d'unités restent
non vérifiées. Les affectations d'extrémités natives vérifient aussi la peinture de trait linéaire oblique
après modification par l'API, annulation/rétablissement et enregistrement/rechargement : huit cas opaques et
translucides à deux ou trois arrêts sur six frameworks, en SVG actif et portable. Les erreurs intérieures
respectent les bornes existantes (maximum quatre, moyenne inférieure à 0,885), l'exactitude au pixel et
l'acceptation de la réouverture native dans Office restant ouvertes. Les mêmes huit cas de peinture
passent aussi avec une vraie modification au pointeur et un rechargement enregistré sur les six frameworks, dans
les bornes de peinture inchangées et le contrat de géométrie du pointeur à quatre décimales existant.
Les autres directions et angles de dégradé et les pixels exacts de la peinture au pointeur restent ouverts. Depuis le 2026-12-28, les traits ont aussi les dégradés radiaux et rectangulaires
(`LineGradientDir` 1 à 13), sur le contour et la moitié de la largeur du trait autour de lui, et un
dégradé de remplissage rectangulaire reste droit dans une forme tournée ; `gradient-kinds-native.md` consigne les deux et
ce que Visio 16 peint pour un dégradé à un seul arrêt ou sans arrêt. Les pointes de flèche ont le dégradé de leur
trait (`line-gradient-arrows-native.md`).

La commande partagée `create-line` crée des lignes droites non collées avec des transformations natives
dérivées des extrémités, une géométrie locale et les styles par défaut de DocumentSettings.
Le dessin de ligne utilise le cycle de vie existant du geste de rectangle, l'allocation partagée des ID de forme
et la conversion en page physique ; le menu et Ctrl+6 la sélectionnent. Quatre
orientations natives correspondent aux formules du noyau, à la géométrie, aux styles et aux poses en cache.
Les six routes de framework vérifient la vraie création par glissement, l'annulation et le rétablissement, l'abandon,
l'enregistrement public et le rechargement, avec des mesures indépendantes des extrémités en SVG natif.
Les rapports natifs dessin-page 0,5, 1, 2 et 3 ont désormais des comparaisons de création
sur les six routes, y compris des lignes dépassant le bord du papier. Les gestes
de ligne conservent ces extrémités au lieu de les écrêter aux dimensions du papier.
L'aimantation native à la souris, la sémantique et la visibilité des gestes hors page,
la colle de lignes contiguës, les autres styles de création, les autres échelles et conventions d'unités,
les pixels de peinture exacts et l'acceptation de la réouverture native dans Office restent non vérifiés.

Forme libre (Ctrl+5), Crayon (Ctrl+4) et Arc (Ctrl+7) dessinent par une seule commande partagée
`create-path`. Le noyau (`path-fit.ts`, `ui/draw-path-plan.ts`) ajuste le
tracé du pointeur : Forme libre simplifie les échantillons avec Ramer-Douglas-Peucker et
ajuste des segments cubiques lisses à travers eux ; Crayon découpe le tracé aux angles
vifs en lignes droites et en arcs de cercle ; Arc dessine un quart de
l'ellipse alignée sur les axes que délimite le glissement. Un tracé de Forme libre ou de Crayon qui se termine
à moins de 1/8 de pouce de son début se ferme en une forme remplie ; les tracés ouverts sont
non remplis. Un tracé qui tient dans un seul segment droit devient une ligne ordinaire.
La forme est une forme 2D locale dont l'unique section Geometry n'utilise que des lignes
relatives (RelMoveTo, RelLineTo, RelCubBezTo, RelEllipticalArcTo ; les rapports d'axes d'arc sont
la formule `Width/Height*k`), de sorte qu'elle se déplace, pivote, se supprime, s'annule et
se redimensionne ; l'admission du redimensionnement n'accepte ces lignes qu'avec cette preuve de rapport et
une rotation d'arc nulle. Non pris en charge ou non vérifié : Visio écrit NURBSTo ou
SplineStart/SplineKnot pour les courbes à main levée et ArcTo pour les arcs du crayon, ce
qui n'est pas reproduit ; Crayon enchaîne les segments au sein d'un même glissement, pas entre
des glissements distincts, et n'a pas de mode de modification des sommets ; Forme libre n'a pas de
réglage de précision ; l'aimantation native à la souris n'est pas déduite, et ces formes n'ont pas encore
été rouvertes dans Visio.

L'outil Connecteur (Accueil > Outils > Connecteur, Ctrl+3) dessine un connecteur
droit avec `create-line` plus `connect: { begin?, end? }`. Une extrémité relâchée
sur une forme 2D visible, locale et de premier niveau lui est collée avec la colle dynamique
native (forme à forme) : `_WALKGLUE(BegTrigger,EndTrigger,WalkPreference)` sur les
cellules d'extrémité collées, déclencheurs `_XFTRIGGER(Sheet.N!EventXFMod)`, `ObjType` 2, une
flèche de fin (code 4) et des lignes `Connect` (`FromCell` BeginX/EndX, `FromPart` 9/12,
`ToCell` PinX, `ToPart` 3). Une extrémité relâchée sur le canevas vide reste non collée. La
forme sous le pointeur est mise en évidence comme cible de colle tant que l'outil est
actif. Les extrémités collées se placent aux milieux des côtés des boîtes d'alignement les plus proches
l'une de l'autre (en ignorant les paires coïncidentes de formes qui se touchent) ; déplacer,
redimensionner (y compris avec ancrage), pivoter ou retourner une forme collée fait parcourir
et recalculer les extrémités, le point médian, la longueur et l'angle du connecteur dans la
même transaction. Faire glisser un connecteur ou l'une de ses extrémités décolle les
extrémités concernées, supprimer une forme collée retire ses lignes `Connect` et laisse l'extrémité
du connecteur là où elle était, et supprimer un connecteur retire ses lignes. L'annulation
et le rétablissement utilisent l'historique de modification ordinaire. Les pages avec colle conservent les modifications de mise en forme, de texte et
d'empilement.

Points de connexion et routes. Accueil > Outils > Point de connexion (Ctrl+Maj+1)
ajoute une ligne `Connection` à l'endroit où l'on clique sur une forme 2D locale de premier niveau, avec
les formules `Width*x` et `Height*y` pour que le point suive le redimensionnement
(`add-connection-point`) ; cliquer sur un point le sélectionne et Suppr le retire
(`delete-connection-point`), décollant sur place les extrémités qui y sont collées et renumérotant
les lignes suivantes ainsi que la colle qui les nomme. Affichage > Aides visuelles >
Points de connexion montre les points de chaque forme (lignes de master héritées comprises,
dessinées plus pâles) sous forme de marqueurs x bleus. Une extrémité de connecteur relâchée à moins de 8 pixels d'un
point s'y colle avec une colle point à point : `PAR(PNT(Sheet.N!Connections.Xk,
Sheet.N!Connections.Yk))` sur les deux cellules d'extrémité et une ligne `Connect` avec `ToCell`
`Connections.Xk` et `ToPart` 100 plus l'index de la ligne (k compte les lignes à partir de 1).
Déposer l'extrémité d'un connecteur sur une forme ou un point le recolle
(`glue-connector`). Les nouveaux connecteurs sont à angle droit par défaut : forme en cellules du
connecteur dynamique de Visio (Angle 0, `Width` `EndX-BeginX`, `Height`
`EndY-BeginY`, `ShapeRouteStyle` 1, `ConLineRouteExt` 1) avec une polyligne orthogonale
issue d'un petit routeur à candidats qui quitte chaque extrémité collée le long de son
côté et évite de traverser les deux formes collées ; la route est recalculée quand une
forme collée se déplace ou se redimensionne, et l'aperçu du déplacement l'affiche en direct. Création >
Connecteurs bascule les connecteurs sélectionnés (et les nouveaux) entre
Angle droit, Droit (`ShapeRouteStyle` 16, la forme en cellules droite) et Courbe
(`ConLineRouteExt` 2, une `NURBSTo` cubique) ; Insertion > Connecteur choisit le style
et arme l'outil Connecteur. Toutes ces opérations sont des modifications ordinaires annulables.

Limites : le routeur n'est pas celui de Visio (il n'évite que les formes pouvant être placées, voir la section correspondante plus haut ;
pas d'espacement entre connecteurs parallèles, pas de Re-Layout) ; les connecteurs à angle droit et courbes
ne peuvent être ni redimensionnés, ni pivotés, ni retournés (ils changent par leurs extrémités
et leur route) ; les points de connexion ne sont ajoutés et collés que sur des formes 2D locales
de premier niveau, de sorte que les instances de master (dont les points viennent du master) ne peuvent être
ni collées ni modifiées, et que les points hérités ne peuvent qu'être affichés ; des points
ne sont jamais ajoutés aux formes 1D ni aux groupes ; les formules autres que la colle qui lisent les
cellules `Connections` d'une forme bloquent la suppression de ses points ; les valeurs `ShapeRouteStyle` et
`ConLineRouteExt` suivent les constantes documentées de Visio, mais la réouverture par Visio de ces connecteurs, de la colle de point et de la
dénomination `Connections.Xk` n'a pas été vérifiée ; la colle dans les fichiers enregistrés par Visio reste refusée pour les modifications
de géométrie car leurs connecteurs sont des instances de master ; faire glisser un connecteur
avec ses formes collées en conservant la colle n'est pas pris en charge. Affichage > AutoConnect
est décrit dans sa propre section en haut.

La création de rectangle partage désormais les références de style de DocumentSettings de la commande de ligne
et l'admission des styles hérités. Les ID par défaut natifs standard et personnalisés distincts
de ligne, de remplissage et de texte vérifient la géométrie effective du rectangle, la couleur, l'épaisseur de ligne
et les poses. Les six routes navigateur comparent les couleurs et l'opacité de remplissage et de trait non sélectionnés
avec le SVG natif, puis vérifient l'annulation et le rétablissement et le rechargement enregistré.
Les formules de style héritées dépendant de la forme restent refusées. Les autres styles par défaut,
la peinture du texte, les pixels exacts et l'acceptation de la réouverture native dans Office restent non vérifiés.

La commande partagée `create-ellipse` utilise désormais la transformation de boîte du rectangle
et la construction de style par défaut du dessin. Le menu Ellipse et Ctrl+9 utilisent le
même cycle de vie de geste, la même conversion de page et le même allocateur d'ID. Les formules de contrôle
natives de DrawOval sont préservées, et les ellipses locales canoniques alignées sur les axes
peuvent se redimensionner par le recalculateur de dépendances existant. Les références de style standard et personnalisées
vérifient la création, le déplacement et le redimensionnement par le noyau ainsi que, sur les six routes, la création au pointeur,
les contrôles de géométrie, l'annulation et le rétablissement et l'enregistrement/rechargement publics. Les comparaisons d'étendue et de
couleur en SVG natif couvrent les ellipses de base sans mise à l'échelle. Les rapports natifs dessin-page
0,5, 2 et 3 couvrent aussi la création au pointeur de rectangles et d'ellipses et le redimensionnement et le déplacement d'ellipses,
l'historique et le rechargement enregistré sur les six routes. La conversion de page partagée est réutilisée,
et les parties de paquet sans rapport restent identiques à l'octet près. Les gestes de rectangle et d'ellipse
conservent désormais les coordonnées hors papier par la même conversion non bornée
que pour les lignes, au lieu d'écraser les deux coins au bord du papier. Les axes de contrôle arbitraires,
les autres formules, les autres échelles et la création pivotée dans le navigateur, l'aimantation native, les pixels exacts
et l'acceptation de la réouverture native dans Office restent non vérifiés.

La commande partagée `rotate-shape` admet aussi les groupes 2D locaux de premier niveau avérés,
y compris les descendants imbriqués. Des affectations natives de l'angle du parent vérifient un pivot
personnalisé à 30 degrés et un groupe à deux niveaux à 210 degrés avec un rapport
dessin-page de 0,5. Les cellules et formules locales des enfants restent inchangées ; le composeur affine
et le moteur de rendu partagés placent chaque descendant à partir de la transformation modifiée du parent.
L'admission du modèle partagé expose désormais la poignée de pointeur existante et le menu
de quart de tour gauche/droite pour ces arbres de groupes, en plus du contrôle d'angle.
Les retournements restent réservés aux feuilles. Cela réutilise la modification de géométrie atomique existante, la
protection, les dépendances, le moteur de rendu d'aperçu, le worker et les chemins d'historique. Les dépendances de descendants affectées par l'Angle modifié, les masters,
les objets étrangers, les descendants 1D et la colle restent refusés. L'aimantation native et la
sémantique de sélection de groupe, les autres modifications de groupe, les modes d'affichage complexes, la peinture exacte
et l'acceptation de la réouverture native dans Visio restent ouverts.

La commande partagée `rotate-shape` définit l'angle d'une forme 2D locale en radians
par la transaction de géométrie, la protection et le chemin de dépendances existants.
Le contrôle expérimental partagé accepte des degrés et transmet cette commande.
Des rotations natives de rectangles et d'ellipses à 30, -45, 90 et 210 degrés, avec
des rapports dessin-page de 1, 2, 0,5 et 3, comparent les poses en cache et la
géométrie et les styles locaux inchangés. Les six bindings couvrent la modification par contrôle, l'annulation et le rétablissement et
l'enregistrement/rechargement publics. LockRotate local ou hérité et les formules d'angle protégées ou dépendantes
sont vérifiés ; les unités d'angle sont explicites. Les formules d'Angle statiques résolues non protégées
partagent désormais la preuve de dépendances et de cache source du retournement. Des captures natives d'angle absolu et
de quart de tour vérifient le remplacement de formule, y compris une affectation de valeur
actuelle qui change la formule sans changer la pose. Cette modification par l'API est
annulable ; les commandes sans formule et à valeur identique préservent toujours les octets source. Les workflows de contrôle,
de pointeur et de menu utilisent le même chemin de commande et d'historique existant.
Les poignées de rotation au pointeur réutilisent
la géométrie partagée et préservent l'épingle source, y compris pour des pivots décentrés.
L'aperçu en direct utilise le moteur de rendu existant sans modifier la source ni l'historique ;
l'aimantation native et la peinture de l'aperçu restent non vérifiées. Le constructeur de commande de quart de tour
partagé réutilise l'admission des formes locales et la modification de rotation existante.
Dix comparaisons natives de rotation de 90 degrés gauche/droite par forme couvrent des épingles personnalisées,
la normalisation signée, des pages mises à l'échelle et les deux limites de demi-tour. Le menu imbriqué
Position > Rotation des formes utilise désormais le contrôle de menu imbriqué partagé et
achemine les commandes de 90 degrés gauche/droite par le chemin worker et historique existant.
Retourner horizontalement et Retourner verticalement utilisent désormais une seule modification atomique du noyau qui bascule
le drapeau de retournement local et nie l'Angle tout en conservant l'épingle enregistrée. Quatre comparaisons natives
de rectangles et d'ellipses couvrent un pivot personnalisé à 30 degrés et des pages mises à l'échelle
à 210 degrés. Les retournements horizontaux natifs verrouillés et à angle protégé
conservent désormais la cellule Angle d'origine tout en basculant le drapeau de retournement ; les deux formes passent
les comparaisons du noyau et les contrôles de menu, d'historique et d'enregistrement/rechargement des six bindings. Les verrous de rotation
hérités scalaires disposent aussi d'une couverture de régression du noyau. Les drapeaux FlipX/FlipY
protégés conservent désormais leur formule et leur cache tandis qu'un Angle non protégé est nié, ce qui correspond à
quatre autres poses natives de rectangle et d'ellipse. Les retournements entièrement bloqués préservent les octets
source sans partie modifiée. Deux références natives entièrement bloquées (Angle protégé
plus drapeau, et verrou de rotation plus drapeau protégé) vérifient désormais des poses et des octets
source inchangés pour les rectangles et ellipses, y compris des pivots mis à l'échelle ou personnalisés. Les contrôles
de menu des six bindings préservent la génération, l'état propre et les branches d'annulation/rétablissement et signalent
qu'aucun changement n'a eu lieu. Les formules statiques d'Angle et de retournement non protégées utilisent désormais l'évaluateur
de dépendances en lecture seule partagé et la preuve du cache source. Trois captures natives
vérifient le remplacement d'un Angle non nul et des formules de drapeau basculées, et la conservation d'une
formule d'Angle nulle ; des comparaisons de menu, d'historique et d'enregistrement/rechargement sur les six bindings couvrent
ces poses de rectangles et d'ellipses. Les sources dépendantes inconnues ou incohérentes,
les transformations héritées, les groupes, masters et la colle, les gestes de retournement natifs plus larges et
l'acceptation de la réouverture dans Microsoft Visio restent ouverts. Les protections non prouvées sont refusées
au lieu d'être écrasées. Les commandes de rotation natives au clavier,
la rotation de formes groupées, de master, collées et 1D, les cas plus larges d'angle et de formule
et de peinture de texte ou de dégradé, les contours et pixels exacts et l'acceptation de la réouverture native dans Office
restent non vérifiés.

L'affectation native d'une cellule d'extrémité après un remplacement de Width conserve la Width fixe,
ce qui modifie le point médian et l'angle tandis que les extrémités affichées divergent des cellules brutes.
Huit cas natifs enregistrés vérifient la géométrie d'affichage sur six frameworks, le
refus actuel de la commande d'extrémité préservant le modèle et les octets source. La sémantique
du glissement à la souris pour ces sources reste non vérifiée ; il ne s'agit pas d'une parité de modification des
extrémités après un redimensionnement par la cellule Width.

Les remplissages linéaires obliques enregistrés utilisent désormais l'assistant d'extrémité physique partagé plutôt que
la rotation de boîte du SVG natif. La peinture native d'un rectangle à 45 degrés et celle à 225 degrés
sur un rectangle pivoté de 30 degrés respectent les bornes intérieures existantes sur
les six routes, en SVG actif et portable, avec une erreur maximale de quatre niveaux par canal.
Les autres formes et angles, les contours, les pixels exacts et la réouverture native restent ouverts.

Les traits linéaires enregistrés réutilisent désormais l'analyseur, l'échantillonneur et le peintre de dégradé de remplissage.
Les traits natifs horizontaux et verticaux de rectangle à deux ou trois arrêts et
transparence indépendante respectent les bornes d'erreur intérieures existantes sur les six
routes, pour le rendu actif et le SVG portable. Les calques colorés les remplacent par une
peinture de calque unie. Les traits obliques de rectangle à 45 degrés et à 225 degrés
sur une forme pivotée de 30 degrés respectent aussi ces bornes intérieures, avec l'assistant
d'extrémité physique partagé. Les pixels exacts, les contours, les autres angles, formes et groupes,
les pointes de flèche, les directions non linéaires, les contrôles de modification et l'acceptation de
l'enregistrement et de la réouverture natifs restent ouverts.

Les remplissages opaques à deux arrêts enregistrés utilisent désormais le profil sigma/gamma mesuré, et les
remplissages radiaux enregistrés utilisent des rayons circulaires physiques. Le test de référence PNG natif
intérieur présente toujours des différences de canal non nulles ; la transparence et les pixels de bord exacts
restent ouverts. Cette amélioration n'établit pas la parité.

Le test de référence PNG natif des dégradés enregistrés couvre désormais les 68 cas capturés :
52 rectangles (directions 0-12) et 16 remplissages de tracé (direction 13 sur des rectangles,
ellipses, triangles et polygones à encoches), avec deux ou trois arrêts et
une peinture opaque ou translucide, sur six frameworks.
Les coutures de régions internes sont supprimées pour tout remplissage de région. Les bornes d'export natives
sont enregistrées explicitement ; tous les dégradés conservent un avertissement de fidélité raster.
Les remplissages de tracé réutilisent le contour évalué et le moteur de rendu partagé de régions et de dégradés radiaux.
Les erreurs intérieures mesurées des remplissages de tracé restent jusqu'à 10 niveaux de canal, avec une
moyenne inférieure à 2,5. Les courbes au-delà des ellipses canoniques, les trous, les contours décalés,
les topologies concaves plus larges et les comparaisons natives transformées restent ouverts.
La capture étendue ajoute des pentagones, des chevrons, des formes en U et des étoiles. Les 80
cas hors étoiles respectent les bornes de régression existantes ; les six scénarios d'étoiles
restent des échecs de fidélité attendus explicites, avec des erreurs de canal maximales de 43.
Ces échecs sont enregistrés indépendamment des contrôles d'import et de rendu réussis.
Une capture distincte de 32 cas de tracé vérifie la rotation de forme de 30 degrés par rapport aux
poses natives en espace page. Vingt-cinq cas respectent les bornes de régression existantes ; les étoiles
et trois cas de polygones opaques restent des échecs explicites. Les PNG pivotés se calent
sur les étendues de géométrie natives avec un ajustement uniforme, plutôt que sur le cadre différent
de l'export SVG. Les pixels de contour exacts et les rotations et groupes plus larges restent ouverts.

L'état d'implémentation repose sur l'inspection du code source. Les noms de fichiers de test identifient les preuves ; les nombres de réussites actuels et les limites sont consignés dans verification.md. Les fixtures générées et la scène de démo d'origine n'établissent pas la parité visuelle avec Microsoft Visio.

| Capacité                                   | Cible                                                                                                                                                                                                                                                            | État actuel                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                               | Preuves à examiner                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                | Encore manquant                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                               |
| ------------------------------------------ | ---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- | --------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- | --------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- | --------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| Ingestion de paquet VSDX                   | Lecture OPC/ZIP locale sûre                                                                                                                                                                                                                                      | Implémentation initiale                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                   | Core package.ts ; package.test.ts                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                 | Corpus de producteurs plus large, revue de sécurité indépendante                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                              |
| Découverte du format et pages              | Relations, ordre des pages, dimensions                                                                                                                                                                                                                           | Implémentation initiale                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                   | Core parser.ts ; parser.test.ts                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                   | Davantage de fixtures de documents authentiques                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                               |
| Pages d'arrière-plan                       | Résoudre et dessiner les pages d'arrière-plan héritées                                                                                                                                                                                                           | Partiel                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                   | Core getVisioPageLayers ; viewer render-svg.ts                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                    | Comparaisons avec des références Visio ; interactions avec l'échelle de page                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                  |
| Héritage des masters                       | Fusion des cellules et sections du master et de l'instance                                                                                                                                                                                                       | Partiel                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                   | Core shapes.ts et sheet.ts                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                        | Redimensionnement piloté par formule, sémantique complète des masters                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                         |
| Transformations de groupe                  | Systèmes de coordonnées imbriqués, rotation, retournements et modes d'affichage de groupe                                                                                                                                                                        | Partiel                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                   | Core geometry.ts ; groupDisplayMode ; tests d'ordre du moteur de rendu                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                            | Corpus de groupes complexes et rendus de référence                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                            |
| Tracés de base                             | Déplacement, ligne, segments quadratiques/cubiques relatifs                                                                                                                                                                                                      | Partiel                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                   | Core geometryPaths dans geometry.ts                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                               | Corpus complet de conformité de la géométrie                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                  |
| Ellipses et arcs                           | Géométrie native en cache d'arcs et d'ellipses                                                                                                                                                                                                                   | Partiel                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                   | Core geometry.ts ; geometry.test.ts                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                               | Cas dégénérés et images de référence                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                          |
| NURBS, splines, polylignes                 | Toutes les formes de lignes Geometry de Visio                                                                                                                                                                                                                    | Partiel : polylignes, splines en cache et approximation NURBS bornée                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                      | Core geometry.ts ; tests analytiques littéraux/splines ; vraie fixture NURBS en amont                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                             | Formes périodiques/non bloquées, expressions, bornes d'erreur globales et fixtures de splines natives                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                         |
| Styles de ligne et de remplissage          | Styles complets, motifs, dégradés et opacité                                                                                                                                                                                                                     | Partiel : bouts/tirets en cache, dégradés de thème et dégradés linéaires, radiaux et rectangulaires enregistrés qui suivent la rotation de la forme, motifs orthogonaux classiques natifs 25-30, motifs à régions triangulaires 31-35 et motifs radiaux 36-40 ; tuiles de hachures natives 2-24 avec alpha d'avant-plan et d'arrière-plan séparés ; axes de hachures alignés sur la page, phase native par quart de tour et bords nets ; motifs de ligne et de remplissage issus de masters                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                               | Tests core de style/racine et de dégradé horizontal généré ; dix vrais dégradés de thème ; six vrais traits de motif 23 ; tests de peinture SVG ; tests de peinture de calque et de dégradé de remplissage hérité ; dégradés classiques natifs à deux et trois arrêts ; 46 pages de motifs natives, tests exacts de tuiles RGBA et comparaisons intérieures actif/export sur les six routes ; 23 pages natives en quart de tour et 23 mises à l'échelle ; 46 pages natives à retournement X/Y de forme unique et 92 pages de groupes à deux niveaux en quart de tour/réfléchis avec comparaisons intérieures exactes actif/export sur les six routes ; régressions de l'affine partagé et de la transformation des hachures ; dix pages radiales natives opaques/translucides et dix pages de dégradés de région avec 240 comparaisons exactes pleine page actif/export ; dégradés natifs enregistrés à 90/270 degrés avec espaces réservés de thème hérités ; comparaisons historiques en SVG natif opaque à 30 degrés et translucide à 225 degrés, remplacées par la projection physique en PNG natif pour les remplissages obliques enregistrés ; sept préréglages radiaux modernes et cinq préréglages rectangulaires modernes avec comparaisons natives opaques/translucides | Égalité au pixel des hachures obliques (des écarts d'un octet par canal subsistent), transformations de groupes imbriqués plus larges, redimensionnement et placement des retournements obliques, dégradés de région plus larges pour les groupes et formes pivotées, dégradés enregistrés transformés plus larges, remplissages et effets suivant le tracé et modification/enregistrement/réouverture natifs                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                 |
| Pointes de flèche                          | Toutes les variantes d'extrémité de connecteur                                                                                                                                                                                                                   | Partiel : codes 1-7 et 9 ; géométrie ouverte native et codes remplis droits 2, 4, 5, 6 avec normalisation mesurée de l'échelle de page et de dessin ; les glyphes gardent leur taille sur les lignes courtes, fermées et à plusieurs lignes Geometry, et les sections pouvant être remplies n'en ont aucun ; extrémités de ligne issues de masters                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                        | Viewer arrowheads.ts ; marqueurs SVG                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                              | Direction des extrémités qui se chevauchent sur les arcs courts, codes restants, corpus d'échelles de page plus large et corpus de pixels navigateur                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                          |
| Connecteurs et colle                       | Connectivité, routage, colle dynamique                                                                                                                                                                                                                           | Partiel : modèle en lecture ; l'outil Connecteur crée des connecteurs à angle droit (par défaut), droits ou courbes avec colle native forme à forme ou point à point qui suivent les formes déplacées, redimensionnées, pivotées ou supprimées ; l'outil Point de connexion ajoute et supprime des points ; les extrémités se recollent                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                   | Modèle de connexion de page du core ; edit-connector*.ts, edit-connection-points.ts, connector-route.ts et leurs tests ; viewer-connector-tool.ts, viewer-connection-points.ts, viewer-connector-routes.ts et leurs tests ; connectors.spec.ts                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                    | Parité du routeur de Visio (évitement d'obstacles, sauts de ligne, Re-Layout), colle sur groupes/masters, modifications de colle enregistrées par Visio, réouverture native                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                   |
| Formules ShapeSheet                        | Recalcul et dépendances                                                                                                                                                                                                                                          | Partiel : recalcul numérique borné des dépendances pour les modifications de géométrie admises et caches numériques locaux de numéro/nombre de pages lors des modifications de pages                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                      | Tests core formula, edit-recalculate et de revue indépendante                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                     | Graphe de paquet/master/thème délimité, fonctions dynamiques et conformité native                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                             |
| Texte                                      | Exécutions, marges, orientation, paragraphes et mise en page                                                                                                                                                                                                     | Partiel : exécutions riches, retour à la ligne, espacement, RTL et puces ; alpha de couleur de caractère quantifié à l'octet                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                              | Modèle de paragraphe du core ; tests bornés de mise en page du texte et des paragraphes ; transparence native des caractères et régressions SVG/instantané partagées                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                              | Métriques de police exactes de Visio, tabulations, typographie avancée et comparaisons avec des références                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                    |
| Thèmes et styles                           | Couleurs de thème, variantes et héritage                                                                                                                                                                                                                         | Partiel : enregistrements de thème sélectionnés, caches de style racine explicites, modifications de Styles rapides qui s'en résolvent, et thèmes intégrés et variantes par page (onglet Création)                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                        | Résolveur de thème du core ; couleurs/dégradés en amont ; régressions de cache racine épinglées par hachage                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                       | Caches manquants, variantes/polices/effets de thème complets et équivalence avec la référence native                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                          |
| Images et données étrangères               | Raster, vectoriel, OLE et objets étrangers                                                                                                                                                                                                                       | Partiel : insertion et rendu de PNG/JPEG/GIF, BMP, TIFF, SVG statique et EMF classique borné, découpés selon la section Geometry que désigne ClippingPath                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                 | Aller-retour du core, insertion d'image dans le navigateur, corpus de sécurité et sondes Visio 16.0 BMP/TIFF/EMF                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                  | Enregistrements EMF non pris en charge, EMF+/WMF, OLE, réouverture SVG native et variantes raster non testées                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                 |
| Calques                                    | Visibilité, verrous, couleurs et paramètres d'impression                                                                                                                                                                                                         | Partiel : contrôles d'affichage partagés, visibilité bornée (une forme est affichée tant que l'un de ses calques l'est ; les indicateurs d'impression s'appliquent au papier, au PDF et au PNG comme dans Visio), couleurs et transparence de calque telles que Visio 16 les peint                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                        | Core layer-paint.test.ts et layer-paint-native.test.ts ; tests de rendu et d'instantané partagés ; API des six bindings                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                           | Modification de la couleur d'un calque ; réouverture native du nouveau corpus de peinture                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                     |
| Données de forme et hyperliens             | Propriétés, graphiques de données et liens                                                                                                                                                                                                                       | Partiel : données en cache, métadonnées d'hyperlien protégées, modification locale de Lien et d'info-bulle avec suivi par Ctrl+clic ; Définir les données de forme (ajout, modification et suppression de lignes Property typées : chaîne, nombre, booléen, date, listes fixes et variables, sur des formes locales et des instances de master de premier niveau) ; Données > Importation rapide et Importation personnalisée d'un CSV ou classeur local (première feuille ou feuille choisie, plage facultative, ligne d'en-tête) par le chargeur xlsx partagé, enregistrés comme parties DataRecordSets (recordsets.xml, parties de données de rowset ADO, relations et types de contenu) avec des liens RowMap ; la fenêtre Données externes avec liaison par glisser-déposer, Lier aux formes sélectionnées, Lier automatiquement par une colonne clé correspondant au texte ou au nom de la forme, Dissocier et Supprimer ; Tout actualiser par la colonne d'identifiant unique (ordre des lignes si aucune n'a été choisie), en signalant les formes dont la ligne a disparu, par un handle File System Access quand le navigateur en fournit un, sinon en choisissant de nouveau le fichier ; Graphiques de données sous forme de formes simples et de mise en forme : les légendes de texte, barres de données et cercles d'icônes sont des formes marquées distinctes, Position, Configurer et Espacement automatique redessinent les graphiques générés à partir du champ, de la position et de la plage dont ils se souviennent, Couleur par valeur change le remplissage de la forme et mémorise l'ancien, Supprimer les graphiques de données, et une légende verticale groupée                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                              | Tests d'aller-retour core des données de forme et des jeux de données (edit-shape-data.test.ts, edit-data.test.ts, data-table.test.ts, data-graphics.test.ts) ; viewer-data.test.ts ; data.spec.ts                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                | Sous-adresses externes, cadres, liens sur les instances de master ; suppression des lignes de données de forme héritées d'un master ; les lignes lues par des formules sont refusées ; la connexion de données enregistrée nomme le fichier source mais pas son dossier, si bien que Visio ne peut pas actualiser la source lui-même, et l'acceptation par Microsoft Visio des DataRecordSets et de la connexion écrits n'est pas vérifiée ; Lier les données ouvre la fenêtre Données externes plutôt que l'assistant de sélection de données de Visio ; la sortie de Data Visualizer n'est pas vérifiée par rapport à Visio, et Champs de graphique de données et Graphiques de données avancés ne modifient que les graphiques marqués de cette visionneuse ; les masters de graphiques de données de Visio (légendes, barres de données et jeux d'icônes qui suivent leur forme) ne sont pas écrits, de sorte que les graphiques de la visionneuse ne bougent pas avec la forme et ne sont pas mis à jour à l'actualisation tant qu'ils ne sont pas réappliqués ; légendes horizontales ; les types durée et devise sont en lecture seule |
| Stencils et légendes                       | Plus de formes, Formes rapides, fichiers de stencils et légendes                                                                                                                                                                                                 | Partiel. Plus de formes ouvre des stencils intégrés avec des ShapeSheets originaux (Formes de base de l'organigramme et Formes de flèches, `stencils.ts` et `stencil-shapes.ts`) ; chacun s'ouvre comme une section réductible et fermable de la fenêtre Formes, se recherche depuis Rechercher et se dépose par le même chemin d'insertion et le même Style rapide par défaut que les Formes de base. Formes rapides affiche les premiers masters de chaque stencil ouvert, modifiables avec Ajouter à / Retirer de Formes rapides ; les stencils ouverts et Formes rapides persistent par navigateur dans localStorage. Insertion > Légende (Rectangle, Arrondi, Ovale, Texte seul) ajoute une zone de texte User.msvStructureType = "Callout" et un connecteur de repère droit collé à elle et à la forme sélectionnée avec la colle dynamique du core, de sorte que le repère suit l'une ou l'autre forme ; supprimer la légende supprime son repère                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                  | stencils.ts, stencil-shapes.ts, stencil-catalog.ts, shapes-sections.ts, edit-diagram-parts.ts ; stencils.test.ts, shapes-sections.test.ts, viewer-diagram-parts.test.ts, diagram-parts.spec.ts                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                    | Stencils binaires hérités (.vss ; les fichiers .vssx, .vstx et .vsdx sont lus) ; comportements complets des masters natifs, modification visuelle et en texte enrichi des masters, et persistance automatique de Mes formes ; certaines courbes sont des polylignes ; le repère de légende est un connecteur distinct, pas une partie d'un master de légende, et les formules Relationships DEPENDSON(3/6) ne sont pas écrites ; non rouvert dans Visio                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                       |
| Conteneurs et couloirs                     | Relations et mise en page des conteneurs                                                                                                                                                                                                                         | Partiel. Insertion > Conteneur (Classique, Simple, Bannière, Pointillé) et le menu de forme Conteneur enveloppent les formes de premier niveau sélectionnées (ou en ajoutent un vide) dans une seule modification `insert-container` du core annulable : une feuille 2D locale avec User.msvStructureType = "Container", une bande d'en-tête et une marge autour des membres, placée derrière eux. Faire glisser le conteneur déplace ses membres dans la même transaction ; le supprimer les conserve. L'appartenance est écrite sous la forme de Visio : la cellule Relationships du conteneur est SUM(DEPENDSON(1, Sheet.N!SheetRef(), ...)), chaque membre porte en retour DEPENDSON(4, Sheet.C!SheetRef()), et les lignes User msvStructureType, msvSDContainerMargin et msvSDContainerResize (ainsi que le propre ooxmlContainerHeading de l'éditeur) portent le comportement ; l'ancienne ligne privée ooxmlContainerMembers est toujours lue. Une forme déposée ou déplacée entièrement dans un conteneur rejoint le plus interne, un membre dont le centre en sort est retiré, et le conteneur s'agrandit pour contenir ses membres avec sa marge (msvSDContainerResize 1 agrandit, 2 ajuste au plus juste, 0 le laisse) dans la même transaction annulable (modifications `reconcile-containers` et `set-container-members` du core) ; supprimer un membre ou un conteneur élague les liens                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                     | edit-diagram-parts.ts, shape-structure.ts, ui/diagram-parts.ts, viewer-diagram-parts.ts ; edit-diagram-parts.test.ts, ui/diagram-parts.test.ts, viewer-diagram-parts.test.ts, diagram-parts.spec.ts                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                               | Les types DEPENDSON (corrigés le 2026-10-30 à 1 sur le conteneur, 4 sur un membre, confirmés par COM) et les valeurs de redimensionnement, la bande d'en-tête suit l'échelle du cadre au lieu de garder sa hauteur, seuls les conteneurs ordinaires non pivotés se redimensionnent, redimensionner le conteneur lui-même ne change pas l'appartenance, listes et couloirs, formules de conteneur ; 2026-10-29 : un conteneur inséré par le core (et un conteneur vide) s'est ouvert dans Visio 16.0 build 20527 sans réparation et la géométrie de son cadre correspondait à nos cellules en cache (203 cellules, écart maximal 0) et a survécu à un Enregistrer sous et une réouverture dans Visio ; il n'a pas été vérifié si Visio le reconnaît comme un conteneur (l'appartenance est la ligne User non native) ni le comportement du conteneur, comme le déplacement des membres, voir les [contrôles natifs de la famille de modifications](/verification#native-visio-edit-family-checks-2026-10-29)                                                                                                                                   |
| Recherche de texte dans le document        | Rechercher et parcourir le texte correspondant du diagramme                                                                                                                                                                                                      | Partiel : recherche littérale bornée dans les formes visibles sur toutes les pages                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                        | Tests partagés du contrôleur/index/UI et intégration native des six bindings                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                      | Mise en évidence par occurrence, expressions régulières, collation linguistique, recherche dans les données de forme et comparaison de visibilité native                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                      |
| Navigation entre les pages                 | Onglets de pages Visio en bas, Ctrl+Page préc./suiv. et état « Page N sur M »                                                                                                                                                                                    | Partiel : onglets de pages partagés, insertion de page vierge, boîtes de dialogue Réorganiser les pages, Renommer la page et Supprimer la page avec annulation/rétablissement                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                             | Tests core edit-pages, edit-page-order, edit-page-rename, edit-page-delete et edit-page-formulas ; page-insertion.test.ts de l'UI partagée ; page-insertion.spec.ts navigateur des six bindings ; scripts de réouverture native Visio                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                             | Option de renumérotation à la suppression et valeurs par défaut de remplacement de modèle/langue ; formules de page générales héritées/chaîne/contexte de rendu d'arrière-plan ; corpus de paramètres de page natifs plus large                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                               |
| Mise en page et arrière-plans              | Création > Mise en page, Arrière-plans, Bordures et titres et Affichage > Sauts de page                                                                                                                                                                          | Partiel : orientation, formats standard, Ajuster au dessin, croissance Auto Size vers la droite et le haut, boîte de dialogue Mise en page (papier, taille, échelle du dessin, propriétés de page), arrière-plans VBackground, bordures et titres en texte brut, lignes de saut de page                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                   | Core edit-page-setup.test.ts, edit-page-decoration.test.ts ; UI viewer-page-setup.test.ts ; navigateur page-setup.spec.ts                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                         | Réouverture native, masters d'arrière-plan et titres PAGENAME de Visio, croissance Auto Size vers la gauche et le bas, modification des marges et du zoom d'impression, origine des tuiles de Visio                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                           |
| Zoom et ajustement                         | Curseur de zoom de la barre d'état de Visio, Ajuster à la fenêtre (Ctrl+Maj+W), Largeur de page, 100 %, Ctrl+molette                                                                                                                                             | Implémentation initiale : curseur de zoom ooxml-ui partagé, groupe Zoom du ruban Affichage et fenêtre flottante Panoramique et zoom (miniature de page, contour de la zone visible, clic ou glissement pour le panoramique, touches fléchées, zoom Ctrl+molette, et son propre curseur de zoom de 10 % à 800 % synchronisé avec le dessin et la barre d'état), plus le tactile : zoom par pincement à deux doigts autour du point médian avec panoramique à deux doigts (min 10 %, max 800 %), panoramique à un doigt sur le papier vide, toucher pour sélectionner, appui long puis relâchement pour le menu contextuel de la forme, un rayon de sélection plus large au doigt pour les connecteurs et lignes fins, des poignées plus grandes avec un pointeur grossier, et touch-action none sur la fenêtre de dessin (viewer-touch-gestures.ts, viewer-touch-math.ts, viewer-touch-hit.ts)                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                             | viewer-element.ts ; viewer-commands.ts ; viewer-pan-zoom.ts ; viewer-chrome.test.ts ; viewer-pan-zoom.test.ts ; visio-toolbar.spec.ts ; task-windows.spec.ts                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                      | Préréglages de la boîte de dialogue Zoom, redimensionnement du contour de Panoramique et zoom pour zoomer, pincement sur la miniature de Panoramique et zoom, les flèches de connexion automatique tactiles, gestes de balayage et performances sur les grands diagrammes                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                     |
| Commandes du ruban et de la barre d'outils | Fenêtre Microsoft Visio : backstage Fichier, barre d'accès rapide, onglets Accueil, Insertion, Création, Données, Processus, Révision, Affichage et Aide, Tell me, fenêtre Formes, menus contextuels, barre de pages et barre d'état, avec les raccourcis natifs | Partiel. La mise en page suit une capture de Visio 16 : onglets, groupes, commandes grandes et sur trois rangées, menus déroulants et fractionnés, lanceurs de boîtes de dialogue ; backstage Fichier ; Dites-nous ce que vous voulez faire (Alt+Q) sur toutes les commandes du ruban avec leur emplacement ; KeyTips (Alt, puis des lettres) sur les onglets et les deux niveaux d'Accueil et d'Affichage ; la fenêtre Formes avec le stencil Formes de base et une bande Formes réduite qui la rouvre ; menus contextuels de formes et de pages ; onglets de pages avec Toutes les pages et Insérer une page ; le bouton Mode Présentation dans la barre d'état. Fonctionnel : mise en forme bornée d'Accueil et des exécutions mixtes, la galerie Styles rapides et les préréglages Effets > Ombre, Reproduire la mise en forme (remplissage, ligne et texte ; pas de dégradés ni d'effets) et Modifier la casse, duplication de source et presse-papiers de formes de la visionneuse, ordre des formes, multi-sélection, suppression atomique et alignement/répartition (voir plus haut), Annuler/Rétablir, outil Pointeur avec déplacement de sélection 2D locale et sélection au lasso, outil Connecteur (Ctrl+3, connecteurs à angle droit, droits ou courbes avec colle forme à forme ou point), outil Point de connexion (Ctrl+Maj+1), Affichage > Points de connexion, Création > Connecteurs et Insertion > Connecteur, outils de dessin Rectangle, Ellipse, Ligne, Forme libre, Arc et Crayon, Outil Texte de taille fixe et tous les masters des Formes de base (Ellipse et Cercle comme ellipses natives, les autres comme contours de lignes locaux issus de `basic-shapes.ts` ; les courbes du Cylindre sont des polylignes et les ShapeSheets de master propres à Visio ne sont pas reproduits), Modifier la forme (la galerie Accueil > Édition des Formes de base, activée pour exactement une forme 2D locale de premier niveau : ses sections Geometry sont remplacées par la modification `change-shape` du core, en conservant la position, la taille, la rotation, les retournements, le texte et la mise en forme, avec Rounding défini pour le rectangle arrondi et effacé sinon ; Ellipse et Cercle utilisent la ligne Ellipse native et gardent la taille propre de la forme ; les instances de master, groupes, lignes et connecteurs 1D, images, formes collées, formes avec poignées de contrôle, LockReplace ou LockVtxEdit, et contours lus par d'autres formules sont refusés avec leur motif ; le remplacement de master propre à Visio, qui échange le master et son ShapeSheet, n'est pas reproduit et les formes modifiées n'ont pas encore été rouvertes dans Visio), Insérer une zone de texte et une page vierge, Modifier le texte, Données de forme, Rechercher, Propriétés du calque, Règle, Grille, Volets Office, Panoramique et zoom, préréglages de zoom, Ajuster à la fenêtre, Largeur de page, Mode Présentation (F5, diaporama en lecture seule page par page), Plein écran, Fichier Nouveau dessin vierge, Ouvrir, Enregistrer et Enregistrer sous (copie VSDX), Exporter en SVG, Imprimer la page actuelle, Fermer, Infos, Compte (éditeur de profil ooxml-ui partagé, stocké sur cet appareil) et Options Visio (boîte de dialogue d'options ooxml-ui partagée ; Nom d'utilisateur et Initiales pris en compte, tout autre paramètre désactivé avec son motif). Toute autre commande, tout autre master et toute autre page sont visibles, désactivés et nomment la capacité manquante. Composé d'éléments ooxml-ui partagés, dont la rangée d'onglets du ruban, le backstage Fichier, l'aperçu avant impression, la barre Rechercher et les règles | ribbon*.ts, backstage.ts, viewer-backstage.ts, viewer-options.ts, viewer-tell-me.ts, viewer-options.test.ts, shapes-window.ts, viewer-stencil.ts, ribbon-change-shape.ts, viewer-change-shape.ts, edit-change-shape.ts, viewer-context-menu.ts, viewer-commands.ts, viewer-presentation.ts, viewer-ruler.ts ; viewer-chrome.test.ts, viewer-commands.test.ts, viewer-presentation.test.ts, shapes-window.test.ts, viewer-change-shape.test.ts, edit-change-shape.test.ts, visio-toolbar.spec.ts. Création et suppression d'un rectangle rouvertes dans Visio 16 par COM avec PinX/PinY/Width/Height exacts ; les autres masters des Formes de base n'ont pas encore été rouverts dans Visio                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                       | Interopérabilité native du presse-papiers et admission plus large du presse-papiers, mise en forme avancée du texte, polices et effets de thème, effets de biseau et 3D, groupement et admission plus large de la disposition, Modifier la forme pour les instances de master et les commandes restantes d'Insertion, Création, Processus et Révision nécessitent de nouvelles commandes de modification du core. Manquent aussi : l'export PDF vectoriel ou à texte sélectionnable (l'export PDF est composé de pages en image), l'aide intégrée, l'admission de gestes sur le canevas plus large et la modification visuelle des masters. Les sauts de page fonctionnent                                                                                                                                                                                                                                                                                                                                                                                                                                                                    |
| Sélection de formes                        | Identifier les formes par page et ID de forme                                                                                                                                                                                                                    | Multi-sélection ordonnée immuable, bascules additives au pointeur/clavier, Tout sélectionner, Échap et première sélectionnée comme principale ; état et événements natifs des six bindings                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                | Sélection limitée à la page, focus itinérant, tests de cycle de vie et workflows navigateur de mise en forme/disposition sur les six bindings                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                     | Sélection au lasso, audit des technologies d'assistance et audit inter-navigateurs plus large                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                 |
| Intégration aux frameworks                 | Un seul moteur de rendu pour tous les frameworks hôtes                                                                                                                                                                                                           | Six adaptateurs natifs fins avec tests de cycle de vie                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                    | Contrôles d'exécution React/Vue/Angular/Svelte/Solid/vanilla ; contrôles SSR/hydratation sélectionnés                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                             | Empaquetage autonome, matrice inter-navigateurs et de versions de pairs historiques                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                           |
| Modification et historique                 | Déplacer, redimensionner, styliser, texte, annuler/rétablir                                                                                                                                                                                                      | Texte brut expérimental et création/déplacement/redimensionnement/suppression de formes 2D locales de premier niveau admises (création de rectangles et d'ellipses canoniques), création/déplacements de lignes droites locales non collées, redimensionnement par la cellule Width et modifications d'extrémités par API/pointeur, suppression de lignes locales non référencées, plus commandes locales de rotation/quart de tour/retournement (y compris les formules de transformation statiques avérées), déplacements bornés d'instances de master primitives avec épingles locales explicites, mise en forme locale bornée/ordre d'empilement, alignement/répartition en multi-sélection, redimensionnement en multi-sélection, redimensionnement de groupe local plat (huit poignées, ResizeMode 0-2) et suppression atomique avec annulation/rétablissement                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                      | API atomique, contrôles de géométrie partagés, transfert des six bindings et tests de modification dans Chrome ; corpus du core : 12 instances de master admises dans quatre fichiers, 59 refus sur 71 analysés                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                   | Visio 16.0 natif, 2026-10-29 : 23 cas de modification réussis (plus 3 refus volontaires du core) sur le document de référence complet créé par Visio et 22 sur le plat s'ouvrent sans réparation, se relisent égaux et se recalculent égaux (déplacement, redimensionnement, mise en forme et disposition d'instances de master ; déplacement et redimensionnement de formes collées avec suivi du connecteur ; duplication et suppression de ligne collée ; géométrie, groupe, multi-sélection, conteneur). La suppression de master, les modifications de groupe au-delà de la rotation et du redimensionnement, les dispositions de connecteurs hors du sous-ensemble de colle itinérante enregistré, les dépendances de paquet non prises en charge, le texte enrichi et la fidélité au pixel restent non pris en charge ou non vérifiés                                                                                                                                                                                                                                                                                                  |
| Enregistrement natif et aller-retour       | Enregistrer un VSDX modifiable en préservant les parties inconnues                                                                                                                                                                                               | Export expérimental d'une copie VSDX locale pour les modifications de texte, de géométrie, de mise en forme et d'ordre admises                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                            | Tests core de préservation atomique, de dépendances et de sûreté indépendante ; modifications isolées dans un worker, historique borné et copies téléchargées explicites. Les paquets signés et à macros sont rejetés                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                             | Écrivain général, texte enrichi et fidélité native générale ; réouverture native Visio 16.0, recalcul des formules et passage Enregistrer sous en copie pour les familles de modifications enregistrées le 2026-10-29 (dossier de vérification) ; la suppression fige les cellules qui lisent une forme supprimée comme Visio (native-delete-*.json)                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                          |
| Export et impression                       | SVG, images, PDF et mise en page d'impression                                                                                                                                                                                                                    | Partiel : export SVG, Fichier > Imprimer de la page courante sur une seule feuille (sans découpage ni paramètres d'imprimante enregistrés) et artefacts d'impression immuables bornés                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                     | API d'export/instantané partagées, tests de handle des six bindings, instantané réel de quatre pages et tests de pixels raster                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                    | Cadres/boîtes de dialogue d'impression, paramètres d'imprimante/calque enregistrés, sortie PNG/PDF, polices intégrées et comparaison native                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                   |
| VSD hérité et autres formats Visio         | VSD, VDX, stencils, modèles, macros                                                                                                                                                                                                                              | Aperçu VSD v11 binaire borné via ole2                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                     | Distribution par signature d'octets ; transformations explicites de page/forme, géométrie de déplacement/ligne et texte brut avec styles de repli diagnostiqués. La source héritée est conservée, avec modification/export VSDX désactivés.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                       | Versions binaires plus anciennes, groupes/masters, mise en forme riche, géométrie complexe, fidélité native de Visio, VDX, stencils, modèles et macros                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                        |
| Collaboration et commentaires              | Modification partagée avec état durable                                                                                                                                                                                                                          | Partiel : Fichier > Partager démarre une session en direct (ooxml-core/collab, Yjs) entre les fenêtres de ce navigateur via BroadcastChannel, et un hôte définit la propriété `collaboration` pour partager entre appareils par son propre serveur y-websocket, fournisseur, session Yjs ou WebRTC. Les pages, formes (jusqu'aux cellules, lignes et sections), connecteurs, masters et images fusionnent élément par élément (`ooxml-core/visio/collab`) ; les autres parties du paquet sont partagées entières, la dernière écriture l'emportant par partie. Annuler et rétablir n'agissent que sur les modifications de cette fenêtre. Les curseurs et sélections en direct, `authToken` et la réécriture par le propriétaire (`onWriteBack`) existent ; les collaborateurs s'affichent avec l'élément de présence ooxml-ui partagé                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                    | core collab/mapping.test.ts et collab/session.test.ts ; viewer-share.test.ts, viewer-collaboration.test.ts, viewer-presence.test.ts ; viewer-write-back.ts                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                        | Un serveur hébergé (à apporter soi-même), la fusion au sein d'une même forme (deux modifications d'une cellule ne gardent qu'une valeur), l'analyse incrémentale des modifications distantes, les commentaires en fil et en direct (les commentaires sont enregistrés dans le fichier ; voir plus haut), des rôles au-delà du simple conseil (un serveur doit les imposer). Voir collaboration.md                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                             |
| Parité visuelle avec Visio                 | Équivalence mesurée sur des documents réels                                                                                                                                                                                                                      | Non établie ; corpus réel en cours de comparaison                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                         | 19 dessins en amont importés ; des comparaisons secondaires avec les miniatures intégrées révèlent des écarts                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                     | Rendus de référence complets, polices/paramètres, fidélité mesurée et revue manuelle                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                          |
| Arrondi des angles                         | Géométrie contiguë arrondie                                                                                                                                                                                                                                      | Partiel : lignes droites à tout angle, ouvertes ou fermées, avec les rayons de Visio                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                      | 31 contours relevés dans Visio 16 (`corner-rounding-native.test.ts`) ; régressions analytiques ; cinq rectangles 60973 et sept connecteurs (18 angles en cache)                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                   | PolylineTo compressé et arrondi de tracés mixtes/courbes ; rerouting en direct et comparaison visuelle native plus large                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                      |
| Échelles du dessin et de la page           | Unités physiques natives de la page et du dessin                                                                                                                                                                                                                 | Partiel : géométrie de la page et des formes normalisée ; l'insertion au pointeur reconvertit en pouces de dessin                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                         | Core page-scale.test.ts ; UI page-scale.test.ts ; six pages natives Visio                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                         | Corpus natif de groupes/images/arrière-plans plus large ; fermeture des dépendances de modification native ; pixels navigateur                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                |

## Preuves requises {#evidence-required}

1. Des documents authentiques créés par Visio et un corpus de compatibilité représentatif.
2. Des rendus de référence Visio versionnés avec les polices et paramètres de page.
3. Des comparaisons mesurées de la géométrie, du texte, des connecteurs et des styles.
4. Des tests complets de modification, d'enregistrement et de réouverture dans Microsoft Visio.
5. La préservation des parties XML et des relations inconnues.
6. Des tests d'interaction et d'accessibilité inter-frameworks et inter-navigateurs.

Les avertissements sont utiles mais non exhaustifs. L'absence de diagnostics n'est pas une garantie de fidélité.

## Références {#references}

- [Référence du format de fichier Microsoft](https://learn.microsoft.com/en-us/office/client-developer/visio/visio-file-format-reference)
- [Introduction à VSDX](https://learn.microsoft.com/en-us/office/client-developer/visio/introduction-to-the-visio-file-formatvsdx)
- [MS-VSDX](https://learn.microsoft.com/en-us/openspecs/sharepoint_protocols/ms-vsdx/50c23601-c943-4ff2-b4a1-02445f52daf0)
- [Moteur](https://github.com/ChristopherVR/ooxml), implémenté dans ce dépôt sous `src/core/visio` (l'UI du visualiseur est `src/ui/src/visio`).

## Graphiques créés comme instances de masters, 2026-10-31 {#created-charts-as-master-instances-2026-10-31}

- **Instances des masters cachés de Visio.** `create-swimlanes` (les modèles de départ de Fichier > Nouveau et les commandes
  d'insertion de couloirs) ajoute désormais CFF Container, Swimlane List, Phase List, Swimlane et Separator au
  dessin (cachés, `MasterType` 34, `cff-author.ts`) et chaque modification touchant une
  page interfonctionnelle marque le cadre, les listes, les couloirs et les séparateurs avec ces masters
  (`edit-swimlane-stamp.ts`), y compris les couloirs et séparateurs insérés plus tard. La page est reliée
  à chaque master qu'elle utilise.
- **Pourquoi la relation de page compte.** Constaté avec Visio 16 par COM : une instance d'un master
  auquel la page n'a aucune relation est silencieusement abandonnée quand Visio charge la page (tout le graphique
  disparaissait). Dichotomie sur quinze variantes de la partie des masters, de l'entrée, des ID, des noms et des cellules
  d'instance ; seule la relation de page importait. `edit-master-instance.ts` le faisait déjà pour
  les dépôts de stencils.
- **Vérifié avec Visio 16 (COM, lecture seule).** Les deux modèles de départ s'ouvrent sans réparation ; les masters sont
  listés comme cachés ; les formes sont nommées `CFF Container.50`, `Swimlane List.51`, `Swimlane.10`, chacune avec
  son master ; le conteneur signale les deux listes comme membres, la Swimlane List signale les couloirs
  dans l'ordre, et `User.numLanes`, `visCFFStyle`, `CFFVertical` et `msvSDListDirection` se relisent.
- **Comment l'éditeur les traite.** Les masters sont créés ici, non copiés depuis Visio : ils portent
  les noms de Visio et les lignes User de structure, mais aucune de ses formules, de sa géométrie ni de ses
  sous-formes d'en-tête. Chaque instance conserve toutes ses cellules, de sorte que les chemins de modification de formes simples existants
  restent inchangés : la marque est levée quand une transaction charge les pages et remise avant leur
  enregistrement, et les masters écrits par ce paquet ne répondent à aucun rôle pour les chemins des graphiques construits par Visio
  (`CffMasterSet.roleOf`), de sorte que seuls `authoredId` et `authoredPart` les voient.
- **Toujours ouvert.** Le propre complément de Visio (Insérer un couloir, gestion des dépôts) agissant sur un graphique
  construit par l'éditeur n'a pas été exercé : il nécessite l'UI de Visio, qui n'est pas pilotée ici, et les
  masters créés n'ont pas les formules sur lesquelles ce complément peut s'appuyer. Les graphiques enregistrés avant ce changement ne gagnent les
  masters que lorsqu'ils sont recréés. Les phases (Insérer une phase), les options (titre, style, étiquettes)
  et la Direction d'un graphique construit par Visio restent refusées, comme avant.

## Phases et options de graphique, 2026-10-31 {#phases-and-chart-options-2026-10-31}

- **Insérer un séparateur sur un graphique construit par Visio.** Le nouveau séparateur est une copie de celui dont la phase
  contient le point de dépôt (nouveaux ID et GUID, même master, mêmes `Relationships` vers la Phase List) et prend
  la partie de cette phase jusqu'au point de dépôt ; le séparateur qui s'y trouvait garde le reste. La
  Phase List les nomme dans l'ordre, le nouveau en premier. La copie vient de l'observation de Visio 16 : avec
  `Application.EventsEnabled` activé, déposer un master Separator par COM fait mettre en page la Phase List par le
  complément Cross-Functional (`CFF14`, `/cmd=20001`), et les fichiers enregistrés se trouvent dans
  `__fixtures__/cross-functional-native-*.vsdx`. Les phases sont bord à bord, chacune aussi large que
  sa phase avec la ligne de séparation à son bord droit ; seule la première porte `FirstHeadingExtend`
  sur les en-têtes de couloirs. `edit-swimlane-cff.test.ts` rejoue le dépôt et chaque cellule que Visio a
  modifiée correspond (la seule différence est le remplissage de thème que le dépôt a pris). Sans point de dépôt, la
  phase la plus large est coupée au milieu ; une phase ne devient jamais plus étroite que 0,4 po.
- **Options.** Style, Afficher la barre de titre, Afficher la barre de séparation et Faire pivoter les étiquettes de couloir définissent les propres
  cellules de Visio (`visCFFStyle`, `visShowTitle`, `visShowPhase` sur le cadre, `visRotateLabel` sur la
  Swimlane List, en nombres simples) et les instances sont recalculées à partir des formules des masters.
  `cff-recalc.ts` résout désormais `CONTAINERSHEETREF(...)!` et `LISTSHEETREF()!` par les relations
  de la forme, lit `INT(INDEX(n,"a;b;c"))` et prend le `LineWeight` à thème d'une partie dans son groupe,
  ce qui reproduit la cascade de styles. Comparé aux fichiers enregistrés de Visio pour chaque option : style, en-têtes de phase
  et insertion de phase correspondent sur chaque cellule ; la barre de titre et les étiquettes pivotées correspondent, sauf les caches d'en-tête qui contiennent une hauteur de texte mesurée
  (`visHeadingHeight`) et un paramètre d'arc.
- **Géométrie comme le font les formules de Visio.** Masquer la barre de titre abaisse le haut du cadre de la hauteur de la barre
  et rien d'autre ne bouge ; masquer les en-têtes de phase relève les couloirs (et leurs formes),
  les listes et les séparateurs situés sous le haut du cadre de la hauteur de la bande et réduit le cadre et la Phase
  List par le bas. La Phase List et les séparateurs d'un graphique natif restent une bande au-dessus
  des couloirs et la Phase List continue de commencer après les en-têtes de couloirs quand des couloirs sont insérés,
  supprimés ou redimensionnés (auparavant, `relayout` aplatissait les deux). Le planificateur traite un cadre sans
  la ligne marqueur de cet éditeur comme celui de Visio (`swimlane.native`).
- **Graphiques créés par l'éditeur.** Les mêmes commandes fonctionnent et écrivent désormais les lignes d'organigramme comme des nombres
  simples, et la Swimlane List porte `visRotateLabel`.
- **Vérifié avec Visio 16 (COM).** Un graphique Visio avec trois phases, un style, des étiquettes pivotées et
  les deux barres masquées s'ouvre sans réparation ; la Phase List signale ses séparateurs dans l'ordre, le
  conteneur ses deux listes, et `visCFFStyle`, `visShowTitle` et `visShowPhase` se relisent. Un
  modèle de départ créé par l'éditeur avec deux phases nommées, un style et le titre masqué s'ouvre aussi et signale
  les phases dans l'ordre.
- **Toujours ouvert.** La Direction d'un graphique construit par Visio reste refusée : Visio échange les masters
  « Swimlane (vertical) » et « Separator (vertical) » (le `USE("Swimlane (vertical)")` du complément) que
  cet éditeur ne copie pas, et définir seules les cellules de direction de liste ne fait que brouiller les couloirs
  (essayé par COM). Les phases, la barre de titre et les en-têtes de phase d'un graphique vertical construit par Visio sont
  aussi refusés : aucun graphique vertical créé par Visio n'était disponible pour confirmer la mise en page des listes. La géométrie du titre
  et des en-têtes de phase a été tirée de la cascade de formules de Visio après avoir défini les cellules, et non
  de la commande du ruban, dont la boîte de dialogue Direction/Orientation bloque un Visio automatisé (une
  instance est restée en attente dessus). Les caches de texte mesuré ne sont pas recalculés.
