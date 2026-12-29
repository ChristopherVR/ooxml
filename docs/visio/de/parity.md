# Visio-Funktionsverzeichnis {#visio-capability-ledger}

## Geordnete Listen {#ordered-lists}

Einfügen > Container bietet Horizontal list und Vertical list für gewöhnliche Shapes der obersten Ebene.
Die Auswahl wird entlang der Listenachse sortiert, die Elemente werden quer zur Achse zentriert und mit
Abständen von einem Viertelzoll versehen. Die Verschiebungen und der neue Rahmen bilden einen einzigen
Rückgängig-Schritt. Eine Liste wandert mit ihren Mitgliedern. Wird ein Shape hineingezogen oder
herausgenommen, werden die geordneten Beziehungen und die Rückverweise aktualisiert. Lock Container
verhindert Änderungen der Mitgliedschaft. Freies Ziehen lässt die Elemente weiterhin dort, wo sie
abgelegt wurden. Listen mit eingeschränkter Kategorie sowie Swimlane- oder Phasenlisten bleiben außerhalb
des gewöhnlichen Listeneditors.

Visio 16 hat die Beispiele mit drei Rechtecken in `edit-ordered-list.test.ts` geöffnet.
`ContainerProperties.GetListMembers()` meldete 1, 2, 3 für Richtung 0 und 3, 2, 1 für
Richtung 2. Beide hatten `User.msvSDListSpacing` von 0.25 Zoll und `MemberOfContainers` von 4 an
jedem Element. Ihre `Relationships` verwendeten `DEPENDSON` der Art 2 an der Liste und 5 an jedem Element.
Für dieselben Shapes in einem einfachen Container lieferte `GetMemberShapes` 1, 2, 3, und Visio
meldete die Arten 1 bzw. 4. Der Katalog, Rückgängig, Wiederholen und das erneute Öffnen der Datei werden
von `e2e/visio/diagram-parts.spec.ts` abgedeckt.

## Absatzgrenzen im Klartext älterer VSD-Dateien {#legacy-vsd-plain-text-paragraph-boundaries}

Natives Visio speichert am Ende nicht leeren binären Shape-Textes einen strukturellen Zeilenvorschub.
Die Vorschau blendet diese Markierung aus, behält aber gewollte nachgestellte Umbrüche, führende
Umbrüche, Tabulatoren und Leerzeichen bei. Das Speichern einer erlaubten Textänderung gleicher Länge in
eine separate VSD-Datei bewahrt die ursprüngliche Markierung und lehnt veralteten Text oder
Änderungen an dessen Steuerzeichen weiterhin ab. Die Originaldatei wird nicht verändert.

Erzeugen Sie die nativen Testeingaben mit
`scripts/office/visio/record-visio-vsd-text.ps1` und setzen Sie dann
`VISIO_NATIVE_VSD_TEXT_DIR` auf dieses Ausgabeverzeichnis. Diese Prüfung deckt keine
Textfelder älterer Dateien und keine ungelösten Steuerzeichen ab.

## Edit Master in gruppierten Shapes {#edit-master-in-grouped-shapes}

Edit Master kann eine Gruppe oder ein einzelnes Shape im Document Stencil einer Zeichnung oder in einer
bearbeitbaren Schablonendatei ansprechen. Die `shapeId` in `edit-document-master`
benennt ein Shape im Master. Der Editor folgt dem entsprechenden `MasterShape`-Pfad
auf jeder Seite, um geerbte Formatierung zu aktualisieren, und behält lokale Überschreibungen bei.
Er lehnt es ab, einen Master-Teil umzuschreiben, den andere Einträge gemeinsam nutzen. Änderungen von
Breite und Höhe gelten für die Gruppe als Ganzes. Die Größenänderung einzelner Mitglieder, das Zeichnen
von Geometrie im Master und native Vergleiche beim erneuten Öffnen bleiben offen.

## Begrenzte ShapeSheet-RGB-Sättigung und -Helligkeit {#bounded-shapesheet-rgb-saturation-and-luminosity}

[SAT](https://learn.microsoft.com/en-us/office/client-developer/visio/sat-function)
und [LUM](https://learn.microsoft.com/en-us/office/client-developer/visio/lum-function)
liefern native Werte von 0 bis 240 für einen expliziten RGB-Ausdruck mit ganzzahligen
Kanälen von 0 bis 255. Eine Shape-Änderung aktualisiert die numerischen Ergebnisse, ohne
die Formeln oder die Dokumentpalette zu ändern. Palettenverweise, HSL-Eingaben und beliebige
Farbumwandlungen bleiben nicht unterstützt.

## Begrenzte ShapeSheet-FORMATEX-Längenformate {#bounded-shapesheet-formatex-length-pictures}

ShapeSheet-Formeln können [FORMATEX](https://learn.microsoft.com/en-us/office/client-developer/visio/formatex-function)
innerhalb von Textverbrauchern wie STRSAME und FIND verwenden. Einfache numerische Formate mit führenden Nullen,
etwa 0.00 und #,##0.00, unterstützen die Literale in, inch, cm, mm, ft und m. Geben Sie beide
Einheiten an, wenn eine einfache Zahl umgerechnet wird (zum Beispiel 5.5 cm in 0.18 ft), oder nur ein
Ziel für eine Länge, die bereits eine Einheit hat. Das Ändern der Shape-Größe aktualisiert
abhängige Zwischenspeicher, ohne die Formeln zu ändern.

Der Editor rät keine fehlenden Anzeigeeinheiten und unterstützt keine Gebietsschema-Umrechnungen, Prozentformate,
lokalisierten Einheitensuffixe, Kalenderformate oder Textoperanden.

## Eingebettete Word-Formeln, geprüft gegen Visio 16, 2026-11-26 {#embedded-word-equations-checked-against-visio-16-2026-11-26}

Visio 16 hat `DoCmd(1646)` (`visCmdMSOInsertEquation`) deaktiviert. `InsertObject` lehnte die
ProgIDs `Equation.3` und `Equation.DSMT4` ab. `InsertFromFile` bettete ein Word-Dokument mit Office
Math als Shape mit `ForeignType="Object"` ein. Die Seite verweist auf eine DOCX in `visio/embeddings`,
und das Paket enthält eine eigene zwischengespeicherte EMF-Beziehung. Der Viewer zeichnet eine
schreibgeschützte Vorschau des Office Math aus dieser DOCX und erhält die vollständige Einbettung,
ihre Beziehungen und ihr EMF, wenn die Zeichnung bearbeitet wird. Die Vorschau deckt Formeln
innerhalb der konfigurierten Grenzen ab. Das Word-Seitenlayout, ältere Formel-Nutzdaten, das
Bearbeiten von Formeln und das native Einfügen von Formeln bleiben offen.
Visio 16 öffnete die exportierte Zeichnung über COM erneut, wobei das OLE-Objekt intakt und die neue
horizontale Position erhalten blieb.
[Visio commands](https://learn.microsoft.com/en-us/office/vba/visio/concepts/docmd-docmd-commands)
[ForeignData](https://learn.microsoft.com/en-us/openspecs/sharepoint_protocols/ms-vsdx/c5a5df0c-02e6-4e72-9042-d5766f614cf5)

## Organigramm-Klebeverbindungen, Shape-Daten und Größenänderung, geprüft gegen Visio 16, 2026-10-31 {#org-chart-glue-shape-data-and-resize-checked-against-visio-16-2026-10-31}

- **Klebeform.** Ein vom Core erzeugtes Diagramm (die Vorlage Organigramm) wurde in
  Visio 16 über COM geöffnet. Visio liest unsere Zeilen `ToCell="Connections.X4"` / `Connections.X1`
  mit `ToPart` 103 / 100 als `Connections.Bottom.X` / `Connections.Top.X` (seine eigenen Namen für die
  Verbindungszeilen Top, Left, Right, Bottom, Float der Belt-Master), jeder Verbinder behält beide
  Enden an diesen Punkten, und das Verschieben einer Position über COM (PinX + 1.5) hält die Linie am
  Top-Punkt, wobei EndX/EndY folgen. Die nummerierte Form wird also unverändert geschrieben. Der
  Belt-Austausch liest jetzt auch die benannte Form (`Connections.Bottom.X`), wenn ein Diagramm sie so
  aufzeichnet.
- **Die Beförderung übernimmt alle Shape-Daten.** `visioOrgSwapMaster` kopiert jede Prop-Zeile der
  Position (Beschriftung, Eingabeaufforderung, Typ, Format, Wert, ausgeblendet) auf den Manager Belt,
  nicht nur die fünf Organigramm-Zeilen. Nur Dauer- und Währungszeilen (Typen 6 und 7), die der Editor
  nicht schreiben kann, bleiben denen des Masters überlassen.
- **PinY des Fotorahmens.** Die am 2026-10-31 notierte Differenz von 0.0035 in ließ sich nicht
  reproduzieren: Ein Position Belt, dessen Größe auf 2 x 1.2, 1.8 x 1.0, 2.4 x 1.5 und 1.625 x 1.1 in
  geändert wurde, hat bei seinen beiden direkten Teil-Shapes dieselben Werte für PinX, PinY, Width und
  Height wie Visio 16 nach derselben Größenänderung über COM (gleich auf 8 Stellen; der PinY des Rahmens
  ist bei 2 x 1.2 gleich 0.6338172572). Ein Unit-Test legt diesen Wert fest. Der frühere Wert stammte
  vermutlich aus einem Diagramm, dessen Linienstärke anders zwischengespeichert war; eine
  Formeländerung war nicht nötig.
- **Manager verliert seinen letzten Untergebenen: keine Änderung.** Die Belt-Master von Visio tragen
  `User.ShapeType` (Executive 0, Manager 1, Position 2), `User.HasSubordinates` (eine einfache 0)
  und `User.msvReplaceClass = "visOrgChart"`; der Typ wird also durch das Ersetzen des
  Organigramm-Add-ins umgeschaltet, nicht durch eine Formel, und das Add-in wird von einer unsichtbaren
  COM-Anwendung nicht ausgeführt (`Addons` listet Organization Chart, aber ohne die Oberfläche ist kein
  Befehl zum Untergeordneten oder zum Löschen erreichbar). In einem Diagramm, das der
  Assistent von Visio gebaut hat, ändert sich weder ein Manager Belt noch ein Position Belt, wenn
  Untergebene gehen oder verklebt werden (gesehen am 2026-12-29); daher ändert sich auch hier nichts.

## Tabulatorausrichtung und der Tabulatoren-Editor, geprüft gegen Visio 16, 2026-10-31 {#tab-stop-alignment-and-the-tabs-editor-checked-against-visio-16-2026-10-31}

In Visio 16 gemessen (installiert, über COM): Shapes, deren Tabs-Zeilen in das Seiten-XML eingefügt
wurden (die Paare `Position<n>`/`Alignment<n>` des Eintrags weiter unten), wurden geöffnet und die
Seite wurde mit `Page.Export` nach SVG exportiert, dessen `dx`-Versätze die Textpositionen liefern
(Calibri 12 pt, linker Rand 0). Die Ausrichtungscodes sind 0 links, 1 zentriert, 2 rechts und 3
dezimal: Ein 12.50 nach einem Tabulator stand am Stopp bei 1 in zentriert (`dx` 4.281em), endend
(3.142em) oder mit seinem Punkt (4.408em), und bei 0 begann es dort (5.421em). Ein Dezimalstopp bei
Text ohne Dezimalpunkt lässt den Text am Stopp enden, wie ein rechter Stopp. Ohne Stopps springen
Tabulatoren zum nächsten Vielfachen von 0.5 in; hinter dem letzten Stopp setzen sich dieselben
0.5-in-Schritte von diesem Stopp aus fort; ein Tabulator geht immer zu einem Stopp streng rechts vom
bisherigen Text; Text, der vor einem rechten Stopp nicht Platz hat, folgt unmittelbar auf den
vorherigen Text. Die Stopps werden von der linken Kante des Textblocks innerhalb des Rands gemessen
(ein Rand von 0.25 in verschob den Stopp mit). In einem zentrierten oder rechtsbündigen Absatz wird
die Zeile ab ihrem eigenen Anfang gesetzt und dann als Ganzes an ihren Anker verschoben, sodass die
Stopps von diesem Anfang aus gemessen werden.

Visio 16 ignorierte die Ausrichtung einer Tabs-Zeile mit nur einem Paar Position/Alignment im
eingefügten XML (der Stopp wirkte als links, und die erneut gespeicherte Zeile enthielt den
Ausrichtungswert als zweite Position); mit einem zweiten Paar, auch einem `0`/`0`-Paar, wurde jeder
Code beachtet. Der Editor schreibt daher immer mindestens zwei Paare, aufgefüllt mit dem 0/0-Paar,
das Visio selbst beim erneuten Speichern ergänzt.

Geändert: `visioTabStarts` behandelte bereits alle vier Ausrichtungen und hat jetzt Unit-Tests, die
aus diesen Positionen gebaut sind (`tab-stops-visio.test.ts`); der Renderer (und der PDF-Export, der
seine Zeilen zeichnet) setzt zentrierte und rechtsbündige Zeilen mit Tabulatoren jetzt, statt einen
einzelnen Lauf beizubehalten. Die Registerkarte Tabulatoren des Dialogs Text schreibt die Stopps
(`tabStops` bei `format-text`, eine Liste wie `36, 108 center, 180 decimal` in Punkt), abgedeckt durch
`edit-text-tabs.test.ts` und `e2e/visio/text-tab-stops.spec.ts`. Die Dialogfelder sind nur englisch,
wie die anderen Felder des Dialogs heute.

Blocksatz- und verteilte Zeilen mit Tabulatoren sowie Zeilen von rechts nach links folgen seit dem
2026-12-28 (`mixed-direction-native.test.ts`). Noch offen: die Stopps werden vom Rand des Textblocks gemessen, nicht vom linken Einzug eines Absatzes
(nicht geprüft); der Editor schreibt Tabs-Zeile 0 für das ganze Shape, sodass ein Text mit
`tp`-Markierungen, die auf andere Tabs-Zeilen zeigen, diese Zeilen behält; die verkürzte Liste setzt
überzählige Paare auf null, statt Zellen zu entfernen; die Datei, die Visio selbst für einen einzelnen
Stopp schreiben würde, ist unbekannt.

## Datengrafiken als Visio-Datengrafik-Master, 2026-10-31 (Welle 6) {#data-graphics-as-visio-data-graphic-masters-2026-10-31-wave-6}

**Wie das Muster gewonnen wurde.** In Welle 5 ließ sich eine Grafik nicht über `Visio.InvisibleApp`
binden. `Visio.Application` mit `Visible = $false` bindet sie, aber nur für ein Shape, das mit einer
Datenzeile verknüpft ist: ein Shape mit einem Recordset verknüpfen (`DataRecordsets.AddFromXML` mit
einem ADO-XML-String, dann `Shape.LinkToData`), eine Schablone mit `Documents.OpenEx(DVCALL_U.VSSX, 64)`
öffnen und `Shape.DataGraphic = Masters.ItemU("Data Table 1")` zuweisen. Visio baute dann seine eigene
Grafik für die Spalten (`Data - Test`, ein Fortschrittsbalken und ein Flags-Symbolsatz) und speicherte
sie; das Zurücklesen von `Shape.DataGraphic` nennt sie. Die Struktur, die Visio speicherte (unter dem
Scratchpad aufgezeichnet, nicht eingecheckt): Das besitzende Shape bleibt Shape 1, wird aber zu
`Type="Group"`, wobei seine eigene Geometrie und sein Text erhalten bleiben (`DisplayMode` 1 zeichnet
es hinter den Mitgliedern); sein User-Abschnitt erhält `visDGDisplayFormat`
(`F="USE({UniqueID of the graphic})"`), `msvLayoutIncludeSubshapes` und `visDGDefaultPos`; seine
Controls erhalten `msvDGPosition`; die Seite erhält eine Ebene `Data Graphic` und `User.msvDGCalloutGap`;
das Dokumentblatt erhält `User.msvLastAppliedDataGraphic`. Jede Beschriftung ist eine untergeordnete
Instanz des Beschriftungs-Masters, dessen `Prop.msvCalloutField` eine Formel auf der Shape-Daten-Zeile
des Besitzers ist (`Sheet.1!Prop._VisDM_Sales`), dessen `visDGDefaultPos` ein PNT-Punkt ist und dessen
Pin eine Formel aus diesem Punkt und der Größe des Besitzers ist. Die Grafik selbst ist ein
ausgeblendeter Master der Art 2, dessen Seitenblatt `visDGNextItemID` und `msvDGCalloutGap` enthält und
dessen Shapes die Elemente auflisten (`visDGUseMaster` = `USE("Progress bar")`, `visDGField0` =
`{Sales}`). Die einzigen ausgelieferten Dateien mit Datengrafik-Instanzen sind die Vorlagen im Stil von
PivotDiagram (PBASLN, PCRTSK, PCSHFL, PRSAVL, PRSSTS, PTSKST und SOCIAL_DISTANCING); kein Muster und
keine andere Vorlage hat eine.

**Was geschrieben wird (`data-graphic-masters.ts`, `data-graphic-instance.ts`,
`edit-data-graphic.ts`).** Eine neue Bearbeitung `set-data-graphic` macht die Grafik eines lokalen
Shapes genau zu einer Liste von Elementen (Text, Balken oder Symbol über einer Shape-Daten-Zeile, mit
Position und Bereich); eine leere Liste entfernt sie. Sie fügt die eigenen Beschriftungs-Master dieses
Pakets hinzu, die wie die CFF-Master aus Welle 5 verfasst sind: die Namen von Visio (`Text callout`,
`Data bar 1`, `Status icons`), seine Zellen `msvCalloutType`, `msvCalloutField` und `visDG*` und hier
gezeichnete Shapes (ein umrandetes Textfeld, ein Rahmen mit einem zweiten Pfad, so breit wie der Anteil
des Bereichs, ein Kreis, dessen Füllung eine Formel des Anteils ist: rot, gelb, grün). Die
DVCALL-Master von Microsoft werden nicht kopiert. Der ausgeblendete Datengrafik-Master trägt die
Elemente; das `visDGDisplayFormat` des Besitzers nennt ihn per GUID. Der Besitzer wird zur Gruppe, die
Beschriftungen sind untergeordnete Elemente, deren Wertzellen Formeln auf der Zeile des Besitzers sind,
und jede speichert zwischen, was Visio berechnen würde. Die Positionen sind die acht des Katalogs
Position, gespeichert als `visDGDefaultPos`-Punkte (`PNT(5,5)`: jenseits der fernen Kante auf jeder
Achse, `-1` jenseits der nahen Kante, 2 zentriert); Elemente an derselben Position stapeln sich nach
`visDGStackHeight`. Das Lesen sowie Position, Automatisch anordnen, Konfigurieren und die Liste
Erweiterte Datengrafiken arbeiten aus diesen Zellen (`ui/data-graphic-native.ts`); ein Shape, das ein
lokales Shape mit Geometrie und ohne markierte Teile ist, erhält die native Grafik, alles andere behält
die markierten Shapes.

**Was sie stimmig hält.** Die Wertzellen der Beschriftungen sind Formeln, aber die Datei speichert sie
auch zwischen, und der Viewer zeichnet den Zwischenspeicher. Nach Bearbeitungen von Shape-Daten,
Datenaktualisierung, Verknüpfung, Aufhebung der Verknüpfung oder Größenänderung wird jede native Grafik
auf den betroffenen Seiten aus ihren eigenen Zellen mit denselben Shape-IDs neu geschrieben
(`edit-data-graphic-refresh.ts`). Größenänderung, Löschen und Duplizieren des Besitzers laufen mit
abgenommener und danach neu geschriebener Grafik (die Gruppenbearbeitungen lehnen Schablonenmitglieder
ab, die eigene Posen-Formeln tragen): Eine Größenänderung ordnet die Beschriftungen für die neue Größe
an, eine Kopie hat ihre eigene Grafik. Das Formatieren eines Besitzers formatiert die eigenen Zellen
des Shapes und nicht die Beschriftungen. Drei kleine Änderungen am gemeinsamen Code waren nötig: Der
Formel-Parser liest eine GUID in geschweiften Klammern als Text, `USE` ist eine Funktion, die keine
Zelle liest, und eine Shape-Daten-Bearbeitung wird nicht abgelehnt, weil eine Beschriftung die Zeile
liest.

**In Visio 16 über COM geprüft (`Visio.InvisibleApp`, eine Datei aus `set-data-graphic`).** Das
`DataGraphic` des Shapes liest `Data Graphic`; die drei Beschriftungen melden `IsDataGraphicCallout`
True und nennen ihre Master; ihre Pins liegen wie geschrieben unter, unter und oberhalb rechts des
Shapes. Das Setzen von `Prop.Sales` auf 10 und `Prop.Region` auf `South` über COM ändert das Feld der
Textbeschriftung zu `South`, das `Prop.msvCalloutField` des Balkens und des Symbols zu 10, ihr
`PercentFilled` zu 0.2 und die Füllung des Symbols zu Rot, und die exportierte Seite liest
`Region: South`. Die Beschriftungen folgen den Daten also in Visio selbst, nicht nur in unserem Viewer.

**Nicht erledigt.** Eine Instanz eines Schablonenmasters (jedes Data-Visualizer-Shape) und eine
gewöhnliche Gruppe erhalten weiterhin die markierten Shapes: Visio macht dort eine Gruppe mit einer
erbenden Kopie, und die Mitglieds- und Posen-Formel-Regeln der Gruppenbearbeitungen lehnen sie ab. Die
Beschriftungs-Master sind unsere: Der Katalog der Datenbalkenstile, Symbolsätze und Beschriftungsformen
von Visio (DVCALL) wird nicht angeboten, und eine daraus von Visio gebaute Grafik wird zwar gelesen,
aber über dieselben drei Arten bearbeitet. Das Handle `msvDGPosition`, die Ebene `Data Graphic`,
`msvDGCalloutGap` auf der Seite und `msvLastAppliedDataGraphic` werden nicht geschrieben (der Abstand
ist in den Formeln ein Literal von 0.05 in). Der Dialog Datengrafik bearbeiten von Visio wurde an
unserer Datei nicht geöffnet (COM kann keinen Dialog bedienen); ein Balken und eine Symbolbeschriftung
werden hier gezeichnet, aber ihr Aussehen wurde im Viewer geprüft, nicht Pixel für Pixel mit dem von
Visio verglichen. Das Gruppieren eines Besitzers, das Aufheben der Gruppierung und Form ändern an ihm
werden nicht unterstützt.

## Tabulatorzellen, geprüft gegen Visio 16, 2026-10-31 {#tab-stop-cells-checked-against-visio-16-2026-10-31}

Visio 16 speichert die Tabulatoren eines Absatzes in einer Tabs-Zeile (der Zeile, die eine
`tp`-Markierung wählt, standardmäßig Zeile 0) als nummerierte Zellenpaare, ab 0 gezählt: `Position0`
in Zoll mit `Alignment0`, dann `Position1` und `Alignment1`. Die von Microsoft ausgelieferten
Schablonen-Master zeigen es (Entity in ENTITY_M.VSSX: 0.25 und 0.75 in, links; Pivot Node in
DRILLD_M.VSSX: 1 in, Ausrichtung 2), und ein Seiten-Shape, das Visio 16 nach dem Einfügen eines
Stopps erneut gespeichert hat, behält dieselben Namen mit `U="IN"`. Unser Leser las diese Namen schon,
daher änderte sich kein Code; die Tests verwenden jetzt das von Visio gespeicherte XML
(`tab-stops.test.ts`). Das von Visio gespeicherte Muster wird von
`scripts/office/visio/record-visio-tab-stops.ps1` aufgezeichnet.

Nicht abgeschlossen: COM kann keine Tabulatoren hinzufügen. Der Abschnitt Tabs lehnt `AddRow` ab
("Operation not allowed for this row type"), und Zellenschreibvorgänge an einem Text-Shape werden beim
Speichern oder erneuten Öffnen nicht behalten, sodass Visio selbst keinen Stopp geschrieben hat. Die
Ausrichtungscodes 1 bis 3 (zentriert, rechts, dezimal) folgen der dokumentierten Reihenfolge und wurden
nicht mit dem Textlayout von Visio verglichen, das COM nicht offenlegt. Stopps in einer Zeile über 0
sind in keiner Schablone und keiner gespeicherten Datei zu sehen.

## Durchgang zur Gebietsschema-Terminologie, 2026-10-31 {#locale-terminology-pass-2026-10-31}

Die für die Registerkarten Bildformat, Containerformat, Organigramm, Data Visualizer,
Datengrafikfelder, Abschrägung und 3D-Drehung, Funktionsübergreifendes Flussdiagramm und für die
Backstage-Ansicht Datei hinzugefügten Zeichenfolgen in de, es, fr und zh-CN wurden auf
Terminologiekonsistenz geprüft, nicht von einem Muttersprachler. Änderungen: de Bevel `Abschrägung`
(passend zu "No Bevel"), `Container-Format` und `Container-Formatvorlagen`, Backstage "Swimlanes" und
"Verbindungslinien" sowie `.vsdx-Datei` in den Textzeichenfolgen; es Wortlaut der
Container-Größenänderungsmeldung; fr Crop `Recadrer` (passend zu Crop to Square und Reset Crop);
zh-CN Add Comment `添加批注` (passend zu Comments). Die Namen des Bildformats (de, es, fr, zh-CN)
entsprachen bereits den erwarteten Begriffen. Die Zeichenfolgen brauchen noch eine Durchsicht durch
Muttersprachler.

## Aktualisierung des Data Visualizer und Verbinderbeschriftungen, 2026-10-31 {#data-visualizer-refresh-and-connector-labels-2026-10-31}

- **Verbinderbeschriftungen sind der eigene Text des Verbinders.** `create-line` nimmt einen optionalen
  `text` an; die Linie erhält einen Textblock (`TxtPinX` bei `Width*0.5`, `TxtAngle` von `-Angle`,
  damit die Beschriftung waagerecht bleibt) und ein Element `Text`, sodass eine Beschriftung mit ihrem
  Verbinder verschoben, neu geroutet und gelöscht wird. Visio 16 öffnete eine Data-Visualizer-Datei
  über COM und las `Yes` und `No` als `Text` der Verbinder. Von der früheren Version gezeichnete
  Dateien behalten ihre getrennten Beschriftungs-Textfelder bis zur nächsten Aktualisierung, die sie
  entfernt.
- **Eine Aktualisierung behält Shapes, deren Zeilenschlüssel übereinstimmt.** Ein Schritt, dessen
  Process Step ID und Shape Type unverändert sind, behält seine Shape-ID, seine Formatierung und seine
  verklebten Verbinder: Nur sein Text, seine Shape-Daten und (in einem funktionsübergreifenden
  Diagramm, wenn sich seine Funktion geändert hat) seine Bahn werden aktualisiert. Ein Verbinder, dessen
  Schlüssel `from>to` bestehen bleibt und dessen Enden erhalten blieben, behält seine ID, und nur sein
  Beschriftungstext wird aktualisiert. Schritte, deren Shape Type sich geändert hat, neue Zeilen und
  neue Verknüpfungen werden gezeichnet; Zeilen und Verknüpfungen, die nicht mehr in der Tabelle stehen,
  werden gelöscht. Vom Benutzer hinzugefügte Shapes bleiben unberührt.
- **Ein Rückgängig-Schritt.** Ein Zeichnen oder Aktualisieren ist ein einziger Aufruf von
  `applyEdits`. Eine Schablonen-Instanz kann nur in einer Transaktion allein aus Löschungen gelöscht
  werden, daher nimmt `delete-shape` `deferred: true` an: Der Editor führt diese Löschungen nach dem
  Rest des Stapels in einer eigenen Transaktion aus, für den Aufrufer weiterhin ein Aufruf. (Aktualisierung
  2026-12-29: Andere Stapel, die eine Gruppe oder eine Schablonenform zwischen anderen Bearbeitungen
  löschen, werden in der angegebenen Reihenfolge ausgeführt, `edit-delete-runs.ts`.)
- **Noch offen: Datengrafik-Master.** Datengrafiken bleiben getrennte markierte Shapes. Befunde für
  den, der weitermacht: `Shape.DataGraphic = master` über die `InvisibleApp` von Visio 16 importiert
  die Master der Grafik in das Dokument, bindet sie aber nicht an das Shape (das Zurücklesen von
  `DataGraphic` ist leer, und die Seite erhält keine Beschriftungen), sodass das Anwenden einer Grafik
  hier nicht über COM aufgezeichnet werden konnte. Was Visio selbst schreibt, wurde aus seinen
  ausgelieferten PivotDiagram-Vorlagen gelesen: Der Besitzer wird zu einer `Group`, deren Kinder eine
  erbende Kopie des ursprünglichen Shapes (`MasterShape`) und je eine Instanz pro Beschriftungselement
  (`Border rectangle`, `Text callout`, ...) enthalten, jeweils eine Schablonen-Master-Instanz, deren
  Zellen Formeln auf den `Prop`-Zeilen des Besitzers sind (die User-Zeilen `visDGCalloutItem`,
  `visDGDefaultPos`, `visDGMinBorderSize`, `visDGCBVFill`), dazu ein Steuerelement `msvDGPosition` am
  Besitzer, eine Ebene `Data Graphic` und die Grafik selbst als ausgeblendeter Master der Art
  Datengrafik, der `visDGNextItemID` und `msvDGCalloutGap` trägt. Das Schreiben braucht die
  Beschriftungselement-Master (die von Microsoft, aus der Schablone `DVCALL`) und eine Umwandlung vom
  Besitzer zur Gruppe, was nicht versucht wurde. Der Data Visualizer nutzt weiterhin nicht den
  Online-Vorlagendienst von Visio.

## Steuerpunkte, Shape-Aktionen, User- und Scratch-Zellen und Tabulatoren, 2026-10-30 {#control-handles-shape-actions-user-and-scratch-cells-and-tab-stops-2026-10-30}

Das Modell trägt jetzt für jedes Shape die Controls-Zeilen (`controls`: lokale Position,
Eingabeaufforderung, welche Achsen ein Ziehen ändern darf und warum nicht), die Actions-Zeilen
(`actions`: Menütext, aktiviert, deaktiviert, unsichtbar, Sortierschlüssel und ob der Editor sie
ausführt), die User-Zellen (`userCells`), die Scratch-Zeilen (`scratch`) und die Tabulatoren jedes
Absatzes (`tabs`), alle mit den Zeilen des Masters zusammengeführt. Ein ausgewähltes Shape zeichnet
pro Steuerpunkt ein gelbes Quadrat (grau, wenn er sich nicht bewegen lässt). Das Ziehen eines solchen
Punkts auf einer freien Achse (XCon oder YCon von 0 und eine X- oder Y-Formel, die ein Verhältnis der
Größe ist, optional innerhalb von `BOUND(...)`) übernimmt eine Bearbeitung `set-control`: Die Zelle
wird zu `Width*r` oder `Height*r` innerhalb ihrer eigenen BOUND-Grenzen, wie Visio es schreibt, der
Wert wird durch diese Grenzen beschränkt, und jeder nachfolgende Zwischenspeicher für Geometrie,
Verbindungspunkte und Textblock wird über den Instanz-Evaluator neu berechnet (Schablonen-Instanzen
schreiben `F="Inh"`-Zwischenspeicher, lokale Shapes aktualisieren ihre zwischengespeicherten Werte).
Eine Formel, die der Evaluator nicht neu berechnen kann, eine gesperrte Achse oder eine Formel, die
kein Verhältnis ist, lehnt das Ziehen mit der Begründung ab und schreibt nichts. Gegen Visio 16 über COM
geprüft (`scripts/office/visio/record-visio-controls.ps1`, optionaler Test
`edit-control-native.test.ts`): Das Ziehen der freien Achse von Dose, Parallelogramm, Trapez, Chevron,
Würfel und Kegel aus den Grundformen auf 30 % speichert dieselben Zellen, Einheiten und Formeln und
dieselbe geparste Geometrie (die Grenze des Kegels ist eine andere Geometriezelle). Kreuz und Tropfen
hatten in diesem Lauf keinen freien ersten Griff und wurden nicht verglichen. Die Geometrie wird beim
Loslassen aktualisiert; während des Ziehens wird nichts live neu berechnet.

Das Kontextmenü des Shapes listet die Actions-Zeilen (aktiviert und deaktiviert bleiben erhalten,
Reihenfolge nach SortKey, die Begründung als Hinweis eines deaktivierten Eintrags). Eine Aktion läuft,
wenn ihre Formel `SETF(GetRef(cell), value)` ist, allein oder addiert, auf einer Zelle des Shapes
selbst; der Wert wird ausgewertet, als einfacher Wert geschrieben, abhängige Zellen werden neu
berechnet, und Menütexte der Form `IF(..., "a", "b")` werden aktualisiert. Gegen Visio 16 geprüft
(`scripts/office/visio/record-visio-actions.ps1`, `edit-action-native.test.ts`) für die Aktion
`Show Box` der Annotations-Beschriftung: Die gespeicherte Seite stimmt Zelle für Zelle überein
(abgesehen von der Reihenfolge der Abschnitte). Andere Funktionen werden mit ihrem Namen deaktiviert.

Tabulatoren werden für linksbündigen Text ab dem linken Rand des Textblocks gesetzt: linke, zentrierte,
rechte und Dezimalstopps, dann Schritte von 0.5 in. Es ließ sich keine von Visio verfasste Datei mit
expliziten Tabulatoren erzeugen (die Automatisierung von Visio fügt keine Stopps hinzu), daher folgen
die Tabs-Zellennamen (`Position<n>`, `Alignment<n>`) der Dokumentation, der Standard von 0.5 in wird
angenommen, und zentrierte, rechtsbündige und im Blocksatz gesetzte Zeilen behalten das alte
Layout mit einem einzelnen Lauf. Für User- und Scratch-Zellen gibt es noch keinen Editor.

## Größenänderungshinweise und Designverzierung, 2026-10-30 {#resize-hints-and-theme-embellishment-2026-10-30}

Die Größenänderung rastet den bewegten Grifffpunkt jetzt an den Kanten und Mitten anderer sichtbarer
Shapes (Dynamisches Raster) und an angezeigten Hilfslinien ein, mit der Schwelle der Verschiebung; das
eingerastete Ziehen wird aus dem Zeiger neu berechnet, und Alt lässt das Einrasten beim Ziehen aus.
Jede eingerastete Achse wird als Ausrichtungslinie gezeichnet, und ein benachbartes Shape, dessen Breite
oder Höhe gleich der des Ergebnisses ist, wird umrandet (`src/core/visio/ui/resize-snap.ts`). Strg
ändert die Größe um die Mitte, sowohl für ein Shape als auch für eine Auswahl; Umschalt behält die
Proportionen. Die Einzelheiten der Geste sind nicht gegen Visio geprüft: COM kann den Zeiger nicht
bedienen, daher folgen Strg und Alt dem Tastaturverhalten, das wir verstehen, und der Stil der
Umrandung ist unser eigener.

Entwurf > Varianten > Weitere > Verzierung bietet Niedrig, Mittel und Hoch. Jede Stufe schreibt die
Zelle `EmbellishmentIndex` der Seite (Niedrig 1, Mittel 2, Hoch 3, die Werte in
`VISIO_EMBELLISHMENT_INDEX`), allein in einer eigenen Bearbeitung. Visio 16 akzeptiert die Zelle und
behält sie über ein Speichern hinweg. Die Zuordnung von Stufe zu Index ist nicht gegen den Katalog von
Visio geprüft, und die Verzierungsgeometrie wird nicht gezeichnet.

## Bildanpassung, Zuschneiden und Containeroptionen, 2026-10-30 {#picture-adjust-crop-and-container-options-2026-10-30}

Picture Format > Adjust setzt Brightness und Contrast jetzt aus den Voreinstellungen von -40 % bis
+40 % von Visio. Visio 16 speichert beide als einfache Shape-Zellen (`Brightness`, `Contrast`, 0 bis 1,
0.5 neutral), nicht in einem Image-Abschnitt; der Viewer zeichnet sie mit einer SVG-Farbübertragung.
Seit 2026-12-27 ist diese
Übertragung die, die Visio 16 verwendet, und auch Gamma wird gezeichnet, und Blur, Sharpen und Denoise
ändern die Pixel wie in Visio (`src/core/visio/__fixtures__/picture-adjust-native.md`). Ein Worker
erledigt das beim Zeichnen der Seite, für bis zu 40 Millionen Pixel je Seite; das unveränderte Bild wird
gezeigt, bis er fertig ist, und ein Hinweis sagt, wo es dabei bleibt. Denoise lässt ein deckendes PNG
oder GIF mit Palette unverändert, das Visio geringfügig ändert. Crop to Square und Reset Crop schreiben
`Width`, `Height`, `PinX/Y`, `ImgOffsetX/Y` und `ImgWidth/Height` und behalten den Maßstab des Bildes
bei, auch bei Metafiles. Seit 2026-12-28 sind die letzten vier Anteile des Rahmens, wie Visio sie für
ein importiertes Bild schreibt, sodass ein zugeschnittenes Bild mit seinem Rahmen wächst. Freies
Zuschneiden durch Ziehen wird nicht angeboten. Format Picture stellt alle sieben Anpassungen in einem
Dialog ein.

Bei einem eingebetteten PNG oder JPEG misst **Auto Balance** die Leuchtdichte des sichtbaren Ausschnitts und
gewichtet die Pixel nach Deckkraft. Es passt den Bereich vom 1. bis zum 99. Perzentil an die Helligkeits- und
Kontrastregler des Viewers an und schreibt beide Zellen. Das Originalbild bleibt für manuelle Anpassungen verfügbar.
Diese Näherung wurde nicht unabhängig gegen Auto Balance von Visio gemessen.

**Compression** bietet 330, 220, 150 und 96 ppi bei der vollen angezeigten Größe des Bildes unter Berücksichtigung
des Zeichnungsmaßstabs. Es behält das ursprüngliche Format, die PNG-Transparenz und zugeschnittene Bereiche bei.
Gemeinsam genutzte Medienteile und Ersetzungen, die die Bildgröße nicht verringern würden, lehnt es ab. Andere
Bildformate liegen außerhalb dieser beiden Befehle. `edit-picture-raster.test.ts` prüft Paketänderungen, und
`e2e/visio/picture-adjustments.spec.ts` prüft beide Befehle über Rückgängig, Wiederholen und erneutes Öffnen
in allen sechs Demos.

Container Format: Margins schreibt `User.msvSDContainerMargin` (Zoll), Automatic Resize schreibt
`User.msvSDContainerResize` (0 keine automatische Größenänderung, 1 bei Bedarf erweitern, 2 immer an
den Inhalt anpassen), und Lock Container schreibt `User.msvSDContainerLocked` (BOOL). Visio 16 meldet
dieselben Zellen über `ContainerProperties` (`ResizeAsNeeded`, `LockMembership`, `FitToContents`). Ein
gesperrter Container lehnt Änderungen der Mitgliedschaft ab, und Shapes, die in ihn hinein oder aus ihm
heraus verschoben werden, lassen ihn unverändert. Fit to Contents nimmt jetzt unabhängig vom
Größenänderungsmodus den Umriss der Mitglieder, sodass es einen bei Bedarf erweiternden Container
verkleinert; Rand und Überschriftenzugabe entsprechen der erweiterten Anpassung.

Die Felder Width und Height in der Gruppe Size (Shape, Picture und Container Format) werden über
dieselbe Core-Größenänderung übernommen wie Size & Position.

Nicht gegen den Katalog von Visio geprüft: Die Prozentwerte der Voreinstellungen und die Bezeichnungen
der Ränder (None, Narrow, Normal, Wide) sind die Wahl des Editors, und das Zuschneiden von Bildern
wurde nur per Zellen-Roundtrip geprüft, nicht durch Rendern. Die Zeichenfolgen für de/es/fr/zh-CN sind
nicht durchgesehen.

## Größenänderung von Gruppen und Auswahlen, 2026-10-30 {#group-and-selection-resize-2026-10-30}

- **Die Größenänderung einer Gruppe** skaliert verschachtelte Gruppen (rekursiv, jede Gruppe gegen ihre
  eigene neue Größe) sowie gedrehte oder gespiegelte Mitglieder. Visio 16, über COM an einer Gruppe aus
  einem einfachen, einem um 30 Grad gedrehten, einem um 90 Grad gedrehten und einem an FlipY
  gespiegelten Rechteck angesteuert (ein Paar in einer verschachtelten Gruppe), berechnet die lokale
  Größe eines Mitglieds als `W' = W(cos^2 sx + sin^2 sy)` und `H' = H(sin^2 sx + cos^2 sy)`, wobei die
  Pins mit `sx` und `sy` skaliert werden; es speichert diese als Formeln `Sheet.N!Width*a+Sheet.N!Height*b`.
  Der Core schreibt dieselben Formeln und behält selbst verfasste, die der Pose bereits folgen.
  `edit-group-resize-native.test.ts` prüft jede Zelle eines Mitglieds, die Visio zurückgelesen hat
  (`__fixtures__/group-nested-rotated.*`).
- **Die Größenänderung einer Auswahl** nimmt Gruppen, gedrehte und gespiegelte Shapes (dieselbe
  Quadratkosinus-Regel auf den Seitenachsen, aus der gespeicherten Transformation; Winkel unverändert),
  Shapes mit verklebten Verbindern (der Core routet sie pro Befehl neu) und Shapes auf entsperrten Ebenen
  (`edit.ts` lehnt für jeden Aufrufer eine gesperrte Ebene ab). Diese Regel für eine freie
  Mehrfachauswahl ist die Gruppenregel von Visio, sinngemäß angewendet; sie wurde nicht gesondert
  gemessen.
- **Weiterhin abgelehnt:** siehe "Glue through groups and stencil members, 2026-10-31" weiter unten.

## Abstand paralleler Verbinder {#parallel-connector-spacing}

Seite einrichten > Layout und Routing speichert Separate (LineAdjustFrom) sowie die
horizontalen und vertikalen Linienabstände (LineToLineX und LineToLineY, in Zeichnungszoll). Das nächste
Zeichnen oder Neurouten verwendet sie. Overlap (LineAdjustTo), Routingstil, Gassenbreite und Blockgröße,
die Visio für die Seite gespeichert hat, werden gelesen; der Dialog bietet sie nicht an.

Rechtwinklige Verbinder einer Schablone liegen dann dort, wo Visio 16 sie hinlegt. Eine Klebeverbindung an
einem ganzen Shape gleitet an den zugewandten Seiten entlang, auch bei einem gedrehten Shape. Eine zweite
Linie zu denselben Verbindungspunkten geht über eine andere Seite. Knicke, die aufeinander lägen, bekommen
eigene Bahnen, und eine Linie mit freien Enden umgeht die platzierbaren Shapes auf ihrem Weg. Schon
vorhandene Linien bleiben liegen, während Visio einige davon verschiebt; die übrigen offenen Teile stehen in der
[Checkliste](https://github.com/ChristopherVR/ooxml/blob/main/docs/project/parity-checklist.md).

`connector-lanes.test.ts` spielt 541 von 549 in Visio 16 aufgezeichneten Zeichnungen nach.
`edit-connector-spacing.test.ts` prüft die gespeicherten Pfade und Klebeverbindungen nach dem Zeichnen
paralleler Linien und vergleicht Ziehvorschauen mit den Verschiebeergebnissen. `viewer-page-setup.test.ts`
prüft Rückgängig und Wiederholen. Der Browsertest zu Layout und Routing speichert die Einstellungen und
öffnet sie erneut.

## Klebeverbindungen durch Gruppen und Schablonenmitglieder, 2026-10-31 {#glue-through-groups-and-stencil-members-2026-10-31}

- **Verschachtelte Klebeverbindung.** Visio 16 (COM) an einer Gruppe aus zwei Rechtecken mit einem an
  ein Mitglied geklebten dynamischen Verbinder: Gruppen-PinX +3 setzt den Beginn des Verbinders auf
  (5.5, 4); Width x1.5 und Height x2 um den Mittelpunkt-Pin auf (5.0, 4.5); Angle 0.5 rad auf (5.1836,
  3.9204); das freie Ende bleibt bei (8, 6.5). Der Core setzt jetzt die Transformation der
  Gruppenkette für ein Klebeziel in beliebiger Tiefe zusammen, routet mit dem vorhandenen Router neu und
  liefert dieselben Zahlen (`edit-group-glue-native.test.ts`,
  `__fixtures__/group-glued-connector.vsdx`).
- **Klebeverbindung an ganzen Gruppen.** Connector und AutoConnect können das Ausrichtungsrechteck einer lokalen Gruppe ansteuern.
  Ein an PinX oder PinY geklebter Verbinder folgt der Gruppe bei Verschieben, verankerter Größenänderung und
  Drehung. `edit-group-glue-native.test.ts` richtet den Verbinder des Fixtures auf die Gruppe aus
  und prüft Vorschau, gespeicherte Endpunkte und wieder geöffnete Connect-Zeilen anhand der Geometrie des Rechtecks.
  Für diese direkten Klebefälle gibt es keine unabhängige Visio-Messung. `ui/auto-connect.test.ts`
  deckt das Erzeugen einer neuen Linie zu einer lokalen Gruppe und das Verschieben dieser Gruppe ab.
- **Feste Punkte an lokalen Gruppen.** Ein Klick auf ein Mitglied mit dem Werkzeug Connection Point fügt der Gruppe
  der obersten Ebene einen Punkt hinzu. Der Punkt bleibt bei seinem Bruchteil von Breite und Höhe der Gruppe.
  Der Browsertest in `e2e/visio/connectors.spec.ts` zeichnet zu diesem Punkt und prüft Rückgängig und
  Wiederholen. `edit-group-glue-native.test.ts` richtet das Fixture auf einen neuen Punkt aus und prüft die
  gespeicherten Enden bei Verschieben, Größenänderung, Vierteldrehung, Neunummerierung und Entfernen. Eine separate Formel,
  die denselben Punkt liest, blockiert die Größenänderung weiterhin. Diese Fälle verwenden berechnete Erwartungen.
- **Gedrehte Klebeziele.** COM bei 0.5 rad an einem Kasten von 1.5 x 2 und an einem Kasten von 2 x 0.75
  bei 30 Grad (der ältere aufgezeichnete Fall) zeigt das verklebte Ende dort, wo die waagerechte oder
  senkrechte Linie durch den Mittelpunkt die zugewandte Seite kreuzt, oder in der Seitenmitte, wenn
  diese Linie durch die benachbarte Seite austritt. Der Core wendet diese Regel für jedes Shape an, das
  nicht auf den Seitenachsen liegt (zuvor nahm er die Mitte der gedrehten Seite, was nur zum Fall mit
  30 Grad passte). Nicht modelliert: Bei 1.2 rad verschob Visio das Ende zusätzlich entlang der Seite
  zur Koordinate des anderen Endes.
- **Schablonen- und Ebenenmitglieder von Gruppen.** Visio 16: Eine Gruppe aus einer Schablonen-Instanz
  Rectangle und einem Rechteck auf Ebene L1, mit x1.5 mal x2 skaliert, liefert die Pins und Größen der
  Mitglieder sowie das verklebte Verbinderende in `edit-group-stencil-resize-native.test.ts`. Der Core
  schreibt PinX, PinY, Width und Height des Schablonenmitglieds als Formeln `Sheet.N!Width*k`,
  aktualisiert die geerbten Zwischenspeicher für Geometrie und Verbindungen über den Instanz-Writer und
  lehnt bei jedem Mitglied eine gesperrte Ebene ab.
- **Auswahlen.** Eine Mehrfachauswahl darf Schablonen-Instanzen enthalten (jede wird über den Pfad für
  einzelne Instanzen skaliert und verschoben; die entstehende Pose wird danach nachgewiesen, nicht gegen
  Visio gemessen) und Verbinder, deren beide Enden innerhalb der Auswahl verklebt sind (sie werden mit
  den Shapes neu geroutet; sie werden nicht verschoben).
- **Verbinder innerhalb von Gruppen.** Ein an zwei Geschwister geklebter dynamischer Verbinder bleibt in der
  Gruppe. Das Verschieben der Gruppe bewahrt den lokalen Pfad. Bei Drehung und Größenänderung routet der Editor
  zwischen den transformierten Mitgliedern auf der Seite und rechnet dann alle Eckpunkte in den Rahmen der Gruppe um.
  Ein freies Ende an einem gedrehten Rechteck kann die benachbarte Kante auf dem Strahl durch seinen Mittelpunkt treffen.
  `scripts/office/visio/record-visio-group-connector.ps1` zeichnet eine mit AutoConnect erstellte Zeichnung auf.
  Visio 16 hat die bearbeiteten Dateien nach einer Verschiebung, einer Drehung um 0.5 rad und einer zentrierten Größenänderung
  auf 7 mal 4 Zoll wieder geöffnet. Alle drei behielten beide Verbindungen. Endpunkte, Knick und Textpin stimmten mit den nativen
  Ergebnissen auf 0.000001 Zoll überein. `edit-group-connector.test.ts` verwendet die erfassten Seiten- und Zellenwerte.
  Für andere Winkel, Hindernisanordnungen und Verbinderstile gibt es keine solche Messung.
- **Verbleibende Grenzen.** Group und Ungroup können Verbinder nicht umhängen. Gruppen mit weiteren
  Linien, freien Enden, externen Klebequellen oder Instanzen von Gruppen-Mastern können Bearbeitungen weiterhin blockieren,
  ebenso Schablonenmitglieder mit anderen Posen-Formeln als der Größe der Gruppe. Ein Verbinder in einer
  Auswahl braucht weiterhin beide Enden innerhalb der Auswahl verklebt.

## Datenverbindungen, Schlüssel und Platzierung von Grafiken, 2026-10-30 {#data-connections-keys-and-graphic-placement-2026-10-30}

- **Datenverbindung.** Visio 16 (schreibgeschütztes COM, `DataRecordsets.Add` über eine CSV) schreibt
  `visio/data/connections.xml` (`DataConnections`, `DataConnection ID ConnectionString Timeout`), vom
  Dokument aus als `.../relationships/connections` mit dem Inhaltstyp
  `application/vnd.ms-visio.connections+xml` verknüpft, und ein `DataRecordSet` trägt `ConnectionID`,
  `Command` und `RowOrder`. Der Import schreibt jetzt dieselben Teile (`data-connections.ts`), teilt
  eine Verbindung zwischen Recordsets mit gleicher Zeichenfolge und entfernt sie mit dem letzten
  Recordset. Ein Browser kennt nur den Dateinamen, daher ist `Data Source` dieser Name (oder `.` für
  einen CSV-Ordner), kein Pfad; Visio müsste auf die Datei gezeigt werden. Ob Visio unsere Verbindung
  akzeptiert, ist nicht geprüft.
- **Primärschlüssel.** `SetPrimaryKey(2, ["ID"])` in Visio 16 schreibt `<PrimaryKey ColumnNameID="ID"/>`
  nach `DataColumns` und lässt `RowOrder` weg. Custom Import nimmt eine Spalte mit eindeutiger
  Kennung und schreibt dasselbe; der Parser liest es.
- **Aktualisierung nach Schlüssel.** `matchRefreshedRows` ordnet jede alte Zeile einer aktualisierten
  Zeile über den Schlüsseltext zu (oder nach Position, wenn es keinen Schlüssel gibt); verknüpfte Shapes
  folgen ihrer Zeile und aktualisieren ihre Werte, und ein Shape, dessen Zeile verschwunden ist, behält
  seine Werte und wird entknüpft. `visioRefreshReport` sagt dem Benutzer, wie viele zugeordnet wurden,
  welche Shapes ihre Zeile verloren haben und wie viele Zeilen neu sind. Eine aktualisierte Tabelle ohne
  die Schlüsselspalte wird abgelehnt.
- **Link Data.** Der Befehl der Registerkarte Data öffnet das Fenster External Data (das Verknüpfen per
  Ziehen, per ausgewählter Zeile und per Schlüsselspalte gab es schon) und importiert zuerst, wenn es
  kein Recordset gibt.
- **Position, Configure, Auto Space.** Erzeugte Grafiken merken sich ihr Feld, ihre Position und ihren
  aufgelösten Bereich in ihrer Markierungszeile (Eingabeaufforderung und Format). Position zeichnet die
  Grafiken eines Besitzers an einer von acht Stellen um ihn neu, Configure öffnet den Dialog
  Datengrafiken mit diesen Werten erneut, und Auto Space stapelt Grafiken, die dieselbe Stelle teilen.
  Die Grafiken sind weiterhin getrennte markierte Shapes, keine Datengrafik-Master von Visio, daher ist
  ihre Platzierung die eigene dieses Viewers.
- **Weiterhin offen.** Datengrafik-Master von Visio (siehe den Eintrag zum Data Visualizer weiter
  unten).

## Data Visualizer, Datengrafikfelder und Erweiterte Datengrafiken, 2026-10-30 {#data-visualizer-data-graphic-fields-and-advanced-data-graphics-2026-10-30}

- **Data Visualizer.** Data > Data Visualizer > Basic Flowchart oder Cross-Functional Flowchart liest
  eine lokale CSV oder Arbeitsmappe (erstes Blatt, Kopfzeile) mit den Spalten Process Step ID,
  Description, Next Step ID, Connector Label, Shape Type und Function (eine Vorlage-CSV lässt sich
  herunterladen). Next Step ID und Connector Label nehmen kommagetrennte Listen an, die nach Position
  zugeordnet werden. Shape Type wird auf Basic-Flowchart-Master abgebildet (Process, Start, End,
  Decision, Subprocess, Data, Document, ...); unbekannte Typen werden als Process gezeichnet und
  gemeldet. Schritte sind Schablonen-Instanzen mit verklebten Verbindern und jeder Spalte als
  Shape-Daten; die funktionsübergreifende Variante baut Swimlanes aus Function. Refresh Diagram zeichnet
  die erzeugten Shapes aus der bearbeiteten Tabelle neu (Schritte, die bleiben, behalten ihre Position;
  neue Schritte kommen unter ihren Vorgänger); vom Benutzer hinzugefügte Shapes bleiben erhalten. Nicht
  gegen die eigene Ausgabe des Data Visualizer von Visio geprüft, der ein Onlinedienst ist.
  Verbinderbeschriftungen sind Textfelder (ein Verbinder hat hier keinen Textblock) und folgen dem
  Verbinder nicht. Erzeugte Shapes sind mit einer ausgeblendeten Zeile `_ooxmlVisualizer` markiert. Eine
  Seite ohne explizite Größe wird für ein breites Diagramm nicht vergrößert.
- **Datengrafikfelder.** Ein Bereich listet die sichtbaren Shape-Daten-Felder des ausgewählten Shapes;
  ein Häkchen zeigt das Feld als Textbeschriftung, das Entfernen des Häkchens entfernt diese
  Beschriftung.
- **Erweiterte Datengrafiken.** Edit Data Graphic listet die Elemente eines Shapes (Textbeschriftung,
  Datenbalken, Symbolsatz, Color by Value, jeweils mit Feld und Position) und fügt sie hinzu, bearbeitet
  oder löscht sie. Ein Shape kann jetzt mehrere Elemente einer Art für verschiedene Felder halten;
  Elemente, die sich eine Stelle teilen, werden gestapelt.
- **Nicht erledigt.** Das Schreiben echter Datengrafik-Master von Visio: nicht versucht (Visio wurde
  nicht ausgeführt, um seine Ausgabe aufzuzeichnen), daher bleiben Grafiken getrennte markierte Shapes.

## PDF-Exportoptionen und eingebettete Schriften, 2026-10-30 {#pdf-export-options-and-embedded-fonts-2026-10-30}

- **Veröffentlichungsoptionen.** Datei > Exportieren > PDF hat Seiten (alle, aktuelle Seite,
  Seitenbereich über die Vordergrundseiten) und lässt die Seite Exportieren danach mit dem Bericht pro
  Seite geöffnet: Vektor oder Bild (und warum), was jede Seite verloren hat, eingebettete Schriften und
  abgelehnte Schriften.
- **Verläufe, Schatten, Leuchten.** Lineare und radiale Verläufe werden zu axialen und radialen
  PDF-Schattierungen (zusammengesetzte Exponentialfunktionen, Einheiten des Begrenzungsrahmens und
  `gradientTransform` beachtet, mit `sh` innerhalb des Ausschnitts der Füllung gemalt). Eine passende
  Graustufen-Schattierung in einer Luminanzmaske bewahrt die Transparenz pro Stopp, einschließlich der
  Verlaufstransformation (`viewer-pdf.test.ts`). Ein unterstützter
  unscharfer Schatten ist ein weich maskiertes Bild. Seit 2026-12-22 (`pdf-svg-effects.test.ts`) ist eine
  Verlaufskontur ein Schattierungsmuster entlang des Strichs, durch eine Maske gesehen, wenn sich die
  Deckkraft ihrer Stopps unterscheidet, ein Leuchten ein weichgezeichnetes Bild der verbreiterten Form,
  eine Spiegelung blendet durch eine Luminanzmaske aus (ihre Unschärfe ist ein Bild), und weiche Kanten
  sind eine weichgezeichnete Maske über der Vektorform. Auch das Leuchten einer Gruppe ist ein Bild
  (`pdf-copies.ts`). Wovon der Schreiber keine Umrisse hat (ein Leuchten um ein Bild oder um Text in einer
  Standardschrift, eine weichgezeichnete Spiegelung davon und ein eigenes Muster mit weichen Kanten), das
  malt der Browser in ein Bild mit derselben Detailtiefe (200 Pixel pro Zoll für das Muster), für bis zu
  200 Effekte je Seite (`pdf-effect-pictures.ts`). Darüber hinaus, bei einem Bild neben Text in einer
  mitgegebenen Schrift und wenn der Browser nichts malt, wird vereinfacht, und der Bericht weist darauf hin.
- **Schraffurfüllungen.** Das PDF wiederholt die 8 × 8-PNG-Kachel von Visio mit sechs Punkten pro Wiederholung,
  einschließlich ihrer Transparenz und der seitenausgerichteten Achsen. Umgebende Pfade bleiben Vektor und Text
  bleibt auswählbar (`render-fill-pattern.test.ts`). Bereichsverläufe aus mehreren Dreiecken
  und Muster, die der Exporter nicht dekodieren kann, erfordern weiterhin eine Bildseite.
- **Eingebettete Schriften.** Die Option `fonts` (jedes Binding und `visio-viewer.fonts`) nimmt
  Schriftdateien vom Host entgegen; die Byte-Einträge (und `data:`/`blob:`-URL-Einträge) werden hier
  eingebettet, und dieselben Schnitte werden vor dem ersten Setzen des Textes einer geladenen Zeichnung
  und im Rahmen von Datei > Drucken für die Anzeige registriert, sodass Bildschirm, Ausdruck und PDF
  einen Schnitt verwenden. Das ältere `visio-viewer.pdfFonts` (veraltet, nur PDF) fügt danach weiterhin
  TrueType-Dateien hinzu. Text in einer passenden Familie (und jeder Text außerhalb von WinAnsi, den
  eine gelieferte Schrift abdeckt) wird als Teilmengen-Schrift Type0/CIDFontType2 mit fortlaufenden
  CIDs, `/W`-Breiten aus der Schrift und einer ToUnicode-CMap geschrieben, sodass er auswählbar bleibt.
  Der Subsetter (`core/text/truetype`) nummeriert Glyphen neu, schreibt zusammengesetzte Komponenten um
  und verwirft das Hinting; TrueType-Schriften mit `fsType`-Lizenzen, die eingeschränkt
  sind oder kein Subsetting erlauben, werden abgelehnt und gemeldet. Eine OpenType-Schrift mit
  CFF-Umrissen wird vollständig eingebettet, eine mit CIDs adressierte (wie viele ostasiatische
  Schriften) auf die verwendeten Glyphen beschränkt. Geprüft mit
  Textextraktion über `pypdf` und einem Rendern einer Arial-Teilmenge (Latein, Minuszeichen,
  Griechisch, Kyrillisch) über `pymupdf`. Es wird nichts mitgeliefert. Weiterhin offen: XPS.
- **Komprimierte Streams, 2026-10-30.** Jeder Stream, den der Writer erzeugt, ist Flate
  (`/FlateDecode`): die Schriftdatei (`/Length1` bleibt die unkomprimierte Größe), ToUnicode, der
  Seiteninhalt und rohe Bilder. Bilder, die bereits einen Filter tragen (Flate oder JPEG), werden so
  geschrieben, wie sie sind. Das Deflate ist `zlibCompress` in `ooxml-core/opc` (das `fflate`, das der
  Core ohnehin mitliefert).
- **Die Backstage-Ansicht Datei spricht die Anzeigesprache, 2026-10-30.** Die Seiten, Kacheln, das
  Optionsfeld für PDF, der Exportbericht und die Statusmeldungen der Backstage-Ansicht laufen über
  dieselben Wörterbücher wie das Menüband (`locales/*-backstage.ts`). Weiterhin englisch: die im
  Schatten gerenderten Lit-Elemente der Navigation (Konto, Anwesenheit, Steuerelemente der
  Druckvorschau) und die Hinweise zu Qualitätseinbußen pro Seite, die der Core schreibt.

## Bahnbearbeitungen an von Visio gebauten Diagrammen, 2026-10-30 {#lane-edits-on-visio-built-charts-2026-10-30}

- **Von Visio gebaute Diagramme nehmen Bahnbearbeitungen an.** Der Rahmen, die Swimlane List, die Phase
  List, die Bahnen und die Trenner werden an ihren Mastern erkannt (CFF Container, Swimlane List, Phase
  List, Swimlane, Separator). Insert Swimlane kopiert die benachbarte Bahn (neue IDs und GUIDs, derselbe
  Master), Delete Swimlane entfernt sie samt ihrer Verbindungen, Resize stapelt neu. `cff-recalc.ts`
  berechnet die zwischengespeicherten Werte von Master-Instanzen aus den Formeln des Masters mit dem
  Interpreter des Editors neu; am nativen Fixture reproduziert es jeden von Visio geschriebenen
  Zwischenspeicher (null Abweichungen) und behält den Zwischenspeicher jeder Zelle, die es nicht
  auswerten kann (Design, Farben, Textmaße). Der Titelbereich, den der Rahmen von Visio über den Bahnen
  behält, bleibt erhalten. Visio 16 öffnete die bearbeitete Datei und meldete den Container, beide
  Listen und die neue Bahn in der Reihenfolge der Swimlane List.
- **Vertikaler Start.** Datei > Neu bietet Cross-Functional Flowchart (Vertical) an.
- **Laden.** Shapes, deren Mittelpunkt in einer Bahn liegt, werden im Modell den Mitgliedern dieser Bahn
  zugeordnet; die Reihenfolge der Liste bleibt unberührt. Gespeicherte Teile bleiben unverändert.
- **Weiterhin offen.** Vom Editor erzeugte Diagramme sind keine Instanzen der ausgeblendeten Master von
  Visio; Phasen, Optionen und Direction eines von Visio gebauten Diagramms werden abgelehnt; die
  Überschriftbögen der Master (`_ELLIPSE_*`) und `DEPENDSON`-Formeln auf Seitenebene werden nicht
  ausgewertet, daher bleiben ihre Zwischenspeicher. Das Setzen einer Bahnhöhe über COM am Fixture lässt
  das CFF-Add-in von Visio hängen, daher wurde über die gespeicherten Zwischenspeicher hinaus kein
  Live-Orakel für die Neuberechnung verwendet.

## Native funktionsübergreifende Flussdiagramme, 2026-10-30 {#native-cross-functional-flowcharts-2026-10-30}

- **Struktur von Visio.** `create-swimlanes` schreibt jetzt, was Visio 16 aus seiner eigenen Vorlage
  Cross-Functional baut (über COM gelesen): einen Rahmen CFF Container, der eine Phase List und eine
  Swimlane List hält (`msvStructureType` List, `msvSDListDirection`, Kategorien), die Bahnen als
  Listenmitglieder und die Trenner als Mitglieder der Phase List, alle über `Relationships`-Formeln
  verknüpft. `ContainerProperties` und `GetListMembers` von Visio melden für unsere Dateien den
  Container, beide Listen, die Reihenfolge der Bahnen und die Trenner. Die Listen, Bahnen und der Rahmen
  sind einfache Shapes mit den Zeilen als direkten Zellen: Die ausgeblendeten CFF-Master von Visio (und
  damit sein Add-in, das Bahnen einfügt und Ablagen behandelt) werden nicht geschrieben, und die
  Master-Gruppen-Bahnen eines von Visio gebauten Diagramms werden gelesen und eingeplant, aber von den
  Bahnbearbeitungen abgelehnt.
- **Beziehungsnummern korrigiert.** Die Art Container-zu-Mitgliedern ist 1 und Mitglied-zu-Container
  ist 4 (Listenmitglieder 2 und 5, Geschwisterlisten 11); der Editor hatte sie vertauscht. Früher
  gespeicherte Dateien werden weiterhin gelesen.
- **Direction, Phasenbeschriftungen, Seitenwachstum, ein Rückgängig-Schritt.** Direction > Horizontal
  oder Vertical dreht ein Diagramm (Bahnen behalten ihre Größe, Shapes werden an die gespiegelte Stelle
  getragen, Balken drehen sich); Trenner tragen einen Phasennamen, und die Phase List behält ihre
  Reihenfolge; die Seite wächst (rechts und oben) mit dem Rahmen im selben Stapel; das Löschen einer
  Bahn mit Schablonen-Shapes ist ein Stapel. Flussdiagramme mit einfachen Containern werden bei ihrer
  ersten Bearbeitung zu Listen überführt.
- **Beobachtet.** Beim Laden fügt Visio die Shapes unter einer Liste den Mitgliedern dieser Liste hinzu;
  harmlos für die Reihenfolge der Liste, aber nicht das, was Visio selbst speichert.

## Organigramm-Typen, Verbindungspunkt-Klebung und Belt-Größenänderung, 2026-10-31 {#org-chart-types-connection-point-glue-and-belt-resize-2026-10-31}

- **Typwechsel.** Org Chart > Subordinate an einem Position Belt ohne Untergebene ersetzt ihn jetzt
  durch eine Instanz des Masters Manager Belt (`ui/org-chart-belt.ts`): Die neue Instanz wird an die
  Stelle der alten gesetzt, übernimmt deren Text und die fünf Organigramm-Shape-Daten-Zeilen, jeder an
  das alte Shape geklebte Verbinder wird an das neue geklebt (unter Beibehaltung seines
  Verbindungspunkts), der Baum wird mit der neuen ID angeordnet, und das alte Shape wird zuletzt
  gelöscht, alles in einem Rückgängig-Schritt. Die Shape-ID der Position ändert sich. Ein Kollege ist
  immer ein Position Belt (der Kollege eines Assistenten ein Assistant Belt), und ein Assistent befördert
  seinen Vorgesetzten nie.
- **Über COM gelesen.** Ein aus ORGCH_M.VSTX abgelegter Executive Belt, über
  `Shape.CellsSRC(7, row, 0)` an einen Position Belt geklebt, behält beide Namen und zeichnet die
  Klebung als FromCell BeginX ToCell `Connections.Bottom.X` und FromCell EndX ToCell
  `Connections.Top.X` auf (ShapeRouteStyle 3).
- **Klebung.** Berichtslinien kleben jetzt am Bottom (Verbindungszeile 3) des Vorgesetzten und am Top
  (Zeile 0) des Untergebenen, geschrieben als `PAR(PNT(Sheet.N!Connections.X4,...))` mit ToCell
  `Connections.X4` / `Connections.X1`, wo Visio die Zeilen benennt (`Connections.Bottom.X`). Die
  Belt-Master benennen ihre Verbindungszeilen (Top, Left, Right, Bottom, Float) und geben ihnen kein IX;
  die Engine nummeriert solche Zeilen jetzt nach Position (`edit-stencil-connector.ts`), was die
  Klebung an diese Zeilen braucht. Eine verschobene Position behält ihre Linie an denselben Punkten (das
  vorhandene Folgen und Neurouten, durch einen Test abgedeckt).
- **In Visio gesehen (2026-12-29).** In einem Diagramm, das der Organigramm-Assistent von Visio gebaut hat und
  dessen Add-in lief, bleibt ein Manager Belt ohne Untergebene einer, und ein Position Belt, der durch eine
  geklebte Linie einen Untergebenen bekommt, bleibt einer, wie hier. Die Linie eines Assistenten endet an
  seinem Punkt Left, oder an Right, wenn er links von seinem Vorgesetzten steht.
- **Größenänderung.** Die Größe einer Belt-Master-Instanz lässt sich ändern. Die Neuberechnung der
  Instanz behält den gespeicherten Wert einer Zelle, die den eigenen Text des Shapes misst
  (`TEXTHEIGHT(TheText,TxtWidth)`), und der Textgrößendurchlauf nach der Bearbeitung misst ihn wie bei
  anderen textgroßen Shapes; eine aus einem solchen Wert errechnete Datenzelle behält ihren
  Zwischenspeicher. Drei Einheitenregeln waren nötig: LineWeight und die Img*-Zellen sind Längen, und
  eine ungetaggte User-Zelle, deren Formel mit einem Längenliteral beginnt (`5MM*DropOnPageScale`), ist
  eine Länge. Über COM gelesen: Der in der Größe geänderte Position Belt (2 x 1.2 in) stimmt mit einem
  Position Belt, den Visio 16 genauso in der Größe geändert hat, in 76 von 80 Zellen überein (die
  anderen drei sind die Position und die Texthöhe, die Visio für ein leeres Shape gemessen hat); die
  vierte, das PinY des Fotorahmens, weicht um 0.0035 in ab, weil die von der Formatvorlage geerbte
  Linienstärke aus dem gespeicherten Zwischenspeicher gelesen wird. Die Schrift einer Position ist die
  des Designs, die der Editor nicht misst, daher behält die Texthöhe ihren gespeicherten Wert
  (Diagnose `edit-text-size-kept`).

## Organigramm-Master, Import und Datentext, 2026-10-30 {#org-chart-masters-import-and-data-text-2026-10-30}

- **Master.** Eine Position ist eine Instanz des Masters Executive Belt, Manager Belt, Position Belt
  oder Assistant Belt von Visio, und eine Berichtslinie eine Instanz des dynamischen Verbinders der
  Schablone Organization Chart. Die fünf Master (mit ihren Formatvorlagen und dem Fotoplatzhalter) werden
  aus ORGCH_M.VSTX nach `org-chart-stencil-data.ts` kopiert
  (`scripts/office/visio/gen-visio-org-stencil.mjs`) und beim ersten Ablegen den Mastern der Zeichnung
  hinzugefügt, wobei jede UniqueID und BaseID erhalten bleibt, sodass die Dokumentschablone sie wie
  die von Visio auflistet. Über COM gelesen: Visio 16 öffnete die Vorlage, ein Diagramm mit hinzugefügtem
  Assistenten und Untergebenem, eines mit gelöschter Position und einen Import von zwölf Personen,
  listete alle Master mit den UniqueIDs von Visio, las Name, Title und ShapeType an jeder Position (0, 1,
  2, 5), den Text an jeder und beide Enden jedes Verbinders verklebt (`Connects.Count` 2). Ein Master,
  der ein Bild besitzt, wird mit ihm kopiert (ein gemeinsames `visio/media/image1.jpeg`). Die eine
  Änderung an den Mastern: `DisplayMode` 2 an der Wurzelgruppe, der Wert, den die Formatvorlage Normal
  von Visio ihr gibt, damit der Text einer Position in einer Zeichnung, deren Formatvorlage Normal
  unsere ist, vor ihrem Foto und Gürtel gezeichnet wird.
- **Assistenten.** Neben der Linie des Vorgesetzten in einem eigenen Band zwischen der Zeile des
  Vorgesetzten und der seiner Untergebenen (die Zeilen darunter machen Platz); die Linie fällt vom
  Vorgesetzten ab und tritt an der Seite des Assistenten ein. Das Layout ist jetzt ein aufgeräumter Baum
  (jeder Vorgesetzte über seinen Untergebenen, eine Zeile pro Ebene, Geschwister behalten ihre
  Reihenfolge).
- **Import.** Org Chart > Import Org Chart (auch auf der Registerkarte Data) liest eine CSV oder ein
  Excel-Blatt über den Leser der Registerkarte Data: die Spalten Name, Title und Reports To (der Name
  des Vorgesetzten, oder die ID, wenn es eine ID-Spalte gibt), optional Department, Telephone, E-Mail
  und Type (Assistant). Spitzen sind Executive Belts, Personen mit Untergebenen Manager Belts, der Rest
  Position Belts; das Diagramm kommt rechts neben das, was die Seite enthält, die Seite wächst, wenn
  nichts auf ihr verklebt ist, ein Rückgängig-Schritt.
- **Text und Daten.** Der Text einer Position ist ihr Name, dann ihr Titel; der Dialog Define Shape Data
  schreibt ihn neu, wenn sich eine der beiden Zeilen ändert.
- **Löschen.** Die Entf-Taste an einer einzelnen Position ist Delete Position: ein Stapel, ein
  Rückgängig-Schritt (neue Verbinder werden zuerst abgelegt und verklebt, die alten Verbinder und die
  Position zuletzt gelöscht).
- **Dafür nötige Änderungen an der Engine.** Gruppeninstanzen werden als Klebeziele registriert; der
  Verbinder des Organigramms (kein TextPosition-Steuerelement, Routenstil 3) ist ein dynamischer
  Verbinder, den der Editor anordnet und der den unteren Rand des Vorgesetzten mit dem oberen des
  Untergebenen verbindet; das Foto eines Gruppen-Masters blockiert das Verschieben der Gruppe nicht
  mehr; Master mit Bildern werden importiert; Seitenbearbeitungen in einem Ablagestapel laufen zuerst.
- **Nicht erledigt.** Das Ändern der Größe einer Position (die Texthöhenformel des Masters wird nicht
  ausgewertet), der Typwechsel, wenn eine Position Untergebene erhält, der Verzeichnisimport, die
  Optionen des Assistenten; das eigene Neurouten von Visio wird nicht ausgeführt: Seine Verbinder kleben
  an den Verbindungspunkten Top und Bottom, wo unsere am ganzen Shape kleben, daher routet Visio sie neu,
  wenn eine Position verschoben wird.

## Organigramm- und Vorlagen-Miniaturen, 2026-10-30 {#org-chart-and-template-thumbnails-2026-10-30}

- **Positionsdaten.** Positionen des Organigramms tragen die Organigramm-Shape-Daten-Zeilen von Visio
  (Department, Telephone, Name, Title, Email mit der Beschriftung E-Mail), die Zeilennamen und die
  Reihenfolge der Master Executive, Manager, Position und Assistant Belt, über COM aus ORGCH_M.VSTX
  gelesen. Visio 16 öffnete ein erzeugtes Diagramm mit hinzugefügtem Untergebenen und las alle 5 Zeilen
  an jeder Position und beide Enden jedes Verbinders an die richtigen Positionen geklebt (nur Lesen).
- **Registerkarte Org Chart.** Kontextabhängig, neben der Formatregisterkarte, solange eine Position
  ausgewählt ist: Subordinate, Coworker und Assistant (ein verklebter Verbinder, die Shape-Daten-Zeilen
  und eine Neuanordnung des Baums in einem Rückgängig-Schritt), Delete Position (ihre Verbinder
  entfallen, ihre Untergebenen wechseln zu ihrem Vorgesetzten) und Layout (das Hierarchielayout des
  Geometriebereichs). Positionen waren damals einfache Rechtecke; der Abschnitt oben hat sie ersetzt.
- **Vorlagen-Miniaturen.** Jede Kachel unter Neu zeigt ihre Vorlage, gezeichnet vom Seitenrenderer des
  Viewers (die Vorlage wird gebaut, geparst und als statisches SVG exportiert), kein gespeichertes Bild.

## Paritätswelle zwei, 2026-10-30 {#parity-wave-two-2026-10-30}

Ziel ist jetzt das aktuelle Microsoft 365 Visio. Offene Reste stehen in `docs/project/parity-checklist.md`.

- **Funktionsübergreifende Flussdiagramme.** Sechs Swimlane-Bearbeitungen (`create-swimlanes`,
  `insert-swimlane`, `delete-swimlane`, `resize-swimlane`, `insert-separator`, `set-swimlane-options`)
  auf einer reinen Stapelfunktion (`swimlane-stack.ts`), die Core und UI-Planer teilen, und die
  kontextabhängige Registerkarte Cross-Functional Flowchart neben der Formatregisterkarte. Visio 16
  öffnete die erzeugte Vorlage und eine bearbeitete Datei schreibgeschützt über COM ohne Reparatur und
  meldete den Rahmen und die Bahnen als Container. Die eigene CFF-Vorlage von Visio (schreibgeschützt)
  verwendet ausgeblendete Master CFF Container, Swimlane List und Phase List mit
  `DEPENDSON`-Listenbeziehungen; wir schreiben einfache Container, daher erkennen die Swimlane-Befehle
  von Visio unsere nicht. Das Verschieben eines Mitglieds eines Schablonen-Containers löst die
  Seitenabhängigkeitsprüfung nicht mehr aus: Eine `SUM(DEPENDSON(...))`-Formel in Relationships liest
  keine Mitgliedszelle.
- **Von Visio gespeicherte Verbinder.** In Visio über COM erstellte Zeichnungen (Klebung, AutoConnect,
  Kreuzungen, ein freies Ende) sind Fixtures; nach dem Verschieben von Shapes, erneutem Kleben und dem
  Ziehen von Enden entsprechen die Endpositionen der Verbinder im Core denen von Visio selbst
  (`edit-connector-visio-native.test.ts`). Die Klebung von AutoConnect mit `ToCell="PinY"` am ganzen
  Shape wird jetzt akzeptiert.
- **Kontextabhängige Registerkarten.** Picture Format, Container Format (Fit to Contents, Select
  Contents, Disband) und Chart Design (Edit Chart, Edit Data, Format Chart) teilen einen Mechanismus mit
  Shape Format.
- **Designschemata.** Schriftarten, Effekte und Verbinder werden einzeln angewendet, und jedes Untermenü
  markiert das aktuelle Schema. Text mit Design verwendet die Nebenschrift des Designs, wie es Visio 16
  für ein eingebautes Design über COM tat. Die eingebauten Designs tragen eine Schriftschema-ID in der
  eigenen Erweiterung von Visio, und jedes definiert jetzt einen Designeffekt, sodass Shapes mit
  Schnellformatvorlage auf einer Seite mit Design ihn zeigen können.
- **Vektor-PDF.** Seiten werden aus dem statischen SVG-Export umgewandelt: Pfade, Strichmuster,
  Pfeilspitzen, rechteckige Ausschnitte, Bilder und Text in Standardschriften, die `pypdf` (strikt)
  parst und `pdftotext` extrahiert. Qualitätseinbußen bei Effekten und Bildersatz werden pro Seite
  gemeldet.

## Paritätswelle, 2026-10-30 {#parity-wave-2026-10-30}

Sechs Erweiterungen kamen gemeinsam hinzu; der offene Rest jeder von ihnen steht in
`docs/project/parity-checklist.md`.

- **Paketarten.** `.vsdm`, `.vstx` und `.vstm` öffnen sich als Zeichnungen, `.vssm` für seine Master.
  Eine Bearbeitung behält ein deklariertes VBA-Projekt, seine Beziehung und seinen Inhaltstyp Byte für
  Byte und führt es nie aus; eine Vorlage wird als Zeichnung derselben Art gespeichert
  (`TEMPLATE_SAVED_AS_DRAWING`); eine Standardsignatur (`_xmlsignatures/`, Ursprungsbeziehung der Wurzel)
  wird mit `SIGNATURE_REMOVED` entfernt. Das Entfernen liest Teile über den begrenzten Paketleser, sodass
  zuerst die Eingabegrenzen gelten. Eine Signaturbeziehung an anderer Stelle oder ein nicht deklariertes
  VBA-Projekt lehnt die Bearbeitung weiterhin ab. Keine native Prüfung einer bearbeiteten `.vsdm`.
- **Neue Vorlagen.** Blank Drawing, Basic Flowchart, Cross-Functional Flowchart und Basic Organization
  Chart werden mit den vorhandenen Writern und eingebauten Mastern erzeugt. Visio 16 öffnete alle drei
  über COM ohne Reparaturabfrage, mit den erwarteten Shape-Anzahlen (9, 14, 11). Bahnen sind einfache
  Shapes in einem Container, nicht der Swimlane-Master von Visio.
- **Designfarben.** Design > Variants > More > Colors schreibt `ColorSchemeIndex` (und die
  Zwischenspeicher für Variante und Farbe) und lässt die Auswahl von Effekt, Verbinder und Schriftart
  unberührt. Visio 16 öffnet eine Zeichnung im Design Harbor mit Ember-Farben und behält
  1004/1002/1002/1002; ob Visio Ember dann auf Shapes mit Schnellformatvorlage malt, wurde nicht
  beobachtet (das Muster verwendet explizite Füllungen).
- **Registerkarte Shape Format.** Kontextabhängig, angezeigt, solange Shapes ausgewählt sind, mit Shape
  Styles, WordArt Styles (mit Begründung deaktiviert), Arrange und Size. Ihre Steuerelemente sind die
  wiederverwendeten Home-Builder, ihr Zustand wird von Home gespiegelt (`viewer-contextual-tabs.ts`).
  Browser-Specs, die einen Befehl einmal ansprechen, beschränken sich jetzt auf die nicht
  kontextabhängigen Registerkarten.
- **Ziehen von Seitenregistern.** Zeigerziehen mit Schwelle, Einfügemarkierung und Escape, über die
  vorhandene Bearbeitung `reorder-page` (ein Rückgängig-Schritt); Hintergrundseiten bewegen sich nur
  untereinander. Das Ziehen wird mit den Blattregistern von Excel geteilt
  (`src/ui/src/chrome/tab-drag.ts`).
- **InfiniteLine.** Wird als offener Strich gezeichnet, durch jede Vorfahrentransformation auf die Seite
  beschnitten. Schablonenvorschauen verwenden die eigenen Seitengrenzen des Masters oder ein lokales
  Shape-Feld, wenn die Seitenmaße fehlen. Ein synthetisches Visio-16-Fixture deckt diagonale,
  waagerechte und senkrechte Linien ab; Core-Tests decken auch transformierte Gruppen und unabhängige
  Master-Grenzen ab, und alle sechs Browser-Bindings prüfen die gezeichneten Vorschauen
  (`stencil-infinite-line.spec.ts`).

## Proportionale Größenänderung, 2026-10-30 {#proportional-resizing-2026-10-30}

Das Ziehen eines Eckgriffs behält jetzt die Proportionen des Shapes, und Umschalt behält sie an jedem
Griff, wie es die
[Anleitung zur Größenänderung](https://support.microsoft.com/en-us/visio/resize-a-shape) von Microsoft
für Visio beschreibt. Die Achse, die sich stärker geändert hat, bestimmt den Maßstab; ein seitliches
Ziehen mit Umschalt vergrößert die andere Achse um ihre Mitte (Anker 0.5). Dieselbe Regel gilt für das
umgebende Rechteck einer Mehrfachauswahl und für flache lokale Gruppen. Das Verhältnis übersteht das
Minimum von 1/16 Zoll.
Seitliche Griffe ohne Umschalt ändern weiterhin eine Dimension. Die Regel liegt im Core
(`visioResizeKeepsProportions`, `visioProportionalSize` in
`src/core/visio/ui/shape-resize.ts`), sodass jedes Binding sie vom gemeinsamen Viewer-Element erhält.

Nicht belegt: ein nativer Vergleich der Geste selbst (COM kann einen Griff nicht ziehen, und
Tastatureingaben in ein sichtbares Visio sind hier nicht erlaubt), Strg und Alt während einer
Größenänderung sowie Ausrichtungs- oder Größenabgleichshinweise bei der Größenänderung.

Verifikation: Die Visio-Core-UI-Tests (270) und die Visio-UI-Tests (1,329) bestehen, und die
Browser-Specs für Größenänderung, Auswahl-Größenänderung, Gruppen-Größenänderung, Schablonen und mobile
Ansicht bestehen in allen sechs Demos (26 Tests).

## Größenänderung flacher lokaler Gruppen, 2026-10-28 {#flat-local-group-resizing-2026-10-28}

Eine ausgewählte flache lokale Gruppe hat jetzt acht Größenänderungsgriffe. Ihre gewöhnlichen,
achsenparallelen Mitglieder können mit der Gruppe skalieren oder ihre Größe behalten, während ihre
Positionen skaliert werden, gemäß konstanten lokalen Werten von ResizeMode (0 erbt, 1 positioniert neu,
2 skaliert). Das Elternelement darf gedreht oder gespiegelt sein; außermittige lokale Pins, gespiegelte
Mitglieder und Zeichnungsmaßstäbe bleiben erhalten. Eine Geste zeigt einen Rahmen als Vorschau, ohne die
Quelle zu ändern, und übernimmt dann eine einzige rückgängig machbare Transaktion.

Der Writer verwendet die vorhandene verankerte Größenänderungsgeometrie und den Formel-Evaluator wieder.
Literale Transformationen von Mitgliedern erhalten proportionale Formeln des Elternelements. Selbst
verfasste und geschützte Formeln bleiben nur erhalten, wenn die Auswertung die verlangte endgültige Pose
nachweist. Derselbe Nachweis prüft Größen-, Positions- und Seitenverhältnissperren sowie betroffene
Zwischenspeicher. Die Prüfungen von Paket- und Formatvorlagen-Abhängigkeiten schließen Schreibvorgänge
an Kindern ein, noch bevor Skalierungsformeln existieren, einschließlich einer Gruppe, die früher in
derselben Transaktion erstellt wurde.

Diese Teilmenge schließt verschachtelte Gruppen, gedrehte Mitglieder, Schablonenmitglieder, Klebung,
Ebenenzugehörigkeit, nicht unterstützte Formeln und ein vom Standard abweichendes ResizeMode auf
Seitenebene aus. Die Größenänderung nicht verankerter Gruppen, Gruppenspiegelungen und Gruppen in einer
Größenänderung einer Mehrfachauswahl bleiben nicht unterstützt. Die allgemeine Gruppensemantik von Visio
und die native Abnahme am Desktop sind weiterhin offen; erzeugte Fixtures und Browser-Abläufe sind kein
Paritätsnachweis.

Die [ResizeMode-Referenz](https://learn.microsoft.com/en-us/office/client-developer/visio/resizemode-cell-shape-transform-section)
von Microsoft definiert die von dieser Implementierung verwendeten Moduswerte.

Verifikation: 4,256 Core-Visio-Tests bestanden (200 optionale übersprungen), und 1,323 Visio-UI-Tests
bestanden (acht optionale übersprungen). Strikte Typprüfungen für Core, UI und Viewer, Core-/UI-Builds
und Lint-/Formatprüfungen der geänderten Quellen bestanden. Zwölf Browser-Abläufe bestanden mit Vanilla,
React, Vue, Angular, Svelte und Solid und deckten die Größenänderung von Gruppen und Mehrfachauswahlen,
Abbruch, Verlauf, Speichern/Wiederöffnen und Aufheben der Gruppierung ab. Der Gruppentest wählt die
wieder geöffnete Gruppe über ihr Tastaturziel aus, weil die Mitte des Begrenzungsrahmens leerer
SVG-Raum sein kann. Für diese Erweiterung wurden keine native Visio-Abnahme, kein erneuter Lauf mit
paketierten Konsumenten und kein `verify`-Skript ausgeführt.

## Größenänderung einer Mehrfachauswahl, 2026-10-28 {#multi-selection-resize-2026-10-28}

Zwei oder mehr ausgewählte gewöhnliche, achsenparallele lokale Shapes teilen jetzt acht
Größenänderungsgriffe. Das Ziehen skaliert ihre Größen und Abstände gemeinsam, während die gegenüberliegende
Kante oder Ecke der Auswahl fest bleibt. Spiegelungen, außermittige lokale Pins und Zeichnungsmaßstäbe
werden unterstützt. Das Überqueren eines gegenüberliegenden Griffs begrenzt den gemeinsamen Maßstab, um
die Mindestgröße jedes Mitglieds zu wahren, ohne eine Spiegelung einzuführen. Ein Ziehen erzeugt eine
Quelltransaktion und einen Rückgängig-Schritt; die Auswahl bleibt über Rückgängig und Wiederholen
erhalten.

Gespeicherter Inhalt bleibt während der Rahmenvorschau unverändert. Abgebrochene oder veraltete Gesten
verwerfen die Vorschau. Ein geschütztes Mitglied lehnt den gesamten Stapel ab, und der Core prüft jede
zugesagte endgültige Pose, bevor der Verlauf das Ergebnis akzeptiert: Formeln über mehrere Shapes hinweg
dürfen ein früheres Mitglied nach seinem Befehl nicht stillschweigend ändern.

Der Plan und die Geometrieprüfung liegen im Core. Die gemeinsame UI zeichnet den Rahmen und übernimmt den
Stapel für alle sechs Bindings. Dabei wird die vorhandene gemeinsame Größenänderungsgeometrie von
PowerPoint mit unabhängigen Minima pro Achse wiederverwendet; kein Algorithmus wurde in einen Viewer oder
ein Binding kopiert.

Dies ist eine begrenzte Bearbeitungsteilmenge, keine native Parität mit Visio. Gemischte Auswahlen mit
gedrehten Shapes, lokalen Gruppen, Schablonen-Instanzen, Ebenen oder angehängten Verbindern erhalten
keine Griffe für Mehrfachauswahlen. Das Verhalten bei Einzelauswahl bleibt unter den bisherigen
Zulassungsregeln erhalten. Allgemeine Gruppen-Größenänderung, Modifikatoren und Einrasten bei der
Größenänderung sowie native Vergleiche von Mehrfachauswahlen bleiben offen. Microsoft Visio ist auf dem
für diese Erweiterung verwendeten Rechner nicht registriert, daher belegen erzeugte
Roundtrip- und Browser-Fixtures keine Gleichwertigkeit mit dem Desktop.

Verifikation: 6,873 Visio-/gemeinsame Geometrietests bestanden (200 optionale übersprungen), und 1,343
Visio-UI-/gemeinsame Interaktionstests bestanden (acht optionale übersprungen). Typprüfungen und Builds
von Core und UI, das vollständige `check` des Viewers und seine abschließende Typprüfung einschließlich
der Browser-Specs bestanden. Die Haupt-Browser-Suite bestand 227 Tests (715 optionale Fixture-Fälle
übersprungen), einschließlich des neuen Ablaufs in allen sechs Demos; alle 36 Browser-Tests der
Framework-Komponenten bestanden ebenfalls. Der neue Browser-Test wurde korrigiert, um die Rundung der
Zeigerkoordinaten zuzulassen, Speicherstände mit der gemessenen Vorschau zu vergleichen und vor dem
Export der Quelle zur Prüfung auf den Bearbeitungs-Worker zu warten.
Alle neun Workspace-Tarballs bestanden die Installation bei einem sauberen Konsumenten sowie die
Prüfungen der Deklarationen und Worker, und ihr paketierter Browser-Konsument bestand mit allen sechs
Frameworks. Diese letzte Stufe lief über `test:packages:workspace`, nachdem das Konsumenten-Fixture
neu erzeugt worden war, das die frühere Prüfung der Registry-Pakete entfernt hatte.

## Präzises Ziehen von Shapes und gemeinsame Geometrie, 2026-10-28 {#precise-shape-dragging-and-shared-geometry-2026-10-28}

Das Verschieben von Shapes unterstützt jetzt Alt, um das Einrasten zu umgehen, Umschalt, um die
Bewegung auf eine Seitenachse zu beschränken, und Alt+Umschalt zusammen. Die Modifikatoren werden bei
jeder Vorschau und noch einmal beim Loslassen gelesen. Ein eingeschränktes Ziehen zeigt Hinweise nur auf
seiner Bewegungsachse und kann durch Raster- oder Shape-Einrasten nicht von der Achse gezogen werden. Das
Einrasten am Raster folgt Snap & Glue unabhängig von der Sichtbarkeit unter View > Grid. Das ersetzt die
Einschränkung des ausgeblendeten Rasters im Eintrag vom 2026-10-10 weiter unten.

Der vorhandene quellengestützte Stapel behandelt ein oder mehrere ausgewählte Shapes, Verlauf, Erhalt der
Auswahl und Schutzfehler. Diese Erweiterung ändert das Verschieben des Shape-Körpers; die Modifikatoren
für Verbinder-Endpunkte, Größenänderung und Drehung behalten ihr bisheriges Verhalten. Der Größenabgleich
des Dynamic Grid, die vollständige Abdeckung der Einrastziele und die native Gleichwertigkeit der
Interaktion bleiben offen.

Der Hilfsbaustein von PowerPoint für die Seitenverhältnis-Beschränkung und seine Tests liegen jetzt in der
gemeinsamen Core-Geometrie, mit kompatiblen UI-Re-Exporten. Durch diese Extraktion wird keine neue
Größenänderungsfunktion von Visio beansprucht. Die aktuellen offenen Lücken über alle Produkte hinweg
stehen in `docs/project/parity-checklist.md` im Stammverzeichnis des Repositorys.

Verifikation: 4,209 Visio-/Core-Geometrietests bestanden (200 optionale übersprungen), und 1,359
gemeinsame Visio-UI-/PowerPoint-Interaktionstests bestanden (acht optionale übersprungen). Die
abschließenden Regressionen zu Koordinatenprüfung und Modifikatoren bestanden ebenfalls nach den letzten
Codeänderungen. Strikte Typprüfungen für Core und beide UIs, Core-/UI-Builds, Lint-/Formatprüfungen der
geänderten Dateien und der vollständige Befehl `check` des Viewers bestanden. Die Haupt-Browser-Suite
bestand 221 Tests (715 optionale Fälle übersprungen), einschließlich des aktualisierten Ablaufs in allen
sechs Demos. Die 36 Browser-Tests der nativen Komponenten bestanden in einem abschließenden seriellen
Lauf; frühere gleichzeitige Läufe hatten sporadische Fehler beim Laden, im Verlauf und bei Designs.
Diese Browser-Komponenten sind Framework-native Steuerelemente, nicht Microsoft Visio selbst.
Die neun Workspace-Tarballs bestanden die Installation bei einem sauberen Konsumenten sowie die
Prüfungen der Deklarationen und Worker; ihr paketierter Browser-Konsument hängte alle sechs Frameworks
ein und prüfte Auswahl, Duplizieren, Zwischenablage-Transaktionen und gespeicherte Worker-Bearbeitungen.
Für diese Erweiterung wurde kein neues Microsoft-Visio-Desktop-Orakel ausgeführt.

## Verbindersprung-Formatierung und Druckerhalt, 2026-10-12 {#connector-jump-formatting-and-print-preservation-2026-10-12}

Page Setup enthält jetzt die Steuerelemente Layout and Routing für Sprungplatzierung, Stil und
waagerechte/senkrechte Richtung. Änderungen werden als eine rückgängig machbare Transaktion gespeichert.
Gespeicherte Überschreibungen von Verbinderstil und Richtung folgen der Mastervererbung und überschreiben
die Seiteneinstellungen in Canvas- und SVG-Ausgabe. Druck-Schnappschüsse behalten jetzt die
Routen-, Klebe- und Seitenlayoutinformationen, die nötig sind, um diese Sprünge zu erhalten.

Die native Aufzählung des Seitenstils ist korrigiert: 0 und 1 sind Arc, 2 ist Gap, 3 ist Square, und 4 bis
9 sind zwei bis sieben Seiten. Früherer Code interpretierte diese als nullbasierte Stilliste und lehnte 9
ab. Die Zuordnungen folgen der
[LineJumpStyle-Referenz](https://learn.microsoft.com/en-us/office/client-developer/visio/linejumpstyle-cell-page-layout-section)
von Microsoft.

Core-Tests decken zwischengespeicherte/geerbte Überschreibungen, Speichern/Wiederöffnen der
Seitenrichtung, native Stilwerte und die Richtung bei gespiegelter/umgekehrter Geometrie ab. UI-Tests
decken den Dialog, Rückgängig/Wiederholen und Druck-Schnappschüsse ab, einschließlich verklebter
Verbinder ohne explizite Routenmetadaten. Ein echter Chromium-Test deckt die neue Registerkarte, den
nativen Gap-Wert, gespeicherte Richtungen, den Verlauf und die passende Druckgeometrie ab.

Verbindersprung-Richtlinie, -Stil und -Richtungen sind jetzt in Format Shape bearbeitbar. Der
Richtlinien-Renderer stimmt mit 125 gemessenen SVG-Fällen von Visio 16 überein, einschließlich
Konflikten zwischen Überschreibungen von Verbindern. Das native Visio öffnete alle vier bearbeiteten
Einstellungen erneut.

Sprungbreiten verwenden jetzt gespeicherte waagerechte/senkrechte Faktoren, Routenabstand und
Zeichnungsmaßstab und stimmen mit 68 nativen Messungen von Visio 16 überein. Page Setup legt auch
Größenprozente offen. Weitere 160 native Beobachtungen belegen eine Dimensionierung/Richtlinie nach
vorherrschender Achse für schräge gerade Linien und bestätigen, dass gekrümmte Verbinder Sprünge
auslassen. Exakte 45-Grad-Gleichstände und die Routenchronologie bleiben eingeschränkt.

Gespeicherte native gerade Verbinder speichern Sprünge in Geometry-Zeilen zwischen. Unterstützte einfache
Zeilen werden jetzt auch beim Speichern aktualisiert, nicht nur bei der Anzeige; die native
Abnahme von Wiederöffnen/SVG deckt deaktivierte Sprünge, Lücken, größere Bögen und umgekehrte Richtung
ab. Die Zuordnung des y-aufwärts gerichteten ArcTo-Schwenks ist korrigiert. Unbekannte Zeilenmetadaten
und Formelbezüge der Geometrie behalten ihren Zwischenspeicher mit einer Diagnose, und unveränderte
Sprungeinstellungen schreiben ihn nicht neu. Siehe
`scripts/office/visio/visio-line-jump-acceptance.ps1` und die Belege unter
`src/core/visio/__fixtures__/native-line-jumps.md`.

Diese Änderungen belegen keine native visuelle Parität mit Visio. Der Eintrag unten hält den früheren
Stand vom 2026-10-10 fest; seine fehlenden Steuerelemente für Richtung/Stil sind hier überholt.

## Linienüberbrückungen, Ruler & Grid, Snap & Glue und eine waagerechte Legende, 2026-10-10 {#line-jumps-ruler-grid-snap-glue-and-a-horizontal-legend-2026-10-10}

Vier Befehle, die deaktiviert angezeigt wurden, funktionieren jetzt, jeweils als eine rückgängig
machbare Bearbeitung der Zeichnung:

- Design > Connectors > Show Line Jumps. Sich kreuzende Verbinder werden mit einem Sprung gezeichnet,
  gemäß LineJumpCode der Seite (keiner, waagerechte Linien, senkrechte Linien, zuletzt oder zuerst
  angezeigt) und LineJumpStyle (Bogen, Lücke, Quadrat, zwei bis sieben Seiten), auf dem Bildschirm und im
  SVG-Export. Der Schalter schreibt LineJumpCode 1 oder 0. Eine Seite ohne die Zellen springt auf
  waagerechten Linien mit Bögen, wie von Visio 16 aufgezeichnet.
- View > Show > Ruler & Grid (der Dialogstarter der Gruppe). Lineal-Unterteilungen und Nullpunkt sowie
  Rasterabstand (Fine, Normal, Coarse, Fixed), Mindestabstand und Ursprung, pro Achse, als
  PageSheet-Zellen gespeichert. Das Canvas-Raster, Snap to Grid und die Lineale folgen ihnen.
- View > Visual Aids > Snap & Glue (der Dialogstarter der Gruppe). Ob Einrasten und Kleben aktiv sind und
  die Listen Snap to und Glue to, gespeichert als DocumentSettings der Zeichnung.
- Data > Insert Legend > Horizontal.

Eine mit diesen Bearbeitungen geschriebene Zeichnung wurde in Visio 16 geöffnet, das jede Zelle und
Einstellung mit den gespeicherten Werten zurücklas und die Datei erneut speicherte.

Nicht übereinstimmend oder näherungsweise:

- Nur routbare oder verklebte Verbinder mit geraden Segmenten springen oder werden übersprungen;
  gekrümmte Verbinder und mit dem Linienwerkzeug gezeichnete Linien nicht. Die Sprungbreite ist eine
  Schätzung (die Basisgröße von Visio ist nicht dokumentiert), und "last routed line" wird als zuletzt
  angezeigt behandelt. Die Sprungzellen pro Verbinder (ConLineJumpCode, ConLineJumpStyle,
  ConLineJumpDirX/Y) werden nicht gelesen, und der Dialog Layout & Routing hat weiterhin keine Seite für
  Linienüberbrückungen.
- Die Schritte des variablen Rasters bei 100 % (1/4, 1/2 und 1 Zoll für Fine, Normal und Coarse) sind
  vom Fenster von Visio abgelesen. Normal- und Coarse-Lineale zeigen die Hälfte und ein Viertel der
  Unterteilungen, was eine Regel dieses Editors ist.
- Snap & Glue wirkt auf Snap (Raster und Hilfslinien), Glue und Glue to connection points. Die übrigen
  Auswahlmöglichkeiten werden nur für Visio gespeichert, und der Dialog sagt das. Die Bedeutung der Bits
  folgt den Aufzählungen VisSnapSettings und VisGlueSettings von Visio und wurde nicht Feld für Feld mit
  dem Dialog von Visio verglichen. Snap to Grid braucht weiterhin View > Grid eingeschaltet, wo Visio
  auch an einem ausgeblendeten Raster einrastet. View
  > Dynamic Grid bleibt ein Schalter pro Viewer und schreibt nicht
  > DynamicGridEnabled; die Registerkarte Advanced (Einrastkraft, Erweiterungen, Winkel) ist
  > nicht gebaut.

Weiterhin deaktiviert, mit je einem schlichten Satz:

- Noch nicht gebaut: Review > Check Accessibility (wie Visio den Alternativtext eines Shapes speichert,
  wurde nicht aufgezeichnet, daher gibt es keine ehrliche Bearbeitung des Alternativtexts, die dazu
  passt), die Registerkarte Tabs des Dialogs Text, Data Graphics Position, Configure und Auto Space,
  Data Graphic Fields, Advanced Data Graphics und Link Data.
- Keine mitgelieferten Daten oder kein Codec: Review > Thesaurus und CAD Drawing.
- In einem Browser-Editor nicht möglich: SharePoint Workflow, New Window, Arrange All, Cascade, Switch
  Windows, Macros, Add-Ons und Ink.

## Schablonengruppen und ihre Teile, 2026-10-10 {#stencil-groups-and-their-parts-2026-10-10}

Schablonenformen, die Gruppen sind (Visios Can, Cube und Pyramid, die meisten Netzwerk-
und Personenformen), werden wie einzelne Schablonenformen bearbeitet. Was gespeichert
wird, wurde mit Visio 16 aufgezeichnet (`scripts/office/visio/record-visio-group-instance.ps1`)
und stimmt für Can, Cube und die verschachtelte Pyramid Zelle für Zelle damit überein;
hier gespeicherte Dateien öffnen sich in Visio erneut, wobei jedes Teil weiterhin an
seinen Master gebunden ist.

- Größenziehpunkte, Size & Position, Ziehen, Verschieben mit den Pfeiltasten, Rotate
  und Flip funktionieren an einer Schablonengruppe; ihre Teile folgen über die
  Formeln des Masters.
- Füllung, Linie und Textformatierung einer Gruppe erreichen jedes Teil, wie es Visios
  Menüband tut. Ein Teil, dessen Master seine Farbe selbst berechnet (die schattierten
  Flächen des Cube), behält sie.
- Ein zweiter Klick in eine ausgewählte Gruppe wählt ein Teil einzeln aus: Es nimmt
  Füllung, Linie und Textformatierung sowie seinen eigenen Text an. Größe und Position
  bleiben bei der Gruppe.
- Ein Master mit mehreren Formen auf oberster Ebene wird wie in Visio als eine Gruppe
  aus dem Document Stencil abgelegt.

Weiterhin abgelehnt, jeweils mit einem klaren Satz:

- Das Ändern der Größe einer Gruppe, von deren Teilen eines eine eigene Größe behält
  (Visio skaliert ein solches Teil; diese Skalierung wird nicht nachgebildet). Sie
  lässt sich weiterhin verschieben und drehen.
- Eine Gruppe, die ein Bild enthält, oder eine Form, die ihr auf der Seite hinzugefügt
  wurde.
- Das einzelne Verschieben oder Skalieren eines Teils; das Füllen eines Teils, dessen
  Master die Füllung schützt.
- Ein Master, dessen Formen auf oberster Ebene gedreht oder gespiegelt sind, wird nicht
  abgelegt.
- Die Textformatierung erreicht nur die Teile, die bereits Text enthalten; Visio
  speichert die Formatvorlage auch bei Teilen ohne Text.
- Auf der Seite gezeichnete Gruppen (nicht aus einer Schablone) lassen sich weiterhin
  verschieben, aber nicht skalieren.

## Formen, die ihre Größe aus ihrem Text ableiten, 2026-10-10 {#shapes-that-size-themselves-from-their-text-2026-10-10}

Eine Form, deren Größe ihrem Text folgt, folgt ihm jetzt auch hier: ein Textfeld, dessen
Höhe `TEXTHEIGHT(TheText, Width)` ist, eine Beschriftung, die so breit ist wie
`TEXTWIDTH(TheText)`, und das Resize with Text der Flussdiagrammformen. Nach einer
Textbearbeitung, einer Änderung von Schriftart, Größe oder Stärke, einer Änderung des
Textblocks oder einer Größenänderung werden die Größe und alles, was sich daraus ergibt
(Pin, Textblock, Geometrie, Verbindungspunkte, die Menüzellen, die Resize with Text
ein- oder ausblenden), neu berechnet, und mit der Form verklebte Verbinder werden neu
geroutet. Bei einer Schablonenform werden die neuen Werte als Caches der Formeln des
Masters gespeichert, die weiterhin gelten.

Mit Visio 16 aufgezeichnet: TEXTWIDTH ist die breiteste Zeile aus den eigenen
Zeichenbreiten der Schrift, ohne Hinting und Kerning, zuzüglich der Breite eines
Leerzeichens und des linken und rechten Rands. TEXTHEIGHT ist 120 % der Schriftgröße
je Zeile (oder der eigene Zeilenabstand des Absatzes) zuzüglich des oberen und unteren
Rands, umbrochen bei der angegebenen Breite abzüglich der seitlichen Ränder.

Gemessen an 192 aufgezeichneten Zeichenketten (Calibri, Arial und Segoe UI, normal und
fett, 8 bis 24 pt, mit und ohne Ränder): Jede Breite liegt innerhalb von 0,011 pt von
Visios Wert. Von 960 umbrochenen Höhen sind 948 gleich und 12 bleiben offen. Bei einer
Flussdiagramm-Form Process, die Visio für eine lange Beschriftung vergrößert hat,
schreibt das Verkleinern und erneute Eingeben der Beschriftung dieselben zwischengespeicherten
Werte wie Visio, Zelle für Zelle. Vier hier gespeicherte Zeichnungen (11 pt, normal und
fett) wurden in Visio erneut geöffnet, mit der Höhe, die Visio selbst berechnet.

Bei der gespeicherten Größe belassen, mit einem Hinweis in den Diagnosen der Bearbeitung,
statt eine zweifelhafte Größe zu schreiben:

- Eine Schrift, die die Messungen nicht abdecken. Eingebaut: Calibri, Calibri Light,
  Arial, Segoe UI und Times New Roman, normal und fett, druckbares ASCII. Im Browser
  werden andere installierte Schriften, kursive Schnitte und andere Zeichen mit den
  Schriften des Browsers bei 1 % Toleranz gemessen; eine nicht installierte Schrift
  wird nie gemessen. Dieser Browserpfad ist nicht mit Visio verglichen.
- Eine Schrift, die nicht sicher bekannt ist: eine fehlende Schriftzelle oder eine,
  die dem Schriftschema eines Designs entnommen ist. Eine Designschrift ohne ausgewähltes
  Schriftdesign wird wie in Visio zur Stammschrift von No Style aufgelöst.
- Eine Zeile, die um weniger als die Toleranz hineinpasst oder überläuft (0,05 % bei
  den eingebauten Tabellen).
- Absätze mit Aufzählungszeichen sowie Hochstellung und Tiefstellung, deren Größe Visio der
  Schrift entnimmt. Kapitälchen, Großbuchstaben und große Anfangsbuchstaben werden so gemessen,
  wie sie gezeichnet werden.
- Eine Größenformel, die mehr als Arithmetik um die beiden Textfunktionen benötigt,
  eine andere Form, deren Formeln die in der Größe geänderte Form lesen, und ein
  verklebter Verbinder, der nicht neu geroutet werden kann.

Die Zeilen sind diejenigen, mit denen die Zeichnung dargestellt wird (`layoutVisioText`), daher folgen
Absatzabstände, Einzüge, Tabulatoren und Zeilenumbrüche den Visio-16-Aufzeichnungen von
`scripts/office/visio/record-visio-text-lines.ps1` (`text-lines-native.test.ts`). Beim Tippen wächst nur der Bearbeitungsrahmen (um
die Mitte der Form oder weg von der Kante, an der der Text ausgerichtet ist); die Form
nimmt ihre neue Größe an, wenn der Text gespeichert wird.

## Visios Dynamic connector, 2026-10-10 {#visios-dynamic-connector-2026-10-10}

Visios eigener Verbinder ist eine Schablonenform (eine Master-Instanz). Bisher wurde
jede Bearbeitung von ihm oder einer mit ihm verklebten Form abgelehnt. Er wird jetzt so
neu geroutet, wie Visio ihn speichert, aufgezeichnet mit Visio 16 über
`scripts/office/visio/record-visio-instance-connector.ps1` und Zelle für Zelle verglichen:

- Eine mit einem Dynamic connector verklebte Form lässt sich verschieben, in der Größe
  ändern und drehen, ob gezeichnet oder aus einer Schablone; der Verbinder folgt. Für
  die aufgezeichneten Fälle (ein gerader Verlauf, ein Knick, ein senkrechter Verlauf,
  eine in der Größe geänderte und eine gedrehte Form, ein Ende an einem Verbindungspunkt)
  entspricht der gespeicherte Verbinder dem von Visio.
- Der Verbinder übernimmt Design > Connectors (rechtwinklig, gerade, gekrümmt), lässt
  sich verschieben und zeigt seine beiden Endpunkt-Ziehpunkte: Das Ziehen eines Endes
  weg löst die Verklebung wie in Visio, und das Ablegen auf einer Form oder einem
  Verbindungspunkt verklebt es.
- Das Connector-Werkzeug und AutoConnect verkleben mit Schablonenformen, und aus einer
  Form bestehende Schablonenformen sind Hindernisse, um die ein rechtwinkliger Verbinder
  herumführt.
- Beim Ziehen folgen AutoConnect-Verknüpfungen, die `PinY` verwenden, dem Shape genauso wie
  solche mit `PinX`. Ohne Verbindungspunkte an beiden Shapes können sich freie
  Enden über die gemeinsame Höhe zweier einander zugewandter Seiten ausrichten.
  `edit-connector-visio-native.test.ts` prüft die Vorschau gegen die aufgezeichneten
  AutoConnect-Endpunkte, und `edit-stencil-connector.test.ts` deckt freie Enden ab.
- Im Beispiel Order to delivery bleiben nach dem Speichern und erneuten Öffnen alle 36 Verbinderenden verklebt, wenn
  Pick and pack, die zugehörige Warehouse-Bahn oder der gesamte Rahmen verschoben wird.
  Das Verschieben des Rahmens nimmt beide Listen, alle fünf Bahnen, beide Trenner und die
  Schritte mit und lässt die Legende stehen. Der Titelblock auf der Hintergrundseite
  kann beim Duplizieren des Titels auch eine Shape-ID wiederverwenden, auf die die Vordergrundseite verweist.
  Das sind Paket-Roundtrips in `edit-master-sample.test.ts`.
- Der Dynamic connector im Document Stencil lässt sich auf der Seite ablegen: ein
  Verbinder mit zwei freien Enden, gespeichert, wie Visio einen abgelegten speichert.
- Die Seite, die jedes Ende einnimmt, folgt für die aufgezeichneten Positionen Visio:
  geradeaus zwischen einander zugewandten Seiten (mit einem Versatz nahe der ersten
  Form, wenn sie nicht auf gleicher Höhe liegen), seitwärts und dann nach oben oder
  unten, wenn sich die Formen überlappen oder in der Höhe fast berühren, sonst nach
  oben oder unten und dann von der Seite hinein.
- Ein gerader Dynamic connector endet auf dem Umriss dessen, woran er geklebt ist (Aktualisierung
  2026-12-29): auf dem ersten, den die Linie durch die Mitte der Form oder Gruppe trifft, oder in der
  Mitte, wenn sie keinen trifft. Aufgezeichnet für 31 Arten von Formen und Gruppen in Visio 16
  (`edit-straight-glue-native.test.ts`). Eine abgerundete Ecke neben einer Kurve oder eines Umrisses mit
  einem `PolylineTo` zählt als eckig, da sie hier nicht rund gezeichnet wird.
- Gezeichnete Formen in einer Zeichnung, die ein mit dem Verbindungspunkt einer
  Schablonenform verklebtes Ende oder einen Verbinder mit freiem Ende hat, lassen sich
  wieder bearbeiten; die Prüfungen, die gespeicherte Werte schützen, halten bei diesen
  beiden Formeln nicht mehr an.

In Visio 16 erneut geöffnete, so geschriebene Dateien: Jeder Verbinder behielt seinen
Master, seine Verklebung und seinen Pfad.

Weiterhin anders oder abgelehnt:

- Wenn der einfache Pfad blockiert ist, findet der gemeinsame Router den Umweg. Visio
  kann an einer anderen Seite der Form enden (im aufgezeichneten Umweg endet es an der
  Oberseite der zweiten Form, dieser Editor an ihrer linken Seite).
- Ein Ende an einem Verbindungspunkt wird wie ein freier Punkt angefahren; Visio
  berücksichtigt die Seite, an der der Punkt liegt.
- Achsenparallele Dynamic connectors verwenden native Endpunkte an einander zugewandten
  Seiten und Eckkurven mit fünf Kontrollpunkten und zwei Abschnitten. Siebzehn native
  Aufnahmen decken Endpunkte ab, und zehn bearbeitete Zeichnungen öffnen sich in Visio
  erneut. Die sechs Eckfälle stimmen auch bei Kontrollpunkten und Knoten überein; die
  Textplatzierung weicht um höchstens 0,0002 Zoll ab. Ein Browser-Regressionstest deckt
  die Ziehvorschau mit zwei Abschnitten, Speichern und Rückgängig/Wiederholen ab.
  Gedrehte oder feste Endpunkte und andere Routen behalten die allgemeine Näherung mit
  einer einzelnen Kubik; kurze nicht unterstützte Kurven können zu geraden Verläufen
  werden.
- Eigene Dynamic connectors können dieselben Formeln für Mittelpunkt, vorzeichenbehaftete Ausdehnung und lokalen Pin
  mit Summen, Differenzen, Verdopplung oder Halbierung schreiben. Das Document Stencil und der Editor
  prüfen die ShapeSheet-Ausdrücke mit `connector-transform.ts`. Ein lokaler neutraler Winkel
  oder eine Spiegelung kann bestehen bleiben. `edit-stencil-connector.test.ts` verschiebt ein verklebtes Shape durch
  einen Knick und einen senkrechten Abschnitt, prüft den unveränderten Master und legt dann eine weitere Instanz ab.
  Der Test verwendet eine erzeugte Zeichnung. Andere Transformationen, mehrere Pfade, Verbinder über
  verschiedene Gruppen und nicht unterstützte Routingstile können ein Neurouten weiterhin verhindern.
- Eine platzierbare Form (ObjType 1: eine Schablonenform oder jede Form, mit der ein
  Verbinder verklebt ist), die auf den gespeicherten Pfad eines rechtwinkligen Verbinders
  verschoben, in der Größe geändert oder gedreht wird, routet diesen Verbinder jetzt
  um sich herum, in derselben Bearbeitung und im selben Rückgängig-Schritt, für
  gezeichnete Verbinder und Instanzen von Visios Dynamic connector gleichermaßen
  (2026-10-15). Verbinder, die nicht neu geroutet werden können (ein geschütztes Ende,
  eine abhängige Formel), bleiben, wie sie waren. Die Ziehvorschau zeichnet weiterhin
  nur die mit den gezogenen Formen verklebten Verbinder neu, sodass der Umweg beim
  Ablegen erscheint. Ein Verbinder wird nicht wieder begradigt, wenn die Form, die einen
  Umweg erzwang, wegbewegt wird. Linienüberbrückungen an Kreuzungen stehen im ersten
  Abschnitt oben.
- Der abgelegte Verbinder wird nicht auf die Ebene Connector gelegt, die Visio
  hinzufügt.
- Das Duplizieren oder Kopieren eines Schablonenverbinders wird weiterhin abgelehnt.

## Befehle für ganze Formen an Schablonenformen, 2026-10-10 {#whole-shape-commands-on-stencil-shapes-2026-10-10}

Eine aus einer Schablone abgelegte Form (eine Master-Instanz) nimmt jetzt die Befehle
an, die auf die Form als Ganzes wirken, und bleibt bei jedem eine Instanz ihres
Masters. Was gespeichert wird, wurde mit Visio 16 aufgezeichnet
(`scripts/office/visio/record-visio-instance-shape.ps1` im Core); Löschen, Duplizieren,
In den Vordergrund, Ebenenzuweisung und Mastertausch werden Zelle für Zelle mit diesen
Aufzeichnungen verglichen, und jede in den Prüfungen geschriebene Datei öffnete sich in
Visio 16 erneut mit den erwarteten Mastern, Größen und Verklebungen.

- Delete entfernt die Form und lässt ihren Master im Document Stencil. Ein Verbinder
  aus einer Schablone (Visios Dynamic connector), der mit ihr verklebt war, behält sein
  Ende dort, wo es war, und verliert die Verklebung, wie in Visio. Das Löschen eines
  solchen Verbinders funktioniert ebenfalls.
- Duplicate (Strg+D), Copy, Cut und Paste kopieren die Form als Instanz desselben
  Masters. Ein mit dem Original verklebter Verbinder bleibt beim Original.
- Bring to Front, Send to Back und die Einzelschrittformen funktionieren an einer
  Schablonenform und an einer gezeichneten Form, die zwischen Schablonenformen, Gruppen
  oder Bildern liegt.
- Assign to Layer schreibt die Zugehörigkeit an die Schablonenform.
- Group nimmt Schablonenformen, mit denen kein Verbinder verklebt ist. Die Gruppe lässt
  sich verschieben, drehen und auflösen; eine von Visio erstellte Gruppe lässt sich
  ebenfalls auflösen.
- Change Shape an einer Schablonenform listet die anderen Formen des Document Stencil
  auf und macht die Form zu einer Instanz der gewählten. Sie behält ihre Position,
  ihre eigene Größe, falls sie eine hat, ihren Text, ihre Formatierung und ihre Ebenen.
- Das Verschieben, Skalieren oder Drehen einer Schablonenform auf einer gesperrten Ebene
  wird vom Core abgelehnt und ist zusätzlich ausgegraut.

Davor lehnte jede in Visio erstellte Zeichnung Duplicate, Copy, die Reihenfolge, Group
und neue Textfelder rundweg ab, weil jeder Schablonenmaster Formeln enthält, die der
Editor als unsicher behandelte (`SETATREF`, `SHAPETEXT`, eine Containerabfrage). Sie
werden jetzt nur noch für das abgelehnt, was sie stören können: eine Funktion, die der
Editor nicht kennt, ein aus Text aufgebauter Verweis oder eine Containerabfrage, wenn die
betroffene Form selbst ein Container ist.

Weiterhin abgelehnt, mit einer klaren Begründung:

- Das Gruppieren einer Linie einer Schablone, deren Master die Linie nicht aus ihren zwei Enden
  berechnet. (Aktualisierung 2026-12-28: Ein mit einer Form innerhalb einer anderen Gruppe verklebter
  Verbinder wird mitgruppiert und behält seine Verklebung, und das Aufheben einer Gruppierung löst die
  an die Gruppe selbst geklebten Verbinder, wie in Visio.) (Aktualisierung 2026-12-27: Die übrigen Linien
  einer Schablone werden gruppiert. Ihre Enden werden zu Punkten der Gruppe, und der Rest wird mit den
  eigenen Formeln des Masters neu berechnet; der gezeichnete Pfad wird vorher und nachher verglichen,
  und eine Linie, die sich verschieben würde, wird abgelehnt. Eine von Visio mit einer solchen Linie
  gespeicherte Gruppe, deren freies Ende Visio an die Größe der Gruppe bindet, wird ebenfalls bearbeitet
  und aufgelöst.)
- Das Einfügen einer Schablonenform in eine andere Zeichnung oder auf eine andere Seite:
  Die Zwischenablage benötigt denselben Master und dieselben Seiteneinstellungen.
- Das Auflösen einer Gruppe, mit der ein Verbinder verklebt ist. (Aktualisierung 2026-12-27: Eine
  gedrehte oder gespiegelte Gruppe, die Verbinder enthält, wird wie in Visio 16 aufgelöst, gemessen mit
  `scripts/office/visio/record-visio-group-lines.ps1`: Ein rechtwinkliger oder gekrümmter Verbinder
  behält seinen Verlauf, seine Beschriftung steht aufrecht in der Mitte des Pfads, und eine Linie einer
  Schablone wird mit den Formeln ihres Masters zwischen ihren Enden gezeichnet. In einer solchen Gruppe
  weiterhin abgelehnt: ein Verbinder mit Linienüberbrückungen, einer, dessen Knicke schräg zur Seite
  verlaufen, und eine Kurve, die dieser Editor nicht zeichnet.)
- Change Shape, wenn ein Verbinder mit einem Verbindungspunkt der Form verklebt ist,
  wenn ein verklebter Verbinder einer anderen Größe folgen müsste oder wenn die Form die
  Kontur ihres Masters von Hand geändert hat. Eine gezeichnete Form wechselt weiterhin
  zu einer Kontur aus Basic Shapes, nicht zu einem Master; eine Schablonenform wechselt
  zu einem Master, nicht zu einer Kontur.
- Das Duplizieren einer gezeichneten Form, mit der ein Verbinder verklebt ist.

Anders als in Visio: Change Shape behält die Shape-ID der Form, wo Visio eine neue
vergibt; eine gruppierte Schablonenform erhält eine einfache Position in der Gruppe, wo
Visio Formeln schreibt, die sie mit der Gruppe skalieren; ein gelöster Verbinder behält
seinen Routingcode.

## Designfarbformeln, der vollständige Bereich Format Shape und die Registerkarte Custom, 2026-10-10 {#theme-colour-formulas-the-full-format-shape-pane-and-the-custom-colour-tab-2026-10-10}

Was jedes Farbfeld der Galerien Fill, Line und Font Color von Visio 16 schreibt, wurde
über UI Automation aufgezeichnet, und die Farbwähler tun jetzt dasselbe:

- Ein Feld aus Theme Colors wird als Visios Formel über der aufgelösten Farbe
  gespeichert: `THEMEGUARD(THEMEVAL("AccentColor"))` für ein Basisfeld,
  `THEMEGUARD(MSOTINT(THEMEVAL("AccentColor"),80))` für ein helleres und ein negativer
  Prozentwert für ein dunkleres. Das Anwenden eines Designs, das Ändern seiner Variante
  oder das Zurücksetzen berechnet diese Farben auf der Seite neu, wie es Visio tut. So
  geschriebene Dateien öffneten sich in Visio 16 mit intakten Formeln und denselben
  Farben, die Visio berechnet.
- Das Raster hat Visios Spalten (White, Black, Light, Dark, Accent 1-6) und seine Reihe
  aus sieben Variantenfarben, mit den eigenen Light und Dark des Seitendesigns. Eine
  Zeichnung ohne Design zeigt die Farben, die Visio dort zeigt.
- More Colors ist die Registerkarte Custom von Office (das gemeinsame `office-ui-color-custom`):
  ein Quadrat für Farbton und Sättigung, ein Helligkeitsregler, Hex sowie Felder für
  Red/Green/Blue und Hue/Sat/Lum.
- Der Aufgabenbereich Format Shape hat Fill (keine oder einfarbig, Farbe, Transparenz,
  Muster und Musterhintergrund), Line (Farbe, Transparenz, Breite, Strichart, Abschluss,
  Rundung, Pfeiltyp und -größe am Anfang und Ende) und Effects (Schatten, Leuchten,
  weiche Kanten, Spiegelung). Linienenden, Abschluss und Rundung sind neue
  `format-shape`-Eigenschaften, gespeichert, wie Visio sie speichert. Die Dialoge
  Fill & Line und Format Shape sind entfallen: Die Befehle More Options und Options der
  Menüs und Format Shape des Formmenüs öffnen den Bereich im passenden Abschnitt.

Weiterhin anders als in Visio:

- Der Farbverlauf ist im Bereich aufgeführt, aber deaktiviert: Farbverläufe werden
  gezeichnet, aber es gibt keine Bearbeitung für Stopps, Winkel oder Typ. Verbundlinien werden gezeichnet,
  aber wie Verbindungstyp, Abschrägung und 3D-Drehung werden ebenfalls nicht angeboten.
- Pfeiltypen sind nummeriert (Arrow 1 bis Arrow 45) ohne Vorschau, und Füllmuster sind
  nummeriert ohne Farbfeld.
- Visio schreibt auch `FillBkgnd` mit einer `SHADE`-Formel um, wenn eine Füllfarbe
  gewählt wird; dieser Editor lässt den Hintergrund, wie er war.
- Die Reihe Standard Colors ist die von Office, nicht Visios leicht abweichende zehn.
- Zuletzt verwendete Farben gelten für die Sitzung eines Viewers; sie werden nicht mit
  der Zeichnung gespeichert.
- Format Painter kopiert weiterhin keine Pfeilspitzen oder Rundungen.
- Excel (Menüband und Format Cells) und Word verwenden jetzt dasselbe gemeinsame
  Farbraster. PowerPoint noch nicht: Jedes seiner fünf Framework-Bindings hat eine eigene
  Farbfeld-Rasterkomponente.

Belege: `src/core/visio/theme-color-ref.test.ts` (aufgezeichnete Formeln und Farben,
Designänderungen), `edit-formatting-line-ends.test.ts`,
`src/ui/src/form/color-custom.test.ts`, `color-grid.test.ts`,
`viewer-color-menus.test.ts`, `viewer-format-pane.test.ts` sowie die Browser-Workflows
`color-picker.spec.ts`, `paint-properties.spec.ts` und `themes-effects.spec.ts`.

## Master im Paket, 2026-10-10 {#masters-in-the-package-2026-10-10}

Eine aus einer eingebauten Schablone gezogene Form ist jetzt, was sie in Visio ist: eine
Instanz eines Masters, den die Zeichnung in ihrem eigenen Document Stencil mitführt.

- Das erste Ablegen eines eingebauten Masters (Basic Shapes, Basic Flowchart Shapes,
  Miscellaneous Flowchart Shapes, Arrow Shapes) kopiert den Master in die Zeichnung
  (`masters.xml`, ein Master-Part, Beziehungen und Inhaltstypen, angelegt, wenn die
  Zeichnung keine hat); spätere Ablagen verwenden ihn wieder. Eine Zeichnung, die bereits
  einen Master dieses Namens hat, etwa Visios eigenen Process, erhält eine Instanz ihres
  eigenen Masters statt eines zweiten.
- Ablegen und Aktivieren im Fenster Shapes, Quick Shapes, AutoConnect und die
  Beispielzeichnung fügen alle Instanzen hinzu. Change Shape an einer Schablonenform
  tauscht ihren Master aus und behält, wie von Visio aufgezeichnet, Position, Größe,
  Text, Formatierung und die Verklebung der ganzen Form, und benennt die Form nach dem
  neuen Master um.
- Eine abgelegte Instanz wird so benannt, wie Visio sie benennt (`Process`, dann
  `Process.7`), tritt den Ebenen des Masters bei (die Ebene Flowchart wird der Seite für
  die Flussdiagramm-Master hinzugefügt) und lässt eine Seite mit Auto Size wachsen.
- Verbinder verkleben mit einer abgelegten Instanz und folgen ihr, wenn sie verschoben
  oder in der Größe geändert wird. Eine abgelegte Instanz aus einer Form behält die Größe
  ihres Masters neben ihrem Pin als geerbte Caches, die Form, die Visio für geerbte Zellen
  speichert; eine Instanz mit nur ihrem Pin, wie sie ein frisches Visio-Ablegen hat, wird
  über ihren Master gelesen.
- Quick Shapes listet zuerst die eigenen Master der Zeichnung auf. Eine Schablonendatei,
  die die Zeichnung andockt und die keinen eingebauten Ersatz hat, wird mit ihrem
  Dateinamen als nicht verfügbar aufgeführt. Die Schablone, die eine Zeichnung andockt,
  ist die angezeigte; ihr Document Stencil wird eingeklappt aufgeführt.

Über COM, ausgeblendet, mit Visio 16 geprüft: Das Beispiel und Zeichnungen mit
abgelegten, in der Größe geänderten, neu formatierten, verbundenen und gewechselten
Instanzen öffnen sich ohne Reparatur, wobei jede Instanz an ihren Master gebunden ist,
die Master im Document Stencil aufgeführt sind und Namen, Ebenen und Größen wie
geschrieben stehen; eine von Visio erneut gespeicherte Datei wird hier weiter bearbeitet,
und das nächste Ablegen verwendet den Master wieder, den Visio behalten hat. Visio
schreibt das Ende der `UniqueID` eines Masters um, daher werden unsere in dieser Form
geschrieben.

Grenzen:

- Die Master sind die Konturen dieses Editors in den Standardformaten der Zeichnung: kein
  Symbol (Visio zeichnet eines), keine Verbindungspunkte, keine Shape Data oder
  Steuerpunkte. Der Designlook einer Ablage wird an der Instanz gespeichert, nicht im
  Master.
- Change Shape behält die ID der Form (Visio gibt der geänderten Form eine neue). Es
  bietet die eingebauten Formen und die anderen Ein-Form-Master des Document Stencil an,
  über eine einzige Core-Bearbeitung. Es wird abgelehnt, solange ein Verbinder mit einem
  Verbindungspunkt der Form verklebt ist, und für Gruppen. Eine Form mit verklebten
  Verbindern behält die Größe, die sie zeigt.
- Ein Verbinder kann nicht mit einer Gruppeninstanz verklebt werden; die Ablehnung sagt
  das.
- Die Kästen des Beispiels und aus dem Fenster Shapes hinzugefügte Formen sind Instanzen.
  Sie werden wie gezeichnete Formen gelöscht, dupliziert, kopiert, angeordnet, gruppiert,
  in der Größe geändert, formatiert und verbunden (`sample-drawing-edits.test.ts`); die
  Grenzen dieser Befehle an Schablonenformen stehen in den Abschnitten unten.
- Ebenen werden den Teilformen eines Gruppenmasters nicht zugewiesen, und eine gesperrte
  Seitenebene lässt die Ablage bei der geerbten Zugehörigkeit des Masters.

## Inline-Schnellformatvorlagen, Designs und Varianten, 2026-10-10 {#inline-quick-styles-themes-and-variants-2026-10-10}

Home > Shape Styles > Quick Styles, Design > Themes und Design > Variants sind wie in
Visio Kachelreihen im Menüband mit einer Schaltfläche More, die die ganze Galerie öffnet.
Sie sind das gemeinsame `office-ui-gallery` in seinem Inline-Modus. Eine Kachel in der
Reihe wird sofort angewendet; die Reihe Themes beginnt beim Design der Seite, wenn dieses
jenseits der ersten Kacheln liegt, und eine Seite ohne Design zeigt vier leere,
deaktivierte Kacheln für Variants.

Das Menüband klappt seine Gruppen nicht ein, daher bestimmt die Breite des Viewers die
Anzahl der Kacheln: sieben, sechs und vier ab 1860 px Breite, abwärts bis jeweils zwei,
und bei 760 px und schmaler wieder die beschrifteten Dropdown-Schaltflächen. Nicht
nachgebildet: Visios Reihe scrollt mit Auf- und Ab-Pfeilen über der Schaltfläche More,
und seine Reihe Quick Styles zeigt die Variant Styles des Designs; diese Reihe ist die
erste Reihe Theme Styles.

## Einklappende Menübandgruppen und das Fenster External Data, 2026-10-10 {#collapsing-ribbon-groups-and-the-external-data-window-2026-10-10}

Ein für das Menüband zu schmales Fenster scrollt es nicht mehr seitlich unter einer
Bildlaufleiste. Gruppen klappen von rechts je zu einer Schaltfläche zusammen (auf Home:
zuerst Editing, zuletzt Clipboard), und die Schaltfläche öffnet die Befehle der Gruppe in
einem Popup; Escape, ein Klick an anderer Stelle oder ein gewählter Befehl schließt es.
Registerkarten von Host-Add-ins klappen genauso zusammen. Unterhalb von 761 px wird
stattdessen das Telefonlayout (die Einblendung Tools) verwendet, und nichts klappt
zusammen. Das Fenster External Data ist jetzt der gemeinsame Aufgabenbereich (Titel und
Schließen-Schaltfläche), mit der Recordset-Auswahl und den Verknüpfungsbefehlen in einer
Leiste über dem Raster.

Weiterhin anders als in Visio:

- Visio verkleinert zuerst große Befehle zu kleinen und Galerien zu weniger Spalten,
  bevor es eine ganze Gruppe zusammenklappt; hier ist eine Gruppe entweder vollständig
  oder eine Schaltfläche.
- Die Registerkarte Home ist breiter als die von Visio (etwa 1620 px gegenüber etwa
  1180 px), sodass Editing bereits bei einem 1600-px-Fenster zusammenklappt, wo Visio es
  noch zeigt.
- Key Tips erreichen keine Befehle innerhalb einer zusammengeklappten Gruppe.
- Das Fenster External Data ist unter der Zeichnung angedockt und lässt sich nicht
  schweben lassen, in der Größe ändern oder anderswo andocken.

## Office-Farbwähler und Aufgabenbereich Format Shape, 2026-10-10 {#office-colour-picker-and-format-shape-task-pane-2026-10-10}

Home > Fill, Line und Font Color öffnen den Farbwähler von Office (das gemeinsame
`office-ui-color-grid`) statt einer kurzen festen Liste: Theme Colors (zehn Spalten, je
eine Basisfarbe über fünf helleren und dunkleren Varianten, nach Offices Helligkeitsregel),
Standard Colors, No Fill oder No Line, Recent Colors und More Colors. More Colors ist ein
Dialog mit einem Hex-Feld und Red, Green und Blue; eine benutzerdefinierte Farbe wird
danach für die Sitzung in jedem Farbwähler unter Recent Colors aufgeführt. Die aktuelle
Farbe der Auswahl ist markiert.

Der Starter von Shape Styles öffnet statt eines Dialogs einen Aufgabenbereich Format
Shape: Fill (No fill oder Solid fill, Farbe, Transparenz) und Line (No line oder Solid
line, Farbe, Transparenz, Breite, Strichtyp). Er folgt der Auswahl, und jede Änderung wird
sofort als eine rückgängig machbare `format-shape`-Bearbeitung je ausgewählter Form
angewendet.

Grenzen, offen benannt:

- Durch den Abschnitt am Anfang überholt: Designfelder werden jetzt als Designformeln
  gespeichert, das Raster hat Visios Spalten, More Colors hat die Registerkarte Custom,
  und der Bereich hat Muster, Linienenden, Abschluss, Rundung und Effekte.
- Recent Colors werden weder mit der Zeichnung noch zwischen Sitzungen gespeichert, und
  es gibt keine Automatic-Schriftfarbe.
- Nicht Pixel für Pixel mit Visio verglichen; das Layout des Bereichs wurde nicht an dem
  von Visio gemessen.

Belege: `src/core/color/theme-palette.test.ts` (Variantenregel und Farben gegenüber
Offices Farbfeldern), `src/ui/src/form/color-grid.test.ts`,
`viewer-color-menus.test.ts`, `viewer-format-pane.test.ts` und der Browser-Workflow
`e2e/visio/color-picker.spec.ts`.

## AutoConnect, 2026-10-10 {#autoconnect-2026-10-10}

View > Visual Aids > AutoConnect funktioniert und ist wie in Visio standardmäßig
eingeschaltet. Mit dem Werkzeug Pointer zeigt das Verweilen von Maus oder Stift auf einer
zweidimensionalen Form der obersten Ebene an jeder Seite außen einen Pfeil. Das Verweilen
auf einem Pfeil öffnet eine Minisymbolleiste mit den ersten vier Quick Shapes der
aktuellen Schablone (der zuletzt im Fenster Shapes geöffneten Schablone, sonst Basic
Shapes). Das Wählen einer davon fügt sie in dieser Richtung hinzu und verklebt einen
rechtwinkligen Verbinder von der Quelle zu ihr; die Form, ihr Designformat und der
Verbinder sind ein Rückgängig-Schritt. Das Klicken auf den Pfeil selbst verbindet mit der
benachbarten Form, auf die er zeigt, oder fügt die erste Quick Shape hinzu, wenn dort
keine Form ist.

Der Abstand wurde mit Visio 16 über `Shape.AutoConnect` aufgezeichnet: Der Abstand
zwischen den beiden einander zugewandten Seiten ist der „space between shapes“ der Seite
(0,375 Zoll in einer neuen Zeichnung), und ein bereits belegter Platz rückt um eine Form
und einen Abstand weiter (bei oben und unten nach rechts). Der rechtwinklige Router des
Core teilt sich jetzt den Raum zwischen zwei nahen einander zugewandten Seiten, sodass
der Verbinder über die Lücke ein Segment ist.

Anders als in Visio:

- Der Abstand beträgt immer 0,375 Zoll; das eigene AvenueSizeX/Y der Seite wird nicht
  gelesen.
- Ein Nachbar ist die nächste verbindbare Form innerhalb von 2 Zoll von dieser Seite,
  die die Quelle quer zur Richtung überlappt. Visios Regel ist nicht dokumentiert und
  wurde nicht gemessen.
- Pfeile erscheinen ohne Visios kurze Hover-Verzögerung, und es gibt keine
  Live-Vorschau der Form vor dem Hinzufügen.
- Schablonen-Instanzen (mit einem Master verknüpfte Formen), Gruppen und Verbinder haben
  keine Pfeile, weil der Core noch nicht mit ihnen verkleben kann.
- Pfeile sind eine Hilfe für Maus und Stift. Touch und Tastatur zeigen sie nicht; das
  Connector-Werkzeug deckt beides ab.
- Nach dem Hinzufügen sind die neue Form und ihr Verbinder beide ausgewählt; Visio wählt
  nur die neue Form aus.

Belege: `src/core/visio/ui/auto-connect.test.ts`,
`src/ui/src/visio/viewer-auto-connect.test.ts` und `e2e/visio/auto-connect.spec.ts`
auf allen sechs Framework-Demos.

## Document Stencil und die eigenen Schablonen der Zeichnung, 2026-10-10 {#document-stencil-and-the-drawings-own-stencils-2026-10-10}

Das Fenster Shapes folgt jetzt der geöffneten Zeichnung, wie es das von Visio tut:

- Eine Zeichnung mit Mastern listet diese zuerst als ihr Document Stencil auf, jeweils
  aus der eigenen Mastergeometrie gezeichnet (ohne Text) und nach ihrem Name oder NameU
  benannt. Das Ziehen auf die Seite oder das Aktivieren fügt eine echte Master-Instanz
  hinzu: eine Form, die den Master nennt und nur seinen Pin trägt, was Visio für eine
  Ablage schreibt. Ein Gruppenmaster erhält je Teilform des Masters eine Teilform. Die
  Seite erhält ihre Beziehung zum Master-Part, wenn sie keine hat.
- Die Schablonen, die eine Zeichnung andockt (die Fenster Stencil in
  `visio/windows.xml`), öffnen sich mit ihr: Basic Shapes, Basic Flowchart Shapes und
  Arrow Shapes stehen für Visios Schablonendateien `BASIC`, `BASFLO` und `ARROWS`. Die
  erste Schablone, die die Zeichnung andockt, ist die angezeigte (ihr Document Stencil,
  wenn sie keine davon andockt); die anderen beginnen eingeklappt. Das
  Beispielflussdiagramm dockt Basic Flowchart Shapes an.
- Basic Flowchart Shapes hat Visios vierzehn Master, Namen, Reihenfolge und
  Ablagegrößen (Process, Decision, Subprocess, Start/End, Document, Data, Database,
  External Data, Custom 1 bis 4, On-page reference, Off-page reference). Die anderen
  Flussdiagrammkonturen wurden nach Miscellaneous Flowchart Shapes verschoben.

Über COM, ausgeblendet, mit Visio 16 geprüft: die Master-Namen und -Größen der
Schablone; dass Zeichnungen mit von diesem Editor abgelegten Instanzen (ein
Ein-Form-Master und ein Gruppenmaster) sich erneut öffnen, wobei jede Instanz an ihren
Master gebunden ist; und dass sich das Beispiel mit angedocktem `BASFLO_U.vssx` erneut
öffnet.

Grenzen:

- Master für Verbinder mit einer einzigen Wurzel, einschließlich gruppierter Verbinder,
  lassen sich aus dem Document Stencil oder einer geöffneten Schablone ablegen.
  Aufnahmen aus Visio 16 für gerade, abgewinkelte, gekrümmte, Ellbogen- und gruppierte
  Master stehen in `src/core/visio/__fixtures__/native-connector-copy-drop.json`.
  Bildmaster und gedrehte Master mit mehreren Wurzeln haben weiterhin Ablehnungen beim
  Ablegen.
- Eine abgelegte Instanz wird nicht auf die Ebenen des Masters gelegt und erhält keinen
  Namen (Visio nennt sie `Process.5`), und die Seite wird nicht vergrößert, um sie
  aufzunehmen.

- Die eingebauten Schablonen verwenden eigene ShapeSheets mit größenrelativer Geometrie,
  vier Verbindungspunkten an der Kontur, einer Zeile für den Typ von Shape Data und
  ausdrücklichem Schutz. Square und Circle behalten ihr Seitenverhältnis. Eine
  angedockte Schablone ohne eingebauten Ersatz wird mit ihrem Dateinamen als nicht
  verfügbar aufgeführt.
- Master im Document Stencil der Zeichnung lassen sich in My Shapes kopieren. Edit
  Stencil gilt für die unten beschriebenen separaten Schablonendateien.
- Vorschauen verwenden die ersten 200 Master und kein Seitendesign.

## Open Stencil und My Shapes, 2026-10-15 {#open-stencil-and-my-shapes-2026-10-15}

More Shapes > Open Stencil... öffnet `.vssx`- und `.vssm`-Schablonen (sowie `.vstx`-,
`.vstm`-, `.vsdx`- und `.vsdm`-Dateien, die für ihre Master gelesen werden) über eine
Dateiauswahl. Jede öffnet sich als Abschnitt des Bereichs Shapes, wobei die Master-Symbole
aus den Formen der Master gezeichnet werden. Das Ablegen oder Aktivieren eines Masters
kopiert ihn beim ersten Mal mit seinen Formatvorlagen (nach Namen wiederverwendet, sonst
kopiert) in den Master-Part der Zeichnung (über die UniqueID wiedergefunden) und speichert
eine Instanz, die auf ihn verweist, sodass seine Verbindungspunkte und Shape Data über den
Master kommen. Ein Rückgängig-Schritt; die gespeicherte Zeichnung öffnet sich erneut, wobei
die Instanz zu ihrem Master aufgelöst ist. Rechtsklick auf einen Master > Add to My Shapes
sammelt ihn für die Sitzung in einem Abschnitt My Shapes.

- Geöffnete Schablonen und My Shapes gelten nur für die Sitzung (die Bytes bleiben im
  Speicher); sie werden nicht zwischen Besuchen gemerkt.
- Ältere `.vss`- und `.vst`-Dateien sowie beschädigte Dateien werden abgelehnt. VBA aus
  einer `.vssm` bleibt in einer gespeicherten Kopie erhalten und wird vom Viewer nie
  ausgeführt.
- Ein Master, der Bilder oder andere Parts besitzt, wird beim Ablegen abgelehnt; Linien-
  und Verbindermaster einer Schablonendatei werden deaktiviert aufgeführt (verwenden Sie
  das Connector-Werkzeug); die bestehenden Ablehnungen des Document Stencil (gedrehte
  Gruppen, Bilder) gelten ebenfalls.
- Die Zeichenfolgen des Bereichs Shapes folgen dem `locale` des Viewers (en, de, es, fr,
  zh-CN).

## Schablonenerstellung {#stencil-authoring}

More Shapes > New Stencil erstellt eine bearbeitbare Schablone. Das Aktionsmenü des
Schablonenabschnitts bietet Edit Stencil und Save Stencil. Add Selected Shape kopiert eine
unterstützte eigenständige 2D-Form oder den ursprünglichen Master, wenn die Auswahl eine
Instanz ist. Das Kontextmenü eines Masters, auch über Umschalt+F10 erreichbar, bietet
Rename Master, Delete Master und eine Standard-Klartextbearbeitung. Add to My Shapes
kopiert einen eingebauten, geöffneten oder Dokumentmaster in eine Sitzungsschablone, die
ebenfalls bearbeitet und heruntergeladen werden kann.

Der Writer verwendet die veröffentlichten Parts [Masters] und [Master Contents] mit den
Dokumenteinstellungen der Schablone. Neue Master erhalten ein 32-Pixel-Symbol, und
vorhandene Symbole bleiben erhalten. Visio 16.0 öffnete die erzeugte Schablone Rectangle
über `Documents.OpenEx` im schreibgeschützten Modus. COM lieferte einen Master, Width
1 Zoll, vier Verbindungspunktzeilen, null interne Connects und eine Zeile Shape Data
(`src/core/scripts/visio-stencil-acceptance.ps1`). Paket-Roundtrip-Tests decken das
Hinzufügen, Umbenennen, Bearbeiten und Löschen von Mastern ab, das Beibehalten undurchsichtiger
VBA-Bytes und das Ablehnen ungültiger oder übergroßer Schablonen-Eingaben.

Der Mastereditor ändert den Standard-Klartext. Rich-Text- und visuelle
ShapeSheet-Bearbeitung, vollständiges natives Masterverhalten und das automatische
Speichern von My Shapes bleiben offen. Einige Kurven verwenden Polylinien. Eine kopierte
Instanz steuert ihren ursprünglichen Master bei, ohne Überschreibungen der Instanz. Master
mit Abhängigkeiten von anderen Mastern benötigen ihre ursprüngliche Schablone.

[Masters]: https://learn.microsoft.com/en-us/openspecs/sharepoint_protocols/ms-vsdx/ac2cee21-ca0e-459b-85e3-35908a476f70
[Master Contents]: https://learn.microsoft.com/en-us/openspecs/sharepoint_protocols/ms-vsdx/10b28d2f-d32d-4b8c-96f5-dad13d32dd11

## ShapeSheet-Funktionen, die bei der Bearbeitung ausgewertet werden, 2026-10-15 {#shapesheet-functions-evaluated-on-edit-2026-10-15}

Eine Größenänderung oder Verschiebung berechnet jetzt Zellen neu, deren Formeln `ROUND`
(Stellenzahl als Dezimalstellen, Halbe von null weg gerundet), `INT` (abgerundet),
`TRUNC`, `POW`, `EXP`, `LN`, `LOG10`, `ASIN`, `ACOS`, `ATAN` und die Konstanten `TRUE` und
`FALSE` verwenden, zusätzlich zu Arithmetik, `IF`, `AND`/`OR`/`NOT`, `MIN`/`MAX`, `ABS`,
`SQRT`, Trigonometrie, `BOUND`, `MODULUS`, `CEILING` und `FLOOR`, die es schon vorher
verarbeitete. Davor lehnte jede betroffene Zelle, die eine davon verwendete, die
Bearbeitung ab (`EDIT_UNSUPPORTED_FORMULA`). Einheiten folgen dem Argument (eine gerundete
Länge bleibt eine Länge; `ASIN`/`ACOS`/`ATAN` liefern Winkel). Aktualisierung 2026-10-30: Die
Neuberechnung lehnt nicht mehr ab, was sie nicht nachvollziehen kann. Ein berechnetes `INDIRECT`
und `EVALCELL` werden während der Auswertung aufgelöst (zyklengeschützt), `DEPENDSON` nennt
seine Abhängigkeiten, eine Funktion, die sie nicht ausführen kann (`SETATREF`, Feld- und
Dokumenteigenschaftsfunktionen, `FONT`, unbekannte Funktionen), behält ihren zwischengespeicherten
Wert und wird als Diagnose `FORMULA_STALE` gemeldet (Visio würde sie neu berechnen, sodass sie
veraltet sein kann, bis es das tut), und Zellen gruppierter, instanziierter oder verbundener
Formen werden als Eingaben gelesen, wenn die Bearbeitung sie nicht erreicht. Weiterhin
abgelehnt: Formeln, die sich nicht parsen lassen, `Polyline`-/`NURBS`-Daten, eine Bearbeitung,
die selbst eine gruppierte oder geerbte Zelle erreicht, Zellen, die nur ein Master definiert,
und die statischen Zulassungsprüfungen für Bearbeitungen einer dynamischen Zelle. Die
Bedeutung der `ROUND`-Stellenzahl stammt aus der Dokumentation der Funktion und ist noch
nicht mit Visio abgeglichen.

### Einfache Bearbeitungen ersetzen Formeln wie Visio, 2026-12-19 {#plain-edits-replace-formulas-as-visio-does-2026-12-19}

Das Verschieben einer gewöhnlichen Seitenform oder das Ändern ihrer Größe mit einem Griff oder per
Größenangabe schreibt den neuen Pin bzw. die neue Größe anstelle der Formel, die die Zelle enthielt, auch
wenn diese Formel andere Blätter liest, eine Funktion aufruft, die der Editor nicht ausführen kann, oder
ein `GUARD` innerhalb eines größeren Ausdrucks enthält, und berechnet die Zellen, die sie lesen, auch auf
anderen Seiten neu. Ein `GUARD` um die ganze Formel lehnt die Bearbeitung weiterhin ab. Ein Wert unter
einem `BOUND` um die ganze Formel wird in dessen Grenzen gehalten und bleibt in der Formel, und die
Bearbeitung einer `SETATREF`-Zelle wird in die Zelle geschrieben, die sie benennt
(`edit-formula-writer.ts` führt die Formen auf, `edit-replaced-formulas.test.ts` prüft sie). Visio 16
(Build 20625) tat mit `Shape.SetCenter` und `Shape.Resize` dasselbe, und die gespeicherten Werte stimmen
damit überein (`scripts/office/visio/record-visio-replaced-formulas.ps1`). Eine Achse, deren Position
sich nicht ändert, behält hier ihre Formel, wie bei `Selection.Move` in Visio; `SetCenter` verwirft sie.

Aktualisierung 2026-12-28: `BOUND` und `SETATREF` übernehmen den Wert auch bei Linien, Gruppen und
Schablonenformen, bei einer Spiegelung, an einem Linienende sowie in Formatzellen und
Seiteneinstellungen. `SETATREF` reicht ihn durch eine Kette von Zellen, an mehrere Zellen, an die Seite
und an eine Wertzelle einer anderen Form weiter. Beim Skalieren mit einem Griff bleibt ein begrenzter
Pin an seiner Grenze stehen. Hält eine Grenze die Größe fest, behält ein Seitengriff die
gegenüberliegende Seite an ihrem Platz und ein Eckgriff nicht: Der Pin geht dorthin, wohin ihn die volle
Größe setzen würde, wie in Visio (in allen acht Richtungen aufgezeichnet,
`edit-limits-native.test.ts`). Geprüft gegen 63 weitere in Visio 16 aufgezeichnete Vorgänge
(`scripts/office/visio/record-visio-redirected-values.ps1`, `edit-redirected-values.test.ts`). Weiterhin
abgelehnt: ein geschütztes Ziel, die Position oder das Format einer anderen Form als Ziel, jede der
beiden Funktionen auf einem lokalen Pin oder auf dem Format einer Schablonenform und eine
Linienverschiebung, die eine Grenze verkürzen würde.

Eine Größenänderung mit einem Griff und eine per Größenangabe teilen sich eine Neuberechnung. Leser auf
den Seiten- und Dokumentblättern und mit `INDIRECT` berechnete Verweise werden verfolgt, ein Nachschlagen,
das der Editor nicht ausführen kann, behält seinen Wert mit dem Hinweis `FORMULA_STALE`, und die
Größenänderung wird abgelehnt, wenn sich nicht beweisen lässt, dass eine Größe, ein Pin oder ein lokaler
Pin, der seine Formel behält, weiterhin gilt (`edit-resize-paths.test.ts`). Ein Griff ersetzt auch eine
Pin-Formel, die der Größe folgt, und lehnt ein Textfeld ab, dessen Wert sich ändert, oder eine Zeichnung,
deren gespeicherte Werte den Formeln, die der Bearbeitung folgen, bereits widersprechen.

Ein Pin, eine Größe, eine Drehung oder ein lokaler Pin mit `BOUND`-Grenzen lehnt eine einfache
Bearbeitung ab. Visio setzt den neuen Wert in das erste Argument eines `BOUND`, das die ganze Formel ist,
und wendet die Grenzen an (`BOUND(3 in,0,FALSE,0 in,2.5 in)` ergibt 2.5 in), und verwirft ein `BOUND`
innerhalb eines größeren Ausdrucks.

Das Verschieben einer Schablonenform baut nicht mehr die effektiven Zellen jeder anderen Instanz auf:
Eine Instanz, deren eigene Formeln sowie Master- und Formatvorlagenformeln kein anderes Blatt lesen, kann
der Bearbeitung nicht folgen. Die Nachweisbudgets sind unverändert. Eine Bewegungs- oder Größensperre,
die kein Blatt erwähnt, zählt als aus, der Standard von Visio.

Die Füllungs-, Linien- und Textformatierung lässt Formeln wie `CONTAINERSHEETREF(1)!User.Style`,
`DEPENDSON(cell)` und `SETF(GetRef(cell), LISTMEMBERCOUNT())` durch, deren Zellen ausgeschrieben sind,
auch wenn das Blatt erst zur Laufzeit gefunden wird, außer sie nennen eine Zelle, die die Bearbeitung
ändert, oder entnehmen sie einer Designfunktion (`THEMEVAL` liest die Quick-Style-Zellen ohne Nennung).
Eine Schablonenform wird als Ganzes abgelehnt, wenn ein anderer ihrer Teile eine Formel erbt, die eine
formatierte Zelle liest. Die Teile eines funktionsübergreifenden Flussdiagramms tun dies mit der Füllung
in anderen Stilen als 1 bis 3, wo Visio `User.FillForegnd` mitändert und der gespeicherte Wert gleich
geblieben wäre.

## Rechtwinklige Verbinder umgehen platzierbare Formen, 2026-10-10 {#right-angle-connectors-route-around-placeable-shapes-2026-10-10}

Rechtwinklige Verbinder, die hier gezeichnet werden, weichen anderen Formen jetzt so aus wie in Visio.
Aufgezeichnet aus Visio 16 (`scripts/office/visio/record-visio-connector-route.ps1`):

- Visio führt einen dynamischen Verbinder nur um platzierbare Formen (`ObjType` 1) herum.
  Eine Form mit `ObjType` 0 bleibt im Weg eines Verbinders, und Visio setzt
  `ObjType` auf 1 an beiden Formen, wenn ein dynamischer Verbinder an sie geklebt wird.
- Sein Umweg biegt 3/16 Zoll vor der Form ab und führt 3/16 Zoll über sie hinweg.

Entsprechend umgesetzt: Das Ankleben eines Verbinders markiert seine Ziele als platzierbar (ein
bereits gesetzter oder per Formel berechneter `ObjType` bleibt unberührt); wenn ein
rechtwinkliger Verbinder gezeichnet, neu geklebt oder neu angeordnet wird, weil eine angeklebte
Form verschoben oder in der Größe geändert wurde, führt die Route um die anderen lokalen platzierbaren
Formen der Seite mit demselben Abstand von 3/16 Zoll herum, und die Ziehvorschau
zeigt dieselbe Route. Für die aufgezeichnete Szene (zwei Formen mit einer drei Zoll hohen
platzierbaren Form dazwischen) entsprechen die erste Biegung und die Höhe des Umwegs
denen von Visio. Eine so gespeicherte Datei öffnet sich in Visio ohne Reparatur, mit der Route
und beiden Klebedatensätzen unversehrt.

Die Suche ist der orthogonale Verbinder-Router von PowerPoint, nach
`ooxml-core/geometry` verschoben und von beiden Produkten gemeinsam genutzt.

Nicht Visios Router, und weiterhin anders:

- Visio wählt die angeklebten Seiten gemeinsam mit der Route; hier sind die Seiten das
  nächstgelegene Paar und werden zuerst gewählt. In der aufgezeichneten Szene endet Visio an der Oberseite der
  zweiten Form, und diese Route endet an ihrer linken Seite.
- Nur ein Verbinder, der gerade angeordnet wird, wird geroutet. Das Ablegen oder Verschieben einer
  nicht zugehörigen Form auf einen vorhandenen Verbinder führt nicht zu einem erneuten Routen (Visio tut das).
- Mastershape-Instanzen sind keine Hindernisse, weil ihre Größe und ihr `ObjType` im
  Mastershape liegen können. Es werden höchstens die 24 nächstgelegenen Hindernisse berücksichtigt.
- Kein Abstand zwischen parallelen Verbindern, kein Re-Layout. (Linienüberbrückungen werden
  jetzt gezeichnet; siehe den Abschnitt dazu weiter oben.)
- Visios eigener dynamischer Verbinder (eine Mastershape-Instanz) kann hier weiterhin nicht neu geroutet oder
  neu geklebt werden. Die aufgezeichnete Instanz behält `PinX`, `PinY`, `LocPinX`,
  `LocPinY`, `TxtPinX`, `TxtPinY` und das TextPosition-Steuerelement als geerbte
  Formeln mit lokalen Caches, `Width` und `Height` als `GUARD`-Formeln, deren
  Form sich mit der Route ändert (`GUARD(0.25 in)` für einen geraden Abschnitt), und ihre
  Geometrie als teilweise Überschreibungen der Zeilen des Mastershapes. Diese Form zu schreiben erfordert
  die Zeilen des Mastershapes, die Regel für die Textposition und weitere aufgezeichnete Fälle; es ist nicht
  umgesetzt, und solche Verbinder werden mit einer Meldung abgelehnt, statt umgeschrieben zu werden.

- Keine Linienüberbrückungen, kein Abstand zwischen parallelen Verbindern, kein Re-Layout.
- Visios eigener dynamischer Verbinder wird jetzt wieder angeordnet (siehe den Abschnitt oben).

## Schablonenformen: verschieben, skalieren, drehen und formatieren, 2026-10-10 {#stencil-shapes-move-resize-rotate-and-format-2026-10-10}

Aus einer Schablone abgelegte Formen (Mastershape-Instanzen), die aus einer einzigen einfachen Form bestehen, bekommen jetzt
die Skalierungsgriffe, Größe und Position, Drehen und Spiegeln, den Drehgriff,
Ziehen und Verschieben mit Pfeiltasten sowie Füllungs-, Linien- und Textformatierung (Menüband, Form formatieren,
Text-Dialog, Format übertragen, Text drehen). Zuvor ließ sich nur ihr Text ändern.

- Gespeichert, wie Visio es speichert, aufgezeichnet aus Visio 16: Die geänderte Größe, der Pin, der Winkel
  oder die Formatzelle wird zu einem lokalen Wert an der Form, und jede geerbte Zelle,
  die sich aus einer neuen Größe oder Position ergibt (Pin, Textblock, Geometrie,
  Verbindungspunkte), erhält einen aktualisierten Wert, der die Formel des Mastershapes behält. Für
  Visios Flussdiagrammformen Prozess, Entscheidung, Dokument und Daten waren die geschriebenen gezeichneten Zellen
  gleich denen von Visio; so geschriebene Dateien wurden in Visio 16 erneut geöffnet, das
  die neue Größe, Position, den Winkel und die Formatierung mit den weiterhin vorhandenen Formeln des Mastershapes
  anzeigte.
- Schablonenformen liegen auf der Ebene ihrer Schablone. Das blockiert sie nicht mehr; eine
  gesperrte Ebene tut es weiterhin. Gezeichnete Formen, die einer Ebene zugewiesen sind, bleiben wie zuvor.
- Gezeichnete Formen in einer Zeichnung, die auch Schablonenformen enthält, lassen sich wieder verschieben und
  formatieren: Die Prüfungen, die gespeicherte Werte schützen, halten nicht mehr an den
  Menü-, Add-on- und Container-Formeln an, die jede Visio-Schablonenform trägt.

Nicht umgesetzt, jeweils mit einer Meldung abgelehnt statt mit einem falschen Ergebnis:

- Eine Schablonenform mit einem daran geklebten Schablonenverbinder, der nicht wie Visios
  dynamischer Verbinder aufgebaut ist, kann nicht verschoben, skaliert oder gedreht werden. Der dynamische
  Verbinder selbst folgt jetzt (siehe den Abschnitt oben).
- Schablonenformen aus mehreren Formen (Gruppen), Schablonenlinien und Verbinder
  sowie Formen innerhalb einer Gruppeninstanz.
- Eine Mastershape-Formel jenseits einfacher Arithmetik auf den eigenen Zellen der Form, wenn eine
  gezeichnete Zelle von ihr abhängt.
- Eine Schablonenform, deren Mastershape sie aus ihrem Text bemisst, folgt dem Text nur
  dort, wo der Text gemessen werden kann (siehe den Abschnitt über Formen, die sich aus ihrem Text
  bemessen); andernfalls behält sie ihre gespeicherte Größe.

## Menüband-Registerkarten mit Visio abgeglichen, Add-in-Registerkarten, 2026-10-10 {#ribbon-tabs-checked-against-visio-add-in-tabs-2026-10-10}

Die Gruppen und Befehle jeder Registerkarte wurden aus Visio 16 über UI
Automation gelesen und mit diesem Menüband verglichen. Zur Angleichung geändert:

- Start > Absatz hat Text drehen. Wie aus Visio aufgezeichnet, addiert jede Verwendung 90
  Grad zu `TxtAngle` und lässt Größe und Pin des Textblocks unberührt; es
  erfordert eine zweidimensionale Form der obersten Ebene.
- Einfügen > Seiten ist Neue Seite (zuvor Leere Seite); Onlinebilder entfällt,
  weil Visio keine solche Schaltfläche hat.
- Daten hat Visios fünf Gruppen: Externe Daten, Datengrafiken (mit Position,
  Konfigurieren und Automatisch verteilen), Daten anzeigen, Ein-/Ausblenden (mit Datengrafikfeldern)
  und Erweiterte Datenverknüpfung.
- Prozess hat SharePoint-Workflow; Überprüfen hat Barrierefreiheit und Freihand; Ansicht >
  Anzeigen hat den Dialogfeldstarter für Lineal & Raster und Visios Reihenfolge der Kontrollkästchen.
- Die Titelleiste zentriert den Namen der Zeichnung und hält das Konto rechts.

Befehle, die nur zur Angleichung hinzugefügt wurden, sind deaktiviert und nennen den Grund in ihrer QuickInfo:
Position, Konfigurieren, Automatisch verteilen, Datengrafikfelder, Daten verknüpfen, Erweiterte Datengrafiken, die vier
SharePoint-Workflow-Befehle, Barrierefreiheit überprüfen, Freihand und
der Dialogfeldstarter für Lineal & Raster.

Weiterhin anders als in Visio:

- Symbole sind die gemeinsamen einfarbigen Liniensymbole, nicht die farbigen von Visio.
- Ansicht > Ansichten behält Vollbild, das Visio nicht hat.
- Ein schmales Menüband scrollt; Visio fasst Gruppen zu Schaltflächen zusammen.
- Der Bereich „Formen“ öffnet für jede Zeichnung die Schablone „Einfache Formen“; Visio
  öffnet die mit der Zeichnung gespeicherten Schablonen (Einfache Flussdiagrammformen für ein
  Flussdiagramm).

Ein Host kann nach Hilfe eigene Registerkarten hinzufügen (`ribbonAddIns`, siehe die API-Seite), so wie
es ein Add-in in Visio tut. Mit dem Viewer wird keine Add-in-Registerkarte ausgeliefert.

## Kommentare, Formberichte, Diagramm überprüfen und Unterprozess, 2026-10-09 {#comments-shape-reports-check-diagram-and-subprocess-2026-10-09}

Überprüfungskommentare werden aus `visio/comments.xml` gelesen (die `AuthorList` und `CommentList` ab Visio 2013,
vom Dokumentteil aus verknüpft) und in das Modell übernommen,
zusammen mit den `Annotation`-Abschnittszeilen von Visio 2010, die schreibgeschützt angezeigt werden.
Überprüfen > Neuer Kommentar, Kommentarbereich, die Befehle Kommentar hinzufügen in den Kontextmenüs von Formen und Seiten
sowie Datei > Info > Kommentar hinzufügen öffnen den gemeinsamen Kommentarbereich von ooxml-ui.
Visios Kommentare sind flach, sodass die Kommentare zu einer Form (oder zur Seite) als
eine Unterhaltung erscheinen: Eine Antwort fügt einen weiteren Kommentar an derselben Form hinzu, Auflösen setzt
Visios `Done`-Kennzeichen bei allen, und Bearbeiten (eigene Kommentare, über den
gemeinsamen Profilnamen) und Löschen ändern einzelne Einträge. Der Autor ist der Profilname unter Datei >
Konto (oder „Anonymous“). Der Core erstellt den Kommentarteil, seine
Beziehung und die Inhaltstyp-Überschreibung, wenn die Zeichnung keinen hat; es werden höchstens
10 000 Kommentare mit bis zu 16 384 Zeichen gehalten. Kommentierte Formen und die
Seite zeigen auf der Zeichenfläche eine Zählmarke, die die Unterhaltung öffnet. Nicht
unterstützt: die Kommentar-Threads von Visio für das Web, @Erwähnungen, die Positionierung
von Kommentaren auf der Seite und das native erneute Öffnen von vom Core geschriebenen Kommentaren in Visio (noch
nicht in Visio verifiziert).

Überprüfen > Formberichte listet die Formen der aktuellen Seite oder jeder
Vordergrundseite (Seite, ID, Name, Typ, Master-ID, Größe, Pin, Text und sichtbare
Formdatenwerte; Gruppenmitglieder nach ihrer Gruppe) mit CSV exportieren (ein lokaler
Download, formelähnlicher Text entschärft) und Kopieren (tabulatorgetrennter Text). Visios
Berichtsdefinitionen (`.vrd`), die Excel/XML-Ausgabe, Filter und Gruppierung werden nicht
unterstützt.

Prozess > Diagramm überprüfen führt die eigenen generischen Regeln dieses Viewers aus: Verbinder, die
nur an einem Ende geklebt sind, wie Verbinder benannte Formen, die an keinem Ende geklebt sind, Verbinder,
die an beiden Enden an dieselbe Form geklebt sind, Formen vollständig außerhalb der Seite, Formen,
die exakt auf einer anderen Form liegen, und Formen ohne Text, die nichts zeichnen,
gruppiert in die Regelsätze Konnektivität, Platzierung und Inhalt, die „Zu prüfende Regeln“
ein- und ausschaltet. Das Fenster „Probleme“ listet sie auf; die Auswahl eines Eintrags wählt die Form aus.
Die eigenen Regelsätze der Zeichnung (`visio/validation.xml`) laufen danach in einem Worker: `checkVisioValidationRules`
wertet die RuleFilter und RuleTest jeder Regel mit den dokumentierten Validierungsfunktionen von Microsoft aus
(Role, OnLayer, ConnectedShapes, GluedShapes, ContainerMembers, ListMembers, Callouts, ParentContainers,
ShapesOnPage, AggCount und FilterSet; siehe [Visio rules and the Flowchart rule set](<https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2010/ff847470(v=office.14)>)
und [FilterExpression](https://learn.microsoft.com/en-us/office/vba/api/visio.validationrule.filterexpression)).
Verglichen mit den Problemen, die Visio 16 für 561 aufgezeichnete Regeln in zwei Zeichnungen gespeichert hat,
ergibt jede Regel, die sie prüft, Visios Probleme (`visio/validation-check.test.ts`).
Eine Regel, die sie nicht bestimmen kann, wird mit Grund als nicht geprüft aufgeführt und nie als bestanden:
OnBoundaryOf, Text mit `=` verglichen, Farben, Namen in einer anderen Sprache, Kleben zwischen zwei Linien,
Zellen, die die Datei auslässt, und Regeln, die ein Add-in mit eigenem Code prüft (BPMN). Das Lesen der Ausdrücke
und ihre Ausführung auf jeder Form teilen sich ein Arbeitslimit. Schlägt die Prüfung selbst fehl, wird jede Regel
mit Grund als nicht geprüft aufgeführt.

In einer bearbeitbaren Zeichnung werden die gefundenen Probleme so gespeichert, wie Visio sie speichert, als ein
rückgängig machbarer Schritt: Ein erneut gefundenes Problem behält seine ID und sein Ignoriert-Kennzeichen, Probleme
nicht geprüfter oder ignorierter Regeln bleiben erhalten, und Inhalte, die dieser Viewer nicht kennt, bleiben im Teil
erhalten. „Dieses Problem ignorieren“, „Diese Regel ignorieren“ und ihre Gegenstücke im Fenster „Probleme“ schreiben
die Ignoriert-Kennzeichen von Visio, und „Zu prüfende Regeln“ listet die Regelsätze der Zeichnung auf und schreibt Aktiviert.
Probleme der generischen Regeln und alle Probleme einer schreibgeschützten Zeichnung werden nur für die Sitzung ignoriert.
Das Löschen einer Form oder Seite, durch einen Befehl oder durch eine andere mitwirkende Person, entfernt ihre
gespeicherten Probleme im selben Schritt, und Rückgängig bringt sie zurück; eine neue Form, die die frei gewordene ID
erhält, startet ohne sie (`visio/edit-validation-prune.test.ts`, `visio/collab/issue-targets.test.ts`). In einem
gemeinsamen Raum bringt Rückgängig sie nicht immer zurück: Löscht eine Person eine markierte Form, löscht danach eine
andere eine andere markierte Form und macht die erste Person rückgängig, kehrt die Form ohne ihr Problem oder ihr
Ignoriert-Kennzeichen zurück. Das Zusammenführen zweier gespeicherter Kopien, die jeweils eine andere markierte Form
gelöscht haben, meldet einen Konflikt; es werden ihre Probleme nicht kombiniert.
„Regeln importieren aus“ kopiert jeden Regelsatz einer anderen .vsdx-Zeichnung so, wie Visios
[AddCopy](https://learn.microsoft.com/en-us/office/vba/api/visio.validationrulesets.addcopy) es tut: Ein Satz mit
demselben Namen (ohne Beachtung der Groß-/Kleinschreibung) ersetzt den eigenen Satz der Zeichnung und entfernt
dessen Probleme, ein ausgeschalteter Satz bleibt aus, und weder Probleme noch ignorierte Regeln werden kopiert
(verglichen mit einer von Visio 16 gespeicherten Datei, `visio/edit-validation.test.ts`). Attribute und Elemente der
Regelsätze der anderen Datei, die dieser Viewer nicht kennt, werden nicht kopiert. Der eingebaute Flussdiagramm-
Regelsatz von Visio wird nicht angeboten.

Prozess > Neu erstellen fügt eine Seite nach der aktuellen Seite ein und verknüpft die
ausgewählte Form mit einem Seitenhyperlink mit ihr; „Aus Auswahl erstellen“ verschiebt die
ausgewählten Formen der obersten Ebene auf eine neue Seite (gleiche Positionen) und ersetzt sie durch
ein Rechteck, das mit dem Seitennamen beschriftet und verknüpft ist; „Mit vorhandener verknüpfen“ verknüpft die
ausgewählte Form mit einer anderen Seite. Jeder Befehl ist eine Transaktion und ein Rückgängig-Schritt.
„Aus Auswahl erstellen“ lässt nur Formen zu, die die Formen-Zwischenablage zulässt (nicht geklebt,
ohne Ebene, lokale Blätter ohne Verweise nach außen), und lehnt Formen mit Textfeldern
oder Formeln ab, die die Seitenzahl, die Seitenanzahl oder den Seitennamen lesen. Visios Unterprozess-
Mastershape und seine automatische Synchronisierung des Seitennamens werden nicht nachgebildet.

## Layout, Ebenen, Auswahl, Hilfslinien und Ausgabe, 2026-10-09 {#layout-layers-selection-guides-and-output-2026-10-09}

- **Entwurf > Seite neu anordnen** (Katalog: Flussdiagramm von oben nach unten, Flussdiagramm von links nach
  rechts, Hierarchie, Kompakte Struktur, Kreis) und der Dialogfeldstarter der Gruppe **Layout**
  (Stil, Abstand, aktuelle Seite oder Auswahl). Der Verbindergraph stammt aus den Connect-Zeilen
  der Seite (Verbinder von Anfang bis Ende); das Layout ist eine kleine geschichtete
  Platzierung (nach Art von Sugiyama: Zyklenauflösung, Schichten nach längstem Pfad oder Breitensuche, Baryzentrum-Sortierung),
  ein eingerückter Baum oder ein Kreis je zusammenhängender Komponente, wobei nicht verbundene Formen danach
  in einem Raster stehen (gemeinsames `geometry/graph-layout.ts`). Es wird
  als ein Stapel von `move-shape`-Bearbeitungen angewendet (ein Rückgängig-Schritt); Verbinder mit dem
  eigenen dynamischen Kleben des Viewers folgen über die Neuberechnung des Klebens im Core. Nicht Visios
  Layout-Engine: keine Verbinder-Routingstile, keine Seitengrößenanpassung, keine Container- oder
  Swimlane-Erkennung; von Visio gespeichertes Kleben, Mastershapes sowie gesperrte und geschützte Formen
  bleiben an ihrem Platz (in der Statusmeldung gezählt) oder werden von der Zulassung im Core abgelehnt.
- **Start > Anordnen > Position > Automatisch ausrichten und verteilen** gruppiert Formmittelpunkte zu
  Zeilen und Spalten, rastet jede Gruppe an einer gemeinsamen Mittellinie ein und verteilt Zeilen und
  Spalten gleichmäßig (mindestens 0,25 Zoll). Es folgt nicht dem Verbinderfluss, wie es Visios
  Befehl tut.
- **Start > Bearbeiten > Ebenen > Ebene zuweisen...** schreibt `LayerMember` an
  Formen der obersten Ebene und kann in derselben Transaktion neue Ebenen zum Abschnitt „Layer“ der Seite hinzufügen
  (`assign-layers`). Gemischte Zugehörigkeiten bleiben je Form erhalten. Gruppen, gesperrte
  Ebenen, formelgesteuerte Zugehörigkeit und Formeln, die `LayerMember` lesen, werden abgelehnt.
  Formen auf entsperrten Ebenen lassen sich verschieben, gruppieren und ihre Gruppen aufheben; Formatieren,
  Skalieren, Duplizieren und Anordnen hier gezeichneter Formen auf Ebenen werden weiterhin abgelehnt.
- **Start > Bearbeiten > Auswählen > Nach Typ auswählen...** wählt nach Formtyp (Formen,
  Gruppen, Verbinder und Linien, reine Textformen, Bilder und Objekte), nach Ebene
  oder nach Master-ID (Mastershape-Namen sind nicht modelliert; ein Instanzname beschriftet jeden).
- **Start > Einfügen > Inhalte einfügen...**: Visio-Formen (die eigene Formen-Zwischenablage des Viewers),
  Unformatierter Text (ein neues Textfeld) und Bild (PNG, JPEG oder GIF über die
  Bearbeitung zum Einfügen von Bildern). Erfordert die Leseberechtigung für die Zwischenablage des Browsers;
  Bild erfordert `navigator.clipboard.read`. Keine anderen Formate.
- **Ansicht > Hilfslinien**: Seitenhilfslinien (Formen mit `Type="Guide"`) werden gezeichnet, wenn sie angezeigt werden;
  vom oberen oder linken Lineal ziehen, um eine hinzuzufügen, eine ziehen, um sie zu verschieben, anklicken und
  Entf drücken, um sie zu entfernen (`create-guide`, `move-guide`, `delete-guide`). Beim Verschieben
  rasten Formen an angezeigten Hilfslinien ein. Hilfslinien, an die Formen geklebt sind, werden abgelehnt;
  Formen werden nicht an Hilfslinien geklebt; Hilfslinien werden nicht gedruckt oder exportiert.
- **Ansicht > Dynamisches Raster** rastet verschobene Formen an den Kanten und Mittelpunkten anderer Formen
  mit Ausrichtungshinweisen ein. Nicht Visios Abstandshinweise oder rasterbezogenes Einrasten.
- **Ansicht > Aufgabenbereiche > Zeichnungs-Explorer**: ein Dialog mit einem Baum aus Seiten, Ebenen, Formen
  (mit Gruppenmitgliedern) und verwendeten Mastershapes; das Aktivieren eines Eintrags navigiert oder wählt aus.
  Er ist kein andockbarer Bereich und listet keine Formatvorlagen, Schriftarten oder Fremddaten auf.
- **Datei > Exportieren > PDF/XPS-Dokument erstellen**: eine Bildseite je Vordergrundseite
  in der Seitengröße der Zeichnung (150 dpi JPEG, auf 4096 px begrenzt), geschrieben vom
  gemeinsamen PDF-Seitenschreiber von `ooxml-ui`. Text ist nicht markierbar und nichts ist
  Vektor; XPS wird nicht angeboten. **Dateityp ändern** bietet nur VSDX, SVG, PDF und PNG
  an.
- **Hilfe** (F1) und **Schulung anzeigen** öffnen die Viewer-Anleitung
  (christophervr.github.io/ooxml/visio/) in einem neuen Tab mit `noopener`; es gibt keine
  mitgelieferten Hilfe- oder Schulungsinhalte.
- Neues Fenster, Alle anordnen, Überlappend und Fenster wechseln bleiben deaktiviert: Der Viewer
  zeigt ein Zeichnungsfenster.

## Präsentationsmodus, 2026-10-09 {#presentation-mode-2026-10-09}

Der Präsentationsmodus (F5, der Befehl der Registerkarte „Ansicht“ und die Schaltfläche der Statusleiste) zeigt die
aktuelle Vordergrundseite an den Bildschirm angepasst auf dunklem Hintergrund, schreibgeschützt, mit
darunter zusammengesetzten Hintergrundseiten wie im Zeichnungsfenster und mit angewendeter Ebenensichtbarkeit des Viewers.
Rechts, Unten, Bild-ab, Leertaste, Eingabetaste und ein Klick gehen
vorwärts; Links, Oben, Bild-auf und Rücktaste gehen zurück; Pos1 und Ende springen zu den Enden;
eine eingegebene Seitenzahl gefolgt von der Eingabetaste springt zu dieser Vordergrundseite; Escape beendet. Eine
kleine Seitenanzeige mit den Schaltflächen Zurück, Weiter und Beenden sitzt in einer Ecke. Die
Präsentation rendert eine eigene Kopie jeder Seite, sodass Seite, Zoom und
Auswahl des Zeichnungsfensters beim Beenden unverändert bleiben. Sie verwendet die Fullscreen-API, wenn der Browser
es erlaubt, und deckt andernfalls das Viewer-Element selbst ab (in der Office-Suite
ist das der Editorbereich, nicht das ganze Fenster). Vollbild wurde von F5 weggenommen und
bleibt auf der Registerkarte „Ansicht“. Nicht unterstützt: Visios Touch-Wischgesten, die Hyperlink-Navigation
und Bildschirmtipps zu Formdaten während der Präsentation, ein Stift oder Laserpointer
sowie das Präsentieren auf einem zweiten Monitor.

## Designs, Varianten und weitere Formeffekte, 2026-10-09 {#themes-variants-and-more-shape-effects-2026-10-09}

Entwurf > Designs ist ein gemeinsamer `office-ui-gallery` mit „Kein Design“ und sechs eingebauten
Designs, die im Core als Daten definiert sind (`theme-builtins.ts`): Office, dessen Akzente
die Office-Ersatzfarben sind, die die Schnellformatvorlagen bereits verwendeten, und fünf Designs, die
für dieses Projekt entstanden sind. Sie sind nicht der Designsatz von Microsoft. Das Anwenden eines Designs sendet eine
`set-page-theme`-Bearbeitung (eine eigene Transaktion): Der Core schreibt das Design als DrawingML-
`a:theme`-Teil über den gemeinsamen `drawingml`-Schreiber, mit den Design-
Erweiterungen von Visio 2012 (Schema-IDs, Hintergrundfarbe, vier Variantenfarbschemata, Verbinder-
Formatschema, Schriftstile, Variantenstilschemata), fügt beim ersten Mal seine Dokument-
Beziehung und seinen Inhaltstyp hinzu und setzt ThemeIndex, ColorSchemeIndex, EffectSchemeIndex,
ConnectorSchemeIndex, FontSchemeIndex, VariationColorIndex und VariationStyleIndex der Seite.
Die Schema-IDs (1000-1005) und die
Erweiterungs-URIs stammen aus diesem Projekt; Microsoft Visio hat diese
Teile nicht erneut geöffnet, daher ist unbestätigt, ob es sie erkennt. Formen, deren Füllung
`THEMEVAL()` ist, werden über die Seitenselektoren neu eingefärbt, wenn die Zeichnung erneut gelesen wird;
lokale Formen, die per Schnellformatvorlage formatiert wurden, als die Zeichnung kein Design hatte (einschließlich abgelegter
Mastershapes aus „Einfache Formen“), tragen die exakten Ersatzfarben als `RGB()`, und diese werden
in `THEMEVAL()` umgewandelt, damit sie dem Design folgen. Abgelegte Mastershapes verwenden jetzt
Variantenfarbe 1 (Schnellformatvorlagenfarbe 100), sodass Entwurf > Varianten sie neu einfärbt.
Formen mit anderen Farben, Mastershape-Instanzen und Formen mit LockFormat oder LockThemeColors
bleiben unberührt. „Kein Design“ setzt diese Seitenzellen auf 0 und wandelt solche Formen
zurück in ihre Ersatzfarben (oder lässt, wenn das Dokument eine verifizierte Wurzel „Kein Stil“
hat, die Wurzelformate von Visio gelten); der Designteil bleibt im
Paket. Entwurf > Varianten zeigt die vier Varianten des Seitendesigns und ändert
VariationColorIndex und VariationStyleIndex. Varianten > Weitere listet Farben, Schriftarten,
Effekte, Verbinder und Verzierung deaktiviert mit Begründung auf: Designschriftarten werden
geschrieben, der Text folgt ihnen aber nicht, Design-Effektstile werden nicht gerendert, und
benutzerdefinierte Farbsätze werden nicht geschrieben. Designs gelten nur für die aktuelle Seite.

Start > Effekte > Leuchten (Kein Leuchten, 5/8/11/18 pt in den Akzenten 1-6 des Seitendesigns bei
60 % Transparenz, Leuchtoptionen), Weiche Kanten (keine, 1 bis 50 pt) und Spiegelung
(eng, halb und voll, anliegend oder mit 4 oder 8 pt Abstand) schreiben GlowColor,
GlowColorTrans, GlowSize, SoftEdgesSize, ReflectionTrans, ReflectionSize,
ReflectionDist und ReflectionBlur über die `format-shape`-Bearbeitung, mit derselben
Zulassung wie Schatten. Der Parser modelliert sie, und der SVG-Renderer zeichnet sie
mit Filtern: Leuchten als verbreiterte, weichgezeichnete Kopie in der Leuchtfarbe unter der
Form, weiche Kanten als die Geometrie, maskiert durch ihren verkleinerten, weichgezeichneten Alphakanal, und
Spiegelung als alles, was die Form zeichnet, unterhalb ihrer Umrisse gespiegelt und durch eine
Verlaufsmaske ausgeblendet. Abschrägung und 3D-Drehung bleiben deaktiviert: Sie benötigen einen
3D-Renderer.

Seit 2026-12-27 geht das Leuchten einer Gruppe einmal um alles, was ihre Mitglieder zeichnen, und
Spiegelungen schließen Text, Pfeilspitzen und Mitglieder ein und fallen immer zum unteren Seitenrand hin.
Beides wurde mit Visio-16-PNG-Exporten verglichen (`record-visio-group-effects.ps1`,
`group-effects-native.md`). Eine Gruppe mit einem Schatten ihrer eigenen Geometrie wirft den Schatten von
allem, was sie zeichnet, sobald sie einen dieser Effekte hat. Der Schatten einer Gruppe enthält die
Spiegelungen ihrer Mitglieder, weiche Kanten machen auch den Schatten weich, und das Leuchten einer in 3D
gedrehten Gruppe wird mit ihr gedreht, um 0.37 seiner Größe verbreitert und nicht um 0.45.

Das Leuchten einer Gruppe wird als eine Silhouette ihrer Mitglieder mit breiteren Linien gezeichnet,
deren Zeitbedarf nicht mit der Größe des Leuchtens wächst, und mit einer Weichzeichnung. Text und Bilder
darin sowie die gesamte Spiegelung wiederholen die Zeichnung per Verweis. Was die Leuchteffekte,
Spiegelungen und weichen Schatten einer Seite kosten dürfen, ist durch die Fläche begrenzt, die sie
malen, gewichtet nach ihrer Weichzeichnung: 20.000 Quadratzoll und 20.000 wiederholte Knoten
(`effect-budget.ts`). Leuchteffekte und Spiegelungen, die alles davon nutzen, werden in Chromium ohne
Grafikkarte in etwa einer Sekunde gemalt und bei 400 % in etwa zwei. Schatten weicher Kanten sind
langsamer: Eine Seite voller großer davon dauert zwei bis drei Sekunden. Die weichen Kanten der Formen
selbst sind nicht begrenzt, sodass achtzig davon mit acht Zoll Seitenlänge etwa zwölf Sekunden brauchen.
Was nicht passt, wird ausgelassen oder beim Schatten weicher Kanten scharf gezeichnet, mit einem Hinweis,
und weiche Schatten nehmen höchstens die Hälfte davon ein: Zwanzig Leuchteffekte von 180 pt um Gruppen
von neun Zoll passen nicht, dreihundert kleine Gruppen mit Leuchten, Schatten und Spiegelung passen. Der
Filter einer Gruppe rechnet in Bruchteilen eines Zolls (`applyFilter` in `render-effects.ts`), weil WebKit
das, was ein solcher Filter aufnimmt, auf ganze Einheiten abrundet.

Seit 2026-12-27 sind Leuchten und weiche Kanten an Visio-16-PNG-Exporte mit 300 und 600 Pixeln
pro Zoll angepasst (`record-visio-glow.ps1`). Das Leuchten ist der Umriss der Form und ihrer
Pfeilspitzen, um 0.45 von GlowSize mit runden Ecken verbreitert und mit einer Abweichung von einem
Sechstel davon weichgezeichnet; GlowColorTrans skaliert es gleichmäßig. Weiche Kanten verkleinern die
Form um 0.86 von SoftEdgesSize und zeichnen mit einer Abweichung von einem Drittel davon weich, über
alle Umrisse der Form zusammen. Beides hängt weder von der Exportauflösung noch vom Zeichnungsmaßstab
ab. Visio rundet auf ganze Pixel, daher weichen Größen von wenigen Punkt um bis zu ein Pixel davon
ab.

Die Optionen-Befehle des Effekte-Menüs öffnen den Dialog „Form formatieren“ (gemeinsamer
`office-ui-dialog`) mit den Abschnitten Füllung (Farbe, Transparenz), Linie (Farbe, Breite, Strich-
typ, Transparenz) und Effekte (Schattenvorgabe, Leuchten, weiche Kanten, Spiegelung);
nur geänderte Felder werden gesendet, als eine rückgängig machbare `format-shape`-Bearbeitung je
ausgewählter Form. Pfeilspitzen, Verläufe, Abschrägung und 3D-Drehung sind darin nicht enthalten.
(Seit 2026-10-10 öffnet der Dialogfeldstarter „Formenvorlagen“ den Aufgabenbereich „Form formatieren“.)

Belege: Core-Tests (Designteil, vom Visio-Leser und vom gemeinsamen Leser geschrieben und zurückgelesen, Beziehung und Inhaltstyp einmalig, Seitenselektoren, Neueinfärbung und
Varianten über `parseVsdx`, Kein Design, Ablehnungen; Effektzellen, Round-Trip,
Szenenvalidierung, Ablehnungen) und UI-Tests (Designs- und Varianten-Kataloge,
Effektvorgaben mit Häkchenstatus und SVG-Ausgabe, Dialog „Form formatieren“, Rückgängig).

## Schnellformatvorlagen und äußere Schatten, 2026-10-09 {#quick-styles-and-outer-shadows-2026-10-09}

Start > Formenvorlagen > Schnellformatvorlagen ist der gemeinsame `office-ui-gallery` mit Visios
Designstilraster: sieben Farben (Dunkel 1 und Akzente 1-6) mal sechs Stilmatrizen
(Dezent bis Intensiv). Eine Auswahl sendet eine `format-shape`-Bearbeitung mit `quickStyle`; der Core
schreibt die Farbzellen QuickStyle Fill/Line/Font/Shadow, die Matrizen Fill/Line/Effects/Font
und QuickStyleVariation 0 und setzt Füllungs- und Linienmuster, Transparenz und
jede Zeichenfarbe zurück, damit der Stil sichtbar wird, wie Visio es tut, wenn
es einen Stil anwendet. Wenn der Designkontext der Form aufgelöst wird (der eigene
Resolver des Parsers, vor dem Schreiben ausgeführt), werden Füllungs-, Linien- und Zeichenfarben zu
`THEMEVAL()` mit einem `Themed`-Cache und werden aus dem Dokumentdesign gerendert. Ohne
Design (zum Beispiel bei neuen Zeichnungen) erhalten sie feste Farben aus einer Näherung der
Office-Designstile (`visioFallbackQuickStyle`), geschrieben als `RGB()`; das sind
nicht die Farben, die Visio selbst für eine Zeichnung ohne Design wählen würde. Die Katalogkacheln
zeigen stets die Ersatzfarben als Vorschau. Keine Kachel zeigt, welcher Stil angewendet ist.

Effekte > Schatten bietet „Kein Schatten“ und neun äußere Versatzvorgaben. Der Core schreibt
ShdwPattern, ShdwForegnd (Schwarz), ShdwForegndTrans 60 %, ShapeShdwType 1,
ShapeShdwOffsetX/Y (3 pt) und ShapeShdwBlur (4 pt, 8 pt für Mitte) an die Form.
Der Parser modelliert einen gespeicherten Schatten (Farbe, Deckkraft, Seitenversatz, Weichzeichnung,
Skalierung, Neigung, innen), und der SVG-Renderer zeichnet ihn als weichgezeichnete Kopie, die durch
Drehung und Spiegelung der Form abgebildet wird. Seit 2026-12-28 folgen skalierte, schräge und innere
Schatten, die Schatten von Text ohne Füllung, von Bildern und von Pfeilspitzen, die Breite einer
Weichzeichnung und das, was eine Gruppe wirft, auf der Seite, in SVG und im PDF Visio 16
(`shadow-kinds-native.test.ts`). Seit 2026-12-27 wird jede Schattenzelle
aus einem Design einzeln aus dem Design gelesen, `ShapeShdwShow` wird für Gruppen und ihre Mitglieder
befolgt, und eine leere oder durchscheinende Füllung wirft nicht mehr Schatten, als sie bedeckt
(`fills-shadows-native.test.ts`, aus Visio 16 aufgezeichnet). Die übrigen Füllungs-, Linien-, Text- und
Effektzellen aus Designs werden ebenfalls einzeln gelesen (`theme-paint-native.test.ts`). Abschrägung und 3D-Drehung bleiben deaktiviert
mit ihren Begründungen (Leuchten, Weiche Kanten und Spiegelung: siehe oben).

Beide Bearbeitungen verwenden die bestehende Zulassung: nur lokale, ebenenlose, ungruppierte Nicht-Mastershape-
Formen, LockFormat und geschützte Zellen lehnen atomar ab, und ein numerischer
Designformel-Cache, der veralten würde, wird mit
`EDIT_UNSUPPORTED_FORMAT_DEPENDENCY` abgelehnt (`Themed`-Caches sind ausgenommen, weil Leser
sie aus den aktuellen Selektoren auflösen). Rückgängig/Wiederholen nutzt den Quellverlauf.
Belege: Core-Tests (geschriebene Zellen, parseVsdx-Round-Trip, designaufgelöste und
Ersatzfarben, Schattenmodell und Szenenvalidierung, Ablehnungen), UI-Tests
(Katalog- und Schattenrouting, Aktivierung, markierte Vorgabe, SVG-Schatten) und ein
Produktionslauf der Suite in Chromium, bei dem drei abgelegte Einfache Formen formatiert wurden. Das native erneute Öffnen
in Visio und der Pixelvergleich von Stilen und Schatten wurden nicht durchgeführt.

## Bilder, Links und QuickInfos einfügen, 2026-10-09 {#insert-pictures-links-and-screentips-2026-10-09}

Einfügen > Bilder und Dateiablagen auf der Zeichenfläche betten validierte PNG-, JPEG-, GIF-, BMP-,
TIFF-, statische SVG- und begrenzte klassische EMF-Dateien als `Type="Foreign"`-Formen ein. Jede
hat `ImgWidth`/`ImgHeight`-Zellen, einen `visio/media`-Teil und eine interne Bild-
Beziehung. Bilder werden in ihrer natürlichen Größe bei 96 DPI zentriert,
ein EMF in der Größe seines Rahmens in Millimetern, und
so verkleinert, dass sie 80 % der Seite füllen. Auswählen, Verschieben, Skalieren und Löschen verwenden die bestehenden
Bearbeitungen. Das Löschen belässt die Medien und die Beziehung im Paket.

Die Bildgrenzen sind 8 MiB, 16 Megapixel und 16384 Pixel je Seite, mit engeren
Grenzen für SVG und EMF. BMP unterstützt unkomprimierte und Bitfield-Scanlines.
TIFF unterstützt ein einzelnes gestreiftes Bild mit unterstützten Samples und unkomprimierten,
LZW- oder PackBits-Daten. Der Viewer dekodiert TIFF zur Anzeige zu PNG und behält
die TIFF-Medien beim Speichern bei. SVG akzeptiert statische UTF-8-Grafiken und interne Verlaufs-
verweise. Es lehnt Skripte, Stylesheets, externe Verweise und nicht unterstützte
Elemente ab. Animiertes PNG bleibt nicht unterstützt.

Eine Visio-16.0-Automatisierungssonde importierte ein einfaches SVG als gruppierte Formen. Hier
erstellte VSDX-Dateien wurden in diesem Visio-Build für die getesteten BMP-,
LZW-TIFF- und klassischen EMF-Beispiele erneut geöffnet und gerendert. Die SVG-Medien wurden in diesem Viewer gerendert und
erschienen in Visio für den Desktop leer. Eine SVG-zu-PNG-Bildbeziehung erschien ebenfalls
leer in Visio für den Desktop. Microsoft dokumentiert diese Beziehung für Webzeichnungen.
[MS-VSDX fallback images](https://learn.microsoft.com/en-us/openspecs/sharepoint_protocols/ms-vsdx/df1d23b8-6a30-4991-bfeb-062f265ab5a1)

Einfügen > Link (Strg+K, auch im Kontextmenü der Form) fügt eine lokale Zeile des Abschnitts Hyperlink
hinzu, bearbeitet oder entfernt sie (Address, SubAddress als Seitenname, Description).
Strg+Klick folgt dem Standardlink oder dem ersten sichtbaren Link: sichere http-, https- und
mailto-Adressen öffnen sich in einem neuen Tab mit `noopener`, und Seitenziele wechseln die
Seiten; die App selbst wird nie navigiert. Einfügen > QuickInfo setzt oder löscht die
Comment-Zelle der Form, angezeigt als SVG-Tooltip und im Fenster „Formdaten“.
Beide lehnen Mastershape-Instanzen (geerbte Abschnitte), formelgesteuerte Zellen und
Zeichnungen ab, deren Formeln `Comment`- oder `Hyperlink`-Zellen lesen. QuickInfos und
Linkfelder sind einzeilig (höchstens 4096 Zeichen), weil der XML-Schreiber
Zeilenumbrüche in Attributen nicht erhalten kann. Einfügen > Objekt bettet lokale
DOCX-, XLSX- oder PPTX-Dateien ohne Makros bis 16 MiB als Symbol ein. Der Import von
DWG/DXF bleibt deaktiviert. Einfügen >
Diagramm ist verfügbar (siehe den nächsten Abschnitt).

## Einfügen > Diagramm, 2026-10-17 {#insert--chart-2026-10-17}

Einfügen > Diagramm öffnet den gemeinsamen `office-ui-chart-picker` (derselbe Rumpf wie Excels
Diagramm einfügen: Typkatalog, Gruppierung, Titel, Datenraster und Live-Vorschau) und bettet
das Ergebnis als Objekt ein: eine Excel-Arbeitsmappe mit den Diagrammdaten plus einer EMF-
Vorschau, sodass das Diagramm anschließend als Daten bearbeitet werden kann. Die Zeichenfläche zeichnet das Diagramm
aus seiner eigenen Arbeitsmappe, sodass es scharf bleibt und der Größenänderung folgt, und ein Doppelklick darauf
öffnet „Diagramm bearbeiten“ mit Typ, Titel und Daten. Das Speichern zeichnet das Diagramm erneut aus
diesen Daten; Formatierungen, die in Excel an der eingebetteten Arbeitsmappe vorgenommen wurden, bleiben nicht erhalten. Das erneute Öffnen
eines exportierten Diagramms in Visio ist im Verifizierungsprotokoll nicht aufgezeichnet. Belege:
`viewer-insert-chart.ts`, `render-embedded-chart.ts` und ihre Tests.

## Diagrammobjekt: Daten bearbeiten und Diagramm formatieren, 2026-10-23 {#chart-object-edit-data-and-format-chart-2026-10-23}

Das Kontextmenü eines Diagrammobjekts erhält „Daten bearbeiten“ und „Diagramm formatieren“ (nur für ein
Diagrammobjekt angezeigt). Beide lesen den Diagrammteil der eingebetteten Arbeitsmappe als neutrales Diagramm-
Modell: „Daten bearbeiten“ ist das gemeinsame `office-ui-chart-data-sheet` (Namen, Kategorien und
Werte; Datenreihen und Kategorien hinzufügen und entfernen; Einfügen), „Diagramm formatieren“ der gemeinsame
`office-ui-chart-format-pane` (Füllung und Kontur von Diagrammbereich, Zeichnungsbereich,
Titel, Legende, Achsen, Gitternetzlinien und Datenreihen, Reihen- und Achsenoptionen, Legenden- und
Datenbeschriftungsoptionen), mit Live-Vorschau. OK schreibt den Diagrammteil über
die gemeinsamen Diagramm-Bearbeitungsoperationen zurück, schreibt den Datenblock bei A1 des Tabellenblatts des Diagramms neu,
wenn sich die Daten geändert haben (Reihenverweise folgen ihm; reine Formatierungsänderungen
lassen die Zellen unberührt), und ersetzt die Arbeitsmappe und die EMF-Vorschau des Objekts als eine
rückgängig machbare Bearbeitung. Anders als beim Doppelklick „Diagramm bearbeiten“ bleibt Formatierung, die bereits im Teil steht,
erhalten. Aktualisiert am 2026-10-26: unterstützte Effekte, Form-3D, Text, Musterfüllungen, Markierungen,
Trendlinien/Fehlerindikatoren und Achsentitel verwenden jetzt gemeinsame Steuerelemente. Die Zuordnung von Bildmedien und
nicht unterstützte Kombinations-/Quellfälle bleiben eingeschränkt. Bei einem Diagramm, dessen Daten an anderer Stelle in seiner
Arbeitsmappe lagen, werden diese Daten weiterhin durch den Standardblock für diesen Ablauf ersetzt. Belege: `viewer-chart-editor.ts` und sein Test,
`core/xlsx/embedded-chart-space.ts` und sein Test, `e2e/visio/chart-object.spec.ts`.

Die native Validierung am 2026-10-26 öffnete und speicherte eine geeignete eingebettete Diagramm-Arbeitsmappe in
Visio 16 erneut, wobei ein bearbeiteter Titel und die übernommene Farbzuordnung erhalten blieben. Der erweiterte Browser-Ablauf für „Diagramm formatieren“
prüft außerdem die Beständigkeit von Trendlinien und Fehlerindikatoren. Diese Prüfungen belegen weder die OLE-
Aktivierung noch die Pixeltreue der nativen Vorschau. Teile mit nicht erhaltbarem Inhalt sind schreibgeschützt, mit
einer lokalisierten Begründung. Gemeinsame Diagrammprimitive fügen keine native Visio-SmartArt-Unterstützung hinzu.

## Textdialog, Textblock, Symbol, Feld und Korrekturhilfen, 2026-10-09 {#text-dialog-text-block-symbol-field-and-proofing-2026-10-09}

Die Dialogfeldstarter Start > Schriftart und Absatz öffnen einen Textdialog (gemeinsamer
`office-ui-dialog`) mit den Registerkarten Schriftart (Schriftart, Stil, Größe, Farbe, Transparenz, Groß-/Kleinschreibung,
Hoch-/Tiefgestellt, Unterstrichen, Durchgestrichen, Sprache), Zeichen (Zeichen-
abstand), Absatz (Ausrichtung, Einzüge, Abstand vor/nach, Zeilenabstand als
Vielfaches oder exakte Punkte), Textblock (vertikale Ausrichtung, Ränder, Textfarbe im
Hintergrund und Transparenz) und Aufzählungszeichen (Visios sieben eingebaute Stile
oder ein benutzerdefiniertes Zeichen). Es werden nur geänderte Felder geschrieben, als eine rückgängig machbare
`format-text`-Bearbeitung über den gesamten Text jeder ausgewählten Form. Die Registerkarte Tabulatoren ist
informativ: Tabstopps werden nicht geschrieben, weil das Layout des Abschnitts Tabs
nicht anhand einer von Visio erstellten Datei verifiziert ist (der Renderer setzt die gelesenen Stopps durchaus um). Zeichen-
skalierung und Positionsversatz, doppeltes Unterstreichen/Durchstreichen, Überstreichung und die Schriftart
der Aufzählungszeichen werden gezeichnet, aber nicht angeboten; die Bearbeitung einzelner Läufe
im Dialog wird ebenfalls nicht angeboten. Der Renderer zeichnet jetzt Zeichen-
abstand, Großbuchstaben/Initialen/Kapitälchen sowie Hoch-/Tiefgestellt (0.65 der Größe, um 0.477 davon
angehoben oder um 0.14 abgesenkt, wie Visio 16 Arial und Segoe UI zeichnet). Ein Texthintergrund
ist ein einziges Rechteck hinter allen Zeilen.
Vertikaler Text (`TextDirection`) wird seit 2026-12-29 wie aus Visio 16 aufgezeichnet gezeichnet und
an Ort und Stelle bearbeitet (`vertical-text-native.md`); noch setzt ihn kein Befehl.

Start > Tools > Textblock (Strg+Umschalt+4) rahmt den Textblock der ausgewählten Form
mit einem verschiebbaren Körper, acht Skalierungsgriffen und einem Drehgriff (ganze Grad) ein.
Das Loslassen schreibt TxtPinX/TxtPinY/TxtWidth/TxtHeight als Formeln `Width*k`/`Height*k`,
TxtLocPin als halben Block und TxtAngle, sodass der Block späteren
Größenänderungen folgt. Es gilt nur für lokale 2D-Formen der obersten Ebene (nicht für Linien, Gruppen,
Mastershapes oder Formen auf Ebenen). Escape schaltet das Werkzeug aus.

Einfügen > Symbol öffnet den gemeinsamen `office-ui-symbol-picker` (häufige Symbole plus
ein Zeichencode-Feld). Hält der Formtext-Editor die Einfügemarke, fügt es
an der Einfügemarke als nicht angewendeter Entwurf ein; andernfalls hängt es per Bereichsbearbeitung an den Text der ausgewählten
Form an (leerer Text wird ersetzt); das Anhängen direkt
nach einem abschließenden Feld wird abgelehnt, weil eine Bereichsbearbeitung mindestens
ein Zeichen außerhalb eines Feldes ersetzen muss. Einfügen > Feld fügt
ein `<fld>` und eine Field-Zeile ein für Datum/Uhrzeit (aktuell, Erstellung, zuletzt gespeichert, zuletzt bearbeitet,
Druck), Dokumentinfo (Titel, Autor, Thema, Manager, Firma, Kategorie,
Stichwörter, Beschreibung), Seiteninfo (Name, Nummer, Anzahl), Geometrie (Width,
Height, Angle) oder eine benutzerdefinierte numerische Formel über die eigenen Zellen der Form, mit einer
unterstützten Teilmenge von Formatbildern. Seiten-, Dokument- und Datumsfelder werden ausgewertet,
wenn die Zeichnung geöffnet wird; Geometriefelder folgen der Neuberechnung bei Größenänderung. Felder
sind im Texteditor atomar: Bearbeitungen um sie herum werden als Bereichsbearbeitungen gespeichert, und
Bearbeitungen, die ein Feld berühren, werden mit Begründung abgelehnt. Das native erneute Öffnen dieser
Field-Zeilen in Visio (Type, Formatbilder, fehlende UI-Kategoriezellen) ist nicht
verifiziert.

Überprüfen > Rechtschreibung (F7) wählt die ausgewählte oder erste Textform der Seite aus und
öffnet den Formtext-Editor mit der nativen Rechtschreibprüfung des Browsers
(`spellcheck`); es wird kein Wörterbuch mitgeliefert, und andere Formen werden nicht
automatisch durchlaufen. Überprüfen > Sprache kennzeichnet den Text der ausgewählten Formen mit einer
Korrektursprache (Char.LangID). Überprüfen > Thesaurus zeigt Synonyme, wenn die Host-Anwendung
`customization.proofing.thesaurus` übergibt; sonst ist der Befehl deaktiviert, denn es wird kein
Thesaurus mitgeliefert.

## Rich-Text-Ersetzung und Core für feste Seitengrößen, 2026-10-09 {#rich-text-replacement-and-fixed-page-size-core-2026-10-09}

Ersetzungen von Quellbereichen erhalten jetzt unterstützte Zeichenformatierung innerhalb von
Absätzen. Der bestehende Planer mit Geltungsbereich gibt diese Befehle aus, während Absatz-
umbrüche den Klartext-Schreiber beibehalten. Vierundzwanzig native Rich-Ausgaben und 18 Klartext-
Ausgaben stimmen überein und lassen sich in Visio 16 erneut öffnen. Felder, das Löschen von Rich-Absätzen, Änderungen an Absatz-
umbrüchen und widersprüchliche Markierungsgrenzen lehnen weiterhin atomar ab.

Der Seitengrößenbefehl wählt feste/benutzerdefinierte Zeichnungsabmessungen, ohne
Formen zu verschieben oder das Druckerpapier zu ändern. Native Vergleichs- und Wiederöffnungsbelege decken
28 Ausgaben über feste Abmessungen, Größenmodi und ein vom Core erstelltes Dokument ab.
Betroffene oder unbekannte Abhängigkeiten von Seitengrößenformeln werden abgelehnt.

## Seiteneinrichtung, Hintergründe und Seitenumbrüche, 2026-10-09 {#page-setup-backgrounds-and-page-breaks-2026-10-09}

Entwurf > Seite einrichten arbeitet über Seitenbearbeitungen im Core, jede ein rückgängig machbarer Schritt:
Ausrichtung vertauscht die Seite und schreibt PrintPageOrientation; Größe bietet Letter,
Tabloid, Legal, Statement, Executive, A3, A4, A5, B4, B5, ANSI C-E und ARCH C-D
in der Ausrichtung der Seite, An Zeichnung anpassen (die Seite wird auf die Ausdehnung der Formen der obersten Ebene
angepasst, und die verschiebbaren Formen werden in einer Transaktion darauf verschoben; angeklebte
Verbinder folgen; jede andere Form, die nicht verschoben werden kann, lehnt die Anpassung ab) und
Weitere Seitengrößen. Automatische Größe schaltet DrawingResizeType um (1 ein, 2 aus); solange sie
eingeschaltet ist, vergrößert ein Erstellen, Verschieben, Skalieren, Einfügen oder Duplizieren, das Formen über den
rechten oder oberen Rand hinaus lässt, die Seite um ganze Druckkacheln (das gespeicherte Papier abzüglich seiner
Ränder beim Druckzoom, sonst die Seitengröße). Visio vergrößert die Seite auch nach links
und unten, indem es den Seitenursprung verschiebt; das ist nicht umgesetzt, und ein Wachstum, das der Core
nicht belegen kann, wird mit einer Diagnose übersprungen, während die Formbearbeitung bestehen bleibt.

Der Dialog „Seite einrichten“ (Dialogfeldstarter der Gruppe und Datei > Drucken > Seite einrichten) bearbeitet das
Druckerpapier (PaperKind) und seine Ausrichtung, die Seitengröße (benutzerdefiniert, Standard,
wie Druckerpapier oder an Zeichnungsinhalt anpassen), den Zeichnungsmaßstab (PageScale
und DrawingScale in in, ft, mm, cm oder m; die physische Seite bleibt erhalten, und Formen behalten
ihre Zeichnungseinheiten, sodass abhängige Formeln wie ThePage!DrawingScale
abgelehnt werden) und die Seiteneigenschaften (Name, Vordergrund-/Hintergrundtyp mit Visios
Registerreihenfolge und der Hintergrund BackPage). Ränder, Druckzoom, der Drucker und
vordefinierte Listen architektonischer/technischer Maßstäbe werden nicht bearbeitet. Die Papier-
tabelle kennt nur gängige DMPAPER-Codes.

Hintergründe sowie Rahmen & Titel sind kleine eigene Entwürfe dieses Viewers (Hintergründe Einfarbig,
Band und Vertikale; Rahmen Einfach, Banner und Unterstrichen), nicht Visios
Schablonen-Mastershapes. Wie Visio erstellen sie eine Hintergrundseite namens
VBackground-n, weisen sie über BackPage zu und zeichnen einfache lokale Rechtecke darauf;
Hintergrundfarbe färbt den angewendeten Hintergrund neu ein. Der Titel ist einfacher bearbeitbarer
Text, mit dem Seitennamen initialisiert: Er ist kein PAGENAME-Feld und folgt späteren
Umbenennungen nicht. Die Formen verwenden explizite Größen, sodass sie sich bei einer späteren
Größenänderung der Seite nicht neu einpassen (den Entwurf erneut anwenden). Eine Seite, die eine eigene
Hintergrundseite ohne VBackground verwendet, wird abgelehnt. „Kein Hintergrund“ und „Kein Rahmen“ entfernen
diese Formen; die VBackground-Seite wird gelöscht, sobald sie leer ist und keine andere Seite
sie verwendet.

Ansicht > Seitenumbrüche zeichnet gestrichelte Linien dort, wo gedruckte Blätter die Seite teilen, gekachelt
von der oberen linken Ecke aus nach gespeichertem Papier, Ausrichtung, Rändern und Druck-
zoom. Ohne gespeichertes PaperKind wird Letter angenommen (die QuickInfo des Kontrollkästchens sagt das
ausdrücklich). Visios tatsächlicher Kachelursprung, Zentrierung und Überlappung werden nicht nachgebildet, und
nichts davon wurde bisher in Visio erneut geöffnet.

## Ersetzen mit Geltungsbereich und SVG-Ausgabe mit Nullstärke, 2026-10-09 {#scoped-replacement-and-zero-weight-svg-output-2026-10-09}

Die gemeinsamen Steuerelemente „Suchen/Ersetzen“ unterstützen wörtliche Vorkommen mit Beachtung der Groß-/Kleinschreibung,
Geltungsbereiche Auswahl/aktuelle Seite/alle Seiten, Ersetzen und atomares „Alle
ersetzen“. Geltungsbereichs-Token überstehen die eigene Navigation durch Ergebnisse, lehnen aber veraltete Quellen
oder manuelle Eingriffe ab. Alle sechs nativen Bindings stellen dieselben Controller-Operationen
und reaktiven Dokument-/Auswahl-Callbacks bereit. Nicht unterstützter passender Text lehnt den
gesamten Quellstapel ab. Die Ersetzungsausgabe des Core stimmt mit 18 nativen Characters-Bereichs-
Fällen überein und lässt sich in Visio 16 erneut öffnen; das native Durchlaufen des Dialogs, die Rich-Text-Ersetzung,
die Groß-/Kleinschreibungsfaltung und der Abgleich ganzer Wörter bleiben offen. Gemeinsame UI-Prüfungen und der volle
Browserlauf mit 861 Fällen bestanden (146 aktiv, 715 optionale native Aufnahmen übersprungen).
Installierte native Handles üben dieselben Ersetzungspläne und reaktiven Hooks aus.
Eine zusätzlich reproduzierte Race Condition bei der Abbruch-Zuständigkeit wurde behoben und durch
41 gezielte Controller-/Adapter-Prüfungen abgedeckt. Produktions-Builds, alle sechs Browser-Abläufe zum Ersetzen
und der abschließende installierte Konsument aus neun Tarballs bestanden nach
dieser Korrektur erneut.

Statisches SVG wendet jetzt die gemessene Nullstärke-Regel an, ohne die rohe
Quellbreite zu ändern: Native Nullstärke wird mit 0,75 Punkten exportiert, während dünne Linien ungleich null
wörtlich bleiben. Zwölf native Fälle bestehen durch den Core und den gemeinsamen DOM-Exporter,
einschließlich gepunkteter Kappenvarianten und Rücksetzungen gefüllter Pfeile. Das belegt keine
Haarlinien-Parität bei nativer Live-, Raster- oder Druckausgabe.

## Malmuster, Transparenz und native Strichlinien, 2026-10-09 {#paint-patterns-transparency-and-native-dashes-2026-10-09}

Das gemeinsame Menü „Linie“ bietet jetzt „Keine Linie“ und eingebaute Muster. „Füllung & Linie“
bietet Füllmuster 0-24, Hintergrundfarbe, Linienmuster 0-23 sowie Vordergrund-/
Hintergrund-Füllungstransparenz und Linientransparenz. Es übernimmt geänderte Felder
als eine Auswahlbearbeitung, wobei unberührte gemischte Werte und exakte Rückgängig-Bytes erhalten bleiben.
Alle sechs nativen Handles verwenden die bestehende generische Bearbeitungs-API und reaktive Hooks.

Der Core erhält geschützte Zellen, nicht betroffene Formatvorlagen, Text und Geometrie; Transparenz
verwendet die native Rundung auf halbe Prozent. Gewöhnliche geerbte einfarbige Designs werden unterstützt.
Aktive Bearbeitungen von Verlaufstransparenz/Hintergrund erfordern einen expliziten Ersatz der Füllung.
Native Belege zum Bearbeiten und erneuten Öffnen decken 54 Fälle über drei Zeichnungsmaßstäbe ab. Gesondert
legen 432 native SVG-Fälle eingebaute Strichlängen und die Kappenzuordnung über alle
Muster, drei Kappen, zwei Strichstärken und drei Maßstäbe fest. Quadratische Punkte behalten
ihre feste Länge von 0,01 Punkt. Vollständige Rastergleichheit, benutzerdefinierte Linienmuster und
das gesamte Bearbeitungsverhalten von Verläufen liegen außerhalb dieser Belege. Core-/UI-Regressionen,
strenge Prüfungen, native Bindings, Produktions-Builds und Prüfungen des installierten Konsumenten aus neun Tarballs
bestanden. Alle sechs installierten nativen Einhängungen verifizierten jedes unterstützte
Füllmuster, die rohe Deckkraft, „Keine Linie“ gefolgt von Muster 23, Dokumentereignisse,
erhaltene Auswahl und das Rückgängigmachen mit exakten Bytes. Sechs gezielte Browser-Abläufe zu Malattributen
bestanden; der vollständige Produktionslauf bestand 140 aktive Prüfungen bei 715
übersprungenen optionalen nativen Aufnahmen und ohne Fehler, in 7,4 Minuten.

Seit 2026-12-27 werden Muster gezeichnet, die eine Zeichnung selbst definiert: Linienmuster, Füllmuster
und Linienenden, deren Zelle 254 und `USE("name")` enthält. Der Core liest den benannten Master, wenn
eine Zeichnung einen hat (`custom-patterns.ts`, im Chunk mit dem übrigen Code, den nur manche Zeichnungen
brauchen), und fügt die Wiederholungen der Geometrie der Form als Umrisse hinzu, gemäß den
`PatternFlags` des Masters, wie in Visio 16 gemessen (`custom-patterns-native.md`): Füllmuster beginnen
unten links im Rahmen um alle Abschnitte, die die Form zeigt, und Linienmuster laufen gerade über eine
Lücke in der Linie hinweg. Was Muster hinzufügen dürfen, ist für jede Form, Seite und Zeichnung begrenzt.
Ein Muster über einer Grenze belässt die einfache Darstellung mit einem Hinweis. Zellen und Master bleiben
beim Speichern unverändert. Die offenen Unterschiede stehen in der Paritäts-Checkliste.

## Textwerkzeug fester Größe und logischer Text, 2026-10-09 {#fixed-size-text-tool-and-logical-text-2026-10-09}

Das Textwerkzeug der Registerkarte „Start“ und „Textfeld einfügen“ teilen sich jetzt einen Klartextentwurf auf einem aufgezogenen
Feld fester Größe. Klicks auf vorhandene Formen blenden die Textbearbeitungssteuerung ein. Die Erstellung von Rechteck,
Ellipse und Linie teilt erfasste Absicht, atomare Quellannahme und
Verlauf der erstellten Auswahl. Änderungen an Seite, Quelle, Auswahl, Zoom, Sichtbarkeit und
Abbruch verdrängen veraltete Zeichenentwürfe und ausstehende Erstellung.
Jedes native Binding erhält diese gemeinsame UI; alle sechs generischen `applyEdits()`-
Handles akzeptieren außerdem den `create-text-box`-Befehl mit Pflichttext.

Der Core besitzt die Quellerstellung, gespeicherte Standardtextstile, Geometrieplanung und
die Zulassung nach Abhängigkeiten/Schutz. Neue Textfelder setzen ausdrücklich `FillPattern=0`
und `LinePattern=0`; die Linienfarbe allein kann ihre Kontur nicht aktivieren. Die Klartext-
Ersetzung beachtet das wirksame `LockTextEdit` und lehnt betroffene oder unbekannte
Textabhängigkeiten ab. Der logische Text von VSDX entfernt eine strukturelle abschließende Absatz-
marke, behält aber beabsichtigte nachgestellte LF-Zeichen und formatierte leere
Absätze bei; das Verhalten von Legacy-VSD bleibt unverändert.

Einfügen > Neue Seite stellt den bestehenden Quellbefehl für leere Seiten auf der Registerkarte
„Einfügen“ bereit. Die Belege zum nativen logischen Text decken zehn gespeicherte Eingaben und vierzig Ausgaben
des Core-Schreibers ab, einschließlich nativem erneuten Speichern/Neu-Parsen. Ein gesondertes natives Orakel der Feldgröße-API
mit 24 Fällen prüft gespeicherte Standardstile und benutzerdefinierte Stile (Nur Text/Arial 18 pt) bei drei
Zeichnungsmaßstäben, die tatsächliche Core-Ausgabe und das native erneute Öffnen. Core/UI, strenge Prüfungen,
native Bindings, Produktions-Builds und alle sechs Abläufe mit installierten Paketen
bestanden. Die vollständige Produktions-Browser-Suite bestand 134 aktive Prüfungen bei 715
übersprungenen optionalen nativen Aufnahmen, einschließlich aller sechs Abläufe für Textwerkzeug und Größenänderung.
Standardwerte des Textwerkzeugs in der GUI, automatische Größenanpassung,
breitere Standardwerte aus Vorlagen/Designs, Rich-Text-Inhaltsbearbeitung, Gesten zum Drehen von Text
und das vollständige Visio-Textlayout bleiben unverifiziert. Siehe
[Verifizierung](/verification) für die begrenzten Belege.

## Verankerte Größenänderung und numerische Größe & Position, 2026-10-09 {#anchored-resize-and-numeric-size--position-2026-10-09}

Das gemeinsame Zeigerwerkzeug stellt jetzt acht Skalierungsgriffe für eine einzelne Auswahl bereit.
Der Core berechnet den festen gegenüberliegenden Anker entlang der gespeicherten gedrehten/gespiegelten lokalen
Achsen und belegt die resultierenden Quellabmessungen, proportionalen lokalen Pins und
abhängigen Caches vor der Änderung. Die Vorschau ändert nur den Auswahlrahmen;
das Loslassen ist eine Verlaufstransaktion. Bestehende `resize-shape`-Befehle ohne
Anker behalten ihr Verhalten mit festem Drehpin.

Ansicht > Aufgabenbereiche > Größe & Position bearbeitet X/Y und Abmessungen in Zeichnungszoll
und den Winkel in Grad gegen den Uhrzeigersinn. Eingabetaste oder Fokusverlust übernimmt ein gültiges Feld;
die Eingabe des exakt aktuellen Wertes erhält Bytes/Formeln/Verlauf. Entwürfe überstehen
nicht zugehörige erneute Renderings bei derselben Quelle/Auswahl. Neuere Absicht zu Quelle/Seite/Auswahl
und Abbruch verdrängen ausstehende Bearbeitungen. Dieselbe gemeinsame Komponente
stellt diese Steuerelemente für alle sechs Bindings bereit.

Die Zulassung ist begrenzt auf quellgestützte gewöhnliche lokale, ebenenlose, nicht geklebte 2D-
Blätter. Geschützte Zellen, unsichere Formeln, nicht proportionale geschützte lokale Pins,
von Abmessungen abhängige Änderungen an Drehung/Spiegelung und betroffene Textfelder können
atomar ablehnen. Gruppen, Mastershapes, Fremdobjekte, die Größenänderung mehrerer Formen, die Vorschau
bei Größenänderung des vollständigen Inhalts, Einrasten, Gesten mit Seitenverhältnis-Modifikator, die numerische Formel-/Einheitenstring-
Eingabe und die Bearbeitung der Pin-Position bleiben offen. Native Quell- und Wiederöffnungsbelege
sind in der [Verifizierung](/verification) festgehalten; sie belegen weder das volle
Visio-Verhalten noch visuelle Parität. (Aktualisierung 2026-10-30: Größenänderung bei Mehrfachauswahl, verankerte
Größenänderung flacher lokaler Gruppen und Einrasten beim Verschieben mit der Alt-Umgehung sind eingetroffen; verschachtelte,
gedrehte und Schablonen-Gruppenmitglieder, Gesten mit Seitenverhältnis-Modifikator und Ausrichtungshinweise bei Größenänderung sind
weiterhin offen. Siehe `docs/project/parity-checklist.md`.)

## Leere Zeichnungen und Zeigergesten, 2026-10-09 {#blank-drawings-and-pointer-gestures-2026-10-09}

Datei > Neu > Leere Zeichnung, Strg+N und alle sechs nativen Handles erstellen über den gemeinsamen Ladelebenszyklus eine bearbeitbare
einseitige VSDX. Der Core besitzt die Paketerzeugung, deklarierte Schriftart-/Stil-Standardwerte
und die physischen Seitenabmessungen. Das native Visio 16 öffnet und speichert leere und Rechteck-
Fixtures in drei Papiergrößen erneut. Vorlagen, Design-
Kataloge und zusätzliche Dokumenttypen unter „Neu“ bleiben offen.

Das Zeigerwerkzeug zeigt jetzt das Verschieben einzelner oder mehrerer lokaler 2D-Formen in der Vorschau und übernimmt es
in einem Verlaufsschritt. Das Ziehen auf der leeren Seite unterstützt Markierungsrahmen mit vollständigem Einschluss
und additiven Modifikatoren. Änderungen an Quelle/Seite/Auswahl brechen Gesten und ausstehende
Quellannahme ab. Geschützte Ziele lehnen das gesamte Verschieben ab. Mastershapes, Gruppen,
Ebenen, Fremdobjekte und angeklebte Verbinder bleiben vom Zeigerverschieben ausgenommen;
Skalierungsgriffe haben jetzt den oben beschriebenen gesonderten, begrenzten Nachweis; das Routing
bleibt nicht unterstützt. (Aktualisierung 2026-10-30: Angeklebte Verbinder folgen jetzt einer verschobenen Form, und
rechtwinklige Verbinder werden um Formen auf ihrem Weg herumgeführt
(`edit-connector-follow.ts`, `edit-connector-reroute.ts`), und Mastershape-Instanzen lassen sich nativ verschieben und
skalieren; Verbinder in von Visio gespeicherten Dateien werden für Geometriebearbeitungen weiterhin abgelehnt.)

Reine Löschstapel lassen jetzt Verweise zu, die vollständig innerhalb der entfernten Menge liegen.
Verbleibende Verweise, Metadaten und Connect-Datensätze lehnen weiterhin ab, wobei alle Zielschutzmaßnahmen
vor der Änderung geprüft werden. Das native Löschen und das erneute Öffnen nach Ausschneiden/Einfügen im Core
decken neun Fälle über drei Zeichnungsmaßstäbe ab. Gemischte Bearbeitungs-/Löschtransaktionen
behalten die bisherige sequenzielle Regel; das Heilen von Verbindern bleibt offen.

## Formen-Zwischenablage, 2026-10-09 {#shape-clipboard-2026-10-09}

Kopieren, Ausschneiden und Einfügen laufen jetzt über die gemeinsame Webkomponente und jedes native
Binding-Handle. Start, Kontextmenüs, „Was möchten Sie tun?“, Tastatur und native Zwischenablage-
Ereignisse verwenden einen einzigen DOM-Adapter. Der Core erfasst Quell-XML in einem Worker; das Einfügen
validiert die tatsächliche Nutzlast, vergibt neue IDs/Namen und wählt das Ergebnis
in einem Verlaufsschritt aus. Ausschneiden löscht erst nach einem erfolgreichen Schreiben in die Zwischenablage.
Verweigerter Zugriff, geschütztes Löschen und verdrängte Aktionen erhalten eine ausdrückliche Rückmeldung.
Texteingabefelder behalten das native Zwischenablageverhalten.

Das ist Unterstützung für die Formen-Zwischenablage des Viewers mit einer begrenzten, versionierten `text/plain`-
Nutzlast. Es ist keine native Interoperabilität mit der Zwischenablage von Microsoft Visio. Erfasste
gewöhnliche lokale, nicht geklebte 2D-Blätter überstehen Bearbeitungen oder das Löschen ihrer Originale.
Das Einfügen erfordert übereinstimmende Schriftart-/Stil-/Designdefinitionen und Seiteneinstellungen, Ordnungszahl,
Hintergrundkontext und Zeichnungsverhältnis. Gruppen, Mastershapes, Ebenen, Fremdinhalt,
Verweise außerhalb der Auswahl und nicht unterstützte Formeln werden weiterhin abgelehnt. Inhalte
einfügen, Ressourcenimport, Platzierung über Maßstäbe hinweg und die native Kaskade beim Einfügen bleiben
offen. Den genauen Vertrag und die Belege finden Sie in der [API](/de/api#shape-clipboard) und im
[Verifizierungsprotokoll](/verification).

## Format übertragen und Groß-/Kleinschreibung, 2026-10-09 {#format-painter-and-change-case-2026-10-09}

Start > Zwischenablage > Format übertragen kopiert die Füllung der einzelnen ausgewählten Form
(einfarbig, klassisches Muster, Hintergrundfarbe, Transparenz oder Keine Füllung),
Linie (Farbe, Stärke, Muster, Transparenz) und Textformatierung (Schriftart, Größe,
Farbe, Fett, Kursiv, Unterstrichen, Durchgestrichen, Ausrichtung, linker Einzug und
Aufzählungszeichen) als die bestehenden Bearbeitungen `format-shape` und `format-text` für die ganze Form.
Ein Klick wendet es einmal auf die nächste Auswahl an (eine Form oder eine Mehrfachauswahl);
ein Doppelklick lässt es eingeschaltet, bis Escape oder ein weiterer Klick auf die Schaltfläche erfolgt. Die
Schaltfläche zeigt im aktivierten Zustand ihren gedrückten Status, und jede Anwendung ist eine atomare,
rückgängig machbare Transaktion. Die Textformatierung stammt vom ersten Lauf und Absatz und
wird auf den gesamten Zieltext angewendet, sodass Unterschiede je Lauf nicht kopiert werden.
Ein Ziel ohne Text erhält nur Füllungs- und Linienformatierung, weil die Textformatierungs-
Bearbeitung im Core sich weigert, ein Text-Element zu erstellen.
Verläufe, Pfeilspitzen, Schatten, Rundung und Designeffekte haben noch keinen Bearbeitungsbefehl
und werden nicht kopiert; Ansage und QuickInfo nennen, was übersprungen wurde.
Quellen und Ziele folgen der bestehenden Formatierungszulassung (lokale Blattformen
ohne Mastershapes, Gruppen, Fremdbilder oder Ebenen), und Schriftarten müssen in der Zeichnung bereits
deklariert sein.

Start > Schriftart > Groß-/Kleinschreibung bietet Satzanfang., Kleinbuchstaben, GROSSBUCHSTABEN, Jedes Wort
beginnt mit Großbuchstaben und gROSS-/kLEINSCHREIBUNG. Die Umwandlung ist das formatneutrale
`changeTextCaseRanges` in `ooxml-core/text`; der Visio-Befehl gibt
`replace-text-ranges`-Spannen aus, die an jeder Lauf- und Zeilengrenze geteilt sind, sodass Rich-Läufe
ihre eigene Formatierung und Markierungen behalten, statt eingeebnet zu werden. Felder,
Formen ohne lokales Text-Element und die übrigen Ablehnungen von Bereichsbearbeitungen werden
ehrlich gemeldet. Die Umwandlung der Schreibung erfolgt je Codepunkt mit Satz- und Wort-
Kontext; Visios eigene Ausnahmen (zum Beispiel seine Satzerkennung nach
Abkürzungen) werden nicht exakt nachgebildet.

Belege: Core `text/change-case.test.ts`, `visio/ui/change-case.test.ts` und
`visio/ui/format-painter.test.ts` (Bearbeiten, Speichern und erneutes Parsen) sowie die gemeinsame UI
`viewer-format-painter.test.ts`. Noch nicht durch natives Speichern/Wiederöffnen in Visio geprüft.

## Home-Formatierung, Auswahl und Anordnung, 2026-10-09 {#home-formatting-selection-and-arrangement-2026-10-09}

Das Home-Menüband leitet jetzt Schriftart/-größe, Schrift vergrößern/verkleinern, Fett, Kursiv,
Unterstrichen, Durchgestrichen, Schriftfarbe, Aufzählungen, Einzüge, horizontale/vertikale
Textausrichtung einschließlich Blocksatz, einfarbige Füllung, Linienfarbe/-stärke sowie
In den Vordergrund/Eine Ebene nach vorne und In den Hintergrund/Eine Ebene nach hinten
über quellgestützte Änderungen.
Alle sechs Bindings verwenden dieselbe Webkomponente, denselben Worker, denselben Verlauf und denselben VSDX-Exportpfad.
Die Zustandsabonnements von React und Vue folgen außerdem dem Austausch des Viewers; nativer reaktiver
Zustand bleibt in React, Vue, Angular, Svelte und Solid verfügbar, in Vanilla mit Abonnements.

Die geordnete Mehrfachauswahl gilt für alle sechs Bindings, mit additiven Klicks,
Alles auswählen, Escape, unveränderlichen `selection-change`-Ereignissen und nativen Zustands-Hooks.
Formatierung und Löschen wirken atomar auf die Auswahl. Sechs Ausrichtungsaktionen
verwenden die zuerst ausgewählte Form als Referenz. Horizontaler und vertikaler Abstand
verwenden gleiche Kantenabstände, geordnet nach den Formmittelpunkten, wobei bei Gleichstand die Auswahlreihenfolge gilt.
Die Anordnung lässt derzeit gewöhnliche lokale Blattformen mit gespeicherten Pins zu,
ausgenommen Gruppen, Mastershapes, Formen auf Ebenen und verbundene Verbinder. Ein geschütztes
Ziel lehnt den gesamten Stapel ab. Bearbeitungsbereiche für einzelne Ziele und Befehle zur Stapelreihenfolge
bleiben bei Mehrfachauswahl deaktiviert.

Die Formatierung lässt derzeit gewöhnliche lokale Blattformen zu. Die Textformatierung ganzer Formen
aktualisiert die wirksamen Zeichen-/Absatzzeilen und erhält dabei gemischte
Laufmarkierungen, nicht betroffene Stilbits und unterstützte zwischengespeicherte Felder.
Zeichen-, Absatz- und vertikale Operationen prüfen ihre eigenen betroffenen Quellabschnitte.
Schriftgrößenschritte setzen eine einheitliche Größe voraus; die explizite Größenauswahl kann Text
mit gemischten Größen formatieren. Schriftarten müssen bereits in der Zeichnung deklariert sein.
Geschützte Zellen, mehrdeutige Zeilen, nicht unterstützte Vererbung und betroffene Formelabhängigkeiten
lehnen die Transaktion ab. Änderungen der Stapelreihenfolge lassen gewöhnliche lokale
Geschwister der obersten Ebene im Anzeigebereich null zu; Ebenen, Mastershapes, Gruppen, fremde Formen
und dynamische Container-Abhängigkeiten bleiben außerhalb dieses Bearbeitungsumfangs. Unberührte
Paketinhalte bleiben erhalten, und erfolgreiche Änderungen nehmen an Rückgängig/Wiederholen teil.

Duplizieren ist im Menü Einfügen von Home, im Kontextmenü der Form, in Tell me,
mit Strg+D und über die Methode `duplicateSelection()` jedes nativen Bindings verfügbar. Der Core klont
zugelassene lokale, nicht verbundene 2D-Blatt-XML-Formen mit neuen IDs und Namen, erhält die
Stapelreihenfolge der Quelle und bildet unterstützte Verweise kopierter Formen neu ab. Die nativen Versätze betragen
0,33 Zeichnungszoll nach rechts und unten, unabhängig vom Seitenmaßstab. Die Kopien werden in einer
rückgängig machbaren Transaktion zur Auswahl; eine neuere Auswahlabsicht des Benutzers hat Vorrang vor
ausstehender Arbeit oder der Wiederherstellung des Verlaufs. Gruppen, Mastershapes, Ebenen, fremde Formen und
nicht unterstützte Formelabhängigkeiten bleiben von der Zulassung zum Duplizieren ausgeschlossen.

Nachweis: Core `edit-formatting.test.ts` und `edit-shape-order.test.ts`, geteilte UI
`viewer-formatting.test.ts`, `viewer-arrangement.test.ts`, der für alle sechs Bindings geltende
`state-lifecycle.test.ts` sowie die Browser-Workflows `ribbon-formatting.spec.ts` und
`multi-selection.spec.ts`. Native Speichern/Wiederöffnen-Prüfungen in Visio 16 decken die Formatierungszellen
und alle vier Stapelaktionen bei drei Zeichnungsmaßstäben, alle acht
Anordnungsaktionen bei drei Maßstäben und 34 Fälle von Überlappung/Gleichstand bei der Verteilung ab.
Die [Verifizierungsdokumentation](/verification) beschreibt den genauen Umfang und die numerischen
Grenzen. Allgemeine native visuelle und Dateikompatibilität bleiben unbewiesen.

Gruppieren und Gruppierung aufheben sind über Home > Anordnen > Gruppieren, das Kontextmenü der Form,
Tell me, Strg+Umschalt+G und Strg+Umschalt+U verfügbar. Die Core-Änderung `group-shapes` fasst
zwei oder mehr zugelassene lokale 2D-Bäume der obersten Ebene in einem neuen Blatt `Type="Group"` zusammen, dessen
Pin, Breite und Höhe die gedrehten Ausrichtungsrahmen der Mitglieder umschließen, platziert es an der
Stapelposition des obersten Mitglieds und schreibt nur die Pins der Mitglieder in gruppenlokale
Zoll um. `ungroup-shape` überführt direkte Mitglieder über Pin, Drehung und Spiegelungen der Gruppe
zurück in Seitenkoordinaten (Winkel und Spiegelzellen werden exakt neu zusammengesetzt) und
wandelt native Gruppenskalierungsformeln der Mitglieder wie `Sheet.N!Width*0.5` in ihre
zwischengespeicherten Werte um. Die geparste Seitenraum-Transformation jedes Mitglieds bleibt durch beide
Änderungen unverändert. Eine Gruppe der obersten Ebene kann (per Zeigerziehen oder im Bereich Größe und Position) als
ein Blatt verschoben werden; der erste Klick auf ein Mitglied wählt dessen äußerste Gruppe aus, und ein zweiter
Klick wählt eine Ebene tiefer aus, wie in Visio. Beide Änderungen sind einzelne rückgängig machbare
Transaktionen, und die neue Gruppe bzw. die früheren Mitglieder werden zur Auswahl.
Abgelehnt werden Mastershapes, Linien und andere 1D-Blätter, fremde Objekte, Mitglieder auf Ebenen,
LockGroup oder anderer aktiver Schutz, Formeln, die den Pin eines Mitglieds lesen
(beim Aufheben der Gruppierung auch dessen Drehung und Spiegelungen), dynamische oder seitenreferenzierende Mitgliedsformeln,
Verweise auf die entfernte Gruppe sowie Gruppen mit eigener Geometrie oder
eigenem Text. Mitglieder werden mit einfachen Werten statt mit den Gruppenskalierungsformeln von Visio geschrieben,
daher bleibt das Skalieren oder Spiegeln einer Gruppe hier nicht unterstützt
(Aktualisierung 2026-10-30: verankertes Skalieren und Drehen flacher Gruppen funktionieren jetzt, `edit-group-resize.ts`
und `edit-group-rotation.ts`; Spiegelungen und verschachtelte Gruppen bleiben nicht unterstützt),
und das native Visio-Verhalten beim Skalieren dieser Gruppen ist nicht verifiziert; Zu Gruppe hinzufügen, Aus Gruppe entfernen,
das Containerverhalten und die native Akzeptanz beim Speichern/Wiederöffnen
bleiben offen. Nachweis: Core `edit-group.test.ts` und `ui/shape-group.test.ts`,
geteilte UI `viewer-grouping.test.ts`.

Zu den verbleibenden Funktionen gehören native Zwischenablage-Interoperabilität, breitere
Zulassung bei der Anordnung, Überschreibungen und Ersetzen von Mastern, Verbinder-Routing/-Klebung,
Textbearbeitung nach Zeichenbereichen, Designschriftarten und -effekte, Abschrägungs- und 3D-Effekte, Daten-Registerkarte-Befehle, Visio-Regelsätze und Prüfung sowie
die übrigen unten als fehlend markierten Funktionen.

Der Umfang der Stapelreihenfolge folgt den von Microsoft dokumentierten
[DisplayLevel-Bereichen](https://learn.microsoft.com/en-us/office/client-developer/visio/displaylevel-cell-shape-layout-section)
und lehnt dynamische Container-Abfragen ab, deren Ergebnisse von der
[Container-Z-Reihenfolge](https://learn.microsoft.com/en-us/office/client-developer/visio/containersheetref-function) abhängen.

## Abschrägung, 3D-Drehung, Verzierung und Design-Pfeilspitzen, 2026-10-30 {#bevel-3-d-rotation-embellishment-and-theme-arrowheads-2026-10-30}

Effekte > Abschrägung und Effekte > 3D-Drehung sind aktiviert und schreiben die Zellen von Visio. Der Nachweis stammt von
Visio 16 über COM (Zellnamen, Bereiche) und dessen Rasterexport (was Visio zeichnet); der eigene SVG-Export
von Visio ignoriert beide Effekte.

- Die Abschrägung schreibt `BevelTopType` (1-12), `BevelTopWidth` und `BevelTopHeight` (6 pt, als Punkte mit der
  Einheit `PT`). Die Nummerierung entspricht der Reihenfolge der Katalogansicht, gelesen aus Renderings der Typen 1-12: 1 Kreis,
  2 Entspannt, nach innen, 3 Kreuz, 4 Cool Slant, 5 Winkel, 6 Weich abgerundet, 7 Konvex, 8 Schräge, 9 Divot,
  10 Riblet, 11 Harte Kante, 12 Art déco (nach Augenschein aus den Renderings bestimmt; 1, 2 und 5 sind
  sicher, die übrigen folgen der Reihenfolge der Katalogansicht). Der Renderer nähert sie mit einer SVG-
  Overlay-Schicht aus diffuser Beleuchtung an (`render-bevel.ts`): Licht von links oben, für die beiden nach innen gerichteten
  Typen invertiert, ein schmaleres Profil für die harten Typen. Er bildet weder die Profile, Materialien,
  Konturen noch die Extrusion nach, die Visio zeichnet, wenn eine Abschrägung mit einer Drehung kombiniert wird, und die Stärke
  ändert sich geringfügig mit dem Zoom. Eine untere Abschrägung oder eine Kontur wird gelesen und gemeldet, nicht gezeichnet. Eine
  `Themed`-Abschrägungszelle wird nicht aus dem Design gelesen: Die installierten Visio-16-Designs (Office-Design,
  Facette, Organic und weitere) enthalten `a:sp3d` nur mit Extrusions- und Konturfarben, kein
  `a:bevelT`.
- Die 3D-Drehung schreibt `RotationXAngle`, `RotationYAngle`, `RotationZAngle` und `Perspective`
  (Bogenmaß mit der Einheit `DEG`). Die neun Voreinstellungen verwenden eigene Winkel, benannt nach dem Office-
  Katalog; die exakten Voreinstellungswinkel von Visio sind nicht verifiziert. Die Zeichnung ist eine Parallelprojektion um
  die Formmitte (`visioRotation3dMatrix`), geprüft am Rasterexport von Visio: X staucht
  die Breite, Y die Höhe, X mit Y schert, sodass die rechte Seite fällt, Z dreht gegen den Uhrzeigersinn, und
  `RotationType` 0 bis 2 zeichnen gleich. Perspektivische Verkürzung und Extrusion werden nicht gezeichnet (eine
  Perspektiv-Voreinstellung wird parallel gezeichnet, und der PDF-Export weist darauf hin); `KeepTextFlat` hält den Text
  aus der Transformation heraus, und sein Schatten folgt der Regel in `flat-text-shadow-native.md`.
  Untergeordnete Formen einer Gruppe werden nicht mit ihr gedreht.
- Der PDF-Export überspringt das Abschrägungs-Overlay und meldet dies; die Drehmatrix wird exportiert. Der SVG-Export
  enthält beide Näherungen.
- Verzierung: `EmbellishmentIndex` ist eine Seitenzelle, die in Visio 16 keine aufgelöste Formzelle ändert
  (auf 0-4 bei einer Form mit Design gesetzt, danach Füllung, Linie, Schatten, Abschrägung und Glühen gelesen). Im Designteil
  ist die Zahl ein Attribut `embellishment` jedes `vt:variationStyleScheme` (Werte 1, 2 und 3 bei
  den vier Varianten des Office-Designs), daher passen Niedrig, Mittel und Hoch als 1, 2 und 3 zur
  Datei. Aus der Zelle lässt sich keine dekorative Geometrie zeichnen; was die Varianten ändern (Füllungs-,
  Linien- und Effektformatvorlagen-Indizes), ist bereits aufgelöst. Was Visio mit `VariationStyleIndex` tut,
  wenn sein Verzierungskatalog verwendet wird, ließ sich nicht kopflos ansteuern.
- Design-Pfeilspitzen: Die installierten Visio-16-Designs enthalten weder `a:headEnd` noch `a:tailEnd` im
  Verbinderschema, und die Pfeilzellen eines Verbinders mit Design sind literale Zahlen. Ein `Themed`-
  `BeginArrow` oder `EndArrow` übernimmt Code und Größe aus `vt:lineEx` des Designs, nur bei gerouteten
  Verbindern und nur bei `QuickStyleType` 3; Visio ignoriert `a:headEnd` und `a:tailEnd` (gemessen am
  2026-12-27, `src/core/visio/__fixtures__/theme-paint-native.md`).

## Perspektive, Extrusion, Kontur und Abschrägungen mit Design, 2026-10-31 {#perspective-extrusion-contour-and-themed-bevels-2026-10-31}

Der Nachweis stammt von Visio 16 über COM (Zellnamen, Wertsemantik) und dessen Rasterexport. Das Rendering
ist weiterhin nicht pixelidentisch zu Visio: Die folgenden Zahlen sind Anpassungen an eine Handvoll Renderings.

- Zellen: `BevelDepthSize` (Länge, PT) und `BevelDepthColor` (Extrusion), `BevelContourSize` und
  `BevelContourColor`, zusätzlich zu den Zellen des vorigen Eintrags. `BevelBottomType/Width/Height` gibt es
  ebenfalls. `RotationType` 0, 1 und 2 rendern gleich. Visio zeichnet Tiefe und Kontur nur, wenn
  `BevelTopType` 1-12 ist (eine Tiefe bei einer Form ohne obere Abschrägung oder eine Kontur allein änderte nichts
  im Export), auch bei einer Abschrägung der Größe null, daher behält der Reader eine Abschrägung der Größe null als
  Marker für "massiv". Eine untere Abschrägung allein oder zusammen mit der oberen änderte bei einer frontal betrachteten Form nichts.
- Perspektive: `Perspective` ist ein Sichtfeld, auf 120 Grad begrenzt. Gemessen an Formen von 3x2 Zoll, 6x2 Zoll,
  1,5x1 Zoll und 3x6 Zoll bei 30, 60 und 100 Grad folgen die Skalierungen der nahen und fernen Kante
  `f / (f - z)` mit `f = 6.36 in / tan(fov / 2)`, unabhängig von der Formgröße, bei fester
  Formmitte. RotationXAngle ist eine Drehung um die vertikale Achse (positiv bringt die rechte Seite
  näher) und RotationYAngle um die horizontale Achse (positiv bringt die Oberseite näher), danach
  RotationZAngle in der Seitenebene. Das ist eine starre Drehung, daher ist die alte Parallelmatrix ihr
  Fall `f -> infinity` (per Unit-Test geprüft). Eine Form mit Perspektive oder Extrusion wird aus ihrem
  projizierten, abgeflachten Umriss gezeichnet (`solid-3d.ts`, `render-solid.ts`), daher besteht der Umriss aus Polylinien.
- Alle gefüllten Abschnitte sind eine Even-odd-Fläche (`hole-effects-native.md`): Ein Loch hat Wände in
  seinem Inneren, und Wände wechseln die Seite, wo sich Umrisse kreuzen (`extrusion-walls.ts`, bis zu
  1.000 Kanten und 4.000 Stücke zwischen Kreuzungen je Form und 250 Millionen verglichene Kantenpaare je
  Seite; darüber hinaus zählt jeder Umriss als massiv, mit einem Hinweis). Massive Körper dürfen 50.000
  Pfade je Seite belegen, neben ihren 60.000 anderen Knoten.
- Extrusion: läuft vom Betrachter weg; der hintere Umriss ist dieselbe Form bei `z = -depth`, und die
  sichtbaren Seitenflächen werden per Back-Face-Culling aussortiert und von hinten nach vorne gemalt. Die Versätze stimmen bei den
  gemessenen Winkeln mit Visio überein (Tiefe 30 pt, 35 Grad: 0,4 Zoll * sin 35 im Bild). Die Seitenhelligkeit ist eine Anpassung an vier
  Renderings (rechts dunkel, oben leicht dunkel, unten hell), nicht die Beleuchtung von Visio; Visio schattiert die
  Flächen mit einem Farbverlauf und beachtet `BevelLightingType`/`BevelMaterialType`, die nicht gelesen werden.
- Kontur: wird als extrudierte Silhouette gezeichnet, mit der doppelten Konturgröße gestrichelt, unter den Flächen.
- Abschrägungen mit Design: Ein `Themed`-Wert bei `BevelTopType`, `BevelTopWidth`, `BevelTopHeight`, `BevelContourSize`
  oder `BevelContourColor` wird aus dem `a:sp3d` der ausgewählten Effektformatvorlage gelesen (Voreinstellungsnamen von `bevelT`
  werden nach der Reihenfolge der Katalogansicht den Typen 1-12 zugeordnet, `contourW`, `contourClr` mit `phClr` als Formfüllung). Die
  mit Visio 16 ausgelieferten Designs (Facette geprüft) haben `a:sp3d` nur mit `extrusionClr` und
  `contourClr`, daher wird für sie nichts gezeichnet; ein Design mit `bevelT` ist an einem erzeugten
  Design per Unit-Test geprüft, ohne Nachweis an einer echten Datei.
- UI: Der Katalog 3D-Drehung erhält Perspektive Oben, Unten, Heroisch links und Heroisch rechts mit
  eigenen Winkeln (nicht am Katalog von Visio verifiziert); der Abschnitt Effekte des Bereichs Form formatieren hat
  Felder für 3D-Tiefe und Konturgröße (Farben lassen sich über die Änderung setzen, haben aber noch kein
  Steuerelement im Bereich).
- Der PDF-Export zeichnet den projizierten Umriss, die Extrusion und die Kontur als gewöhnliche Pfade und meldet, dass
  Text und Bilder eine Parallelprojektion verwenden; das Abschrägungs-Beleuchtungs-Overlay wird weiterhin übersprungen und
  gemeldet.
- Weiterhin offen: Abschrägungsprofile und Beleuchtung, Materialien, Farbverläufe der Seitenflächen, die
  Wirkung einer unteren Abschrägung (von vorne nicht sichtbar), das Mitdrehen untergeordneter Formen mit einer Gruppe, Perspektive für Text
  und Bilder.

## Abschrägungsprofile, Beleuchtung, der Office-Drehungskatalog und projizierte Inhalte, 2026-10-31 {#bevel-profiles-lighting-the-office-rotation-gallery-and-projected-content-2026-10-31}

Der Nachweis stammt von Visio 16 über COM (Zellen, Rasterexport) und PowerPoint über COM (die Office-
Voreinstellungskameras). Das Rendering ist weiterhin nicht pixelidentisch zu Visio.

- Katalog 3D-Drehung: Der Katalog von Visio ist über COM nicht erreichbar, daher folgt er dem Office-
  Katalog. Das Objekt `ThreeD` von PowerPoint liefert jeden ECMA-376-`presetCameraType` als X, Y, Z und ein
  Sichtfeld (45 Grad bei den perspektivischen Kameras, 80 bei den extremen heroischen, keines bei
  den parallelen). Das Rendern desselben Dreiecks in beiden Produkten mit denselben Zahlen zeigte,
  dass `RotationXAngle` und `RotationZAngle` von Visio die Negative von `RotationX` und
  `RotationZ` von PowerPoint sind und `RotationYAngle` gleich ist, daher werden die Voreinstellungen als
  (-X, Y, -Z) mit `Perspective` als Sichtfeld gespeichert (`rotation-presets.ts`). Die Liste lautet jetzt
  Keine Drehung, Isometrisch links unten, rechts oben, oben oben und unten unten, Achsenversetzt 1 und 2 (links,
  rechts, oben) sowie die Perspektiv-Gruppe (Oben, Unten, Links, Rechts, Entspannt, Mäßig entspannt,
  Kontrastierend links und rechts, Heroisch links und rechts, Heroisch extrem links und rechts). Die früheren
  erfundenen Winkel (Achsenversetzt links und rechts, Perspektiven mit 60 und 90 Grad) entfallen. Die schrägen
  Kameras lesen 0, 0, 0 und haben keine Form mit Drehungszellen, daher werden sie nicht angeboten. Nicht verifiziert: die
  Werte, die Visio schreibt, wenn sein eigener Katalog angeklickt wird, und die genaue Reihenfolge des Katalogs.
- Abschrägungsbeleuchtung: `BevelLightingType` nimmt in Visio 16 Werte von 0 bis 16 an; 0, 1 und 16 rendern gleich, und
  2 bis 15 sind die übrigen Katalogbeleuchtungen. Für jede wurden die Fläche und die vier Facetten einer Winkel-Abschrägung
  gegen die unbeleuchtete Füllung gemessen, und `bevelLight` passt ein gerichtetes Licht und einen
  Umgebungsterm daran an (`bevel-shading.ts`). Die Lichtfarben (warm, kalt) werden ignoriert;
  Einträge, die in Visio auf Weiß abgeschnitten werden, werden begrenzt. `BevelMaterialType` 7 ist flach (keine Schattierung),
  9 bis 11 heben die Fläche Richtung Weiß an und mildern die Schattierung, 8 rendert Weiß (gemeldet, als
  Standard gezeichnet), die übrigen liegen nahe am Standard. `BevelLightingAngle` änderte den Export nicht.
  (Aktualisierung 2026-12-27: Bei einem Beleuchtungstyp von 1 bis 15 tut er das, siehe den nächsten Abschnitt.)
- Abschrägungsprofile: Jeder der 12 Typen hat ein Höhenprofil h(t), nach Augenschein aus Exporten einer
  0,3-Zoll-Abschrägung geformt (konvexe, konkave, gestufte, gerillte Charakteristika). Der SVG-Filter verwischt das Alpha der Form,
  bildet es über eine Tabelle, die die S-Kurve der Unschärfe rückgängig macht, auf die Profilhöhe ab
  (`bevelHeightTable`) und beleuchtet diese mit `feDiffuseLighting`; gezeichnet wird nur die Abweichung von der
  Fläche. Das ersetzt das feste verwischte Overlay. Ecken werden gerundet, nicht auf Gehrung geschnitten, und die
  Stärke hängt weiterhin etwas vom Zoom ab (SVG-Beleuchtung arbeitet mit Geräte-Pixeln, nominell werden 96 pro
  Zoll angenommen).
- Text und Bilder bei Perspektive: eine affine Matrix, per Methode der kleinsten Quadrate an die Projektion
  des Formrahmens angepasst und in der Mitte verankert (`projectionMatrix`). Sie folgt der Verkürzung und
  Scherung, aber nicht dem Zusammenlaufen, daher kann Inhalt in den Ecken geringfügig neben dem projizierten Umriss liegen. Eine
  parallele Drehung bleibt exakt. Der PDF-Bericht nennt dies.
- Gruppen: Die untergeordneten Formen einer Gruppe mit 3D-Drehung werden in dieselbe angepasste Matrix gehüllt, sodass sie sich
  mit ihr drehen (exakt bei paralleler Drehung, eine Näherung bei Perspektive). Die eigene Drehung eines untergeordneten Elements
  wird darin zusammengesetzt. Verschachtelte Gruppen werden durch Verschachtelung zusammengesetzt. (Aktualisierung
  2026-12-27: Visio ignoriert die eigene Drehung des untergeordneten Elements, siehe den nächsten Abschnitt.)
- Der PDF-Export überspringt weiterhin die Abschrägungsschattierung (der Bericht nennt jetzt Profile und Beleuchtung) und exportiert die
  angepassten Matrizen und projizierten Umrisse.
- Weiterhin offen: die eigenen Katalogwerte von Visio, schräge Voreinstellungen, exakte Abschrägungsprofile und Gehrungsecken,
  Lichtfarben, Material 8, punktweise Projektion von Text, Bildern und untergeordneten Gruppenformen,
  zoomunabhängige Stärke.

## Abschrägungsflächen, gedrehte Gruppen und Tiefenreihenfolge, geprüft gegen Visio 16, 2026-12-27 {#bevel-faces-turned-groups-and-depth-order-checked-against-visio-16-2026-12-27}

Gemessen an Visio-16-PNG-Exporten erzeugter Zeichnungen
(`__fixtures__/bevel-scene-native.*`, aufgezeichnet mit `scripts/office/visio/record-visio-bevel-scene.ps1`,
sowie weitere, nicht eingecheckte Seiten mit jedem Typ, Licht, Material und jeder Größe). Wo dieser
Abschnitt und die darüber abweichen, gilt dieser.

- **Schwarze Flächen.** In Chromium hatten die meisten abgeschrägten Formen eine fast schwarze Fläche oder
  bei den Lichtern 5 bis 8, 11, 14 und 15 eine weiße. Chromium nimmt als Höhe eines SVG-Lichts durch die
  Transformation des Elements den Mittelwert der x- und y-Skalierung, der unter der y-Spiegelung der Seite
  0 ist, daher bekam die Fläche bei keinem Zoom, keiner Größe und keinem Typ Licht; resvg und librsvg
  zeichneten dieselbe Datei korrekt. Außerdem multipliziert es `surfaceScale` mit der Benutzereinheit, was
  in Zoll gemessene Neigungen 96-mal zu steil machte: der schwarze Ring innerhalb der Kante, den Visio nicht
  zeichnet. Der Filter läuft jetzt in ungespiegelten Seitenpixeln (`bevel-lighting.ts`) und hängt daher
  nicht mehr vom Zoom ab. Unter dem Standardlicht liegen die Flächen für jeden Typ in Chromium (1, 2 und
  3 Gerätepixel), resvg und librsvg innerhalb von 7 von 255 gegenüber Visio. Firefox und Safari wurden nicht
  getestet.
- **Lichtrichtung.** Das Licht dreht und spiegelt sich mit der Form und ihren Gruppen. `BevelLightingAngle`
  dreht es im Uhrzeigersinn, wenn `BevelLightingType` 1 bis 15 ist, und bewirkt ohne einen solchen nichts.
  Lichter, die die Fläche abdunkeln, tun das jetzt.
- **Profile.** Die 12 Höhenprofile werden aus der Helligkeit einer 0.5-in-Abschrägung integriert. Cross,
  Convex, Slope, Soft Round, Hard Edge, Riblet, Divot und Art Deco hatten zuvor die falsche Form. Eine
  Abschrägung, die breiter als die halbe Form ist, wird wie in Visio in der Mitte abgeschnitten. Der
  PDF-Export von 3D-Bildern in Word verwendet dieselben Profile; sie wurden nur in Visio gemessen.
- **Gedrehte Gruppen sind eine Szene.** Jedes Mitglied wird Punkt für Punkt um die Mitte der Gruppe mit der
  Kamera der Gruppe projiziert. Die eigene Drehung eines Mitglieds und die einer inneren Gruppe wird
  ignoriert, sodass Flächen nicht mehr zweimal gedreht werden. `Perspective` allein macht eine Gruppe zu
  einer Szene. `KeepTextFlat` zählt nur für den eigenen Text der Gruppe (`scene-3d.ts`).
- **Tiefe.** Mitglieder mit oberer Abschrägung behalten ihre Extrusion in der Szene; die Tiefe einer Gruppe
  wird nicht weitergegeben. `DistanceFromGround` hebt eine Form vor der Drehung zum Betrachter hin an und
  addiert sich über Gruppen. Ist unter den Mitgliedern ein Körper, verdeckt der nähere den weiter entfernten,
  unabhängig von der Zeichenreihenfolge; flache Mitglieder behalten ihre Reihenfolge, und ein Körper, der auf
  einem flachen steht, bleibt darauf. Über 90 Grad hinaus gedreht, wird die Rückseite eines Körpers mit einer
  dunkleren Füllung geschlossen. Durch die Perspektive verdeckte Seitenflächen werden weggelassen, und ihre
  Helligkeit folgt einer Anpassung an 16 Drehungen.
- Der PDF-Export folgt Projektion, Tiefe und Reihenfolge. Er lässt das Licht der Abschrägung weiterhin weg
  und sagt das. Material 7 zeichnet keine Abschrägung, während Visio ihre Kante noch leicht schattiert.
- Weiterhin offen: der Glanz, den Visio auf gekrümmten Kanten und auf lichtzugewandten Flächen ergänzt,
  Lichtfarben, Gehrungsecken, Material 8, Seitenflächen unter anderen Lichtern als dem Standard, ein Verlauf
  entlang gekrümmter Seiten, Körper, die einander durchdringen oder eine Fläche teilen (Mitglieder werden als
  Ganzes geordnet, nicht Fläche für Fläche), der Umriss der Rückseite sowie Text und Bilder, die mit der
  Perspektive zusammenlaufen. Dafür braucht es einen echten 3D-Renderer oder eine Beleuchtung pro Pixel.

## Funktionsinventar {#capability-inventory}

Volle Parität mit Microsoft Visio ist ein Ziel, keine aktuelle Behauptung. Stand: erstmals am 2026-10-09 geschrieben und bis 2026-10-28 aktualisiert (Schablonen und Legenden 2026-10-15, Bearbeiten und Verlauf 2026-10-28; Zusammenarbeit und Kommentare am 2026-10-22 erneut geprüft). Nicht genannte Zeilen wurden nach dem 2026-10-09 nicht erneut geprüft.

Die Farbverlaufstreue bleibt offen: Native PNG-Aufnahmen zeigen, dass Zweistopp-Farben
und pfadfolgende Konturen vom nativen SVG-Export abweichen. Die unten aufgeführten exakten Vergleiche mit nativem SVG
begründen keine native Rasterparität. Siehe verification.md
für die 68-Fall- und die erweiterte 84-Fall-Rasteraufnahme sowie die
Diagnose zu nicht verifizierten Farbverlaufsrastern.

Die Anzeige linearer Farbverläufe umfasst auch native Linienformen der Höhe null. Entlang der Linie,
senkrecht und gedreht schräg erfüllen Aufnahmen die bestehenden Innenraumgrenzen
auf allen sechs Routen für Live- und portables SVG. Speichern/Core-Neuparsen erhält ihre
Füllung bei direkter Verschiebung gerader Linien und beim Verschieben eines unabhängigen 2D-Steuerelements.
Native horizontale, diagonale, vertikale und umgekehrte gerade Linien
werden jetzt über den gemeinsamen Bearbeitungs- und Abhängigkeitspfad verschoben, wobei die Formeln für Mittelpunkt und
Länge erhalten bleiben. Alle sechs Routen decken Steuerelemente, Rückgängig/Wiederholen, Download und erneutes Laden ab.
Nicht referenzierte lokale Linien werden ebenfalls über das gemeinsame LockDelete und die Referenzprüfungen gelöscht, mit nativem Löschen von vier Linien
und Verlauf/Download/Neuladen-Vergleichen über alle sechs Bindings. Die Verschiebeprüfungen umfassen lokale und geerbte Endpunktsperren.
Die Größenänderung über die Breitenzelle lässt jetzt eine positive Breite mit Höhe null bei belegten lokalen
geraden Linien zu. Native Zuweisungen erhalten die Endpunktzellen und die Formeln für Mittelpunkt/Winkel,
während Breite ersetzt und Geometrie/lokale Pins neu berechnet werden. Vier
native Ausrichtungen und Vergleiche von Steuerelementen/Verlauf/Download/Neuladen über alle sechs Bindings
verifizieren Caches und Posen. Die Innenräume von Farbverläufen nach der Größenänderung erfüllen die bestehenden nativen PNG-
Grenzen auf allen sechs Live-/Exportrouten. Eine Linienhöhe ungleich null,
breitere 1D-Größenänderungs-/Verschiebeformeln, Routing/Klebung, Pfeilfüllung,
punktgroße Striche und die native Akzeptanz beim Wiederöffnen in Office bleiben offen.

Die gemeinsame API `move-line-endpoint` bearbeitet jetzt Anfangs- oder Endkoordinaten bei belegten
lokalen, nicht verbundenen geraden Linien mit nativen abgeleiteten Transformationsformeln. Acht native
Fälle und zwölf Worker/Verlauf/Download/Neuladen-Szenarien über alle Frameworks verifizieren
Caches und Posen. Zeiger-Endpunktgriffe übernehmen jetzt denselben Befehl einmal beim
Loslassen, mit Vorschau, Abbruch und Vergleichen von nativer Pose/Verlauf/Speichern/Neuladen über alle sechs Bindings.
Statische Überschreibungen der Breite, gespiegelte oder zusammenfallende Endpunkte, breitere
Formeln und das Routing verbundener Verbinder bleiben offen. Natives Visio-Einrasten und die
Tastaturbedienung der Endpunkte bleiben unverifiziert. Native Verhältnisse von Zeichnung zu Seite
von 0,5, 2 und 3 haben 72 unterschiedliche API-/Zeiger-Workflows über sechs Frameworks,
einschließlich beider Endpunkte, Rückgängig/Wiederholen, Download und Neuladen. Unabhängige native SVG-
Messungen verifizieren physische Papierformate und gespeicherte Endpunkte, und die Metadaten des Seitenmaßstabs
bleiben byteweise erhalten. Andere Maßstäbe und Einheitenkonventionen bleiben
unverifiziert. Native Endpunktzuweisungen verifizieren außerdem die schräge lineare Strichfüllung
nach API-Bearbeitung, Rückgängig/Wiederholen und Speichern/Neuladen: acht deckende und
transparente Fälle mit zwei/drei Stopps über sechs Frameworks, Live- und portables SVG. Die Innenraumfehler
erfüllen die bestehenden Grenzen (maximal vier, Mittelwert unter 0,885); exakte Pixel und die native
Akzeptanz beim Wiederöffnen in Office bleiben offen. Dieselben acht Füllungsfälle
bestehen auch die tatsächliche Zeigerbearbeitung und das gespeicherte Neuladen über alle sechs Frameworks innerhalb
der unveränderten Füllungsgrenzen und des bestehenden Zeigergeometrievertrags mit vier Nachkommastellen.
Andere Farbverlaufsrichtungen/-winkel und exakte Zeiger-Füllungspixel bleiben offen.

Der gemeinsame Befehl `create-line` erzeugt nicht verbundene gerade Linien mit nativen
von den Endpunkten abgeleiteten Transformationen, lokaler Geometrie und DocumentSettings-Formatvorlagenstandards.
Das Zeichnen von Linien verwendet den bestehenden Lebenszyklus der Rechteckgeste, die gemeinsame Vergabe von Form-IDs
und die Umrechnung in die physische Seite; das Menü und Strg+6 wählen es aus. Vier
native Ausrichtungen stimmen mit Core-Formeln, Geometrie, Formatvorlagen und zwischengespeicherten Posen überein.
Alle sechs Framework-Routen verifizieren das tatsächliche Erzeugen per Ziehen, Rückgängig/Wiederholen, Abbrechen,
öffentliches Speichern und Neuladen, mit unabhängigen nativen SVG-Endpunktmessungen.
Native Verhältnisse von Zeichnung zu Seite von 0,5, 1, 2 und 3 haben jetzt Vergleiche beim Erzeugen
über alle sechs Routen, einschließlich Linien, die über den Papierrand hinausreichen. Liniengesten
behalten diese Endpunkte bei, statt sie auf die Papierabmessungen zu begrenzen.
Natives Maus-Einrasten, die Gestensemantik außerhalb der Seite und deren Sichtbarkeit,
Klebung an angrenzende Linien, andere Erzeugungsstile, andere Maßstäbe/Einheitenkonventionen,
exakte Füllungspixel und die native Akzeptanz beim Wiederöffnen in Office bleiben unverifiziert.

Freihand (Strg+5), Bleistift (Strg+4) und Bogen (Strg+7) zeichnen über einen gemeinsamen
Befehl `create-path`. Der Core (`path-fit.ts`, `ui/draw-path-plan.ts`) passt den
Zeigerstrich an: Freihand vereinfacht die Abtastpunkte mit Ramer-Douglas-Peucker und
passt glatte kubische Segmente an sie an; Bleistift teilt den Strich an scharfen
Ecken in gerade Linien und Kreisbögen; Bogen zeichnet ein Viertel der
achsparallelen Ellipse, die vom Ziehen aufgespannt wird. Ein Freihand- oder Bleistiftstrich, der
innerhalb von 1/8 Zoll seines Anfangs endet, schließt sich zu einer gefüllten Form; offene Pfade sind
ungefüllt. Ein Strich, der in ein gerades Segment passt, wird zu einer gewöhnlichen Linie.
Die Form ist eine lokale 2D-Form, deren einziger Geometry-Abschnitt nur relative
Zeilen verwendet (RelMoveTo, RelLineTo, RelCubBezTo, RelEllipticalArcTo; die Achsenverhältnisse von Bögen sind
die Formel `Width/Height*k`), sodass sie sich verschieben, drehen, löschen, rückgängig machen und
skalieren lässt; die Zulassung zur Größenänderung akzeptiert diese Zeilen nur mit diesem Verhältnisnachweis und
einer Bogendrehung von null. Nicht unterstützt oder nicht verifiziert: Visio schreibt NURBSTo oder
SplineStart/SplineKnot für Freihandkurven und ArcTo für Bleistiftbögen, was
nicht nachgebildet wird; Bleistift verkettet Segmente innerhalb eines Ziehens, nicht über
getrennte Ziehvorgänge hinweg, und hat keinen Modus zur Bearbeitung von Eckpunkten; Freihand hat keine Einstellung
für Präzision; natives Maus-Einrasten wird nicht abgeleitet, und diese Formen wurden noch nicht
in Visio wieder geöffnet.

Das Verbinder-Werkzeug (Home > Werkzeuge > Verbinder, Strg+3) zeichnet einen geraden
Verbinder mit `create-line` plus `connect: { begin?, end? }`. Ein Ende, das auf einer sichtbaren, lokalen
2D-Form der obersten Ebene losgelassen wird, wird mit nativer dynamischer
(Form-zu-Form-)Klebung daran verbunden: `_WALKGLUE(BegTrigger,EndTrigger,WalkPreference)` in den
Zellen des verbundenen Endpunkts, `_XFTRIGGER(Sheet.N!EventXFMod)`-Trigger, `ObjType` 2, ein
Endpfeil (Code 4) und `Connect`-Zeilen (`FromCell` BeginX/EndX, `FromPart` 9/12,
`ToCell` PinX, `ToPart` 3). Ein Ende, das auf leerer Zeichenfläche losgelassen wird, bleibt unverbunden. Die
Form unter dem Zeiger wird als Klebeziel hervorgehoben, solange das Werkzeug
aktiv ist. Verbundene Enden sitzen an den Seitenmitten der Ausrichtungsrahmen, die einander
am nächsten liegen (zusammenfallende Paare sich berührender Formen werden übersprungen); Verschieben,
Skalieren (einschließlich verankertem Skalieren), Drehen oder Spiegeln einer verbundenen Form führt die Endpunkte, den Mittelpunkt, die Länge und den Winkel des Verbinders
nach und berechnet sie in derselben Transaktion neu. Das Ziehen eines Verbinders oder eines seiner Endpunkte löst die
betroffenen Enden, das Löschen einer verbundenen Form entfernt deren `Connect`-Zeilen und lässt das
Ende des Verbinders an seiner Stelle, und das Löschen eines Verbinders entfernt dessen Zeilen. Rückgängig
und Wiederholen verwenden den gewöhnlichen Bearbeitungsverlauf. Seiten mit Klebung behalten Formatierungs-, Text- und
Stapelreihenfolge-Änderungen.

Verbindungspunkte und Routen. Home > Werkzeuge > Verbindungspunkt (Strg+Umschalt+1)
fügt eine `Connection`-Zeile dort hinzu, wo auf eine lokale 2D-Form der obersten Ebene geklickt wird, mit
den Formeln `Width*x` und `Height*y`, damit der Punkt der Größenänderung folgt
(`add-connection-point`); ein Klick auf einen Punkt wählt ihn aus, und Entf entfernt ihn
(`delete-connection-point`), löst daran verbundene Enden an Ort und Stelle und nummeriert
spätere Zeilen zusammen mit der Klebung, die sie benennt, neu. Ansicht > Visuelle Hilfen >
Verbindungspunkte zeigt die Punkte jeder Form (einschließlich geerbter Master-Zeilen,
blasser gezeichnet) als blaue x-Markierungen. Ein Verbinderende, das innerhalb von 8 Pixeln eines
Punkts losgelassen wird, wird mit Punkt-zu-Punkt-Klebung daran verbunden: `PAR(PNT(Sheet.N!Connections.Xk,
Sheet.N!Connections.Yk))` in beiden Endzellen und eine `Connect`-Zeile mit `ToCell`
`Connections.Xk` und `ToPart` 100 plus dem Zeilenindex (k zählt Zeilen ab 1).
Das Ablegen des Endpunkts eines Verbinders auf einer Form oder einem Punkt verbindet ihn neu
(`glue-connector`). Neue Verbinder sind standardmäßig rechtwinklig: die dynamische
Verbinderzellform von Visio (Angle 0, `Width` `EndX-BeginX`, `Height`
`EndY-BeginY`, `ShapeRouteStyle` 1, `ConLineRouteExt` 1) mit einer orthogonalen
Polylinie aus einem kleinen Kandidaten-Router, die jedes verbundene Ende entlang seiner
Seite verlässt und das Kreuzen der beiden verbundenen Formen vermeidet; die Route wird neu berechnet, wenn eine
verbundene Form verschoben oder skaliert wird, und die Verschiebungsvorschau zeigt sie live. Entwurf >
Verbinder schaltet die ausgewählten Verbinder (und neue) zwischen
Rechtwinklig, Gerade (`ShapeRouteStyle` 16, die gerade Zellform) und Gekrümmt
(`ConLineRouteExt` 2, ein kubischer `NURBSTo`) um; Einfügen > Verbinder wählt den Stil
und aktiviert das Verbinder-Werkzeug. Alle diese Änderungen sind gewöhnliche rückgängig machbare Bearbeitungen.

Einschränkungen: Der Router ist nicht der von Visio (er meidet nur platzierbare Formen, siehe den Abschnitt dazu weiter oben;
kein Abstand zwischen parallelen Verbindern, kein Neu-Layout); rechtwinklige und gekrümmte
Verbinder lassen sich nicht skalieren, drehen oder spiegeln (sie ändern sich über ihre Enden
und die Route); Verbindungspunkte werden nur zu lokalen 2D-Formen der obersten Ebene hinzugefügt und nur dort verklebt,
daher können Master-Instanzen (deren Punkte vom Master stammen)
weder verklebt noch bearbeitet werden, und geerbte Punkte können nur angezeigt werden; Punkte
werden nie zu 1D-Formen oder Gruppen hinzugefügt; andere Formeln als Klebung, die die
`Connections`-Zellen einer Form lesen, blockieren das Löschen ihrer Punkte; die Werte von `ShapeRouteStyle` und
`ConLineRouteExt` folgen den dokumentierten Konstanten von Visio, aber das eigene
Wiederöffnen dieser Verbinder, der Punktklebung und der Benennung `Connections.Xk` durch Visio ist
nicht verifiziert; Klebung in von Visio gespeicherten Dateien wird für Geometrieänderungen weiterhin abgelehnt,
weil deren Verbinder Master-Instanzen sind; das Ziehen eines Verbinders
zusammen mit seinen verbundenen Formen unter Beibehaltung der Klebung wird nicht unterstützt. Ansicht > AutoConnect
wird in einem eigenen Abschnitt am Anfang beschrieben.

Das Erzeugen von Rechtecken teilt jetzt die DocumentSettings-Formatvorlagenverweise des Linienbefehls
und die Zulassung geerbter Formatvorlagen. Native Standard- und eigene Standard-IDs für
Linie/Füllung/Text verifizieren die wirksame Rechteckgeometrie, Farbe, Linienstärke
und Posen. Alle sechs Browser-Routen vergleichen Füllungs-/Strichfarben und Deckkraft nicht ausgewählter Formen
mit nativem SVG und verifizieren dann Rückgängig/Wiederholen und gespeichertes Neuladen.
Formabhängige geerbte Formatvorlagenformeln werden weiterhin abgelehnt. Andere Standardformatvorlagen,
Textfüllung, exakte Pixel und die native Akzeptanz beim Wiederöffnen in Office bleiben unverifiziert.

Der gemeinsame Befehl `create-ellipse` verwendet jetzt die Rahmentransformation des Rechtecks
und die Konstruktion der Formatvorlage aus den Zeichnungsstandards. Das Ellipse-Menü und Strg+9 verwenden
denselben Gesten-Lebenszyklus, dieselbe Seitenumrechnung und dieselbe ID-Vergabe. Native DrawOval-
Steuerformeln bleiben erhalten, und kanonische achsparallele lokale Ellipsen
lassen sich über den bestehenden Abhängigkeits-Neuberechner skalieren. Standard- und eigene
Formatvorlagenverweise verifizieren Erzeugen/Verschieben/Skalieren im Core sowie Zeiger-Erzeugen über alle sechs Bindings,
Geometrie-Steuerelemente, Rückgängig/Wiederholen und öffentliches Speichern/Neuladen. Native SVG-Ausdehnungs- und
Farbvergleiche decken einfache unskalierte Ellipsen ab. Native Verhältnisse von Zeichnung zu Seite von
0,5, 2 und 3 decken außerdem das Zeiger-Erzeugen von Rechtecken/Ellipsen sowie das Skalieren/Verschieben von Ellipsen,
Verlauf und gespeichertes Neuladen über alle sechs Routen ab. Die gemeinsame Seitenumrechnung wird wiederverwendet,
und nicht zugehörige Paketteile bleiben byteweise unverändert. Gesten für Rechtecke und Ellipsen
behalten jetzt Koordinaten außerhalb des Papiers durch dieselbe unbegrenzte Umrechnung wie
bei Linien bei, statt beide Ecken am Papierrand zusammenfallen zu lassen. Beliebige Steuerachsen,
andere Formeln, andere Maßstäbe und gedrehte Browser-Erstellung, natives Einrasten, exakte Pixel
und die native Akzeptanz beim Wiederöffnen in Office bleiben unverifiziert.

Der gemeinsame Befehl `rotate-shape` lässt jetzt auch belegte lokale 2D-Gruppen der obersten Ebene zu,
einschließlich verschachtelter Nachfahren. Native Zuweisungen des übergeordneten Winkels verifizieren einen eigenen
Drehpunkt bei 30 Grad und eine zweistufige Gruppe bei 210 Grad bei einem Verhältnis von Zeichnung zu Seite
von 0,5. Lokale Zellen und Formeln der Kinder bleiben unverändert; der gemeinsame affine
Komponist und Renderer platzieren jeden Nachfahren aus der geänderten Transformation des Elternelements.
Die gemeinsame Modellzulassung stellt für diese Gruppenbäume jetzt den bestehenden Zeigergriff und das
Viertelumdrehungsmenü links/rechts neben dem Winkel-Steuerelement bereit.
Spiegelungen behalten die reine Blattzulassung. Das nutzt die bestehende atomare Geometrieänderung,
Schutz, Abhängigkeit, Vorschau-Renderer, Worker und Verlaufspfade wieder. Abhängigkeiten von Nachfahren, die vom geänderten Angle betroffen sind, Master,
fremde Objekte, 1D-Nachfahren und Klebung bleiben abgelehnt. Natives Einrasten und
Gruppenauswahlsemantik, andere Gruppenänderungen, komplexe Anzeigemodi, exakte Füllung
und die native Akzeptanz beim Wiederöffnen in Visio bleiben offen.

Der gemeinsame Befehl `rotate-shape` setzt den Winkel einer lokalen 2D-Form im Bogenmaß
über die bestehende Geometrietransaktion, den Schutz und den Abhängigkeitspfad.
Das gemeinsame experimentelle Steuerelement akzeptiert Grad und leitet diesen Befehl weiter.
Native Drehungen von Rechtecken und Ellipsen um 30, -45, 90 und 210 Grad, mit
Verhältnissen von Zeichnung zu Seite von 1, 2, 0,5 und 3, vergleichen zwischengespeicherte Posen und unveränderte
lokale Geometrie/Formatvorlagen. Alle sechs Bindings decken Steuerelement-Bearbeitung, Rückgängig/Wiederholen und
öffentliches Speichern/Neuladen ab. Lokales/geerbtes LockRotate und geschützte/abhängige Winkel-
Formeln werden geprüft; Winkeleinheiten sind explizit. Ungeschützte aufgelöste statische Angle-
Formeln teilen jetzt den Nachweis von Abhängigkeit/Cache der Spiegelquelle. Native Aufnahmen mit absolutem Winkel und
Viertelumdrehung verifizieren das Ersetzen von Formeln, einschließlich einer Zuweisung des aktuellen Werts,
die die Formel ändert, ohne die Pose zu ändern. Diese API-Bearbeitung ist
rückgängig machbar; formelfreie Befehle mit gleichem Wert erhalten weiterhin die Quellbytes. Steuerelement-,
Zeiger- und Menü-Workflows verwenden denselben bestehenden Befehls-/Verlaufspfad.
Zeiger-Drehgriffe verwenden die gemeinsame Geometrie wieder und erhalten den Quell-Pin, einschließlich außermittiger Drehpunkte.
Die Live-Vorschau verwendet den bestehenden Renderer ohne Änderungen an Quelle/Verlauf;
natives Einrasten und die Vorschaufüllung bleiben unverifiziert. Der gemeinsame Befehlsbauer für Viertelumdrehungen
verwendet die Zulassung lokaler Formen und die bestehende Drehungsänderung wieder.
Zehn native Vergleiche je Form für Links/Rechts 90 Grad decken eigene Pins,
vorzeichenbehaftete Normalisierung, skalierte Seiten und beide Halbumdrehungsgrenzen ab. Das verschachtelte
Menü Position > Formen drehen verwendet jetzt das gemeinsame verschachtelte Menü-Steuerelement
und leitet die Befehle Links/Rechts 90 Grad über den bestehenden Worker-/Verlaufspfad.
Horizontal spiegeln und Vertikal spiegeln verwenden jetzt eine atomare Core-Änderung, die
das lokale Spiegelflag umschaltet und Angle negiert, wobei der gespeicherte Pin erhalten bleibt. Vier native
Vergleiche von Rechtecken/Ellipsen decken einen eigenen Drehpunkt bei 30 Grad und skalierte
Seiten bei 210 Grad ab. Native gesperrte und geschützte horizontale Spiegelungen des Winkels
behalten jetzt die ursprüngliche Angle-Zelle bei, während das Spiegelflag umgeschaltet wird; beide Formen bestehen
Core-Vergleiche und Menü-/Verlauf-/Speichern-/Neuladen-Prüfungen über sechs Bindings. Skalare
geerbte Drehsperren haben ebenfalls Core-Regressionsabdeckung. Geschützte FlipX/FlipY-
Flags behalten jetzt ihre Formel/ihren Cache, während ein ungeschützter Angle negiert wird, passend zu
vier weiteren nativen Posen von Rechtecken/Ellipsen. Vollständig blockierte Spiegelungen erhalten die Quell-
bytes ohne geänderten Teil. Zwei native vollständig blockierte Referenzen (geschützter Angle
plus Flag sowie Drehsperre plus geschütztes Flag) verifizieren jetzt unveränderte Posen und Quell-
bytes für Rechteck/Ellipse, einschließlich skalierter/eigener Drehpunkte. Menüprüfungen über sechs Bindings
bewahren Generation, sauberen Zustand und Rückgängig/Wiederholen-Zweige und melden,
dass keine Änderung stattfand. Ungeschützte statische Angle-/Spiegelformeln verwenden jetzt den gemeinsamen
schreibgeschützten Abhängigkeitsauswerter und den Quell-Cache-Nachweis. Drei native Aufnahmen
verifizieren ersetzte Formeln für Angle ungleich null und umgeschaltete Flags sowie die Beibehaltung einer
Angle-Formel mit Wert null; Menü-/Verlauf-/Speichern-/Neuladen-Vergleiche über sechs Bindings decken
diese Posen von Rechtecken/Ellipsen ab. Unbekannte oder inkonsistente abhängige Quellen,
geerbte Transformationen, Gruppen/Master/Klebung, breitere native Spiegelgesten und die
Akzeptanz beim Wiederöffnen in Microsoft Visio bleiben offen. Nicht belegte Schutzmaßnahmen werden abgelehnt,
statt überschrieben zu werden. Native Tastaturbefehle zur Drehung,
Drehung von gruppierten/Master-/verbundenen und 1D-Formen, breitere Fälle mit Winkel/Formel
und Text-/Farbverlaufsfüllung, exakte Konturen/Pixel und die native Akzeptanz beim Wiederöffnen in Office
bleiben unverifiziert.

Die native Zuweisung von Endpunktzellen nach einer Überschreibung der Breite behält die feste Breite bei,
ändert Mittelpunkt und Winkel, während die angezeigten Endpunkte von den Rohzellen abweichen.
Acht gespeicherte native Fälle verifizieren die Anzeigegeometrie über sechs Frameworks, wobei
die derzeitige Ablehnung des Endpunktbefehls Modell/Quellbytes erhält. Die native
Maus-Ziehsemantik für diese Quellen bleibt unverifiziert; das ist keine Parität bei der Endpunkt-
bearbeitung nach der Größenänderung über die Breitenzelle.

Gespeicherte schräge lineare Füllungen verwenden jetzt den gemeinsamen Helfer für physische Endpunkte statt
der Rahmendrehung des nativen SVG. Native 45-Grad-Füllung eines Rechtecks und 225-Grad-
Füllung eines um 30 Grad gedrehten Rechtecks erfüllen die bestehenden Innenraumgrenzen auf
allen sechs Routen für Live- und portables SVG, mit einem maximalen Kanalfehler von vier.
Andere Formen/Winkel, Konturen, exakte Pixel und natives Wiederöffnen bleiben offen.

Gespeicherte lineare Striche verwenden jetzt Parser, Sampler und Painter der Füllungsverläufe wieder.
Native horizontale und vertikale Rechteckstriche mit zwei/drei Stopps und
unabhängiger Transparenz erfüllen die bestehenden Innenraum-Fehlergrenzen auf allen sechs
Routen für Live-Rendering und portables SVG. Farbige Ebenen überschreiben sie mit
deckender Ebenenfüllung. Schräge Rechteckstriche bei 45 Grad und bei 225 Grad
an einer um 30 Grad gedrehten Form erfüllen diese Innenraumgrenzen ebenfalls und verwenden den gemeinsamen
Helfer für physische Endpunkte. Exakte Pixel, Konturen, andere Winkel/Formen/Gruppen,
Pfeilspitzen, nichtlineare Richtungen, Bearbeitungs-Steuerelemente und die native Akzeptanz beim Speichern/Wiederöffnen
bleiben offen. Seit 2026-12-28 haben auch Linien die runden und rechteckigen Verläufe
(`LineGradientDir` 1 bis 13), über den Umriss und die halbe Linienbreite um ihn herum, und ein
rechteckiger Füllungsverlauf bleibt in einer gedrehten Form aufrecht; `gradient-kinds-native.md` hält
beides fest sowie das, was Visio 16 für einen Verlauf mit einem Stopp oder keinem malt. Pfeilspitzen
haben den Verlauf ihrer Linie (`line-gradient-arrows-native.md`).

Gespeicherte deckende Zweistopp-Füllungen verwenden jetzt das gemessene Sigma/Gamma-Profil, und gespeicherte
radiale Füllungen verwenden physische kreisförmige Radien. Der native PNG-Innenraum-Benchmark
zeigt weiterhin Kanaldifferenzen ungleich null; Transparenz und exakte Randpixel
bleiben offen. Diese Verbesserung begründet keine Parität.

Der Benchmark für gespeicherte Farbverläufe mit nativem PNG deckt jetzt alle 68 aufgenommenen Fälle ab:
52 Rechtecke (Richtungen 0-12) und 16 Pfadfüllungen (Richtung 13 bei Rechtecken,
Ellipsen, Dreiecken und gekerbten Polygonen), mit zwei/drei Stopps und
deckender/transparenter Füllung, über sechs Frameworks.
Interne Regionsnähte werden für jede Regionsfüllung unterdrückt. Native Exportgrenzen
sind explizit registriert; alle Farbverläufe behalten eine Warnung zur Rastertreue.
Pfadfüllungen verwenden den ausgewerteten Umriss und den gemeinsamen Region-/Radial-Renderer wieder.
Gemessene Innenraumfehler bei Pfadfüllungen bleiben bei bis zu 10 Kanalstufen, mit einem
Mittelwert unter 2,5. Kurven jenseits kanonischer Ellipsen, Löcher, versetzte Umrisse,
breitere konkave Topologien und transformierte native Vergleiche bleiben offen.
Die erweiterte Aufnahme ergänzt Fünfecke, Chevrons, U-Formen und Sterne. Die 80
Fälle ohne Sterne erfüllen die bestehenden Regressionsgrenzen; alle sechs Sternszenarien
bleiben explizit erwartete Treuefehler, mit maximalen Kanalfehlern von 43.
Diese Fehler werden unabhängig von erfolgreichen Import-/Render-Prüfungen erfasst.
Eine separate Pfadaufnahme mit 32 Fällen verifiziert die Formdrehung um 30 Grad gegen native
Seitenraum-Posen. Fünfundzwanzig Fälle erfüllen die bestehenden Regressionsgrenzen; Sterne
und drei Fälle mit deckenden Polygonen bleiben explizite Fehler. Gedrehte PNGs werden
mit einheitlicher Anpassung auf native Geometrieausdehnungen registriert, statt auf den abweichenden SVG-
Exportrahmen. Exakte Konturpixel und breitere Drehungen/Gruppen bleiben offen.

Der Implementierungsstand beruht auf einer Quellprüfung. Testdateinamen bezeichnen die Nachweise; aktuelle Anzahlen bestandener Tests und Einschränkungen sind in verification.md festgehalten. Erzeugte Fixtures und die ursprüngliche Demo-Szene begründen keine visuelle Parität mit Microsoft Visio.

| Funktion                           | Ziel                                                                                                                                                                                                                                                                         | Aktueller Stand                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                     | Zu prüfender Nachweis                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                    | Noch offen                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                 |
| ---------------------------------- | ---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| VSDX-Paketaufnahme                 | Sicheres lokales Lesen von OPC/ZIP                                                                                                                                                                                                                                           | Erste Implementierung                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                               | Core package.ts; package.test.ts                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                         | Breiteres Korpus von Erzeugern, unabhängige Sicherheitsprüfung                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                             |
| Formaterkennung und Seiten         | Beziehungen, Seitenreihenfolge, Abmessungen                                                                                                                                                                                                                                  | Erste Implementierung                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                               | Core parser.ts; parser.test.ts                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                           | Mehr echte Dokument-Fixtures                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                               |
| Hintergrundseiten                  | Geerbte Hintergrundseiten auflösen und zeichnen                                                                                                                                                                                                                              | Teilweise                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                           | Core getVisioPageLayers; Viewer render-svg.ts                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                            | Vergleiche mit Visio-Referenzen; Interaktionen mit dem Seitenmaßstab                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                       |
| Master-Vererbung                   | Zusammenführen von Zellen/Abschnitten von Master und Instanz                                                                                                                                                                                                                 | Teilweise                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                           | Core shapes.ts und sheet.ts                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                              | Formelgesteuerte Größenänderung, vollständige Master-Semantik                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                              |
| Gruppentransformationen            | Verschachtelte Koordinatensysteme, Drehung, Spiegelungen und Gruppenanzeigemodi                                                                                                                                                                                              | Teilweise                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                           | Core geometry.ts; groupDisplayMode; Tests zur Renderer-Reihenfolge                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                       | Komplexes Gruppenkorpus und Referenz-Renderings                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                            |
| Einfache Pfade                     | Move, Line, relative quadratische/kubische Segmente                                                                                                                                                                                                                          | Teilweise                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                           | Core geometryPaths in geometry.ts                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                        | Umfassendes Korpus zur Geometriekonformität                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                |
| Ellipsen und Bögen                 | Native zwischengespeicherte Bogen- und Ellipsengeometrie                                                                                                                                                                                                                     | Teilweise                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                           | Core geometry.ts; geometry.test.ts                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                       | Entartete Fälle und Referenzbilder                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                         |
| NURBS, Splines, Polylinien         | Alle Zeilenformen der Visio-Geometrie                                                                                                                                                                                                                                        | Teilweise: Polylinien, zwischengespeicherte Splines und begrenzte NURBS-Näherung                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                    | Core geometry.ts; Analytiktests für Literale/Splines; echte NURBS-Fixture aus dem Upstream                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                               | Periodische/nicht geklemmte Formen, Ausdrücke, globale Fehlergrenzen und native Spline-Fixtures                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                            |
| Linien- und Füllformate            | Vollständige Formatvorlagen, Muster, Farbverläufe und Deckkraft                                                                                                                                                                                                              | Teilweise: zwischengespeicherte Linienenden/Strichelungen, Design-Farbverläufe und gespeicherte formdrehende lineare, radiale und rechteckige Farbverläufe, native klassische orthogonale Muster 25-30, Dreiecksregionsmuster 31-35 und radiale Muster 36-40; native Schraffurkacheln 2-24 mit getrennter Vorder-/Hintergrund-Alpha; seitenausgerichtete Schraffurachsen, native Viertelumdrehungsphase und scharfe Kanten; Linien- und Füllmuster aus Mastern                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                      | Core style/root und Tests mit erzeugten horizontalen Farbverläufen; zehn echte Design-Farbverläufe; sechs echte Striche mit Muster 23; SVG-Füllungstests; Tests zu Ebenenfüllung und alten Füllungsverläufen; native klassische Verläufe mit zwei und drei Stopps; 46 native Musterseiten, exakte RGBA-Kacheltests und Innenraumvergleiche Live/Export über alle sechs Bindings; 23 native Seiten mit Viertelumdrehung und 23 skalierte native Seiten; 46 native Seiten mit einzelnen Formen mit X/Y-Spiegelung und 92 Seiten mit zweistufigen Gruppen mit Viertelumdrehung/Spiegelung mit exakten Innenraumvergleichen Live/Export über alle sechs Bindings; gemeinsame Regressionen zu affiner Transformation und Schraffur; zehn native deckende/transparente radiale Seiten und zehn Seiten mit Regionsverläufen mit 240 exakten Vollseitenvergleichen Live/Export; native gespeicherte 90/270-Grad-Verläufe mit geerbten Design-Platzhaltern; historische Vergleiche mit nativem SVG bei deckenden 30 Grad und transparenten 225 Grad, abgelöst durch die physische native PNG-Projektion für gespeicherte schräge Füllungen; sieben moderne radiale Voreinstellungen und fünf moderne rechteckige Voreinstellungen mit deckenden/transparenten nativen Vergleichen | Pixelgleichheit schräger Schraffur (Kanalunterschiede von einem Byte bleiben), breitere verschachtelte Gruppentransformationen, Größenänderung und schräge Spiegelplatzierung, breitere gruppierte/gedrehte Regionsverläufe, breitere transformierte gespeicherte Verläufe, pfadfolgende Füllungen und Effekte sowie natives Bearbeiten/Speichern/Wiederöffnen                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                             |
| Pfeilspitzen                       | Alle Endvarianten von Verbindern                                                                                                                                                                                                                                             | Teilweise: Codes 1-7 und 9; native offene Geometrie und gerade gefüllte Codes 2, 4, 5, 6 mit gemessener Normalisierung von Seiten-/Zeichnungsmaßstab; Glyphen behalten ihre Größe auf kurzen, geschlossenen und mehrzeiligen Linien, und füllbare Abschnitte haben keine; Linienenden aus Mastern                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                   | Viewer arrowheads.ts; SVG-Marker                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                         | Richtung überlappender Enden auf kurzen Bögen, übrige Codes, breiteres Korpus mit skalierten Seiten und Browser-Pixelkorpus                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                |
| Verbinder und Klebung              | Konnektivität, Routing, dynamische Klebung                                                                                                                                                                                                                                   | Teilweise: Lesemodell; das Verbinder-Werkzeug erzeugt rechtwinklige (Standard), gerade oder gekrümmte Verbinder mit nativer Form-zu-Form- oder Punkt-zu-Punkt-Klebung, die verschobenen, skalierten, gedrehten oder gelöschten Formen folgen; das Werkzeug Verbindungspunkt fügt Punkte hinzu und löscht sie; Endpunkte werden neu verklebt                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                         | Core-Seitenverbindungsmodell; edit-connector*.ts, edit-connection-points.ts, connector-route.ts und ihre Tests; viewer-connector-tool.ts, viewer-connection-points.ts, viewer-connector-routes.ts und ihre Tests; connectors.spec.ts                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                     | Parität mit dem Visio-Router (Hindernisvermeidung, Linienüberbrückungen, Neu-Layout), Klebung an Gruppen/Mastern, von Visio gespeicherte Klebungsänderungen, natives Wiederöffnen                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                          |
| ShapeSheet-Formeln                 | Neuberechnung und Abhängigkeiten                                                                                                                                                                                                                                             | Teilweise: begrenzte numerische Abhängigkeitsneuberechnung für zugelassene Geometrieänderungen und lokale numerische Caches für Seitenzahl/-anzahl bei Seitenänderungen                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                             | Core-Tests zu Formeln, edit-recalculate und unabhängiger Prüfung                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                         | Abgegrenzter Graph aus Paket/Master/Design, dynamische Funktionen und native Konformität                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                   |
| Text                               | Läufe, Ränder, Ausrichtung, Absätze und Layout                                                                                                                                                                                                                               | Teilweise: formatierte Läufe, Umbruch, Abstände, RTL und Aufzählungen; auf Bytes quantisiertes Alpha der Zeichenfarbe                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                               | Core-Absatzmodell; begrenzte Tests zu Text-/Absatzlayout; native Zeichentransparenz und gemeinsame SVG-/Snapshot-Regressionen                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                            | Exakte Visio-Schriftmetriken, Tabulatoren, erweiterte Typografie und Referenzvergleiche                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                    |
| Designs und Formatvorlagen         | Designfarben, Varianten und Vererbung                                                                                                                                                                                                                                        | Teilweise: ausgewählte Designdatensätze, explizite Root-Style-Caches, Schnellformatvorlagen-Änderungen, die daraus aufgelöst werden, sowie integrierte Designs und Varianten je Seite (Registerkarte Entwurf)                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                       | Core-Designauflöser; Upstream-Farben/-Verläufe; per Hash fixierte Regressionen des Root-Caches                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                           | Fehlende Caches, vollständige Designvarianten/-schriftarten/-effekte und native Referenzäquivalenz                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                         |
| Bilder und Fremddaten              | Raster, Vektor, OLE und fremde Objekte                                                                                                                                                                                                                                       | Teilweise: PNG/JPEG/GIF, BMP, TIFF, statisches SVG und begrenztes klassisches EMF werden eingefügt und gerendert, zugeschnitten auf den Geometry-Abschnitt, den ClippingPath benennt                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                | Core-Roundtrips, Bildeinfügung im Browser, Sicherheitskorpus und Visio-16.0-Prüfungen zu BMP/TIFF/EMF                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                    | Nicht unterstützte EMF-Datensätze, EMF+/WMF, OLE, natives Wiederöffnen von SVG und ungetestete Rastervarianten                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                             |
| Ebenen                             | Sichtbarkeit, Sperren, Farben und Druckeinstellungen                                                                                                                                                                                                                         | Teilweise: gemeinsame Anzeigesteuerung, begrenzte Sichtbarkeit (eine Form wird angezeigt, solange eine ihrer Ebenen angezeigt wird; Druckkennzeichen gelten wie in Visio für Papier, PDF und PNG), Ebenenfarben und Transparenz, wie Visio 16 sie zeichnet                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                          | Core layer-paint.test.ts und layer-paint-native.test.ts; gemeinsame Rendering- und Snapshot-Tests; APIs aller sechs Bindings                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                             | Ändern einer Ebenenfarbe; natives Wiederöffnen des neuen Füllungskorpus                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                    |
| Formdaten und Hyperlinks           | Eigenschaften, Datengrafiken und Links                                                                                                                                                                                                                                       | Teilweise: zwischengespeicherte Daten, geschützte Hyperlink-Metadaten, lokale Bearbeitung von Link und QuickInfo mit Folgen per Strg+Klick; Formdaten definieren (Hinzufügen, Ändern und Löschen typisierter Property-Zeilen: Zeichenfolge, Zahl, Boolean, Datum, feste und variable Listen, bei lokalen Formen und Master-Instanzen der obersten Ebene); Daten > Schnellimport und Benutzerdefinierter Import einer lokalen CSV oder Arbeitsmappe (erstes oder gewähltes Blatt, optionaler Bereich, Kopfzeile) über den gemeinsamen xlsx-Loader, gespeichert als DataRecordSets-Teile (recordsets.xml, ADO-Rowset-Datenteile, Beziehungen und Inhaltstypen) mit RowMap-Verknüpfungen; das Fenster Externe Daten mit Ziehen zum Verknüpfen, Mit ausgewählten Formen verknüpfen, Automatisch verknüpfen über eine Schlüsselspalte, die zu Formtext oder -namen passt, Verknüpfung aufheben und Entfernen; Alle aktualisieren über die Spalte mit eindeutigem Bezeichner (Zeilenreihenfolge, wenn keine gewählt wurde), mit Meldung der Formen, deren Zeile verschwunden ist, über ein File-System-Access-Handle, wenn der Browser eines liefert, sonst durch erneutes Auswählen der Datei; Datengrafiken als einfache Formen und Formatierung: Text-Legenden, Datenbalken und Symbolkreise sind getrennte markierte Formen, Position, Konfigurieren und Automatisch verteilen zeichnen die erzeugten Grafiken aus dem gemerkten Feld, der gemerkten Position und dem gemerkten Bereich neu, Farbe nach Wert ändert die Formfüllung und merkt sich die alte, Datengrafiken entfernen sowie eine gruppierte vertikale Legende                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                          | Core-Roundtrip-Tests zu Formdaten und Datenrecordsets (edit-shape-data.test.ts, edit-data.test.ts, data-table.test.ts, data-graphics.test.ts); viewer-data.test.ts; data.spec.ts                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                         | Externe Unteradressen, Frames, Links bei Master-Instanzen; Löschen von vom Master geerbten Formdaten-Zeilen; von Formeln gelesene Zeilen werden abgelehnt; die gespeicherte Datenverbindung nennt die Quelldatei, aber nicht deren Ordner, sodass Visio die Quelle nicht selbst aktualisieren kann, und die Akzeptanz der geschriebenen DataRecordSets und Verbindung durch Microsoft Visio ist unverifiziert; Daten verknüpfen öffnet das Fenster Externe Daten statt des Datenauswahl-Assistenten von Visio; die Ausgabe des Datenvisualisierers ist nicht gegen Visio verifiziert, und Datengrafikfelder und Erweiterte Datengrafiken bearbeiten nur die markierten Grafiken dieses Viewers; Visio-Datengrafik-Master (Legenden, Datenbalken und Symbolsätze, die ihrer Form folgen) werden nicht geschrieben, daher bewegen sich die Grafiken des Viewers nicht mit der Form und werden bei der Aktualisierung nicht aktualisiert, bis sie erneut angewendet werden; horizontale Legenden; die Typen Dauer und Währung sind nur lesbar |
| Schablonen und Legenden            | Weitere Shapes, Schnellformen, Schablonendateien und Legenden                                                                                                                                                                                                                | Teilweise. Weitere Shapes öffnet integrierte Schablonen mit originalen ShapeSheets (Einfache Flussdiagrammformen und Pfeilformen, `stencils.ts` und `stencil-shapes.ts`); jede öffnet sich als einklappbarer, schließbarer Abschnitt des Fensters Shapes, ist über die Suche durchsuchbar und wird über denselben Einfügepfad und dieselbe Standard-Schnellformatvorlage wie Einfache Formen abgelegt. Schnellformen zeigt die ersten Master jeder geöffneten Schablone, bearbeitbar mit Zu Schnellformen hinzufügen / Aus Schnellformen entfernen; geöffnete Schablonen und Schnellformen bleiben pro Browser in localStorage erhalten. Einfügen > Legende (Rechteck, Abgerundet, Oval, Nur Text) fügt ein Textfeld mit User.msvStructureType = "Callout" und einen geraden Hinweislinien-Verbinder hinzu, der mit dem Textfeld und der ausgewählten Form über die dynamische Core-Klebung verbunden ist, sodass die Hinweislinie beiden Formen folgt; das Löschen der Legende löscht ihre Hinweislinie                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                            | stencils.ts, stencil-shapes.ts, stencil-catalog.ts, shapes-sections.ts, edit-diagram-parts.ts; stencils.test.ts, shapes-sections.test.ts, viewer-diagram-parts.test.ts, diagram-parts.spec.ts                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                            | Binäre Legacy-Schablonen (.vss; .vssx-, .vstx- und .vsdx-Dateien werden gelesen); volles natives Master-Verhalten, visuelles und Rich-Text-Bearbeiten von Mastern sowie automatische Persistenz von Meine Shapes; einige Kurven sind Polylinien; die Hinweislinie der Legende ist ein separater Verbinder, nicht Teil eines Legenden-Masters, und Formeln für Relationships DEPENDSON(3/6) werden nicht geschrieben; nicht in Visio wieder geöffnet                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                        |
| Container und Swimlanes            | Containerbeziehungen und Layout                                                                                                                                                                                                                                              | Teilweise. Einfügen > Container (Klassisch, Einfach, Banner, Gestrichelt) und der Container im Formmenü fassen die ausgewählten Formen der obersten Ebene zusammen (oder fügen einen leeren hinzu), in einer rückgängig machbaren Core-Änderung `insert-container`: ein lokales 2D-Blatt mit User.msvStructureType = "Container", einem Überschriftenband und einem Rand um die Mitglieder, hinter diesen platziert. Das Ziehen des Containers verschiebt dessen Mitglieder in derselben Transaktion; das Löschen behält sie. Die Mitgliedschaft wird in der Form von Visio geschrieben: die Zelle Relationships des Containers ist SUM(DEPENDSON(1, Sheet.N!SheetRef(), ...)), jedes Mitglied trägt DEPENDSON(4, Sheet.C!SheetRef()) zurück, und die User-Zeilen msvStructureType, msvSDContainerMargin und msvSDContainerResize (plus die eigene ooxmlContainerHeading des Editors) halten das Verhalten; die ältere private Zeile ooxmlContainerMembers wird weiterhin gelesen. Eine Form, die vollständig in einen Container gezogen oder verschoben wird, tritt dem innersten bei, ein Mitglied, dessen Mittelpunkt ihn verlässt, wird entfernt, und der Container wächst, um seine Mitglieder mit seinem Rand aufzunehmen (msvSDContainerResize 1 wächst, 2 passt eng an, 0 lässt ihn), in derselben rückgängig machbaren Transaktion (Core-Änderungen `reconcile-containers` und `set-container-members`); das Löschen eines Mitglieds oder Containers bereinigt die Verknüpfungen                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                           | edit-diagram-parts.ts, shape-structure.ts, ui/diagram-parts.ts, viewer-diagram-parts.ts; edit-diagram-parts.test.ts, ui/diagram-parts.test.ts, viewer-diagram-parts.test.ts, diagram-parts.spec.ts                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                       | Die DEPENDSON-Arten (am 2026-10-30 korrigiert auf 1 beim Container, 4 bei einem Mitglied, per COM bestätigt) und die Größenänderungswerte, das Überschriftenband skaliert mit dem Rahmen, statt seine Höhe zu behalten, nur ungedrehte gewöhnliche Container ändern ihre Größe, die Größenänderung des Containers selbst ändert die Mitgliedschaft nicht, Listen und Swimlanes, Containerformeln; 2026-10-29: Ein vom Core eingefügter Container (und ein leerer) öffnete sich in Visio 16.0 Build 20527 ohne Reparatur, und seine Rahmengeometrie stimmte mit unseren zwischengespeicherten Zellen überein (203 Zellen, maximale Abweichung 0) und überstand Speichern unter und Wiederöffnen in Visio; ob Visio ihn als Container erkennt (die Mitgliedschaft ist die nicht native User-Zeile) und das Containerverhalten wie das Verschieben von Mitgliedern wurden nicht geprüft, siehe [Prüfungen der nativen Bearbeitungsfamilien](/verification#native-visio-edit-family-checks-2026-10-29)                                         |
| Textsuche im Dokument              | Passenden Diagrammtext finden und dorthin navigieren                                                                                                                                                                                                                         | Teilweise: begrenzte literale Suche in sichtbaren Formen über Seiten hinweg                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                         | Gemeinsame Tests zu Controller/Index/UI und native Integration in alle sechs Bindings                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                    | Hervorhebung je Vorkommen, reguläre Ausdrücke, Sortierung nach Sprache, Suche in Formdaten und Vergleich der nativen Sichtbarkeit                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                          |
| Seitennavigation                   | Visio-Seitenregisterkarten unten, Strg+Bild auf/ab und Status "Seite N von M"                                                                                                                                                                                                | Teilweise: gemeinsame Seitenregisterkarten, Einfügen leerer Seiten, Dialoge Seiten neu anordnen, Seite umbenennen und Seite löschen mit Rückgängig/Wiederholen                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                      | Core-Tests edit-pages, edit-page-order, edit-page-rename, edit-page-delete und edit-page-formulas; gemeinsame UI page-insertion.test.ts; Browser-Test page-insertion.spec.ts über sechs Bindings; Skripte zum nativen Visio-Wiederöffnen                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                 | Option zur Neunummerierung beim Löschen und Standardwerte beim Ersetzen von Vorlage/Gebietsschema; allgemeine geerbte/Zeichenfolgen-/Hintergrund-Renderkontext-Seitenformeln; breiteres natives Korpus an Seiteneinstellungen                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                              |
| Seiteneinrichtung und Hintergründe | Entwurf > Seiteneinrichtung, Hintergründe, Ränder und Titel und Ansicht > Seitenumbrüche                                                                                                                                                                                     | Teilweise: Ausrichtung, Standardgrößen, An Zeichnung anpassen, Auto-Größe mit Wachstum nach rechts und oben, Dialog Seiteneinrichtung (Papier, Größe, Zeichnungsmaßstab, Seiteneigenschaften), VBackground-Hintergründe, Ränder und Titel aus einfachem Text, Seitenumbruchlinien                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                   | Core edit-page-setup.test.ts, edit-page-decoration.test.ts; UI viewer-page-setup.test.ts; Browser page-setup.spec.ts                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                     | Natives Wiederöffnen, Visio-Hintergrundmaster und PAGENAME-Titel, Auto-Größe mit Wachstum nach links/unten, Bearbeitung von Rändern und Druckzoom, Visio-Kachelursprung                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                    |
| Zoom und Anpassen                  | Zoomregler der Visio-Statusleiste, An Fenster anpassen (Strg+Umschalt+W), Seitenbreite, 100 %, Strg+Mausrad                                                                                                                                                                  | Erste Implementierung: gemeinsamer ooxml-ui-Zoomregler, Gruppe Zoom im Menüband Ansicht und das schwebende Fenster Pan & Zoom (Seitenminiatur, Umriss des sichtbaren Bereichs, Klicken oder Ziehen zum Verschieben, Pfeiltasten, Strg+Mausrad-Zoom sowie ein eigener Zoomregler von 10 % bis 800 %, der mit Zeichnung und Statusleiste synchronisiert ist), dazu Touch: Zwei-Finger-Pinch-Zoom um den Mittelpunkt mit Zwei-Finger-Verschieben (min. 10 %, max. 800 %), Ein-Finger-Verschieben auf leerem Papier, Tippen zum Auswählen, langes Drücken und Loslassen für das Formkontextmenü, ein größerer Treffer-Radius für Finger bei dünnen Verbindern und Linien, größere Griffe bei grober Zeigereingabe und touch-action none im Zeichnungsfenster (viewer-touch-gestures.ts, viewer-touch-math.ts, viewer-touch-hit.ts)                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                      | viewer-element.ts; viewer-commands.ts; viewer-pan-zoom.ts; viewer-chrome.test.ts; viewer-pan-zoom.test.ts; visio-toolbar.spec.ts; task-windows.spec.ts                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                   | Voreinstellungen im Zoom-Dialog, Größenänderung des Umrisses in Pan & Zoom zum Zoomen, Pinch auf der Miniatur von Pan & Zoom, die Touch-Pfeile für Auto-Verbinden, Wischgesten und Leistung bei großen Diagrammen                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                          |
| Menüband- und Symbolleistenbefehle | Microsoft-Visio-Fenster: Datei-Backstage, Symbolleiste für den Schnellzugriff, Registerkarten Start, Einfügen, Entwurf, Daten, Prozess, Überprüfen, Ansicht und Hilfe, Tell me, Fenster Shapes, Kontextmenüs, Seitenleiste und Statusleiste, mit nativen Tastenkombinationen | Teilweise. Das Layout folgt einer Aufnahme von Visio 16: Registerkarten, Gruppen, große und dreizeilige Befehle, Dropdown- und geteilte Menüs, Dialogstarter; Datei-Backstage; Was möchten Sie tun (Alt+Q) über jeden Menübandbefehl mit seinem Ort; KeyTips (Alt, dann Buchstaben) über Registerkarten und beide Ebenen von Start und Ansicht; das Fenster Shapes mit der Schablone Einfache Formen und eine minimierte Shapes-Leiste, die es wieder öffnet; Kontextmenüs für Formen und Seiten; Seitenregisterkarten mit Alle Seiten und Seite einfügen; die Schaltfläche Präsentationsmodus in der Statusleiste. Funktionsfähig: begrenzte Formatierung in Home und für gemischte Läufe, der Katalog Schnellformatvorlagen und Effekte > Schatten-Voreinstellungen, Format übertragen (Füllung, Linie und Text; keine Farbverläufe oder Effekte) und Groß-/Kleinschreibung ändern, Quellduplizierung und Form-Zwischenablage des Viewers, Formreihenfolge, Mehrfachauswahl, atomares Löschen und Ausrichten/Verteilen (siehe oben), Rückgängig/Wiederholen, Zeigerwerkzeug mit Verschieben der Auswahl lokaler 2D-Formen und Auswahlrahmen, Verbinder-Werkzeug (Strg+3, rechtwinklige, gerade oder gekrümmte Verbinder mit Form-zu-Form- oder Punktklebung), Werkzeug Verbindungspunkt (Strg+Umschalt+1), Ansicht > Verbindungspunkte, Entwurf > Verbinder und Einfügen > Verbinder, Zeichenwerkzeuge Rechteck, Ellipse, Linie, Freihand, Bogen und Bleistift, Textwerkzeug mit fester Größe und jeder Master von Einfache Formen (Ellipse und Kreis als native Ellipsen, die übrigen als lokale Linienumrisse aus `basic-shapes.ts`; die Kurven der Dose sind Polylinien, und die eigenen Master-ShapeSheets von Visio werden nicht nachgebildet), Form ändern (der Katalog Home > Bearbeiten der Einfachen Formen, aktiviert für genau eine lokale 2D-Form der obersten Ebene: ihre Geometry-Abschnitte werden durch die Core-Änderung `change-shape` ersetzt, wobei Position, Größe, Drehung, Spiegelungen, Text und Formatierung erhalten bleiben, mit gesetzter Rounding beim abgerundeten Rechteck und sonst gelöscht; Ellipse und Kreis verwenden die native Ellipse-Zeile und behalten die eigene Größe der Form; Master-Instanzen, Gruppen, 1D-Linien und Verbinder, Bilder, verbundene Formen, Formen mit Steuergriffen, LockReplace oder LockVtxEdit sowie von anderen Formeln gelesene Umrisse werden mit Begründung abgelehnt; der eigene Master-Austausch von Visio, der den Master und sein ShapeSheet tauscht, wird nicht nachgebildet, und geänderte Formen wurden noch nicht in Visio wieder geöffnet), Textfeld einfügen und Leere Seite, Text bearbeiten, Formdaten, Suchen, Ebeneneigenschaften, Lineal, Raster, Aufgabenbereiche, Pan & Zoom, Zoom-Voreinstellungen, An Fenster anpassen, Seitenbreite, Präsentationsmodus (F5, schreibgeschützte seitenweise Vorführung), Vollbild, Datei Neu leere Zeichnung, Öffnen, Speichern und Speichern unter (VSDX-Kopie), SVG exportieren, aktuelle Seite drucken, Schließen, Info, Konto (gemeinsamer ooxml-ui-Profileditor, auf diesem Gerät gespeichert) und Visio-Optionen (gemeinsamer ooxml-ui-Optionsdialog; Benutzername und Initialen werden beachtet, jede andere Einstellung ist mit Begründung deaktiviert). Jeder andere Befehl, Master und jede andere Seite ist sichtbar, deaktiviert und nennt die fehlende Funktion. Zusammengesetzt aus gemeinsamen ooxml-ui-Elementen, darunter die Registerkartenzeile des Menübands, Datei-Backstage, Druckvorschau, Suchleiste und Lineale | ribbon*.ts, backstage.ts, viewer-backstage.ts, viewer-options.ts, viewer-tell-me.ts, viewer-options.test.ts, shapes-window.ts, viewer-stencil.ts, ribbon-change-shape.ts, viewer-change-shape.ts, edit-change-shape.ts, viewer-context-menu.ts, viewer-commands.ts, viewer-presentation.ts, viewer-ruler.ts; viewer-chrome.test.ts, viewer-commands.test.ts, viewer-presentation.test.ts, shapes-window.test.ts, viewer-change-shape.test.ts, edit-change-shape.test.ts, visio-toolbar.spec.ts. Rechteck erzeugen plus Löschen in Visio 16 über COM wieder geöffnet, mit exakten PinX/PinY/Width/Height; die übrigen Master von Einfache Formen sind noch nicht in Visio wieder geöffnet                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                 | Native Zwischenablage-Interoperabilität und breitere Zulassung der Zwischenablage, erweiterte Textformatierung, Designschriftarten und -effekte, Abschrägungs- und 3D-Effekte, Gruppierung und breitere Zulassung der Anordnung, Form ändern für Master-Instanzen und die übrigen Befehle von Einfügen, Entwurf, Prozess und Überprüfen benötigen neue Core-Änderungsbefehle. Ebenfalls fehlend: vektorieller oder textauswählbarer PDF-Export (der PDF-Export besteht aus Bildseiten), gebündelte Hilfe, breitere Zulassung von Gesten auf der Zeichenfläche und visuelles Bearbeiten von Mastern. Seitenumbrüche funktioniert                                                                                                                                                                                                                                                                                                                                                                                                            |
| Formauswahl                        | Formen nach Seite und Form-ID identifizieren                                                                                                                                                                                                                                 | Geordnete unveränderliche Mehrfachauswahl, additive Umschaltungen per Zeiger/Tastatur, Alles auswählen, Escape und zuerst Ausgewähltes als primär; alle sechs nativen Zustands-/Ereignis-Bindings                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                   | Seitenbezogene Auswahl, wandernder Fokus, Lebenszyklustests und Browser-Workflows zu Formatierung/Anordnung über alle sechs Bindings                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                     | Auswahlrahmen, Prüfung mit Hilfstechnologien und breitere browserübergreifende Prüfung                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                     |
| Framework-Integration              | Ein Renderer für alle Host-Frameworks                                                                                                                                                                                                                                        | Sechs dünne native Adapter mit Lebenszyklustests                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                    | Laufzeitprüfungen für React/Vue/Angular/Svelte/Solid/Vanilla; ausgewählte SSR-/Hydrierungsprüfungen                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                      | Eigenständige Paketierung, browserübergreifende und historische Peer-Versionsmatrix                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                        |
| Bearbeiten und Verlauf             | Verschieben, Größe ändern, Formatvorlage, Text, Rückgängig/Wiederholen                                                                                                                                                                                                       | Experimentell: einfacher Text und zugelassenes Erzeugen/Verschieben/Skalieren/Löschen lokaler 2D-Formen der obersten Ebene (Rechteck und kanonische Ellipse), Erzeugen/Verschieben lokaler nicht verbundener gerader Linien, Größenänderung über die Breitenzelle und Endpunkt-Bearbeitung per API/Zeiger, Löschen nicht referenzierter lokaler Linien, dazu Befehle für lokale Drehung/Viertelumdrehung/Spiegelung (einschließlich belegter statischer Transformationsformeln), begrenztes Verschieben primitiver Master-Instanzen mit expliziten lokalen Pins, begrenzte lokale Formatierung/Stapelreihenfolge, Ausrichten/Verteilen bei Mehrfachauswahl, Größenänderung bei Mehrfachauswahl, Größenänderung flacher lokaler Gruppen (acht Griffe, ResizeMode 0-2) und atomares Löschen mit Rückgängig/Wiederholen                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                | Gemeinsame Geometrie-Steuerelemente, atomare API, Weiterleitung an alle sechs Bindings und Chrome-Bearbeitungstests; Core-Korpus: 12 zugelassene Master-Instanzen in vier Dateien, 59 Ablehnungen aus 71 gescannten                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                      | Natives Visio 16.0, 2026-10-29: 23 bestandene Bearbeitungsfälle (plus 3 absichtliche Core-Ablehnungen) am von Visio erstellten vollständigen Referenzdokument und 22 am flachen öffnen sich ohne Reparatur, lesen sich gleich zurück und berechnen sich gleich neu (Verschieben, Skalieren, Formatieren und Anordnen von Master-Instanzen; Verschieben und Skalieren verbundener Formen mit Verbinder-Nachführung; Duplizieren und Löschen verbundener Linien; Geometrie, Gruppe, Mehrfachauswahl, Container). Löschen von Mastern, Gruppenänderungen über Drehung und Größenänderung hinaus, Verbinder-Layouts außerhalb der aufgezeichneten Teilmenge mit wandernder Klebung, nicht unterstützte Paketabhängigkeiten, Rich Text und Pixeltreue bleiben nicht unterstützt oder unverifiziert                                                                                                                                                                                                                                              |
| Natives Speichern und Roundtrip    | Bearbeitbares VSDX speichern und unbekannte Teile erhalten                                                                                                                                                                                                                   | Experimenteller lokaler VSDX-Kopienexport für zugelassene Text-, Geometrie-, Formatierungs- und Reihenfolgeänderungen                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                               | Atomare Erhaltung im Core, Abhängigkeits- und unabhängige Sicherheitstests; Worker-isolierte Änderungen, begrenzter Verlauf und explizit heruntergeladene Kopien. Signierte Pakete und Pakete mit Makros werden abgelehnt                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                | Allgemeiner Writer, Rich Text und allgemeine native Treue; natives Visio-16.0-Wiederöffnen, Formelneuberechnung und Speichern als Kopie für die aufgezeichneten Änderungsfamilien am 2026-10-29 bestanden (Verifizierungsdokumentation); Löschen friert Zellen ein, die eine gelöschte Form lesen, wie Visio (native-delete-*.json)                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                        |
| Export und Druck                   | SVG, Bilder, PDF und Drucklayout                                                                                                                                                                                                                                             | Teilweise: SVG-Export, Datei > Drucken der aktuellen Seite als ein Blatt (ohne Druckkacheln oder gespeicherte Druckereinstellungen) und begrenzte unveränderliche Druckartefakte                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                    | Gemeinsame Export-/Snapshot-APIs, Handle-Tests für alle sechs Bindings, realer Snapshot mit vier Seiten und Raster-Pixeltests                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                            | Druckrahmen/-dialoge, gespeicherte Drucker-/Ebeneneinstellungen, PNG-/PDF-Ausgabe, eingebettete Schriftarten und nativer Vergleich                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                         |
| Legacy- und andere Visio-Formate   | VSD, VDX, Schablonen, Vorlagen, Makros                                                                                                                                                                                                                                       | Begrenzte Vorschau des binären VSD v11 über ole2                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                    | Dispatch nach Byte-Signatur; explizite Seiten-/Formtransformationen, Verschiebe-/Liniengeometrie und einfacher Text mit diagnostizierten Ersatzformatvorlagen. Die Legacy-Quelle bleibt erhalten, VSDX-Bearbeiten/-Export sind deaktiviert.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                              | Ältere Binärversionen, Gruppen/Master, Rich-Formatierung, komplexe Geometrie, native Visio-Treue, VDX, Schablonen, Vorlagen und Makros                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                     |
| Zusammenarbeit und Kommentare      | Gemeinsames Bearbeiten mit dauerhaftem Zustand                                                                                                                                                                                                                               | Teilweise: Datei > Freigeben startet eine Live-Sitzung (ooxml-core/collab, Yjs) zwischen Fenstern dieses Browsers über BroadcastChannel, und ein Host setzt die Eigenschaft `collaboration`, um über Geräte hinweg über seinen eigenen y-websocket-Server, Provider, seine Yjs-Sitzung oder WebRTC zu teilen. Seiten, Formen (bis hinunter zu Zellen, Zeilen und Abschnitten), Verbinder, Master und Bilder werden Element für Element zusammengeführt (`ooxml-core/visio/collab`); andere Paketteile werden als Ganzes geteilt, der letzte Schreibvorgang je Teil gewinnt. Rückgängig und Wiederholen wirken nur auf die Änderungen dieses Fensters. Live-Cursor und -Auswahlen, `authToken` und Rückschreiben durch den Besitzer (`onWriteBack`) sind vorhanden; Mitwirkende werden mit dem gemeinsamen ooxml-ui-Präsenzelement angezeigt                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                         | core collab/mapping.test.ts und collab/session.test.ts; viewer-share.test.ts, viewer-collaboration.test.ts, viewer-presence.test.ts; viewer-write-back.ts                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                | Ein gehosteter Server (selbst mitbringen), Zusammenführen innerhalb einer Form (zwei Änderungen einer Zelle behalten einen Wert), inkrementelles Parsen entfernter Änderungen, Kommentare in Threads und live (Kommentare werden in der Datei gespeichert; siehe oben), Rollen über reine Hinweise hinaus (ein Server muss sie durchsetzen). Siehe [Zusammenarbeit](/de/collaboration)                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                     |
| Visuelle Parität mit Visio         | Gemessene Äquivalenz an echten Dokumenten                                                                                                                                                                                                                                    | Nicht hergestellt; echtes Korpus im Vergleich                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                       | 19 Upstream-Zeichnungen werden importiert; sekundäre Vergleiche mit eingebetteten Miniaturen zeigen Lücken                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                               | Vollständige Referenz-Renderings, Schriftarten/Einstellungen, gemessene Treue und manuelle Prüfung                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                         |
| Eckenrundung                       | Gerundete zusammenhängende Geometrie                                                                                                                                                                                                                                         | Teilweise: gerade Linien in beliebigem Winkel, offen oder geschlossen, mit den Radien von Visio                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                     | 31 in Visio 16 aufgezeichnete Umrisse (`corner-rounding-native.test.ts`); analytische Regressionen; fünf Rechtecke aus 60973 und sieben Verbinder (18 zwischengespeicherte Ecken)                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                        | Komprimiertes PolylineTo und Rundung gemischter/gekrümmter Pfade; Live-Neurouting und breiterer nativer visueller Vergleich                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                |
| Zeichnungs-/Seitenmaßstäbe         | Native physische Seiten- und Zeichnungseinheiten                                                                                                                                                                                                                             | Teilweise: Seiten- und Formgeometrie normalisiert; das Einfügen per Zeiger rechnet zurück in Zeichnungszoll                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                         | Core page-scale.test.ts; UI page-scale.test.ts; sechs native Visio-Seiten                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                | Breiteres natives Korpus zu Gruppen/Bildern/Hintergründen; Abhängigkeitsabschluss beim nativen Bearbeiten; Browser-Pixel                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                   |

## Erforderliche Nachweise {#evidence-required}

1. Echte, von Visio erstellte Dokumente und ein repräsentatives Kompatibilitätskorpus.
2. Versionierte Visio-Referenz-Renderings mit Schriftarten/Seiteneinstellungen.
3. Gemessene Vergleiche von Geometrie, Text, Verbindern und Formatvorlagen.
4. Durchgängige Tests zum Bearbeiten, Speichern und Wiederöffnen in Microsoft Visio.
5. Erhalt unbekannter XML-Teile und Beziehungen.
6. Framework-/browserübergreifende Interaktions- und Barrierefreiheitstests.

Warnungen sind nützlich, aber nicht erschöpfend. Das Fehlen von Diagnosen ist keine Garantie für Treue.

## Referenzen {#references}

- [Microsoft file format reference](https://learn.microsoft.com/en-us/office/client-developer/visio/visio-file-format-reference)
- [Introduction to VSDX](https://learn.microsoft.com/en-us/office/client-developer/visio/introduction-to-the-visio-file-formatvsdx)
- [MS-VSDX](https://learn.microsoft.com/en-us/openspecs/sharepoint_protocols/ms-vsdx/50c23601-c943-4ff2-b4a1-02445f52daf0)
- [Engine](https://github.com/ChristopherVR/ooxml), in diesem Repository unter `src/core/visio` implementiert (die Viewer-UI ist `src/ui/src/visio`).

## Erzeugte Diagramme als Master-Instanzen, 2026-10-31 {#created-charts-as-master-instances-2026-10-31}

- **Instanzen der versteckten Master von Visio.** `create-swimlanes` (Datei > Neu-Startvorlagen und die Befehle
  zum Einfügen von Swimlanes) fügt der Zeichnung jetzt CFF Container, Swimlane List, Phase List, Swimlane und Separator hinzu
  (versteckt, `MasterType` 34, `cff-author.ts`), und jede Änderung, die eine
  funktionsübergreifende Seite berührt, versieht Rahmen, Listen, Bahnen und Trennlinien mit diesen Mastern
  (`edit-swimlane-stamp.ts`), einschließlich später eingefügter Bahnen und Trennlinien. Die Seite ist
  mit jedem von ihr verwendeten Master verknüpft.
- **Warum die Seitenbeziehung wichtig ist.** Mit Visio 16 über COM gefunden: Eine Instanz eines Masters,
  zu dem die Seite keine Beziehung hat, wird beim Laden der Seite von Visio stillschweigend verworfen (das gesamte Diagramm
  verschwand). Eingegrenzt über fünfzehn Varianten des Master-Teils, Eintrags, der IDs, Namen und Instanz-
  zellen; nur die Seitenbeziehung war entscheidend. `edit-master-instance.ts` tat dies bereits für
  Schablonen-Drops.
- **Mit Visio 16 verifiziert (COM, schreibgeschützt).** Beide Startvorlagen öffnen sich ohne Reparatur; die Master werden
  als versteckt aufgelistet; Formen heißen `CFF Container.50`, `Swimlane List.51`, `Swimlane.10`, jeweils mit
  dem Master; der Container meldet die beiden Listen als Mitglieder, die Swimlane List meldet die Bahnen
  der Reihe nach, und `User.numLanes`, `visCFFStyle`, `CFFVertical` und `msvSDListDirection` lesen sich zurück.
- **Wie der Editor sie behandelt.** Die Master werden hier erstellt, nicht aus Visio kopiert: Sie enthalten
  die Namen von Visio und die User-Zeilen der Struktur, aber keine seiner Formeln, Geometrie oder Überschriften-
  Teilformen. Jede Instanz behält alle ihre Zellen, sodass die bestehenden Bearbeitungspfade für einfache Formen
  unverändert sind: Der Stempel wird abgehoben, wenn eine Transaktion die Seiten lädt, und vor deren
  Speichern wieder aufgesetzt, und die von diesem Paket geschriebenen Master haben keine Rolle in den Pfaden für von Visio gebaute Diagramme
  (`CffMasterSet.roleOf`), sodass nur `authoredId` und `authoredPart` sie sehen.
- **Weiterhin offen.** Das eigene Add-in von Visio (Swimlane einfügen, Drop-Behandlung), das auf ein vom Editor
  gebautes Diagramm wirkt, wurde nicht geprüft: Es erfordert die Visio-UI, die hier nicht gesteuert wird, und die erstellten
  Master haben nicht die Formeln, auf die dieses Add-in angewiesen sein könnte. Vor dieser Änderung gespeicherte Diagramme erhalten die
  Master nur, wenn sie neu erstellt werden. Phasen (Phase einfügen), Optionen (Titel, Stil, Beschriftungen)
  und die Richtung eines von Visio gebauten Diagramms werden weiterhin abgelehnt, wie zuvor.

## Phasen und Diagrammoptionen, 2026-10-31 {#phases-and-chart-options-2026-10-31}

- **Trennlinie einfügen in einem von Visio gebauten Diagramm.** Die neue Trennlinie ist eine Kopie derjenigen, in deren Phase
  sie fällt (neue IDs und GUIDs, derselbe Master, dieselben `Relationships` zur Phase List) und übernimmt
  den Teil dieser Phase bis zum Ablagepunkt; die vorhandene Trennlinie behält den Rest.
  Die Phase List nennt sie der Reihe nach, die neue zuerst. Die Kopie stammt aus der Beobachtung von Visio 16: Bei
  gesetztem `Application.EventsEnabled` veranlasst das Ablegen eines Separator-Masters über COM das
  Cross-Functional-Add-in (`CFF14`, `/cmd=20001`), die Phase List anzuordnen, und die gespeicherten Dateien liegen
  in `__fixtures__/cross-functional-native-*.vsdx`. Phasen laufen von Kante zu Kante, jede so breit wie ihre
  Phase, mit der Trennlinie an ihrem rechten Rand; nur die erste trägt `FirstHeadingExtend`
  über die Bahnüberschriften. `edit-swimlane-cff.test.ts` spielt das Ablegen nach, und jede Zelle, die Visio
  geändert hat, stimmt überein (der einzige Unterschied ist die Design-Füllung, die das Ablegen übernahm). Ohne Ablagepunkt wird die
  breiteste Phase in der Mitte geteilt; eine Phase wird nie schmaler als 0,4 Zoll.
- **Optionen.** Stil, Titelleiste anzeigen, Trennleiste anzeigen und Bahnbeschriftungen drehen setzen die eigenen
  Zellen von Visio (`visCFFStyle`, `visShowTitle`, `visShowPhase` am Rahmen, `visRotateLabel` an der
  Swimlane List, als einfache Zahlen), und die Instanzen werden aus den Formeln der Master neu berechnet.
  `cff-recalc.ts` löst jetzt `CONTAINERSHEETREF(...)!` und `LISTSHEETREF()!` über die Beziehungen der Form
  auf, liest `INT(INDEX(n,"a;b;c"))` und übernimmt das designbezogene
  `LineWeight` eines Teils aus seiner Gruppe, was die Stilkaskade reproduziert. Im Vergleich mit den
  gespeicherten Dateien von Visio für jede Option: Stil, Phasenüberschriften und das Einfügen von Phasen stimmen in jeder
  Zelle überein; Titelleiste und gedrehte Beschriftungen stimmen überein, außer bei Überschriften-Caches, die eine gemessene Text-
  höhe enthalten (`visHeadingHeight`), und einem Bogenparameter.
- **Geometrie, wie Visios Formeln sie erzeugen.** Das Ausblenden der Titelleiste senkt die Oberkante des Rahmens um die Leiste,
  und nichts sonst bewegt sich; das Ausblenden der Phasenüberschriften hebt die Bahnen (und ihre Formen),
  die Listen und die Trennlinien unter der Oberkante des Rahmens um das Band an und verkleinert den Rahmen und die Phase
  List von unten. Die Phase List und die Trennlinien eines nativen Diagramms stehen weiterhin ein Band oberhalb
  der Bahnen, und die Phase List beginnt weiterhin nach den Bahnüberschriften, wenn Bahnen eingefügt,
  gelöscht oder in der Größe geändert werden (zuvor machte `relayout` beides flach). Der Planer behandelt einen Rahmen ohne
  die Markierungszeile dieses Editors als den von Visio (`swimlane.native`).
- **Vom Editor erstellte Diagramme.** Dieselben Befehle funktionieren und schreiben die Flussdiagramm-Zeilen jetzt als einfache
  Zahlen, und die Swimlane List trägt `visRotateLabel`.
- **Mit Visio 16 verifiziert (COM).** Ein Visio-Diagramm mit drei Phasen, einem Stil, gedrehten Beschriftungen und
  beiden ausgeblendeten Leisten öffnet sich ohne Reparatur; die Phase List meldet ihre Trennlinien der Reihe nach, der
  Container seine beiden Listen, und `visCFFStyle`, `visShowTitle` und `visShowPhase` lesen sich zurück. Eine
  vom Editor erstellte Startvorlage mit zwei benannten Phasen, einem Stil und ausgeblendetem Titel öffnet sich ebenfalls und meldet
  die Phasen der Reihe nach.
- **Weiterhin offen.** Die Richtung eines von Visio gebauten Diagramms bleibt abgelehnt: Visio tauscht die Master "Swimlane
  (vertical)" und "Separator (vertical)" ein (das `USE("Swimlane (vertical)")` des Add-ins), die
  dieser Editor nicht kopiert, und das alleinige Setzen der Zellen für die Listenrichtung bringt nur die Bahnen durcheinander
  (über COM versucht). Phasen, Titelleiste und Phasenüberschriften eines vertikalen, von Visio gebauten Diagramms werden
  ebenfalls abgelehnt: Es stand kein von Visio erstelltes vertikales Diagramm zur Verfügung, um das Listenlayout zu bestätigen. Die Geometrie von Titel
  und Phasenüberschriften wurde aus der Formelkaskade von Visio nach dem Setzen der Zellen übernommen, nicht
  aus dem Menübandbefehl, dessen Dialog für Richtung/Ausrichtung ein automatisiertes Visio blockiert (eine
  Instanz blieb darauf wartend zurück). Gemessene Text-Caches werden nicht neu berechnet.
