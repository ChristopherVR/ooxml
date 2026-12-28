# Meilensteine zur Word-Parität

Status am 2026-10-03 mit dem aktuellen Modell, dem gemeinsamen Editor und den Regressionstests
abgeglichen. Am 2026-10-15 für fortgesetzte Fußnoten, verschachtelte Tabellen, Felder aktualisieren,
das Zeichnen von Diagrammen und bearbeitbare Drucklayout-Seiten überprüft. Gleichwertigkeit mit Microsoft Word ist das Ziel, keine Zusage für
diese Version. Import, visuelles Layout, Bearbeitung, Export, Erhaltung und Barrierefreiheit
müssen jeweils unabhängig nachgewiesen werden. Dass XML erhalten bleibt, beweist nicht, dass es korrekt
dargestellt oder neu berechnet wird.

## Aktuelle Grundlage

Ein einziges `<docx-editor>` implementiert die Oberfläche für sechs Lebenszyklus-Adapter: React, Vue,
Angular, Svelte, Solid und Vanilla. Die gesamte Dokumentlogik gehört nach `ooxml-core/docx`
und seine Layout-/Load-Subpfade; `docx-core` ist ein dünner Re-Export. Gemeinsame Zeichnungs-,
Diagramm-, Mathematik- und Kollaborationslogik gehört in die entsprechenden Kernbereiche.
`ole2` besitzt die alten Binär-Codecs. Ein Verhalten wird einmal im gemeinsamen Editor korrigiert
und dann über jeden Adapter geprüft.

Der derzeit implementierte Umfang umfasst:

| Bereich                     | Verfügbares Verhalten                                                                                                                                                                                                                                 | Nachweis und verbleibende Grenze                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                            |
| --------------------------- | ----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- | ----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| Text und Formatierung       | Bearbeiten, Rückgängig/Wiederholen, Absatz- und Zeichenformatvorlagen, Designschriftarten/-farben, direkte Formatierung, Richtungs-/Sprachmetadaten, Schriftskalierung/-abstand/-position/Unterschneidung und Ligaturen                               | `editor.spec.ts`, `advanced-font-preservation.spec.ts`, `font-advanced-controls.spec.ts`, Kerntests für Formatvorlagen, Designs und Umschalter. Textformung im Browser und Glyphenmetriken von Word können abweichen.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                       |
| Listen                      | Aufzählungszeichen, Nummerierung, Definitionen für Listen mit mehreren Ebenen, mit Überschriften verknüpfte Gliederungen, Regeln zum Neubeginn und Ausrichtung der Listenzeichen                                                                      | `numbering-restart.spec.ts`, `heading-numbering.spec.ts`, `multilevel-list-dialog.spec.ts`, Kerntests zur Nummerierung. Manche mit Formatvorlagen verknüpfte oder benutzerdefinierte Nummerierungen bleiben eingeschränkt.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                  |
| Tabellen                    | Zeilen-/Spaltenbefehle für rechteckige Tabellen, Eigenschaften für Zeilenhöhe/Wiederholung/Umbruch, Standard- und Zellenränder der Auswahl, Zellrahmen sowie einfarbige Schattierung für Zelle/Tabelle                                                | `table-properties.spec.ts`, `table-borders.spec.ts`, `table-shading.spec.ts`, `table-cell-margins.spec.ts`, Kerntests zur Tabellenerhaltung. Verbundene und verschachtelte Tabellen unterstützen Zeilen-, Spalten-, Verbinden- und Teilen-Befehle (an Word angeglichen, siehe [Erhaltung](/de/preservation)); das Einfügen einer Spalte links von oder durch eine verbundene Zelle wird weiterhin abgelehnt; Tabellen mit Zeilenversatz, nachverfolgten Zeilenänderungen oder Inline-Auszeichnungen in Zellen bleiben geschützt. Keine Rahmenstifte pro Seite und kein Editor für Musterfüllungen.                                                                                                                                                                                                                                                                                                          |
| Abschnitte und Textbereiche | Seiteneinrichtung und Umbrüche pro Abschnitt, bearbeitbare Kopf-/Fußzeilen/Notizen, Varianten für erste/gerade/Standardseite, Mit vorheriger verknüpfen, Seitenzahlfelder                                                                             | Browserverträge für Kontext, Varianten, Verknüpfung und Verlauf von Kopf- und Fußzeilen, Kerntests zum Erstellen und Bearbeiten von Textbereichen. Dekorative Kataloge und das vollständige Word-Layout der Textbereiche fehlen noch.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                       |
| Verweise und Überprüfung    | Bearbeitbare Feldergebnisse, Inhalts-/Abbildungsverzeichnis, Beschriftungen/Querverweise, ausdrückliches Felder aktualisieren, Kommentare und Befehle zur Änderungsverfolgung                                                                         | `fields.spec.ts` sowie Tests des gemeinsamen Editors und des Kerns zu Feldern, Beschriftungen, Kommentaren und Überarbeitungen. Nicht unterstützte Feldschalter und die automatische Neuberechnung bleiben eingeschränkt.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                   |
| Bilder und Objekte          | Bilder, unterstütztes Layout für frei positionierte Bilder, Hyperlinks/Lesezeichen, einfache Inline-Textfelder, SmartArt-Anzeige/-Einfügen/-Knoten/-Text/-Layout/-Formatvorlage/-Farbbearbeitung, Bearbeitung von Diagrammen und zugelassenem ChartEx | Gemeinsamer Diagramm-/Schaubild-Kern und Browsertests der Produkte decken Verlauf sowie Speichern und erneutes Öffnen in sechs Bindings ab. Der Formatbereich bietet unterstützte Effekte, 3D für Formen, Text, Musterfüllung, Analyse, Datenpunkte und Achsentitel; die Zuordnung von Bildmedien, weitere Kombinationsfälle und originalgetreue Typografie und Effekte bleiben eingeschränkt. SmartArt verwendet den neutralen Interpreter mit ausdrücklichem Fallback und konservativ erzeugten 2D-Caches; Formatvorlagen/Farben ändern behalten Knotenüberschreibungen. Weitere native Formatvorlagen, komplexe 3D- und Rich-Text-Erstellung sowie Zeichnungen in Seitentextbereichen sind noch unvollständig. Semantische Prüfungen zum erneuten Öffnen in Word/Excel sind im [gemeinsamen Lieferverzeichnis](https://github.com/ChristopherVR/ooxml/blob/main/docs/project/parity-done.md) festgelegt. |
| Datei und Einstellungen     | Datei > Start, Informationen/Eigenschaften, Neu/Öffnen/Speichern/Speichern unter/Exportieren/Drucken; Anzeigesprache, Design, Überprüfungsautor, Einstellungen für Rechtschreibung/Lineal/Markierungen/Miniaturansichten                              | `file-tab.spec.ts`, `document-properties.spec.ts`, Tests für Backstage und Fensterrahmen. Einstellungen gelten für diese Editorsitzung; zuletzt verwendete Dateien sowie Konto- und Cloudfreigabe fehlen. Schutz für Formulare, nur Lesen, nur Kommentare und nur nachverfolgte Änderungen wird durchgesetzt (`form-fields.spec.ts`); die Liste erlaubter Formatvorlagen bei Formatierungseinschränkungen bleibt erhalten, wird aber nicht durchgesetzt.                                                                                                                                                                                                                                                                                                                                                                                                                                                    |
| Suche und Koautorenschaft   | Unicode-fähiges Suchen und Ersetzen mit Platzhaltern und Format-Kriterien, autoritätsbasierte Schrittsynchronisierung und Cursor anderer Teilnehmer                                                                                                   | Tests für Suche/Controller und Zusammenarbeit sowie die lokale Demo zur Koautorenschaft. Die Suche deckt den Textkörper und die übrigen Textbereiche ab, noch nicht Kommentare, Textfelder in Textbereichen oder den Suchdialog des Hosts (nur Textkörper). Netzwerk, Berechtigungen, Speicherung und die Abstimmung gemeinsamer Speichervorgänge liegen beim Host.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                         |

Diagramme in Zeichnungsgruppen erscheinen im Editor, im Drucklayout und in exportierten PDFs.

Sieben Anzeigesprachen stehen zur Verfügung: Englisch, Französisch, Deutsch, Spanisch,
vereinfachtes Chinesisch, Japanisch und Koreanisch. Dies ist die Lokalisierung der Oberfläche, getrennt von der Dokumentsprache
und der Rechtschreibung. Die Rechtschreibprüfung verwendet den Dienst des Browsers; eine mitgelieferte,
mit Word gleichwertige Grammatik- oder Korrekturhilfe gibt es nicht.

Importierte Inline- und abgesetzte Formeln werden jetzt über natives MathML mit
`ooxml-core/math` dargestellt. **Einfügen > Formel** fügt neue Formeln aus LaTeX oder dem Katalog hinzu, und die
ausgewählte Formel lässt sich bearbeiten. Eine importierte, nicht bearbeitete Formel behält ihr ursprüngliches
OMML, wenn der umgebende Text bearbeitet und gespeichert wird. Nicht unterstützte Formelvorschauen zeigen einen sichtbaren
Hinweis. Das Drucklayout zeichnet Formeln als SVG aus dem gemeinsamen Boxmodell von `ooxml-core/math`
(der Platzhalter `[Equation]` erscheint nur, wenn kein gezeichnetes Objekt verfügbar ist); das
bildet das Formellayout von Word nicht nach.

Das Drucklayout und das PDF zeichnen auch alte EQ-Felder ohne gespeichertes Ergebnis. Sie
unterstützen Überstreichungen und verwenden den gemeinsamen Formel-Renderer für Brüche, Quadrat- und
indizierte Wurzeln, zentrierte Arrays, Standardklammern und Rahmen. Diese Strukturen lassen sich
ineinander verschachteln. Beim Speichern bleiben die Feldcodes erhalten. Eigener Abstand und eigene
Ausrichtung von Arrays, verschachtelte Überstreichungen, gemischte Operandenformatierung und weitere
Schalter bleiben eingeschränkt.

Reine Text-Phonetikhilfen von Word (`w:ruby`) bleiben beim Bearbeiten des Absatzes zusammen.
Die API `editRubyText` aktualisiert die Lesung oder den Basistext über formatierte Runs hinweg.
Drucklayout und PDF berücksichtigen die Anhebung der Lesung und alle fünf horizontalen Ausrichtungen
und verteilen die Zeichen bei Bedarf auf die schmalere Ebene. Seitliche Lesungen (`rightVertical`)
stehen rechts vom Basistext. Kana und Bopomofo bleiben aufrecht, lateinischer Text wird
im Uhrzeigersinn gedreht. Hilfen mit Feldern oder Zeichnungen werden noch nicht unterstützt.
Das Drucklayout kombiniert und
dreht außerdem ostasiatische Runs, passt gruppierten Text an eine angegebene Breite an und
reserviert Platz für Betonungszeichen.

Das Drucklayout paginiert bereits über `ooxml-core/docx/layout`, einschließlich
Abschnitten/Spalten, Zusammenhalteregeln, Aufteilung von Tabellenzeilen, wiederholten Tabellenüberschriften,
Fußnoten, Kopf-/Fußzeilen, Seitenfeldern und unterstützten frei positionierten Bildern. Die
Hauptbearbeitungsfläche bleibt fortlaufend, und auch die Seiten des Drucklayouts sind bearbeitbar: Cursor,
Auswahl und IME laufen über die ProseMirror-Eingabe des Editors und werden auf die Seiten gezeichnet
(`print-editing.spec.ts`, `print-cursor.spec.ts`). Kopfzeilen, Fußzeilen, Fußnoten und Endnoten
werden direkt auf den Seiten bearbeitet (Doppelklick auf eine Kopf- oder Fußzeile; Klick auf den Text einer Notiz),
und frei positionierte Bilder lassen sich dort auswählen (siehe die [Liste der fertigen Paritätsarbeiten](https://github.com/ChristopherVR/ooxml/blob/main/docs/project/parity-done.md)). Horizontale und vertikale Verbindungen lassen sich bearbeiten, auch in wiederholten Tabellenüberschriften und in Zellen, die auf der nächsten Seite fortgesetzt werden (`print-table-editing.spec.ts`). Die Cursorplatzierung an Zeilen- und Seitengrenzen ist heuristisch. Die Paginierung ist eine Annäherung.

**Tabellenentwurf** und **Tabellenlayout** erscheinen, wenn die Auswahl in eine Tabelle gelangt. Bei rechteckigen
Tabellen im Textkörper bieten die Register integrierte Formatvorlagen, Dokumentformatvorlagen, Optionen für Tabellenformatvorlagen,
Zellschattierung und Rahmen, Zeilen- und Spaltengrößen, AutoAnpassen, Zellausrichtung, Ränder,
wiederholte Überschriften, positionsbezogene Formeln, Text- und Zahlensortierung sowie die Umwandlung in Text.
Die Vorschauen der Formatvorlagen nähern den Katalog von Word an. **Rahmen übertragen** wendet den Stift auf
vorhandene Kanten an. Freihändiges **Tabelle zeichnen** und der **Radierer** sind nicht verfügbar. Formelergebnisse
werden beim Einfügen zwischengespeichert. Siehe `table-tabs.spec.ts`,
`table-cell-alignment.spec.ts` und die Kerntests zur Tabellenbearbeitung.

Seitenlayout und PDF verwenden die AutoAnpassen-Regeln von Word für führende und nachgestellte Lücken (Twips, Prozentwerte und Lücken ohne Breite), für verbundene Zellen, deren bevorzugte Breite von der ihrer Spalten abweicht, und für prozentuale Spalten neben anderen. Eine linksbündige automatische Tabelle im Kompatibilitätsmodus 15 kann den zusätzlichen Platz eines negativen Einzugs nutzen. Automatische und prozentuale Spalten einer in eine feste Tabelle verschachtelten Tabelle brauchen noch Arbeit. Der Zellenabstand (`w:tblCellSpacing`) wird so bemessen und gezeichnet, wie Word ihn speichert und exportiert, und lässt sich in den Tabelleneigenschaften festlegen.

Zwischenablagebefehle in der Symbolleiste und im Kontextmenü behalten unterstützte HTML-Formatierungen und Tabellen im Textkörper und in den Textbereichen (`formatted-clipboard.spec.ts`); Browser-APIs, die nur Klartext liefern, funktionieren weiterhin. Externes HTML garantiert nicht die Erhaltung nicht unterstützter OOXML-Eigenschaften oder -Objekte. Eine eingefügte Tabelle behält Rahmen, Spaltenbreiten, Zeilenhöhen, Zellenränder, Abstand, Schattierung und Ausrichtung, aus diesem Editor, aus Word, von einer Webseite oder aus einer Tabellenkalkulation; ein Muster wird zu einer einfarbigen Fläche, und eine schwebende Position wird nicht übernommen. Nach dem Einfügen aus Word stellt Strg und dann K, M oder T die ursprüngliche Formatierung wieder her, führt die Formatierung zusammen oder behält nur den Text. Inhalte einfügen kann auch RTF verwenden. Word 16 hat Browserbeispiele mit den gewählten Absatzformatvorlagen, einer Fußnote und einem eingebetteten Bild wieder geöffnet (`word-paste.spec.ts`). Ein ganzes Word-Feld bleibt ein Feld; Felder, die Dateien abrufen oder Befehle ausführen, Formularfelder und von der Auswahl angeschnittene Felder fügen ihr Ergebnis ein. Ein innerhalb des geöffneten Dokuments kopiertes oder gezogenes INCLUDETEXT-, USERNAME-, MACROBUTTON- oder EMBED-Feld bleibt dort ein Feld; zwischen Textkörper und Kopfzeile, Fußzeile oder Notiz hinterlässt es sein Ergebnis als Text. Formatierung zusammenführen folgt der Beschreibung von Microsoft: Hervorhebungen auf einem Teil des Textes bleiben, und die Formatierung vor der Einfügemarke wird übernommen. In einem Dokument kopierter Text bringt seine Notizen, Kommentare, Textmarken, Formatvorlagen, Listen und Zeichnungen in ein anderes mit, auch in einem anderen Browsertab (`copied-notes.spec.ts`, `copied-between-windows.spec.ts` und [Text in ein anderes Dokument kopieren](/de/editing#copy-text-to-another-document) zu den Grenzen). Auch Kopf- und Fußzeilen und Notizen übernehmen Formatvorlagen und Bilder; die Notizen aus Words eigenem HTML bleiben dort Text, und die von in diesem Editor kopiertem Text entfallen, wie in Word. Inhalte einfügen bietet ein kopiertes PNG- oder SVG-Bild an. Bilder, die Word nur über einen lokalen Pfad referenziert, können nicht wiederhergestellt werden.

## Nächste Umsetzungsprioritäten

Dies ist die einzige aktuelle Liste offener Arbeiten. Die [Liste der fertigen Paritätsarbeiten](https://github.com/ChristopherVR/ooxml/blob/main/docs/project/parity-done.md) hält die
Einzelheiten und Grenzen jeder bereits gebauten Funktion fest.

1. **Zuverlässiges Layout.** Die Seiten des Drucklayouts sind bearbeitbar (Cursor, Auswahl, IME und
   Textbereiche). Offen sind die Cursorplatzierung an Zeilen- und Seitengrenzen, Silbentrennung (Seiten mit intelligenter Silbentrennung unterscheiden sich noch in den Glyphenpositionen), Text zwischen mehreren Bildern in einer Zeile, automatische Tabellenanpassung, frei positionierte Objekte in Tabellenzellen,
   Textfeldlayout, vertikaler und ostasiatischer Text, komplexe Schriften und Schriftersetzung,
   jeweils gemessen an von Word dargestellten Referenzen.
2. **Dokumenterhaltung bei umfangreicheren Bearbeitungen.** Zellen verbinden und teilen sowie Zeilen- und
   Spaltenbefehle sind vorhanden. In den Tabelleneigenschaften lassen sich die linke, zentrierte und rechte Tabellenausrichtung festlegen und der linke Einzug rechteckiger linksbündiger Tabellen bearbeiten. Offen sind kontextbezogene Formatierung für verbundene oder verschachtelte Tabellen, modellierte Überarbeitungen der Tabellenstruktur (`cellIns`, `cellDel`,
   `cellMerge`, `tblPrChange`, `trPrChange`, `tcPrChange`), die Tabellen, die weiterhin
   abgelehnt werden (`gridBefore`/`gridAfter`, `hMerge`, Zeilen-SDTs, Inline-Auszeichnungen in Zellen),
   identitätsbewusstes Rückgängigmachen und Tests zum Speichern und erneuten Öffnen sowie die Abdeckung der formatierten Zwischenablage über
   Absätze, Zellen und Textbereiche hinweg. Der Import alter `.doc`-Dateien beschränkt sich auf den Text des Hauptteils und braucht
   Tabellen, Kopfzeilen, Bilder, Felder und Formatierung.
3. **Zeichnungen und eingebettete Objekte.** SmartArt, klassische Diagramme und die Bearbeitung zugelassener ChartEx
   laufen auf dem formatneutralen Kern und gemeinsamen `ooxml-ui`-Elementen. Kataloge für SmartArt-Formatvorlagen und -Farben
   sowie zugelassene erzeugte 2D-Caches sind implementiert. Als Nächstes folgen weitere native Formatvorlagen, komplexe
   Typografie/3D, das Erstellen von Bildbeziehungen und Formen über voreingestellte Geometrie hinaus. Jedes davon wird erst ergänzt, wenn die Verträge von Modell, Parser, Layout und
   Serialisierer das Quellpaket erhalten. UI-Steuerelemente bleiben in `ooxml-ui`
   und Framework-Adapter im Viewer.
4. **Breite der Word-Erstellung.** Word kann Formatvorlagen über das Menüband **Start** erstellen und ändern, und
   der DOCX-Export schreibt Formatvorlagenkataloge, latente Formatvorlagen und Designänderungen. **Entwurf** bietet einen gemeinsamen
   Katalog aktueller und historischer Designnamen, benannte benutzerdefinierte Farb- und Schriftartenschemas mit
   vom Host verwalteter Wiederverwendung, Steuerelemente für den Absatzabstand und Standardwerte für neue leere Dokumente. **Nach
   Designs suchen** importiert eigenständige `.thmx`-Paletten, Schriftarten und Formatmatrizen, einschließlich Dateien,
   die PowerPoint 16 gespeichert hat. PowerPoint 16 hat einen Export über **Aktuelles Design speichern** per COM angewendet und
   die erwartete Akzentfarbe zurückgegeben.
   Der Katalog **Effekte** zeigt DrawingML-Effektformatvorlagen, und Word-Formen zeichnen gewöhnliche äußere und
   innere Schatten, Leuchteffekte und weiche Kanten. Genaue historische Designwerte, Designvarianten und zugehörige
   Ressourcen sowie die Darstellung von Spiegelungen, Effekt-DAGs und 3D-Formatvorlagen sind noch offen. Die integrierten Namen
   folgen dem [Word-Katalog „Entwurf“](https://support.microsoft.com/en-gb/word/training/design-and-edit-in-word)
   und dem [dokumentierten historischen Katalog](https://learn.microsoft.com/en-us/answers/questions/4838663/office-2013-themes-missing).
   **Sendungen** unterstützt Briefe, Verzeichnisse, Umschläge und voreingestellte Etikettenbögen, lokale oder vom Host
   bereitgestellte Empfänger, native Adress- und Grußzeilenfelder, interaktive Seriendruckabfragen, Ausgabe als DOCX und zum Drucken
   sowie E-Mail-Entwürfe oder Zustellung durch den Host. Benutzerdefinierte Etikettenformate, druckerspezifische
   Einzugseinstellungen für Umschläge und vollständige regionale Adress- und Grußformate sind noch offen.
   **Überprüfen > Vergleichen** vergleicht zwei DOCX-Dateien oder das aktuelle Dokument mit einer Datei, zeigt die Änderungen in einer
   Vorschau und exportiert eine separate Kopie mit nachverfolgten Änderungen. Word 16 und alle sechs Bindings nehmen
   deren Überarbeitungen an und lehnen sie ab (`e2e/docx/compare-documents.spec.ts`). Dokumente kombinieren und genaue
   Änderungsgrenzen auf Zeichenebene sind noch offen.
   **Verweise** kann einen Index, Zitate, ein Literaturverzeichnis und ein Rechtsquellenverzeichnis aus
   Word-Feldern und Dokumentquellen erzeugen. Das Browser-Testbeispiel für Verweise lässt sich in Word 16 erneut öffnen und behält
   nach `Fields.Update` denselben sichtbaren Ergebnistext. Word fügt Absatz- und Abschnittstrennzeichen ein,
   wenn es die Blockfelder neu erzeugt. Weitere Literaturverzeichnisformate, gemeinsame Quellen, genaue Endpunkte von
   Lesezeichen, gemischte Formatierung im Rechtsquellenverzeichnis und seltenere Feldschalter sind noch offen.
   **Layout**, **Bildformat** und **Formformat** bieten Befehle zum Anordnen für Bilder und Formen.
   **Bildformat** wendet alle 28 Bildformatvorlagen an, legt einen Rahmen und einzelne Effekte fest, passt Helligkeit,
   Kontrast, Farbe und Transparenz an, setzt das Bild zurück und ändert seine Größe proportional.
   Die im Browser gespeicherten Änderungen lassen sich in Word 16 wieder öffnen (`e2e/docx/picture-drop-wrap.spec.ts`).
   Hintergrund entfernen, vollständige Kataloge für künstlerische Effekte und Farben, Komprimieren, Ersetzen, Bildlayout
   und die direkte Formatierung von VML-Bildern sind noch offen. Die vollständige Zuschneide-Parität (Word-Zuschneidegriffe, Auf Form zuschneiden, Zuschnitt in Prozent oder Länge) bleibt ebenfalls offen.
   Positionsvorgaben funktionieren in Entwurf, Weblayout und Drucklayout. Ausrichten, Gruppieren und der Wechsel
   zwischen festen und mitbewegten Ankern brauchen weiterhin das Drucklayout. Das
   Gruppieren von Bildern oder formatierten Objekten, vertikal angeordnete Tabellenzellen im
   Drucklayout und im PDF sowie eine breitere Abdeckung von an der Seite verankerten Objekten sind noch offen.
   Weitere offene Arbeiten sind das Neuberechnen von IF-, `=`-, DOCPROPERTY- und INCLUDE-Feldern sowie **Suchen und Ersetzen** in Kommentaren, Textfeldern in Textbereichen und im Suchdialog des Hosts sowie die Barrierefreiheitsprüfung bleiben offen. Nicht unterstützte importierte Inhalte müssen
   sichtbar bleiben oder ausdrücklich gekennzeichnet und erhalten werden.
5. **Produktionsprüfung und Integration.** Korrekturdienste, Vergleich/Schutz
   und Anwendungsspeicherung als ausdrückliche Verträge ergänzen. Abdeckung für verschiedene Browser,
   Tastatur/Sprachausgabe, große Dokumente und gleichzeitige Bearbeitung vervollständigen, bevor
   eine Zuverlässigkeit auf dem Niveau eines Ersatzes beworben wird.

## Dokumentansichten

Das Register **Ansicht** und die Statusleiste bieten **Entwurf**, **Drucklayout**, **Weblayout**, **Lesemodus**,
**Gliederung** und **Fokus**. **Weblayout** fließt über die Breite des Editors und zeigt die
Seitenfarbe des Dokuments. Entwurf und Weblayout verwenden die Regeln des Drucklayouts für die vertikale Ausrichtung frei positionierter Bilder und Formen und schätzen die Seitengrenzen aus der Höhe des fließenden Texts. **Lesemodus** lässt den Textkörper in eine oder zwei Spalten pro
Bildschirm fließen, mit Seitenschaltflächen und Tastaturnavigation. Escape kehrt zur
vorherigen Editoransicht zurück. **Fokus** blendet das Menüband und die umgebenden Bereiche aus und
lässt das aktuelle Layout bearbeitbar.

**Gliederung** zeigt Überschriften der obersten Ebene und Textblöcke. Sie unterstützt das Filtern nach Ebenen,
das Erweitern und Reduzieren von Zweigen, Textformatierung und die Anzeige nur der ersten Zeile, rückgängig machbare
Änderungen der Gliederungsebene und das Verschieben benachbarter Überschriftenzweige innerhalb eines Abschnitts.
Änderungen der Ebene erhalten die vorhandene Formatvorlage des Absatzes. Befehle für die Gliederungsstruktur
sind nicht verfügbar, während Änderungen nachverfolgt werden, gemeinsam bearbeitet wird oder ein eingeschränktes
Dokument bearbeitet wird. **Lesemodus** verwendet das Spaltenlayout des Browsers und zeigt den Hauptteil an.

## Abnahme für Word-Gleichwertigkeit

Ein eingechecktes Korpus aus in Word erstellten DOCX-Dateien mit von Word dargestellten Referenzseiten
und semantischen Erwartungen aufbauen. Es umfasst gewöhnliche Geschäftsdokumente und schwierige
Fälle: mehrere Abschnitte, komplexe Tabellen, verknüpfte Textbereiche, nachverfolgte Änderungen, Felder,
frei positionierte Zeichnungen, SmartArt/Diagramme/Formeln, RTL/CJK, Schriftersetzungen und große
Dateien. Wo hilfreich, mit einem anderen Renderer gegenprüfen, aber Word ist die primäre
Referenz für das genannte Ziel.

Für jede unterstützte Funktion wird verlangt:

- Importdiagnosen und erwartetes Modell bzw. erwarteter Text, einschließlich nicht unterstützter Inhalte.
- Bearbeitung in der Oberfläche, Rückgängig/Wiederholen, Auswahl und Tastaturverhalten in allen sechs Bindings.
- Exportvalidierung, erneutes Öffnen in Word und in diesem Editor sowie Prüfungen, dass nicht betroffene
  Teile, Beziehungen, Inhaltstypen und undurchsichtiges Quell-XML unverändert bleiben.
- Seitenzahlen, Zeilen- und Formpositionen sowie visuelle Vergleiche mit festgehaltenen
  Toleranzen. Ein bestandener Serialisierertest belegt keine visuelle Parität.
- Abdeckung von Barrierefreiheit, Zwischenablage und IME; Browser- und Schriftversionen werden
  mit den visuellen Referenzen festgehalten, damit Abweichungen untersucht werden können.

Das Word-Referenzkorpus, seine Neuerzeugung und seine aktuellen Ergebnisse stehen unter
[Verifizierung](/verification) (Englisch).

Die bestehenden Word-COM-Prüfungen, die in der [Liste der fertigen Paritätsarbeiten](https://github.com/ChristopherVR/ooxml/blob/main/docs/project/parity-done.md) dokumentiert sind,
validieren bestimmte exportierte Eigenschaften. Sie sind nützliche Nachweise für diese Fälle,
aber kein vollständiges Vergleichskorpus dargestellter Dokumente und kein Beweis vollständiger Parität.

## Freigabekriterien

Die CI-Prüfungen des Repositorys, die Browserverträge der Frameworks und unabhängige Prüfungen
gepackter Nutzer ausführen. Eine veröffentlichte Kernversion verwenden, temporäre `file:`-Abhängigkeiten
vor dem Commit zurücksetzen und kopierte Kern- oder Binärlogik ablehnen. Keine nicht unterstützte
Funktion darf stillschweigend verschwinden. Bekannte Annäherungen in Oberfläche und Dokumentation festhalten und
für jede Zusage über eine Fähigkeit einen Nachweis verlangen.

Die [Liste der fertigen Paritätsarbeiten](https://github.com/ChristopherVR/ooxml/blob/main/docs/project/parity-done.md) hält implementiertes Verhalten und seine
Grenzen fest. [Text bearbeiten](/de/editing) und [Zusammenarbeit](/de/collaboration) beschreiben die
aktuellen Integrationsverträge.
