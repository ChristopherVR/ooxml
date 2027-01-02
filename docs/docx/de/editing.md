# Text bearbeiten

Unter **Einfügen > Seiten** stehen Deckblatt, Leere Seite und Seitenumbruch bereit. Der
Spaltenumbruch befindet sich unter **Layout > Umbrüche**. **Einfügen > Kommentar** öffnet
denselben Kommentar-Editor wie **Überprüfen > Neuer Kommentar**. Unter Windows öffnet **Strg+Alt+M** ihn im fokussierten Dokumenttext. Bei geöffneter Kopf- oder Fußzeile
steht **Mit vorheriger verknüpfen** auf der Kontextregisterkarte. **Einfügen > Symbole** enthält
Formel und Symbol. Onlinevideo unter **Einfügen > Medien** erscheint nur, wenn der Host die Videoseiten benennt, die es einbetten darf (`onlineVideoHosts`); ohne sie ist der Befehl ausgeblendet.

Jedes Framework bindet denselben Web-Component-Editor ein. Befehle, Tastenkürzel, Suche, Sprachmetadaten und Dokumentkonvertierung haben genau eine Implementierung.
Mit **Strg+]** oder **Strg+[** vergrößern oder verkleinern Sie die Schriftgröße um einen Punkt. Jeder markierte Textlauf behält seine eigene relative Größe, und bei leerer Markierung ändert sich nur der als Nächstes getippte Text.

Unter Windows fügen Sie im Editor mit **Strg+Umschalt+Leertaste** ein geschütztes Leerzeichen ein, das die umgebenden Wörter in einer Zeile zusammenhält.
Mit **Strg+Umschalt+Eingabe** fügen Sie unter Windows und mit **Befehl+Umschalt+Return** auf dem Mac einen Spaltenumbruch ein.
Mit **Strg+Umschalt+K** unter Windows oder **Befehl+Umschalt+K** auf dem Mac wenden Sie Kapitälchen an, ohne den Text zu ändern. Wenn der Browser das Tastenkürzel abfängt (Edge unter Windows dupliziert zum Beispiel den aktuellen Tab), verwenden Sie die Option **Kapitälchen** im Schriftart-Dialog.

## Suchen und Ersetzen

Verwenden Sie **Suchen und Ersetzen** oder **Strg+F** (**Befehl+F** unter macOS), solange der Editor den Fokus hat. Geben Sie eine Suchphrase ein und springen Sie mit **Weitersuchen** oder **Vorheriges suchen** durch die Treffer. **Groß-/Kleinschreibung beachten** steuert die Unterscheidung von Groß- und Kleinschreibung. **Erweitern >>** zeigt weitere Optionen: **Nur ganze Wörter suchen**, **Platzhalter verwenden**, **Präfix beachten**, **Suffix beachten**, **Interpunktionszeichen ignorieren** und **Leerzeichen ignorieren**. **Sonderzeichen** fügt Word-Codes (etwa `^p` für eine Absatzmarke, `^t` für einen Tabulator (auch `^9` wird akzeptiert) oder `^?` für ein beliebiges Zeichen) in das fokussierte Feld ein. Mit Escape schließen Sie das Panel und der Fokus kehrt zum Dokument zurück. Bei einer einfachen Suche entspricht Leerraum (`^w`) einer Folge aus Leerzeichen, geschützten Leerzeichen und Tabulatoren. Mit **Platzhalter verwenden** ist er nicht verfügbar.

Ein Treffer in einem Kommentar öffnet den Kommentarbereich und markiert den gefundenen Text in diesem Kommentar.

Platzhalter folgen der Word-Syntax (`?`, `*`, `@`, `<`, `>`, `[abc]`, `[a-z]`, `[!x]`, `{n,m}`, `( )`-Gruppen und Escape-Sequenzen mit `\`). Bei aktivierten Platzhaltern sind die Optionen für ganze Wörter, Präfix, Suffix und das Ignorieren von Zeichen wie in Word deaktiviert. Unter **Ersetzen durch** fügen `\1` bis `\9` die Gruppen eines Platzhaltermusters und `^&` den gefundenen Text ein.

Die Suche erstreckt sich über benachbarte formatierte Runs. Eine einfache Suche findet keine Treffer über Absätze, Tabellenzellen oder harte Zeilenumbrüche hinweg; `^p` sucht über eine Absatzmarke hinweg. Treffer, die ein Unicode-Graphem trennen würden, etwa einen Teil einer kombinierenden Zeichenfolge oder eines zusammengesetzten Emojis, werden vermieden. Die Kriterien Format > Schriftart, Absatz und Formatvorlage sind im Suchen-und-Ersetzen-Dialog verfügbar, allein oder zusammen mit Text.

Die Suche durchsucht zuerst den Textkörper, dann Kopf- und Fußzeilen (und die Textfelder darin), Fußnoten und Endnoten (und deren Textfelder), die Kommentare und die Textfelder des Textkörpers. Ein Treffer in einer Kopf-, Fußzeile oder Fußnote öffnet deren Editor; ein Treffer in einem Kommentar öffnet den Kommentarbereich bei seinem Thread. **Suchen in** beschränkt die Suche auf einen dieser Bereiche: Hauptdokument, Kopf- und Fußzeilen, Kommentare, Fußnoten, Endnoten oder Textfelder; aufgelistet werden nur die Bereiche, die das Dokument enthält. Das Suchfeld des Navigationsbereichs listet jeden Treffer unter **Ergebnisse** mit seinem Abschnitt und den umgebenden Wörtern auf; wählen Sie einen Treffer aus, um dorthin zu gelangen. Drücken Sie **Escape** im Bereich, um ihn zu schließen und den Tastaturfokus zurück zum Dokument zu geben.

**Alle Treffer markieren** markiert alle Treffer im Text des Hauptdokuments gemeinsam, um ihre Formatierung zu ändern, sie zu kopieren (jeden in einen eigenen Absatz) oder sie in einem Schritt zu löschen. Befehle, die genau eine Stelle brauchen, etwa das Einfügen eines Kommentars, verwenden den ersten Treffer. Treffer in anderen Bereichen gehören nicht zur Markierung.

**Ersetzen** ändert den aktuellen Treffer; **Alle ersetzen** ändert die Treffer des Dokuments in einem einzigen rückgängig machbaren Vorgang über alle Abschnitte hinweg. Ein Kommentar ändert sich nur, wenn Sie ihn selbst bearbeiten könnten (Ihr eigener, außer er enthält Felder, nachverfolgte Änderungen, Links oder Textfelder). Der Ersetzungstext übernimmt die Formatierung des ersten Zeichens des Treffers. Text außerhalb des Treffers behält seine Formatierung. Im schreibgeschützten Modus funktioniert die Suche; das Ersetzen ist deaktiviert. Die bestehenden Prüfungen zur DOCX-Erhaltung gelten weiterhin, wenn Änderungen rund um nicht unterstützte Quellinhalte exportiert werden.

## Kommentare bearbeiten {#editing-comments}

**Bearbeiten** bei Ihrem eigenen Kommentar öffnet dessen Text mit Schaltflächen für Fett, Kursiv, Unterstrichen und Durchgestrichen (Strg+B, Strg+I und Strg+U funktionieren ebenfalls) und zeigt den formatierten Text unter dem Feld. Text in einem Link kann bearbeitet und formatiert werden; der Link behält sein Ziel. **Link** gibt dem markierten Text eine Adresse, und steht die Einfügemarke in einem Link, ändert oder entfernt es diesen: Web-, E-Mail-, Telefon- und FTP-Adressen werden angenommen. Ein neuer Kommentar oder eine Antwort wird zunächst als reiner Text geschrieben.

## Kommentare mit Bildern und Tabellen {#comments-with-pictures-and-tables}

Der Kommentarbereich zeigt die Bilder, Diagramme, SmartArt-Grafiken, Formen und Tabellen eines Kommentars und markiert darin einen Suchtreffer. **Bearbeiten** bei Ihrem eigenen Kommentar ändert den Text darum herum. Eine gelöschte Zeile bleibt als leere Zeile stehen, und eine Änderung, die zwei Absätze verbindet, wird abgelehnt, wobei Ihr Entwurf erhalten bleibt. Ein Kommentar mit Feldern, nachverfolgten Änderungen, Inhaltssteuerelementen oder Textfeldern bleibt schreibgeschützt.

## Text in ein anderes Dokument kopieren {#copy-text-to-another-document}

Text, den Sie in einem Dokument kopieren und in ein anderes einfügen, auf derselben Seite oder in einem anderen Browsertab oder -fenster, bringt mit, was zu ihm gehört:

| Im kopierten Text                              | Im anderen Dokument                                                                                                                      |
| ---------------------------------------------- | ---------------------------------------------------------------------------------------------------------------------------------------- |
| Fußnoten und Endnoten                          | Neue Notizen mit demselben Text, derselben Formatierung, Links, Bildern und Tabellen. Die vorhandenen Notizen bleiben.                   |
| Kommentare                                     | Ein neuer Kommentar mit Antworten, Autor und Datum, wenn der gesamte kommentierte Text kopiert wurde. Sonst bleibt der Kommentar zurück. |
| Textmarken                                     | Die Textmarke, wenn sie vollständig kopiert wurde und das Dokument keine mit diesem Namen hat.                                           |
| Formatvorlagen                                 | Die eigene Formatvorlage des Dokuments mit diesem Namen. Eine fehlende wird samt der Vorlagen, auf denen sie basiert, hinzugefügt.       |
| Listen                                         | Eine neue Liste für alle eingefügten Elemente mit demselben Nummerierungsformat.                                                         |
| Nachverfolgte Änderungen, Block-Steuerelemente | Dieselben, mit eigenen IDs.                                                                                                              |
| Formen, Textfelder und Diagramme               | Dieselben, weiterhin bearbeitbar. Ein Diagramm erhält eine neue Arbeitsmappe mit den angezeigten Werten.                                 |

Im selben Dokument ist die Kopie einer Notiz eine neue Notiz, und ausgeschnittener und eingefügter Text behält seine Notiz. Kopfzeilen, Fußzeilen, Notizen und Textfelder können keine Notizen enthalten, daher entfallen die Nummern dort, wie in Word. **Nur den Text übernehmen** fügt die Nummer einer Notiz als Text ein.

Ein Abschnittsumbruch wird nicht kopiert, nur der Text darum herum. Eine Liste schließt sich nie einer des anderen Dokuments an, ein Bildaufzählungszeichen wird zu einem Zeichen, und ein Steuerelement verliert seine Verknüpfung mit Daten in der Herkunftsdatei. Während mehrere Personen ein Dokument bearbeiten, wird eine fehlende Formatvorlage nicht hinzugefügt, und ihr Text ist unformatiert. Eine Tabelle, deren Tabellenformatvorlage das Dokument nicht hat, behält nur die Formatierung ihrer eigenen Zellen.

SmartArt, ein Feld mit Schatten und eine Gruppe mit einem Bild oder Diagramm können im selben Dokument, in einem anderen und in einem anderen Tab eingefügt werden. Ein Link auf einer solchen Zeichnung wird nicht kopiert. Mit Word 2003 gespeichertes WordArt wird nicht in ein anderes Dokument eingefügt. Während mehrere Personen ein Dokument bearbeiten, kann nichts davon aus einem anderen eingefügt und SmartArt nicht kopiert werden. Eine Meldung weist darauf hin. Verwenden Sie für SmartArt Kopieren und Einfügen, nicht das Ziehen mit Strg. Fußnoten, Endnoten und Textfelder nehmen Bilder, Diagramme und SmartArt auf, aber wie in Word keine Formen, Textfelder, Gruppen oder Freihand.

Zwischen Tabs und nach erneutem Laden der Seite übernimmt **Einfügen** im Menüband oder Kontextmenü Fuß- und Endnoten, Kommentare, Textmarken und Listen, wenn der Browser das Zwischenablageformat des Editors bereitstellt. Manche Browser geben mit Strg+C kopierte Inhalte nur über Strg+V vollständig weiter. Wenn nur die Nummer der Fußnote erscheint, machen Sie den Vorgang rückgängig und drücken Sie Strg+V (Befehlstaste+V auf dem Mac).

Die Zusatzdaten entfallen, wenn sie einschließlich der Bilder mehr als etwa 32 Millionen Zeichen umfassen. Bilder außer PNG, JPEG und SVG sowie Zeichnungen, die eine Datei auf Ihrem Gerät nennen, gelangen nicht in einen anderen Tab. Eine Anwendung, die den Editor einbettet, kann dies mit [`copyBetweenWindows`](./api.md) abschalten.

## Felder in eingefügtem und gezogenem Text {#fields-in-pasted-and-dragged-text}

Ein Feld, das eine Datei liest, den Benutzer nennt oder ein Makro ausführt (etwa INCLUDETEXT, INCLUDEPICTURE, LINK, USERNAME oder MACROBUTTON), und das EMBED-Feld eines eingebetteten Objekts werden beim Einfügen zu reinem Text mit ihrem letzten Ergebnis, weil jede Webseite ein solches Feld in die Zwischenablage legen kann. Andere Felder wie PAGE oder REF bleiben Felder.

Felder, die Sie im geöffneten Dokument kopieren, ausschneiden oder ziehen, bleiben Felder, wenn Sie sie dort wieder einsetzen. Der Editor merkt sich ihre genauen Anweisungen, bis das Dokument geschlossen oder neu geladen wird; Text aus einem anderen Dokument oder Programm bringt nie eines mit, das nicht darunter ist. Textkörper, Kopfzeile, Fußzeile und Notiz sind hier getrennt: Ein von einem in den anderen verschobenes Feld hinterlässt sein Ergebnis als Text. Gleiches gilt für ein Feld, dessen Anweisung länger als 65.536 Zeichen ist oder Felder tiefer als acht verschachtelt, und für die ältesten nach 10.000 Feldern oder einer Million Zeichen.

## Barrierefreiheit prüfen {#check-accessibility}

**Überprüfen > Barrierefreiheit überprüfen** öffnet den Bereich Barrierefreiheit. Er prüft Textkörper, Kopf- und Fußzeilen, Fußnoten, Endnoten und Textfelder anhand der Regeln, die Microsoft für Word veröffentlicht: Objekte ohne Alternativtext oder mit einem Dateinamen als solchem, Tabellen ohne Kopfzeile und Inhaltssteuerelemente ohne Titel sind Fehler; Tabellen mit verbundenen, geteilten oder verschachtelten Zellen und schwer lesbarer Text auf seinem Hintergrund (unter 4,5:1) sind Warnungen; ein Dokument ohne Überschriftenformatvorlagen oder Inhaltsverzeichnis erhält einen Tipp. Wählen Sie ein Ergebnis, um dorthin zu springen. Eine Schaltfläche daneben öffnet den Alternativtext oder die Eigenschaften des Steuerelements, aktiviert die Kopfzeile der Tabelle oder gibt dem Text eine lesbare Farbe. Der Bereich prüft während der Bearbeitung erneut, bei einem Dokument, dessen Prüfung lange dauert, nach einer längeren Pause. Ein Ergebnis außerhalb des Textkörpers nennt seine Stelle; die Auswahl öffnet Kopfzeile, Fußzeile, Notiz oder Textfeld in der Entwurfsansicht. Ein Textfeld, das nicht direkt bearbeitet werden kann, wird markiert.

**Alternativtext** (Layout, Bildformat, Formformat und Kontextmenü) beschreibt Bilder, Formen, Diagramme, SmartArt und Freihand. **Als dekorativ markieren** weist Screenreader an, das Objekt zu überspringen, und auch die Prüfung überspringt es; die Beschreibung bleibt in der Datei. Im älteren VML-Format gespeicherte Objekte haben keinen Platz für die Markierung.

Kommentare werden nicht geprüft, ebenso wenig der Kontrast von Text über einem Bild, einem Farbverlauf oder einer Form ohne eigene Füllung. Für die Tabellenstruktur bietet der Bereich keine Korrektur, auch nicht für Tabellen in Kopf- und Fußzeilen und Notizen. Ergebnisse in einem Textfeld haben keine, wenn das Feld nur reinen Text enthält, seinen Text mit verknüpften Feldern teilt, WordArt enthält oder in einer Kopfzeile, Fußzeile oder Notiz steht. Die veröffentlichte Regel zu eingeschränktem Zugriff betrifft rechteverwaltete Dateien, die verschlüsselt sind und hier nicht geöffnet werden können. Hosts können `checkDocumentAccessibility(model)` aus `ooxml-core/docx` für denselben Bericht aufrufen und den Befehl mit der Aktions-ID `check-accessibility` ausblenden.

## Mehrsprachige Dokumente

Absatzrichtung und Textsprache sind getrennte Eigenschaften. Verwenden Sie **Absatzrichtung** für ein Layout von links nach rechts oder von rechts nach links und **Run-Richtung** für eine ausdrückliche Richtungsvorgabe innerhalb eines Absatzes. Die Sprachsteuerelemente speichern die Sprachkennungen von Word für lateinische, ostasiatische und komplexe Schriften. Sprachmetadaten übersetzen keinen Text und installieren keine Rechtschreibprüfung.

### Rechtschreib- und Grammatikmarkierungen {#spelling-and-grammar-marks}

Ohne Korrekturdienst des Hosts markiert die Prüfung des Browsers falsch geschriebene Wörter. Bindet der Host einen an und aktiviert die Prüfung während der Eingabe, markiert Word, was der Dienst findet: eine rote Wellenlinie für Rechtschreibung, eine blaue Doppellinie für Grammatik. Das gerade getippte Wort bleibt unberührt, bis Sie es verlassen.

- Klicken Sie mit der rechten Maustaste auf ein markiertes Wort, oder setzen Sie die Einfügemarke hinein und drücken Sie **Umschalt+F10**, für Vorschläge, **Einmal ignorieren**, **Alle ignorieren** und, sofern der Dienst ein Wörterbuch führt, **Zum Wörterbuch hinzufügen**. Ein Vorschlag ist ein Rückgängig-Schritt und bei aktiver Änderungsverfolgung eine nachverfolgte Änderung.
- **Alt+F7** springt zum nächsten markierten Fehler und öffnet dieses Menü. Screenreader sagen die Markierungen als Rechtschreib- oder Grammatikfehler an.
- **Datei > Optionen > Dokumentprüfung** enthält **Rechtschreibung während der Eingabe überprüfen** und blendet die Markierungen nur für dieses Dokument aus.

Die Markierungen werden nie gespeichert, gedruckt, kopiert oder mit Mitautoren geteilt. Runs mit **Rechtschreibung und Grammatik nicht prüfen**, nachverfolgte Löschungen sowie geschützte oder abgeschlossene Dokumente werden nicht geprüft.

Der Editor erhält Unicode-Text, darunter Arabisch, Hebräisch, CJK, kombinierende Zeichen und Emojis. Browserschriften, Textformung (Shaping) und bidirektionales Layout bestimmen die Darstellung auf dem Bildschirm. Diese Steuerelemente stellen weder eine mit Word gleichwertige Typografie für komplexe Schriften noch Seitenumbrüche oder das IME-Verhalten des Betriebssystems her.

Die Wortzählung verwendet die Unicode-Wortsegmentierung des Browsers, wo unterstützt auch die wörterbuchbasierte Segmentierung für Schriften ohne Leerzeichen. Die Zählungen können sich zwischen ICU-Versionen und von Microsoft Word unterscheiden. Ältere Browser verwenden eine weniger genaue Ersatzlösung.

## Integration der Koautorenschaft

Der [Leitfaden zur Zusammenarbeit](/de/collaboration) beschreibt das versionierte Bearbeitungsprotokoll und wie eine Anwendung den gemeinsamen Editor mit ihrer Autorität verbindet. Dies ist eine Integrations-API, kein gehosteter Dienst für die Zusammenarbeit. Zugriffskontrolle, Netzwerk, Speicherung und Wiederverbindungsrichtlinie liegen bei der Anwendung.

## Oberflächensprache

Setzen Sie die Eigenschaft `locale` des gemeinsamen Editors (oder die Prop `locale` des Bindings) auf `en`, `fr`, `de`, `es`, `zh-CN`, `ja` oder `ko`. Regionale und Schriftvarianten werden auf die nächste unterstützte Sprache abgebildet (`fr-CA`, `de-DE`, `es-MX`, `zh-Hans`, `zh-SG`); nicht unterstützte Locales, einschließlich Traditionell Chinesisch (`zh-TW`, `zh-Hant`), fallen auf Englisch zurück. `EDITOR_LOCALES` listet die Codes auf und `normalizeEditorLocale()` bildet jedes Tag auf einen davon ab. Jede Locale definiert jeden Zeichenfolgenschlüssel (zur Kompilierzeit und durch Tests geprüft). Die deutschen, spanischen und vereinfacht chinesischen Zeichenfolgen wurden nicht von Muttersprachlern geprüft. Die japanischen und koreanischen Zeichenfolgen wurden vollständig gelesen und ihre Begriffe mit den von Microsoft veröffentlichten abgeglichen (24.12.2026), aber kein Muttersprachler hat sie gelesen; siehe [Japanische und koreanische Begriffe](https://github.com/ChristopherVR/ooxml/blob/main/docs/shared/japanese-korean-terms.md). Ein Wechsel der Oberflächensprache erhält das aktuelle Dokument, die Auswahl, den Verlauf zum Rückgängigmachen und die Sprachmetadaten des Dokuments.

## Formatvorlagen erstellen und ändern

Der Formatvorlagenkatalog im Register „Start“ listet die Absatzformatvorlagen des geladenen DOCX auf. Der Editor löst unterstützte Ausrichtung, Richtung, Abstände und Einzüge über die Dokumentstandards und die Vererbungskette der gewählten Formatvorlage auf. Direkte Absatzformatierung hat weiterhin Vorrang. Die Wahl einer Formatvorlage ändert deren Referenz, ohne vererbte Eigenschaften in jeden Absatz zu übernehmen.

Öffnen Sie den Katalog oder Bereich **Formatvorlagen** und wählen Sie **Formatvorlage erstellen**.
Die Formatierung der Auswahl dient als Ausgangspunkt. Sie können Absatz-, Zeichen-, verknüpfte
und Tabellenformatvorlagen erstellen. Über **Ändern** bearbeiten Sie Namen, Basis- und Folgevorlage
sowie grundlegende Schrift- und Absatzformatierung. Änderungen an der Vorlage und ihrer Anwendung
auf die Auswahl lassen sich rückgängig machen und wiederholen.

Beim Speichern werden die Definitionen in die DOCX-Datei geschrieben. Wenn Sie ein geladenes Dokument bearbeiten, bleiben beim Speichern nicht modellierte Kindelemente der Formatvorlagen im ursprünglichen Paket erhalten. Das Erstellen von
Vorlagen ist in lokalen, ungeschützten Dokumenten verfügbar. Eine neue Tabellenvorlage wird auf die
ausgewählte Tabelle angewendet, wenn ihre Struktur bearbeitbar ist. Ihre Absatzformatierung wird
gespeichert und kann im Editor abweichend dargestellt werden.
