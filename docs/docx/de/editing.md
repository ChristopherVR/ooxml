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

Platzhalter folgen der Word-Syntax (`?`, `*`, `@`, `<`, `>`, `[abc]`, `[a-z]`, `[!x]`, `{n,m}`, `( )`-Gruppen und Escape-Sequenzen mit `\`). Bei aktivierten Platzhaltern sind die Optionen für ganze Wörter, Präfix, Suffix und das Ignorieren von Zeichen wie in Word deaktiviert. Unter **Ersetzen durch** fügen `\1` bis `\9` die Gruppen eines Platzhaltermusters und `^&` den gefundenen Text ein.

Die Suche erstreckt sich über benachbarte formatierte Runs. Eine einfache Suche findet keine Treffer über Absätze, Tabellenzellen oder harte Zeilenumbrüche hinweg; `^p` sucht über eine Absatzmarke hinweg. Treffer, die ein Unicode-Graphem trennen würden, etwa einen Teil einer kombinierenden Zeichenfolge oder eines zusammengesetzten Emojis, werden vermieden. Die Kriterien Format > Schriftart, Absatz und Formatvorlage sind im Suchen-und-Ersetzen-Dialog verfügbar, allein oder zusammen mit Text.

Die Suche durchsucht zuerst den Textkörper, dann Kopf- und Fußzeilen (und die Textfelder darin), Fußnoten und Endnoten (und deren Textfelder), die Kommentare und die Textfelder des Textkörpers. Ein Treffer in einer Kopf-, Fußzeile oder Fußnote öffnet deren Editor; ein Treffer in einem Kommentar öffnet den Kommentarbereich bei seinem Thread. **Suchen in** beschränkt die Suche auf einen dieser Bereiche: Hauptdokument, Kopf- und Fußzeilen, Kommentare, Fußnoten, Endnoten oder Textfelder; aufgelistet werden nur die Bereiche, die das Dokument enthält. Das Suchfeld des Navigationsbereichs listet jeden Treffer unter **Ergebnisse** mit seinem Abschnitt und den umgebenden Wörtern auf; wählen Sie einen Treffer aus, um dorthin zu gelangen. Drücken Sie **Escape** im Bereich, um ihn zu schließen und den Tastaturfokus zurück zum Dokument zu geben.

**Ersetzen** ändert den aktuellen Treffer; **Alle ersetzen** ändert die Treffer des Dokuments in einem einzigen rückgängig machbaren Vorgang über alle Abschnitte hinweg. Ein Kommentar ändert sich nur, wenn Sie ihn selbst bearbeiten könnten (Ihr eigener Kommentar in reinem Text). Der Ersetzungstext übernimmt die Formatierung des ersten Zeichens des Treffers. Text außerhalb des Treffers behält seine Formatierung. Im schreibgeschützten Modus funktioniert die Suche; das Ersetzen ist deaktiviert. Die bestehenden Prüfungen zur DOCX-Erhaltung gelten weiterhin, wenn Änderungen rund um nicht unterstützte Quellinhalte exportiert werden.

## Mehrsprachige Dokumente

Absatzrichtung und Textsprache sind getrennte Eigenschaften. Verwenden Sie **Absatzrichtung** für ein Layout von links nach rechts oder von rechts nach links und **Run-Richtung** für eine ausdrückliche Richtungsvorgabe innerhalb eines Absatzes. Die Sprachsteuerelemente speichern die Sprachkennungen von Word für lateinische, ostasiatische und komplexe Schriften. Sprachmetadaten übersetzen keinen Text und installieren keine Rechtschreibprüfung.

Der Editor erhält Unicode-Text, darunter Arabisch, Hebräisch, CJK, kombinierende Zeichen und Emojis. Browserschriften, Textformung (Shaping) und bidirektionales Layout bestimmen die Darstellung auf dem Bildschirm. Diese Steuerelemente stellen weder eine mit Word gleichwertige Typografie für komplexe Schriften noch Seitenumbrüche oder das IME-Verhalten des Betriebssystems her.

Die Wortzählung verwendet die Unicode-Wortsegmentierung des Browsers, wo unterstützt auch die wörterbuchbasierte Segmentierung für Schriften ohne Leerzeichen. Die Zählungen können sich zwischen ICU-Versionen und von Microsoft Word unterscheiden. Ältere Browser verwenden eine weniger genaue Ersatzlösung.

## Integration der Koautorenschaft

Der [Leitfaden zur Zusammenarbeit](/de/collaboration) beschreibt das versionierte Bearbeitungsprotokoll und wie eine Anwendung den gemeinsamen Editor mit ihrer Autorität verbindet. Dies ist eine Integrations-API, kein gehosteter Dienst für die Zusammenarbeit. Zugriffskontrolle, Netzwerk, Speicherung und Wiederverbindungsrichtlinie liegen bei der Anwendung.

## Oberflächensprache

Setzen Sie die Eigenschaft `locale` des gemeinsamen Editors (oder die Prop `locale` des Bindings) auf `en`, `fr`, `de`, `es`, `zh-CN`, `ja` oder `ko`. Regionale und Schriftvarianten werden auf die nächste unterstützte Sprache abgebildet (`fr-CA`, `de-DE`, `es-MX`, `zh-Hans`, `zh-SG`); nicht unterstützte Locales, einschließlich Traditionell Chinesisch (`zh-TW`, `zh-Hant`), fallen auf Englisch zurück. `EDITOR_LOCALES` listet die Codes auf und `normalizeEditorLocale()` bildet jedes Tag auf einen davon ab. Jede Locale definiert jeden Zeichenfolgenschlüssel (zur Kompilierzeit und durch Tests geprüft). Die deutschen, spanischen und vereinfacht chinesischen Zeichenfolgen wurden nicht von Muttersprachlern geprüft. Ein Wechsel der Oberflächensprache erhält das aktuelle Dokument, die Auswahl, den Verlauf zum Rückgängigmachen und die Sprachmetadaten des Dokuments.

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
