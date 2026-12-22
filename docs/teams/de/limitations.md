# Einschränkungen

OpenTeams befindet sich in der Beta-Phase. Diese Seite listet auf, was es nicht kann, damit Sie
vor dem Einsatz entscheiden können.

## Nicht Microsoft Teams

OpenTeams ist nicht Microsoft Teams, steht in keiner Verbindung zu Microsoft und erhebt keinen Anspruch auf Funktionsgleichheit.
Es implementiert:

- Kanäle, Beiträge mit Antworten und Thread-Bereichen, Reaktionen, Bearbeiten und Löschen nur durch den Autor, Suche und Zähler für Ungelesenes;
- 1:1- und Gruppenchats, jeweils in einem eigenen Raum, dem nur die Mitglieder beitreten können;
- einen Aktivitäts-Feed und Benachrichtigungen in der App (Hinweis, Browser-Benachrichtigung bei geöffnetem Tab, Ton);
- einen Kalender mit Besprechungen, Wiederholungen, Erinnerungen und `.ics`-Export;
- Präsenz: wer online ist, wer tippt, und einen Status, den Sie selbst setzen (verfügbar, beschäftigt, nicht stören, gleich zurück, abwesend, offline) mit optionaler Rücksetzzeit, eine Statusnachricht und automatisch abwesend bei Inaktivität;
- angeheftete Nachrichten in einer Leiste oben im Kanal (jedes Mitglied kann anheften oder lösen);
- Besprechungen in einem Kanal: Audio, Video, Bildschirmfreigabe und Handheben, mit einem Bildschirm vor dem Beitritt;
- Dateien, die in der Unterhaltung als Links geteilt werden, wobei Word-, Excel-, PowerPoint- und Visio-Dateien
  am Namen erkannt werden.

Drücken Sie Strg+Alt+E im Arbeitsbereich, um zur Nachrichtensuche zu springen. Mit Pfeil nach oben und unten wechseln Sie
zwischen den Ergebnissen; Eingabe öffnet die Unterhaltung und setzt den Fokus auf den passenden Beitrag oder die Antwort.
Escape im Suchfeld oder auf einem Ergebnis löscht die Suche und gibt den Fokus an das Feld zurück.
Wenn keine Nachricht passt, meldet der Suchstatus das, ohne den Fokus zu verschieben.
Die Suche gleicht Nachrichtentext, Absendernamen oder freigegebene Dateinamen ab. Dateiinhalte liest sie nicht.
Alt+Umschalt+R setzt den Fokus auf das Eingabefeld der sichtbaren Unterhaltung oder des Threads, entsprechend dem
[Microsoft-Teams-Web-Tastenkürzel](https://support.microsoft.com/en-us/accessibility/teams/keyboard-shortcuts-for-microsoft-teams).
Das Tastenkürzel verschiebt den Fokus nicht aus einem Textfeld oder Dialog und lässt den Entwurf unverändert.
Verlässt jemand den Kanal, während @Erwähnungs-Vorschläge geöffnet sind, behalten die übrigen Optionen eine gültige
Tastaturauswahl, ohne den Fokus aus dem Entwurf zu verschieben.
Das Bestätigen eines Zeichens mit einem Eingabemethoden-Editor veröffentlicht keine Profilstatusnachricht.
Escape während der Zeichenkomposition schließt weder den Profilstatus-Editor noch die Arbeitsbereichs-Einstellungen.
In der Einstellungssuche löscht Escape eine nicht leere Abfrage, ohne den Fokus zu verschieben; ein zweites Escape schließt die Einstellungen.
Mit dem Fokus im Emoji-Auswahlfeld schließt Escape es und gibt den Fokus an Emoji zurück, ohne den Thread zu schließen oder den Entwurf zu ändern.
Beim erneuten Öffnen von Neuer Chat sind die Suche leer und keine Personen ausgewählt.
Die Schaltflächen Beitreten in der Kalenderagenda enthalten die Besprechungszeit, um Besprechungen mit gleichem Titel zu unterscheiden.
Die Anrufliste nennt den Kanal im zugänglichen Namen jeder Schaltfläche Jetzt besprechen und Beitreten.
Das Bearbeiten oder Absagen einer wiederkehrenden Besprechung setzt den Fokus auf die Auswahl des Termins; Zurück führt zur Aktion zurück, die sie geöffnet hat.
Wenn F6 oder Umschalt+F6 einen Nachrichtenbereich betritt, landet der Fokus auf der neuesten Nachricht. Pfeil nach oben und unten
wechseln dann zwischen Nachrichten, ohne die Unterhaltung oder den Thread zu verlassen. Ein Fokusrahmen folgt der
fokussierten Nachricht oder Systemmeldung, auch im Modus für hohen Kontrast. Pfeiltasten auf Nachrichtenschaltflächen
behalten ihr normales Verhalten.
Die Schnellreaktions-Schaltflächen zeigen an, ob Sie diese Reaktion hinzugefügt haben, unabhängig von anderen Personen.
In der Registerleiste eines Kanals bewegen Links und Rechts den Fokus, Pos1 und Ende springen zu den Enden,
und Eingabe oder Leertaste öffnet das fokussierte Register.
Das Entfernen des aktiven geteilten Registers gibt den Tastaturfokus an Beiträge zurück.
In Register hinzufügen führt Zurück den Tastaturfokus zur gewählten App zurück.
Das Archivieren des aktiven Kanals setzt den Fokus auf die Überschrift des Kanals, der an seiner Stelle ausgewählt wird.
In der erweiterten Liste angehefteter Nachrichten schließt Escape die Liste und gibt den Fokus an die Anzahl angehefteter Nachrichten zurück.
Das Lösen per Tastatur gibt den Fokus an die Anzahl zurück, solange andere Anheftungen bleiben, ohne die Liste zu schließen.
Die Schaltflächen für gelesen und ungelesen in der Aktivität beschreiben die Benachrichtigung, auf die sie wirken.
Die Schaltflächen zum Lösen nennen den Autor und die Nachrichtenvorschau oder bei einem reinen Dateibeitrag den Dateinamen.
In der Aktivität zeigt Strg+Alt+U ungelesene Einträge, Strg+Alt+M zeigt @Erwähnungen, und Strg+Alt+K markiert alle
Einträge als gelesen. Diese Tastenkürzel greifen nicht, wenn Sie in einem Feld tippen oder mit einem Dialog arbeiten.
Der Kalender kennzeichnet den heutigen Tag für Hilfstechnologien als aktuelles Datum, wenn er sichtbar ist.
In Gefolgte Threads wird ein Beitrag ohne Text durch den Dateinamen seines ersten Anhangs gekennzeichnet.
Die Schaltflächen zum Lesen und Entfolgen geben Hilfstechnologien den Kanal und die Beitragsvorschau als Kontext.
Wenn das Entfolgen oder Als-gelesen-Markieren eines Threads eine Zeile entfernt, wechselt der Fokus zu einem verbleibenden Thread
oder kehrt zur Überschrift Gefolgte Threads zurück, wenn die Liste leer ist.
Entwürfe ohne Nachrichtentext zeigen den Dateinamen des ersten Anhangs. Dateinamen bleiben nach einem Neuladen erhalten, aber
Dateien müssen vor dem Senden erneut angehängt oder verworfen werden. Die Schaltfläche zum Verwerfen gibt Hilfstechnologien
ihre Unterhaltung und Vorschau als Kontext. Nach dem Verwerfen eines Entwurfs wechselt der Fokus zum nächsten Entwurf
(oder zum vorherigen, wenn Sie die letzte Zeile verworfen haben). Sind keine Entwürfe mehr übrig, wechselt der Fokus zur
Überschrift Entwürfe.

Es implementiert **nicht** Aufzeichnung, Hintergrundunschärfe, Live-Untertitel, Push- oder E-Mail-Benachrichtigungen
(Benachrichtigungen funktionieren nur bei geöffneter App), Einladungen außerhalb des Arbeitsbereichs oder Zusagen (RSVP).

## Inhaltsbereich

Word zeigt eine schreibgeschützte Vorschau; Excel bietet lokales Bearbeiten und das Speichern neuer Kanalkopien,
wenn Speicher konfiguriert ist; Visio nutzt den vorhandenen Viewer.
Es gibt kein gemeinsames Bearbeiten, kein Überschreiben und kein versioniertes Zurückspeichern. PowerPoint öffnet sich in einer
nativen Vorschau; ein Host kann stattdessen eine eingebettete Viewer-Seite bereitstellen. Fehlende Integrationen werden im Bereich gemeldet.
Das Öffnen einer Datei in der Vorschau des Hauptarbeitsbereichs setzt den Fokus auf ihren Dateinamen. Das Laden des Inhalts verschiebt den Fokus nicht erneut.
Das Schließen einer aus Geteilt oder Dateien geöffneten Vorschau setzt den Fokus auf die Zeile dieser Datei zurück oder auf die Suche, wenn die Zeile nicht mehr vorhanden ist.
In einer Präsentationsvorschau bleibt der Fokus auf dem Navigationselement, wenn die erste oder letzte Folie erreicht ist.
Textlesevorgänge sind auf 2 MiB und native Office-Lesevorgänge auf 32 MiB begrenzt. Die Oberfläche gibt es auf Englisch, Deutsch, Spanisch, Französisch, in vereinfachtem Chinesisch, Japanisch und Koreanisch (Eigenschaft `locale`); von Personen geschriebener Text wird nie übersetzt.

Die Dateiansichten unterstützen direktes Hochladen, das Anlegen leerer Excel-Dateien und die Metadatensuche, wenn
Speicher konfiguriert ist. In Geteilt zeigt die aktuelle Sortierspalte Hilfstechnologien ihre Richtung an.
Uploads zeigen einen Beschäftigt-Zustand und erlauben Abbruch und Wiederholen, ohne Byte-Fortschritt.
In Geteilt meldet eine Suche ohne passende Dateien das, ohne den Fokus zu verschieben.
Ein erneuter Versuch im selben Bereich Geteilt verwendet Dateien wieder, deren Upload bereits abgeschlossen war.
Ein abgebrochener Stapel oder ein Upload, der ohne Bestätigung endet, kann Dateien hinterlassen, die an keiner Nachricht
hängen; der Referenzserver entfernt seine unvollständigen Uploads und lässt die hochladende Person oder einen
Moderator den Rest löschen (`DELETE /files/<scope>/<name>`), tut das aber nicht von selbst. Der Referenzserver
beschränkt Dateien privater Chats auf deren Mitglieder und zählt den Speicher pro Workspace; Kanaldateien kann jede
angemeldete Person des Servers lesen. Ordner, Indizierung des Dokumentinhalts und Dateiversionsverlauf sind
nicht implementiert.

Markdown unterstützt Überschriften, Aufzählungen, flache nummerierte Listen, Zitate, umzäunten Code, einfache Hervorhebung, Web-Links, flache Aufgabenlisten, Tabellen auf oberster Ebene und dateirelative Web-Links. Es implementiert nicht das vollständige
CommonMark/GFM, verschachtelte Strukturen oder Referenzlinks. Rohes HTML wird als Text angezeigt.

Websites und HTML-Anhänge nutzen eine Sandbox ohne Same-Origin-, Popup- oder Top-Navigations-
Berechtigung. Manche Websites blockieren das Einbetten oder verlangen Berechtigungen, die diese
Sandbox nicht gewährt. Das externe Öffnen bleibt verfügbar. Definitionen von Datei- und Website-Tabs können in Kanälen
geteilt werden; die Plattform für eingebettete Apps, die Authentifizierung und die Berechtigungen
von Microsoft Teams sind nicht implementiert. Prüfungen auf den Tab-Ersteller laufen
im Client und benötigen eine Serverautorisierung, um durchsetzbar zu werden.

## Sicherheit und Datenschutz

- **Keine Ende-zu-Ende-Verschlüsselung.** Der Chat läuft als Yjs-Updates über Ihren Server, der sie lesen kann
  und speichert. Hochgeladene Dateien werden unverändert gespeichert. Anruf-Medien sind DTLS-SRTP zwischen den Teilnehmern (ein
  TURN-Relay kann sie nicht entschlüsseln).
- **Autorisierung ist Aufgabe des Servers.** Mit Konten prüft der Referenzserver bei jeder Aktualisierung die [Urheberschaft und Moderatorenrolle](https://github.com/ChristopherVR/ooxml/blob/main/viewers/teams/server/README.md#authorship-and-moderators). Ohne Konten bleibt die Benutzer-ID eine Behauptung. Dann prüft nur der Client, und ein manipulierter Client kann alles schreiben, was der Server annimmt.
- **Authentifizierung ist standardmäßig Pflicht.** Der Referenzserver startet nur mit Konten, einem `authenticate`-Hook oder `authorizeSync`; `--insecure-dev` wählt einen offenen Entwicklungsmodus mit Warnung. Mit Konten signiert er Sitzungen für konfigurierte Benutzer (oder Ihre `authenticate`-Funktion) und übernimmt die Benutzer-ID aus der Sitzung; `authorizeSync` kann den Zugriff pro Raum entscheiden. Ein gemeinsames `TEAMS_TOKEN` allein ist ein Geheimnis im Browser, keine Authentifizierung pro Benutzer, und Benutzer-IDs sind Behauptungen. Es gibt kein SSO, kein Zurücksetzen von Passwörtern und keine Zugriffssteuerung für Teams und Kanäle. Siehe [was der Referenzserver nicht kann](/de/server#was-der-referenzserver-nicht-kann). Ein Server mit ausschließlich `authorizeSync` bietet nur Synchronisierung, ohne Anmeldung, Dateien oder Anrufe.
- **Präsenz ist beratend und nicht authentifiziert**, wie jede Yjs-Awareness: Ein Client kann jeden
  Namen angeben.
- Alles, was ein Teilnehmer sendet, wird beim Zurücklesen erneut validiert und als Text dargestellt, nie als Markup.

## Skalierung

- **Mesh-Anrufe** verbinden jeden Teilnehmer mit jedem anderen. Das braucht keinen Medienserver und
  funktioniert für eine Handvoll Personen (die Obergrenze ist standardmäßig 12), nicht für ein Webinar.
- **Der Verlauf wächst.** Der Referenzserver hält einen Snapshot pro Raum und verdichtet ihn beim Laden des Raums und standardmäßig alle 6 Stunden (`TEAMS_COMPACT_INTERVAL_MIN`).
- **Ein Serverprozess.** Der Referenzserver hält Räume im Arbeitsspeicher und skaliert nicht
  horizontal.

## Lokaler Modus und die Live-Demos

`mode: 'local'` nutzt `BroadcastChannel`, sodass sich nur Tabs desselben Browsers auf derselben Website
sehen. Nichts wird an einen Server gesendet, Dateien werden nur per Name geteilt (es gibt keinen Ort zum Hochladen)
und das gemeinsame Dokument wird im `localStorage` dieses Browsers gehalten. Die
[Live-Demos](/de/demos) laufen so, weil GitHub Pages keinen Server hosten kann.

## Anrufe über Netzwerke hinweg

Öffentliches STUN funktioniert in offenen Netzen. Hinter symmetrischem NAT oder strikten Firewalls benötigen Sie einen eigenen TURN-
Server; ohne ihn kommen manche Anrufe nicht zustande. Kameras und Mikrofone erfordern `localhost` oder
HTTPS.
