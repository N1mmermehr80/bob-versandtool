# Order Desk

_Früher „S4T Versandzentrale“. Programmdatei und Einstellungsordner heißen weiter `BOB-Sendcloud-Versand`._

Holt offene Aufträge direkt aus Speed4Trade CONNECT (oder liest den S4T-Versandexport `GLS_*.csv`), legt ausgewählte Aufträge als DHL-Sendung bei Sendcloud an und meldet die Sendungsnummern an Speed4Trade zurück (bzw. exportiert sie als CSV).

**Programm:** Ordner mit `BOB-Sendcloud-Versand.exe` und Unterordner `_internal` (aus `BOB-Sendcloud-Versand.zip` im Release), z. B. `C:\BOB-Versandtool\`. Keine Installation nötig, gestartet wird die exe im Ordner (am besten per Verknüpfung). Die Ordner-Variante startet in rund 1 Sekunde, weil sie sich nicht bei jedem Start entpacken muss.

## Ablauf

1. **Aus S4T abholen:** Holt alle Aufträge mit Status 130 „bezahlt, Versand offen“ aus Speed4Trade. Alternativ **CSV importieren…** für den S4T-Export.
2. **Prüfen:** Farbe der Zeile beachten (siehe unten). Per Doppelklick lassen sich Adresse, Paketanzahl und Gewicht ändern.
3. **Auswählen:** Kästchen in der ersten Spalte anklicken (oder Leertaste), das Kästchen im Spaltenkopf wählt alle angezeigten aus bzw. ab. Alternativ „Alle auswählen“. Fehlerhafte und zu prüfende Aufträge werden dabei nicht automatisch erfasst. Versendete Aufträge zeigen einen grünen Haken.
   - **Scan abgleichen…** (Kopfleiste): Die gedruckten Aufträge einscannen (PDF) und einlesen. Das Tool erkennt die Namen (bzw. Firmen) auf den Seiten und hakt die passenden Aufträge an. Text kommt aus der Textebene des PDFs, sonst aus der Texterkennung von Windows (Deutsch muss als Texterkennung installiert sein: Einstellungen → Zeit und Sprache → Sprache → Deutsch → Optionen). Vorher zeigt ein Dialog alle Treffer: Seite, Auftrag, Hinweise wie „Name nur ähnlich erkannt“ oder „Name passt auf mehrere Aufträge“ (dann nicht vorangehakt) sowie Seiten ohne Treffer mit dem gelesenen Text. Abgeglichen wird nur über den Namen; bereits angehakte Aufträge bleiben angehakt, versendete werden nur angezeigt.
   - **Sortieren:** Klick auf eine Spaltenüberschrift sortiert aufsteigend (▲), erneuter Klick absteigend (▼), ein dritter stellt die ursprüngliche Reihenfolge wieder her. Leere Werte stehen immer unten.
   - **Einzeln senden:** „Senden ›“ in der Zeile (grau, in der markierten Zeile gelb) oder „Diesen Auftrag senden“ im Detailbereich sendet genau diesen Auftrag (mit derselben Sicherheitsabfrage).
4. **Senden** (Strg+Enter): Der Knopf zeigt die Anzahl („12 Aufträge senden“). Ausgewählte Aufträge an Sendcloud senden. Die Sendungen werden bei DHL angemeldet, die Labels liegen danach zum Drucken im Sendcloud-Panel.
5. **Labels drucken** (Strg+P): Die Label-PDFs werden beim Senden automatisch ins Programm geladen. Hier lassen sie sich gesammelt drucken:
   - **Drucken…** öffnet den Windows-Druckdialog (Drucker, Eigenschaften, Exemplare) und druckt direkt, ohne PDF-Programm. Der gewählte Drucker wird je Format (A6/A4) gemerkt und beim nächsten Mal vorausgewählt. In den Einstellungen (Allgemein → Drucken) lassen sich **Etikettendrucker (A6)** und **Bürodrucker (A4, Pickliste)** fest auswählen; mit „Ohne Druckdialog direkt drucken“ (wird bei der Auswahl eines Druckers automatisch gesetzt) geht der Druck sofort an diese Drucker. Retourenlabels fragen weiterhin.
   - **Als PDF öffnen** zeigt das Sammel-PDF wie bisher im PDF-Programm.
   - Bricht man den Druckdialog ab, bleiben die Labels als ungedruckt markiert.
   - Der Dialog zeigt vorher, auf welchen Drucker Labels und Pickliste gehen. Eingabetaste = Drucken.
   - Nach dem Druck fragt eine blaue Leiste nach: **Erledigt** (erst dann verschwinden gedruckte und exportierte Aufträge aus der Liste), **Nochmal drucken…** (dasselbe PDF, mit Druckerauswahl, z. B. nach Papierstau) oder **Nicht gedruckt** (wieder als ungedruckt markieren). Auch „Als PDF öffnen“ fragt so nach.
   - Auswahl: alle ungedruckten, nur angehakte oder die markierte Zeile
   - Reihenfolge im Sammel-PDF: so, wie die Aufträge vor dem Senden angehakt wurden (auch über mehrere Sendevorgänge). Aufträge ohne Häkchen-Reihenfolge, z. B. von Kollegen gesendet, kommen danach in Listenreihenfolge.
   - Format: A6 für den Etikettendrucker oder A4 für den Bürodrucker (mehrere Labels pro Seite)
   - **Pickliste** (Haken im Druckdialog, wird gemerkt): nach dem Labeldruck kommt eine A4-Liste auf den Bürodrucker – alle Artikel zusammengefasst nach Artikelnummer (Gesamtmenge – über 1 schwarz hinterlegt –, Bezeichnung, alle Auftragsnummern – bei vielen Aufträgen mehrzeilig –, Abhakkästchen) zum Holen aus dem Lager. **Nur Pickliste** druckt sie ohne Labels (z. B. erneut). Die PDFs liegen im Ordner `sammeldruck`.
   - Sendcloud liefert DHL-Labels in einem Sonderformat (~69 × 140 mm). Das Tool setzt sie automatisch formatfüllend auf echtes A6 (105 × 148 mm).
6. **Exportieren** (Strg+E): Sendungsnummern als CSV (`Auftragsnummer;Sendungsnummer`) speichern.

**Sendung erfassen…:** Legt eine Sendung ohne Auftrag aus Speed4Trade oder CSV von Hand an (z. B. Nachlieferung, Ersatzteil an eine Werkstatt): Referenz (vorbelegt mit `M-Datum-Uhrzeit`, frei änderbar), Empfänger, Inhalt, Warenwert, Pakete und Gewicht. Danach läuft sie wie jeder andere Auftrag: Senden, Drucken, Export. Eine Rückmeldung an Speed4Trade gibt es dafür nicht.

**Neue Sendung aus dem Archiv:** In der Sendungsverfolgung eine frühere Sendung auswählen → **Neue Sendung daraus…** (Knopf oder Rechtsklick), z. B. für eine Nachlieferung. Empfänger, Inhalt, Warenwert und Pakete werden übernommen, die Referenz wird `<Auftrag>-2`, `-3` … Die Daten kommen aus der Liste, aus dem gemeinsamen Ordner (erledigte Aufträge ab Version 1.0.19) oder aus Speed4Trade.

**Retourenlabel (DHL):** Rechtsklick auf einen Auftrag oder in der Sendungsverfolgung **Retourenlabel…** → Kundenadresse prüfen, Gewicht und Warenwert angeben. Das Tool erzeugt über die DHL-Retouren-API ein Label (PDF) und einen QR-Code (für Filiale/Packstation), legt beides im gemeinsamen Ordner unter `retouren` ab und öffnet in Outlook einen Entwurf an den Kunden mit beiden Anhängen (Outlook wird direkt angesteuert; geht das nicht, öffnet sich eine neue Mail mit Text und der Ordner zum Hineinziehen der Anhänge). Die Retoure erscheint in der Sendungsverfolgung („Über: Retoure“); dort per Rechtsklick **Retourenlabel öffnen**, **Retouren-Mail an den Kunden erstellen…** (erneut) oder den Ordner öffnen. Nur aus Deutschland, nicht von Packstationen. Einrichtung: Einstellungen → DHL → **Retouren-Abrechnungsnr.** (Verfahren 07) eintragen, neben Retouren-Empfänger-ID **Bei DHL abrufen**, Speichern.

**Alle Aufträge:** läuft als **eigenes Programmfenster** (`Order Desk.exe --auftraege`) mit eigenem Eintrag in der Taskleiste – unabhängig vom Hauptfenster, z. B. dauerhaft auf dem zweiten Bildschirm. Öffnen über den Knopf **Alle Aufträge** im Hauptfenster (ist es schon offen, wird es nach vorn geholt) oder über die Desktop-Verknüpfung „Order Desk – Alle Aufträge“, die beim ersten Start einmal angeboten wird. Zeigt Speed4Trade-Aufträge in jedem Status (offen, Rückstand, versendet/abgeschlossen, storniert); **Zeitraum wählbar: 90 Tage, 1 Jahr oder Alle**. Offene Aufträge stehen immer drin. „Alle“ holt beim ersten Mal die ganze Historie (rund 19.000 Aufträge, einige Minuten), danach alle 5 min nur Änderungen (`last_changed`), einmal pro Woche werden die letzten 90 Tage komplett nachgelesen. Die Liste zeigt höchstens die 2.000 neuesten Treffer, die Suche (Auftrag, Kunde, Ort, Artikel, Sendungs-, eBay- und Rechnungsnummer) findet alle. Aufträge außerhalb des Zeitraums: Auftragsnummer eingeben und Enter. Details zeigen Adresse, Artikel, Pakete, Rechnung/Storno. **Rechnung drucken/per Mail, Neue Sendung daraus und Retourenlabel** führt das Hauptfenster aus (Arbeitsliste, Protokoll, Drucker liegen dort) – ist es nicht offen, wird es nach Rückfrage gestartet. Bei DHL öffnen geht direkt. Beide Fenster verständigen sich nur über 127.0.0.1 mit einem Zufallsschlüssel in `%APPDATA%\BOB-Sendcloud-Versand\ipc_*.json`. Vor einem Update schließt das Hauptfenster „Alle Aufträge“, damit die Programmdateien frei sind. Der Stand liegt nur lokal in `%APPDATA%\BOB-Sendcloud-Versand\s4t_alle_auftraege.json` (Zeitraum und Fensterposition in `alle_auftraege_ansicht.json`). Die Versand-Arbeitsliste bleibt davon unberührt.

**Rechnungen (Speed4Trade):** Rechtsklick auf einen Auftrag mit Rechnung → **Rechnung drucken** (Bürodrucker aus Einstellungen → Drucken; Druckdialog nur, wenn „ohne Druckdialog“ aus ist) oder **Rechnung per Mail…** (Outlook-Entwurf an den Kunden mit der Rechnung im Anhang, zum Prüfen und Absenden; ohne Outlook-Steuerung neue Mail + Ordner). Ist der angeklickte Auftrag angehakt, gilt das für alle angehakten Aufträge mit Rechnung. Die PDF wird jedes Mal frisch über `fetchOrderDocuments` (base64) aus Speed4Trade geholt und nur lokal unter `%APPDATA%\BOB-Sendcloud-Versand\rechnungen\` abgelegt. Druck und Mail stehen im Protokoll.

**Selbstabholer** (Versandart „Selbstabholung“ bzw. eBay-Kennzeichen ISPU) werden beim Abholen aus Speed4Trade übersprungen; bereits vorhandene, unbearbeitete werden aus der Liste genommen.

**✔ Manuell versendet:** Markiert einen Auftrag ohne Sendcloud als versendet, mit oder ohne Sendungsnummer, z. B. bei Abholung. Mit Sendungsnummer erscheint er im Export. Ein zweiter Klick nimmt die Markierung zurück.

**🗑 Löschen** (oder Entf-Taste): Entfernt die angehakten Aufträge aus der Liste, ohne Häkchen die markierte Zeile. Das Label wird dabei **nicht** in Sendcloud storniert. Lädst du später eine Exportdatei, die gelöschte Aufträge enthält, fragt das Tool, ob sie wieder angezeigt werden sollen.

**🔍 Schnellsuche** (Strg+F): Sucht beim Tippen in Auftragsnummer, Name, Firma, Adresse, PLZ, Ort, E-Mail, Artikel und Sendungsnummer. Mehrere Wörter werden UND-verknüpft, z. B. „mazda frunk“. Mit Enter oder Pfeil runter springst du in die Liste, Esc leert die Suche.
- **Filter-Reiter** neben der Suche, jeweils mit Live-Zähler: Alle, Offen, Prüfen, Fehler, Ausgewählt, Rechnung, Versendet, Ungedruckt, Nicht exportiert. **Rechnung** zeigt Aufträge, an denen in Speed4Trade eine Rechnung hängt (Register „Dokumente“ am Auftrag; abgefragt bei jedem S4T-Abgleich über `fetchOrderDocuments`, ohne die PDFs zu laden). Die Rechnungsnummer steht in den Hinweisen und ist durchsuchbar. Stornorechnungen heben Rechnungen auf (je Storno die älteste): Ist alles storniert, zählt der Auftrag nicht als „Rechnung“, in den Hinweisen steht „Rechnung storniert“. Druck und Mail nehmen nur gültige Rechnungen. Der aktive Reiter ist gelb unterstrichen.
- **„Alle auswählen“** gilt bei aktiver Suche oder aktivem Filter nur für die angezeigten Aufträge.

**Tastatur:** Strg+F Suche, Leertaste Haken setzen, Entf löschen, Strg+Enter senden, Strg+P drucken, Strg+E exportieren; alle Knöpfe per Tab erreichbar (Enter/Leertaste löst aus).

**Rechtsklick auf eine Zeile:** Bearbeiten, manuell versendet, Label öffnen, als „nicht gedruckt“ markieren, löschen.

**Arbeitsliste:** Die Liste wird nach jeder Änderung automatisch gespeichert und beim nächsten Start wiederhergestellt.

**Import einer neuen Exportdatei:** Die neuen Aufträge werden der Liste **hinzugefügt**, nichts wird ersetzt.
- Aufträge, die schon in der Liste stehen, behalten ihren Stand und ihre Bearbeitungen.
- **Erledigte** Aufträge werden dabei automatisch aus der Liste entfernt. Erledigt heißt: versendet, Label gedruckt (falls vorhanden) und Sendungsnummer exportiert (falls vorhanden).
- Erledigte und gelöschte Aufträge kommen bei späteren Importen nicht wieder. Bei gelöschten fragt das Tool nach.
- Nach dem Import zeigt eine Meldung, wie viele Aufträge hinzugefügt, schon vorhanden, übersprungen und entfernt wurden.

### Zeilenfarben

Automatisch korrigierte Aufträge bleiben weiß, Details dazu stehen im Hinweisbereich. Eingefärbt werden nur Zeilen, bei denen etwas zu tun ist oder die erledigt sind.

| Farbe | Bedeutung |
|---|---|
| orange | Gewicht nur geschätzt (Radsatz oder Warenwert über 500 €) – bitte prüfen, wird von „Alle auswählen“ nicht erfasst |
| rot | nicht sendbar |
| grün | Label erstellt |
| blau | war schon in Sendcloud vorhanden |
| lila | manuell versendet |

## GEL Express (schwere Sendungen, Radsätze)

Einrichten unter **Einstellungen → GEL**: Depotnummer, Kundennummer, Benutzername und Passwort der GEL-Internetsendungserfassung (service.equicon.de), dazu die Vorgaben Leistung (Standard `2` = Express 48) und Colli (`kg x Länge x Breite x Höhe`, Standard `20x70x70x25`). „Verbindung testen“ meldet sich einmal an. Passwort verschlüsselt pro PC, Depot/Kundennummer/Vorgaben gelten für alle Plätze.

- **Rechtsklick am Auftrag → Über GEL versenden…**: Dialog mit Leistung, Anzahl Colli, Gewicht und Maßen je Colli (alle Colli gleich). Bei einem Radsatz sind 4 Colli vorbelegt. **Bei GEL anlegen** legt die Sendung sofort an, **Nur vormerken** setzt den Auftrag auf GEL – er geht dann mit dem normalen „Senden“ über GEL. „Doch über DHL versenden“ hebt das wieder auf.
- **Avis:** Im Dialog stehen Telefon und E-Mail des Kunden (änderbar, Änderungen gehen in den Auftrag) und die Auswahl **kein Avis / SMS-Avis / E-Mail-Avis** (Vorschlag: E-Mail, sonst SMS). An GEL geht das als Sonderleistung A mit Avis-Typ 20 (SMS, Nummer als +49…) bzw. 21 (E-Mail). Ohne gültige Nummer/Adresse lässt sich der Auftrag nicht senden. Die Telefonnummer kommt aus der Lieferadresse, sonst aus der Rechnungsadresse in Speed4Trade.
- **Europaletten-Tausch:** Im GEL-Dialog die Anzahl leerer Europaletten eintragen, die GEL bei der Zustellung im Tausch mitbringt (0 = kein Tausch, höchstens 99). Geht an GEL in Spalte 23 (FP) der Importdatei, steht im Detailbereich, in der Rückfrage vor dem Anlegen und im Protokoll.
- **Ablauf:** Das Tool meldet sich im Portal an, sucht nach einer schon angelegten Sendung mit der Auftragsnummer als Referenz (60 Tage, keine doppelten Sendungen), lädt eine Importzeile hoch (CSV-Format laut GEL-Beschreibung „Import_Shipment_CSV.pdf“), wertet die Prüfung des Portals aus und speichert. Die Antwort enthält die **GEL-Sendungsnummer**. Danach wird das Etikett geladen (PDF A6, je Colli eine Seite, für den Etikettendrucker) und der Versand an Speed4Trade gemeldet (Versanddienstleister „GEL“).
- Absender ist die Adresse zur GEL-Kundennummer, Frankatur frei. Zustellhinweis = Adresszusatz, Kontakt = Telefon (sonst E-Mail). GEL liefert nach DE, AT, LU, CH.
- Die Sendungsverfolgung im Tool fragt nur DHL ab; GEL-Sendungen stehen dort nicht.
- Technik: Der GEL-Server spricht nur ältere TLS-Verfahren, das Tool lässt dafür SECLEVEL=1 zu (Zertifikat wird weiter geprüft).

## Speed4Trade-Anbindung

Einrichten unter **Einstellungen → Speed4Trade-Anbindung…**: Server-Adresse, Webservice-Benutzer und Passwort. Liegt eine `.env` mit `S4T_IP`, `S4T_Benutzername` und `S4T_Passwort` neben der exe, werden die Werte beim ersten Start übernommen.

- **Abholen:** alle Aufträge im eingestellten Status (Standard 130 = bezahlt, Versand offen). Optional lässt sich auf ein Auftragskennzeichen einschränken. Aufträge, die schon in der Liste stehen, bleiben unverändert.
- **Automatischer Abgleich:** Beim Start und danach alle 5 Minuten holt das Tool im Hintergrund neue Aufträge, ohne Rückfrage. Aufträge, die in Speed4Trade nicht mehr offen sind (z. B. dort von Hand versendet oder storniert), verschwinden aus der Liste, sofern sie hier noch unbearbeitet sind. Angehakte, gesendete oder gerade gesendete Aufträge bleiben stehen. Meldet Speed4Trade einen so entfernten Auftrag später wieder als offen (z. B. weil sein Status dort nur kurz geändert war), kommt er automatisch zurück in die Liste. Versendete und von Hand gelöschte Aufträge bleiben ausgeblendet. Das Ergebnis steht in der Statuszeile. Während Senden oder Drucken läuft, wartet der Abgleich auf den nächsten Durchlauf.
- **Rückmeldung:** Nach dem Senden meldet das Tool den Versand mit Sendungsnummer (DHL) an Speed4Trade. Speed4Trade setzt den Auftrag dann auf „versendet“, beim nächsten Abholen kommt er nicht wieder. Gemeldete Aufträge gelten als exportiert, ein CSV-Export ist für sie nicht mehr nötig.
- **Zurückgesetzter Status:** Der eBay-Abgleich von Speed4Trade setzt gemeldete Aufträge manchmal kurz danach wieder auf 130 (er überschreibt den Status mit einem älteren Stand; z. B. 01.12.2026, 14 Aufträge um 09:01). Findet der Abgleich einen offenen Auftrag, den das Tool schon mit Sendungsnummer erledigt hat und an dem in Speed4Trade bereits eine Sendungsnummer steht, meldet er ihn automatisch erneut als versendet – nur den Status, ohne neue Pakete. Das steht im Protokoll („erneut als versendet gemeldet“) und in der Statuszeile.
- **Fehler bei der Rückmeldung:** Das Label bleibt gültig. Der Auftrag zeigt den Fehler in den Hinweisen, die Meldung lässt sich per **Rechtsklick → An Speed4Trade als versendet melden…** nachholen. Darüber lassen sich auch manuell versendete Aufträge mit Sendungsnummer melden.
- **Gewicht:** Speed4Trade liefert in den Aufträgen kein Gewicht. Es gelten die Regeln unten (Erfahrungswerte, Radsatz-Regel, sonst 2,01 kg).
- **Zertifikat:** Der Server nutzt ein selbst ausgestelltes Zertifikat. Beim ersten „Verbindung testen“ zeigt das Tool den Fingerabdruck zur Bestätigung. Danach gehen die Zugangsdaten nur an genau diesen Server. Ändert sich das Zertifikat, bricht das Tool ab, ohne etwas zu senden, und fragt beim nächsten Test erneut.
- Server, Status, Mandant, Kennzeichen und der bestätigte Fingerabdruck gelten für alle Arbeitsplätze (gemeinsamer Ordner). Benutzer und Passwort bleiben pro PC.

## Mehrere Arbeitsplätze (gemeinsame Liste)

Ohne Server und ohne Adminrechte: Die Liste liegt in einem **Netzwerkordner**, auf den alle schreiben dürfen.

**Einrichten** (an jedem PC einmal):
1. Unter **Einstellungen → Gemeinsamer Ordner** den Pfad eintragen, z. B. `\\server\freigabe\Versand`. Alle müssen **denselben** Pfad verwenden.
2. Das Tool neu starten. Unten links steht dann „Gemeinsame Liste · angemeldet als <Windows-Benutzer>“.
3. Wer zuerst umstellt, wird gefragt, ob die lokale Liste in den Ordner übernommen werden soll.

**So arbeitet die gemeinsame Liste:**
- **Ablage:** Jeder Auftrag ist eine eigene Datei mit Versionsnummer. Änderungen der Kollegen erscheinen nach etwa 4 Sekunden.
- **Senden:** Das Tool reserviert den Auftrag vorher im Ordner. Sendet ein Kollege gerade, steht in der Zeile „wird gesendet… (Name)“. Der Auftrag ist dann für alle anderen gesperrt, und es entstehen keine doppelten Labels. Eine Reservierung verfällt nach 15 Minuten, z. B. nach einem Absturz.
- **Gleichzeitige Änderungen:** Ändern zwei Leute denselben Auftrag gleichzeitig, gewinnt der zuerst Gespeicherte. Der andere bekommt einen Hinweis und sieht den neuen Stand.
- **Import, Löschen, Erledigt:** gelten für alle.
- **Labels:** liegen im Ordner (`labels\`). Jeder kann alle Labels am gemeinsamen Drucker drucken.
- **Protokoll:** je Benutzer in `protokoll\<Benutzer>.csv`.
- **Netzlaufwerk weg:** Unten erscheint ein roter Hinweis. Senden ist dann nicht möglich, Änderungen werden nachgereicht, sobald der Ordner wieder erreichbar ist.

**Pro PC einzeln:**
- Sendcloud-Zugangsdaten
- Absender und weitere Einstellungen
- die eigene Auswahl (Häkchen)

**Netzlaufwerk:** Auf Netzlaufwerken (z. B. `U:\…`) dauert jedes Öffnen einer Datei spürbar (~0,3 s). Das Tool liest deshalb parallel und beim Abgleich nur geänderte Dateien. Bekannte Aufträge werden beim Abholen gar nicht erst in den Ordner geschrieben.

## Gemeinsame Datenbank (statt Netzwerkordner)

Alternativ zum Netzwerkordner kann die gemeinsame Liste in einer Datenbank (Supabase) liegen. Dann braucht kein PC ein Netzlaufwerk. Adresse und öffentlicher Schlüssel (anon) der Datenbank sind nicht im Programm hinterlegt, sondern werden unter Einstellungen → Arbeitsplätze eingetragen.

**Umsatz-Datenbank (S4T-Umsatz):** Im Datenbank-Modus mit Speed4Trade-Anbindung überträgt der Order Desk im Hintergrund Wert und Status geänderter Aufträge (ohne Personendaten) in die Tabelle `s4t_auftraege` – Grundlage für https://bob-db.fix-das.de/umsatz. Die Datenbank sorgt dafür, dass höchstens alle 15 Minuten ein PC abgleicht. Nichts einzurichten; Fehler stehen im Ereignisprotokoll („Fehler melden“). Details: Repo `s4t-umsatz`.

**Einrichten** (an jedem PC einmal): **Einstellungen → Arbeitsplätze → Datenbank** wählen, **Mit Microsoft anmelden** (der Browser öffnet sich), speichern. Das Tool startet neu. Unten links steht „Gemeinsame Liste (Datenbank) · angemeldet als <Name>“.

- **Zugang:** nur Microsoft-Konten, die ein Administrator in der Tabelle `versand_benutzer` freigeschaltet hat. Die Anmeldung bleibt gespeichert (verschlüsselt für den Windows-Benutzer).
- **Gleiches Verhalten wie im Ordner:** Reservierung beim Senden (keine doppelten Labels), Konflikterkennung bei gleichzeitigen Änderungen, Abgleich alle 4 Sekunden.
- **In der Datenbank:** Aufträge, erledigte/gelöschte Aufträge (Archiv), gemeinsame Einstellungen, Protokoll. Labels, Retouren, Gewichts-Erfahrungswerte und die Sendungsverfolgung liegen als Dateien in der Datenbank-Ablage und werden lokal unter `%APPDATA%\BOB-Sendcloud-Versand\datenbank\` gespiegelt.
- **Umstieg vom Netzwerkordner:** Im selben Reiter den bisherigen Ordner eintragen und **Netzwerkordner in die Datenbank übernehmen…** klicken. Kopiert Aufträge, Archiv, Einstellungen, Protokoll, Labels, Retouren und Gewichte. Mehrfaches Ausführen ist unschädlich, Vorhandenes wird nicht überschrieben. Der Ordner bleibt unverändert und kann als Rückweg weiter gewählt werden.
- **Server nicht erreichbar:** wie beim Ordner roter Hinweis unten, Änderungen werden nachgereicht.
- **Datenbankschema:** `supabase/versand.sql` (wiederholt ausführbar).

## Automatische Korrekturen

- Land steht im Export in `STATE CODE` → wird nach `COUNTRY CODE` übernommen.
- Abgeschnittene eBay-E-Mails (`…@members.e`) werden vervollständigt.
- Hausnummer wird aus Straße oder Adresszusatz getrennt.
- Gutschein- und Rabattzeilen kommen nicht ins Paket, ihr Betrag wird aber vom Warenwert abgezogen.
- Mehrere Exportzeilen eines Auftrags werden zu einer Sendung zusammengefasst.

## Gewicht

Das Gewicht wird in dieser Reihenfolge bestimmt:

1. Gewicht aus dem Export, sofern bei allen Artikeln gepflegt. Artikelgewichte unter 50 g gelten als Platzhalter. Fehlt ein Artikelgewicht, ist das Auftragsgewicht (`ORDER WEIGHT`) zu niedrig und wird nur noch als Untergrenze genutzt.
2. Erfahrungswert aus früheren Sendungen desselben Artikels (häufigster Wert der letzten 10 Aufträge). Er wird nur übernommen, wenn er schwerer als das Standardgewicht ist oder mehrere Pakete ergibt.
   - Das Tool speichert nach jedem Label Paketanzahl und Gewicht von Aufträgen mit nur einem Artikel im Ordner `gewichte\` (im gemeinsamen Ordner, sonst unter `%APPDATA%`). Jeder Arbeitsplatz schreibt eine eigene Datei. Das gilt für Sendcloud und DHL direkt.
   - Solange Sendcloud-Schlüssel eingetragen sind, ergänzt das Tool höchstens alle 12 Stunden die Werte aus Sendcloud in `gewichte\sendcloud.json` (beim ersten Mal 3 Jahre). Die Datei bleibt erhalten, auch wenn Sendcloud nicht mehr erreichbar ist.
3. Radsätze (Kompletträder, WKR, Reifengröße im Namen): 4 Pakete à 20 kg.
4. Sonst das Standardgewicht von 2,01 kg (in den Einstellungen änderbar).

Bei mehreren Paketen wird je Paket eine eigene Sendung mit derselben Auftragsnummer angelegt.

## Sicherheit

- **Doppelte Labels:** Vor jedem Anlegen prüft das Tool, ob es zur Auftragsnummer schon eine aktive Sendung gibt. Wenn ja, legt es keine neue an und übernimmt die vorhandene Sendungsnummer.
- **Ablageort:** Unter `%APPDATA%\BOB-Sendcloud-Versand\` liegen:
  - Einstellungen
  - Arbeitsliste (`arbeitsliste.json`)
  - Label-PDFs (`labels\`) und Sammeldrucke (`sammeldruck\`)
  - Protokoll aller Sendungen (`sendungen_log.csv`)
  - Erfahrungswerte (`gewichte\`, ohne gemeinsamen Ordner)
- **Zugangsdaten:** Die Sendcloud-Schlüssel und das Speed4Trade-Passwort werden mit Windows-DPAPI verschlüsselt gespeichert und sind nur für den eigenen Windows-Benutzer lesbar. Beim ersten Start werden sie aus einer `.env` neben der exe übernommen, falls vorhanden.

## Updates und neue Versionen (GitHub)

Das Tool prüft beim Start und danach alle 6 Stunden, ob es auf GitHub eine neuere Version gibt. Wenn ja, erscheint oben ein gelber Hinweis mit **„Jetzt aktualisieren“**:
- Das Paket (ZIP) wird heruntergeladen, mit der Prüfsumme von GitHub verglichen, nach `_update\neu` im Programmordner entpackt und auf Vollständigkeit geprüft.
- Das Tool beendet sich. Die neue Version wartet, bis es zu ist, sichert die alte als `*.alt`, kopiert sich in den Programmordner und startet. Geht dabei etwas schief (z. B. eine Datei ist gesperrt), stellt sie die alte Version wieder her und startet diese.
- `*.alt` und `_update` werden beim nächsten Start aufgeräumt.
- **Umstellung von der Einzel-exe (bis 1.0.6):** Diese Versionen aktualisieren sich zunächst auf die neue Einzel-exe. Die bietet dann „Schnellere Programmversion verfügbar“ an und stellt auf die Ordner-Variante um, im selben Ordner.
- Adminrechte sind nicht nötig, solange der Programmordner für den Benutzer beschreibbar ist (z. B. `C:\BOB-Versandtool`, nicht `C:\Program Files`).
- Die Arbeitsliste bleibt erhalten.

Unter **Einstellungen → Updates** stehen die installierte Version, das Repository und „Jetzt nach Updates suchen“.

### Einmalig einrichten
1. Auf GitHub ein Repository anlegen. Es muss **öffentlich** sein, sonst kann das Tool ohne Zugangsdaten keine Updates abrufen. Der Code enthält keine Zugangsdaten.
2. **Nur den Ordner `tool\`** hochladen, nicht den Projektordner darüber. Dort liegen `.env` mit Passwörtern und `sample\` mit Kundendaten. Die `.gitignore` schließt CSV, PDF, JSON und `.env` zusätzlich aus.
3. In `versand_tool.py` bei `UPDATE_REPO` das Repository eintragen, hier `"N1mmermehr80/bob-versandtool"`. Alternativ trägt jeder es unter Einstellungen → Updates ein.

### Neue Version veröffentlichen
```
git commit -am "Beschreibung der Änderung"
git tag v1.1.0
git push --tags
```
GitHub Actions (`.github/workflows/release.yml`) baut daraus automatisch die Ordner-Variante als ZIP und übergangsweise die Einzel-exe, prüft das Paket, setzt die Versionsnummer aus dem Tag und veröffentlicht ein Release. Ein Testlauf ohne Release (Actions → Release → Run workflow) stellt ZIP und exe drei Tage als Download bereit. Wenige Minuten später bieten alle Arbeitsplätze das Update an. Die Versionsnummer muss dabei steigen, z. B. v1.0.0 → v1.1.0.

## Lokal bauen

`build.bat` ausführen. Voraussetzung: Python 3 mit `pip install pyinstaller pypdf pypdfium2==5.14.0`. Hinweis: Mit der Python-Version aus dem Microsoft Store fehlt in der Ordner-Variante teils `python313.dll` – für Releases baut deshalb GitHub.

Test ohne Oberfläche und ohne Sendungen anzulegen:

```
python versand_tool.py --selftest datei.csv [--history]
```
