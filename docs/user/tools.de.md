# Die O365 Tools im Überblick

Welche Tools es gibt und wie du sie startest. Einzelheiten stehen in den
[ausführlichen Anleitungen](../sandbox/README.md) (nur auf Englisch).

## Drei Arten, die O365 Tools zu benutzen

**Doppelklick auf ein einzelnes Tool.** Für alle, die PowerShell nicht benutzen. Du
bekommst eine Startdatei für ein Tool, zum Beispiel `Check-Upload.cmd`, klickst
doppelt darauf und beantwortest ein paar Fragen. Das Tool startet sofort.

**Doppelklick auf `Office365-Tools.cmd`.** Auch für alle, die PowerShell nicht
benutzen. Diese Datei bekommst du, wenn du mehrere Tools erhältst. Es öffnet sich ein
Fenster mit allen verfügbaren Tools, jedes mit einer kurzen Beschreibung. Klicke das
Tool an, das du starten möchtest. Im Moment sind das **SharePoint-Liste als PDF** und die **Upload-Prüfung**; neue
Tools erscheinen in diesem Fenster von selbst. Unten links kannst du im Feld
**Language / Sprache** die Sprache ändern.

**PowerShell.** Für alles andere. Öffne PowerShell 7 im Ordner des Repositorys und
starte ein Skript, oder benutze die Befehle direkt.

Ist ein Tool fertig, fragt das Fenster, wie es weitergeht: dasselbe Tool
nochmals, das andere, das Hauptmenü oder schliessen. Es schliesst nur, wenn du
schliessen wählst. Du meldest dich einmal an: Die Anmeldung bleibt gespeichert,
solange das Fenster offen ist, und wird entfernt, wenn du es über diese Frage oder
das Menü schliesst. Schliesst du das Fenster mit dem X, bleibt die Anmeldung auf
deinem Computer gespeichert, bis du das nächste Mal richtig schliesst;
`pwsh packaging/Clear-SignIn.ps1` entfernt sie sofort.

## SharePoint-Liste als PDF (Doppelklick)

Druckt eine SharePoint-Liste oder eine ihrer Ansichten als PDF, das du aufbewahren,
verschicken oder ausdrucken kannst. Es liest nur und verändert nie etwas in
SharePoint.

1. Doppelklicke `List-To-Pdf.cmd`. Mit `Office365-Tools.cmd` klickst du im Fenster
   stattdessen auf **SharePoint-Liste als PDF**.
2. Beim ersten Mal fragt es nach einer Adresse. Kopiere sie aus deinem Browser und
   füge sie ein. Es kann die Adresse der Website sein oder einer Seite darin: Kopierst
   du die Adresse der gewünschten Liste, wird daraus die Website genommen und auch die
   Liste, du wirst also nicht nach ihr gefragt. Eine Seite, die keine Liste ist, etwa
   die Startseite der Website, nennt keine Liste, dann wirst du gefragt. Trage die Adresse in `list-to-pdf.xml`
   ein, dann fragt es nicht mehr. Deine Fassung der Datei liegt in
   `%LOCALAPPDATA%\gbj\office365_tools` (füge das in die Adresszeile des
   Explorers ein). Der erste Start legt sie dort an, verschiebt dabei die Datei
   neben dem Starter dorthin, falls es eine gibt, und sagt es. Steht die Website
   in der Datei und ist keine Liste genannt, wirst du trotzdem nach der Adresse
   einer Liste oder einer ihrer Ansichten gefragt; mit Enter wählst du aus den
   Listen der Website.
3. Melde dich mit deinem Geschäftskonto an und wähle dann die **Liste** und die
   **Ansicht** aus nummerierten Listen. Die Ansichten sind die gespeicherten Auswahlen
   dieser Liste, so benannt, wie sie die Ansichtsauswahl in SharePoint zeigt; Enter
   nimmt die Standardansicht. In `list-to-pdf.xml` kannst du stattdessen eine Ansicht
   benennen, dann wird nicht gefragt.
   Die Zeilen kommen in der Reihenfolge der Ansicht. Willst du selbst sortieren,
   nenne die Spalten in `<SortBy>`, die wichtigste zuerst, zum Beispiel
   `Kapitel, Abschnitt`. Zahlen in einem Text werden als Zahlen
   sortiert (2 vor 10), und Zeilen ohne Wert in einer Spalte stehen am Schluss.
   Damit Unterpunkte zusammenbleiben, nenne die Nummernspalte in
   `<GroupByNumber>`: 4, 4.1 und 4.2 stehen dann unter einer Überschrift für 4.
4. Wähle, was daraus werden soll: eine **Tabelle**, wie hier beschrieben, oder
   deine eigene **Word-Vorlage** (siehe unten). `<Format>` in `list-to-pdf.xml`
   erspart die Frage. Für eine Tabelle tippst du, warum du exportierst, oder drücke Enter, um das wegzulassen. Der Grund steht
   auf der ersten Seite.
   Dann fragt es, ob die Breite von Spalten geändert werden soll. Mit `j` siehst du
   jede Spalte mit ihrer Breite, wählst eine mit ihrer Nummer und tippst die neue
   Breite in Millimetern (`40`) oder als Anteil der Seite (`25%`); Enter bei der
   Nummer druckt.
5. Du wirst gefragt, wohin das PDF soll. Enter legt es in
   `Documents\Office365-Tools\Reports` ab; du kannst einen anderen Ordner
   tippen oder die Adresse eines Ordners in einer SharePoint-Dokumentbibliothek
   einfügen, dann wird es dorthin hochgeladen (und auf dem Computer bleibt keine
   Kopie). Ein Ordner in einer Kopie dieser Tools wird abgelehnt, damit nie beim
   Programm landet, was in einer Liste steht. `<OutputFolder>` in
   `list-to-pdf.xml` nennt einen Ort, dann wird nicht gefragt. Der Ordner öffnet
   sich, wenn das PDF fertig ist; eine Datei in SharePoint wird nicht ersetzt, die
   neue bekommt die Uhrzeit an den Namen.

Die erste Seite sagt, was exportiert wurde, wann, von wem (dein Name, aus der
Anmeldung) und warum. Das Papier ist A4 quer; `list-to-pdf.xml` bietet auch A3, A5,
Letter, Legal und Hochformat an. Eine Liste mit vielen Textspalten liest sich auf A3
besser.

So wird jede Art von Spalte gedruckt:

| Spalte in SharePoint | Auf der Seite |
|---|---|
| Einzelne Textzeile, Auswahl, Zahl, Währung, Berechnet | Der Text, wie ihn die Liste zeigt. Mehrere Auswahlwerte sind mit `;` getrennt. |
| Mehrere Textzeilen, einfach | Der ganze Text mit seinen Zeilenumbrüchen. |
| Mehrere Textzeilen, erweiterter Rich-Text | Der Text mit Absätzen, Aufzählungen und Nummern. Links darin sind anklickbar. Emoji werden gedruckt. |
| Datum und Uhrzeit | Das Datum, und die Uhrzeit, wenn es eine gibt. |
| Ja/Nein | Yes oder No. |
| Person oder Gruppe | Der Anzeigename. Mehrere Personen stehen untereinander, ein Name pro Zeile. Der Name öffnet eine E-Mail an die Person; eine Gruppe hat keine Adresse. |
| Nachschlagen, Verwaltete Metadaten | Der Wert, oder die Werte, mit `;` getrennt. |
| Link, Bild | Die Beschreibung, oder die Adresse, wenn es keine gibt. Es ist ein anklickbarer Link. |
| Anlagen, Inhaltstyp | Werden nicht gedruckt, es sei denn, die Ansicht enthält sie. |

Farben aus SharePoint (bedingte Formatierung, farbige Auswahlwerte) werden nicht
übernommen: Die Tabelle hat eine graue Kopfzeile, und jede zweite Zeile ist schattiert.

Jede Spalte ist so breit, wie ihr Inhalt es braucht, eine kurze höchstens 70 mm; die
langen Textspalten teilen sich den Rest der Seite. Aller Text steht auf der Seite:
lange Texte brechen um und können auf der nächsten Seite weitergehen, nichts wird
abgeschnitten. Nach dem Drucken liest das Tool das PDF zurück und prüft, dass jeder
Wert darin steht. Fehlt einer, sagt es das und rät, dich nicht auf die Datei zu
verlassen. Eine Ansicht ohne Zeilen schreibt kein PDF.

Braucht PowerShell 7 (der Starter sagt, wie du es bekommst) und für die Anmeldung die
Anwendungs-ID deiner Organisation. Eine Liste, die jemand in SharePoint nicht lesen
darf, kann nicht gedruckt werden.

### Eine eigene Word-Vorlage

Die Liste kann eine Word-Vorlage ausfüllen, etwa jene, mit der du Protokolle oder
Briefe schreibst. Das Tool weiss nichts über deine Vorlage oder deine Liste: Du
sagst einmal, was wohin kommt. Für das PDF braucht es Word auf deinem Computer.

**Was die Vorlage markieren muss.** Das Tool kann nur Stellen ausfüllen, die die
Vorlage markiert:

| In Word markieren mit | Das Tool kann dort einsetzen |
|---|---|
| Inhaltssteuerelement mit Titel (Registerkarte Entwicklertools) | Eine Spalte, eine Antwort von dir, das heutige Datum oder den Text der Vorlage |
| Textmarke um Zeilen (Einfügen, Textmarke) | Zeilen, die sich für jede Zeile der Liste oder für erfasste Einträge wiederholen; einzelne Zeilen, nach denen jedes Mal gefragt wird |
| Textmarke über Zellen einer Tabellenzeile | Die Zeile, wiederholt |

**Der Ablauf.**

1. Wähle die Word-Vorlage und füge ihre Adresse ein: die Adresszeile des
   Browsers, die Adresse der Datei oder einen Pfad auf deinem Computer. Ein
   Freigabelink (*Link kopieren*) lässt sich nicht öffnen. Die Adresse wird nicht
   gespeichert.
2. Beim ersten Mal fragt das Tool, **wohin die Zeilen der Liste sollen**: in
   welchen Abschnitt oder an das Ende des Dokuments. Ein Abschnitt ist ein Teil
   der Vorlage mit einer Textmarke. Dann, welche seiner Überschriften einen Punkt
   zeigen, getippt als die Nummern, die Word zeigt, etwa `6-7` (es schlägt sie
   vor, wenn die Vorlage einen Punkt mehrmals zeigt), welche Spalte Nummern wie 4 und 4.1 enthält, und für **jede
   Spalte**, wohin sie kommt: in eine dieser Zeilen, unter jeden Punkt mit ihrem
   Namen (Enter) oder nirgends. Deine Vorlage musst du dafür nicht ändern: Die
   Textmarken darin sind die Abschnitte.
3. Danach listet es die Stellen der Vorlage und wo jede Spalte landet. Ein Feld,
   das wie eine Spalte heisst, erhält diese Spalte; nach jedem anderen Feld wird
   gefragt. Tippe die Nummer einer Stelle, um sie zu ändern, `l`, um neu zu
   wählen, wohin die Liste kommt, und Enter, wenn du fertig bist. Bei anderen
   Abschnitten sagst du, welche Zeilen sich wiederholen und was jeder ihrer Teile
   erhält (ein Teil ist, was ein Tabulator trennt, oder eine Zelle einer
   Tabellenzeile), oder nach welchen Zeilen gefragt wird. Ein Punkt, der nur
   Unterpunkte hat, erhält eine Überschrift, nach deren Titel gefragt wird.
4. Deine Zuordnung wird für diese Vorlage und Liste gespeichert und beim nächsten
   Mal angeboten.
5. Beantworte die Fragen zum Lauf; Enter behält, was angezeigt wird. Bei
   erfassten Einträgen lässt du den ersten Teil leer, um aufzuhören.

Die gespeicherten Zuordnungen sind XML-Dateien in
`%LOCALAPPDATA%\gbj\office365_tools\mappings`. Du musst nie eine schreiben; du
kannst jemandem eine Kopie geben. Darin stehen die Spalten deiner Liste, behalte
die Dateien also bei deinen eigenen. Ändern sich Vorlage oder Ansicht, sagt das
Tool, was nicht mehr passt, und fragt erneut danach.

**Nichts aus der Liste geht verloren.** Jeder Wert jeder Spalte der Ansicht
steht im Dokument, ausser du hast die Spalte weggelassen: Eine Spalte ohne
eigene Stelle steht unter ihrem Punkt, und das Tool nennt sie. Danach wird das
fertige PDF nach jedem Wert durchsucht, wie er in der Liste steht. Fehlt einer,
sagt das Tool welcher und rät, dich nicht auf die Datei zu verlassen.

Angeboten werden die Spalten der Ansicht. Die Vorlage bestimmt Gestaltung und
Nummerierung; nummeriert Word eine Überschrift anders als die Liste, sagt das
Tool es. Links in Rich-Text werden zu reinem Text, ein Bild wird zu seiner
Beschreibung.

## Die Upload-Prüfung (Doppelklick)

Prüft einen Ordner **vor** dem Hochladen nach SharePoint und **danach**, ob alles
angekommen ist. Die Prüfung liest nur und verändert nie etwas.

1. Doppelklicke `Check-Upload.cmd`, oder ziehe den Ordner, den du prüfen willst,
   darauf. Mit `Office365-Tools.cmd` klickst du im Fenster stattdessen auf
   **Upload-Prüfung**.
2. Wähle den Ordner und dann, was passieren soll: vor dem Hochladen prüfen, nach dem
   Hochladen prüfen, ob alles angekommen ist, oder beides.
3. Lies den Bericht in `Documents\Office365-Tools\Reports`. Rot heisst: Das musst du
   vor dem Hochladen beheben.

Die Prüfung vor dem Hochladen braucht keine Anmeldung. Für die Prüfung danach
meldest du dich mit deinem Geschäftskonto an.

## Die PowerShell-Tools

Starte jedes Skript so, im Ordner des Repositorys:

```powershell
pwsh ./scripts/<Name>.ps1
```

Skripte, die auf SharePoint zugreifen, brauchen eine Verbindung zu deinem Tenant
(siehe "Vor dem ersten Start" unten). Manche brauchen weitere Angaben, etwa welche
Bibliothek oder Liste; `Get-Help ./scripts/<Name>.ps1 -Full` zeigt sie. Skripte,
die Daten ändern, sagen das in ihrer Hilfe. Wenn sie die Änderung vorab anzeigen
können, kennen sie `-WhatIf`.

| Ich möchte ... | Start | Ändert Daten? |
|---|---|---|
| Eine oder alle Bibliotheken auf Probleme prüfen und Berichte bekommen | `Invoke-LibraryAudit.ps1` | Nein, nur lesend |
| Einen Ordner vor dem Hochladen prüfen, oder ob ein Upload angekommen ist | `Test-Upload.ps1` | Nein |
| Dokumentsätze finden, deren Dateien nicht mehr dieselben Metadaten haben | `Test-DocumentSetSync.ps1` | Nein, nur lesend |
| Die Metadaten jedes Dokumentsatzes auf seine Dateien und Ordner übertragen | `Repair-DocumentSetSync.ps1` | Ja, zuerst `-WhatIf` probieren |
| Jeden fehlenden Dokumentsatz in eine Übersichtsliste aufnehmen | `Sync-DocumentSetRegister.ps1` | Erst, nachdem du eine Plan-Datei freigibst |
| Eine Liste als PDF drucken und prüfen, ob jeder Wert in der Datei steht | `Export-ListToPdf.ps1` | Nein, schreibt ein PDF und einen Bericht |
| Listeneinträge an einem wiederkehrenden Datum anlegen, etwa jeden zweiten Sonntag | `New-ListItemDateSeries.ps1` | Erst, nachdem du eine Plan-Datei freigibst |
| Einen Auswahlwert in jedem Eintrag umbenennen, der noch den alten hat | `Update-SpoFieldValue.ps1` | Ja, zuerst `-WhatIf` probieren |
| Die Spalten einer Liste in eine andere kopieren (nicht Nachschlage-, verwaltete Metadaten- oder berechnete Spalten) | `Copy-ListSchema.ps1` | Nur mit `-Apply` |
| Inhaltstypen und Spalten über ein Menü ansehen und bearbeiten | `Manage-ContentType.ps1` | Ja, nachdem du jede Änderung bestätigst |
| Die Anmeldung für deine Organisation einrichten (Administration, einmalig) | `Register-PnPApplication.ps1` | Registriert eine Anwendung in deinem Tenant |

Jedes Skript beschreibt sich selbst: `Get-Help ./scripts/Test-Upload.ps1 -Full`.

## Vor dem ersten Start

Du brauchst PowerShell 7 und, für alles, was auf SharePoint zugreift, eine
Anwendungs-ID für deine Organisation. Wer deinen Tenant verwaltet, registriert sie
einmal und gibt sie dir. Wie, steht in [Anmeldung](../sandbox/authentication.md)
(nur auf Englisch).

## Sprache

Die O365 Tools sind auf Englisch und Deutsch verfügbar. Siehe [Sprache](language.md).
