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
Briefe schreibst. In die Vorlage schreibst du, wohin die Liste kommt. Das Tool
erstellt daraus ein neues Dokument, du füllst in Word aus, was nur du weisst, und
dann schreibt das Tool die Liste in dein Dokument und macht das PDF. Es weiss
nichts über deine Vorlage oder deine Liste. Für das PDF braucht es Word auf
deinem Computer.

#### Die Vorlage einmal vorbereiten

Tippe **Platzhalter** dort, wo Werte der Liste stehen sollen: die Überschrift
einer Spalte zwischen doppelten geschweiften Klammern, genau wie die Ansicht sie
zeigt, etwa `{{Betreff}}`. Die Zeilen, die sich für jede Zeile der Liste
wiederholen, stehen zwischen einer Zeile mit `{{#je Zeile}}` und einer mit
`{{/je}}`:

```text
{{#je Zeile; Ebene aus Nummer}}
{{Betreff}}                          Formatvorlage Überschrift 1
{{Betreff}}                          Formatvorlage Überschrift 2
{{Text}}                             Formatvorlage deines Textes
{{Ergebnis}}                         Formatvorlage deiner Ergebnisse
{{Nummer}}   [Tab]   {{Zuständig}}   Formatvorlage deiner Verweiszeile
{{/je}}
```

Jede Zeile behält ihre Formatvorlage, Gestaltung und Nummerierung bleiben also
deine.

| Du schreibst | Das Tool macht |
|---|---|
| `{{Betreff}}` | Schreibt den Wert dieser Spalte. Eine Spalte nennst du mit ihrer Überschrift oder ihrem internen Namen. |
| `{{Datum:dd.MM.yyyy}}` | Schreibt ein Datum in diesem Format. Ohne Angabe steht es so, wie Windows ein kurzes Datum schreibt. |
| `{{#je Zeile}}` ... `{{/je}}` | Wiederholt die Zeilen dazwischen für jede Zeile der Liste. In einer Tabelle setzt du das erste in die erste und das zweite in die letzte Zelle einer Zeile, dann wiederholt sich die Tabellenzeile. |
| `{{#je Zeile; Ebene aus Nummer}}` | Eine Nummer wie `4` oder `4.1` wählt die Überschrift: `4` bekommt die Zeile in Überschrift 1, `4.1` die in Überschrift 2. Überschriften, die direkt aufeinander folgen, teilen sich die Zeilen darunter. |
| `{{#je Zeile; sortiert nach Datum, Betreff}}` | Sortiert die Zeilen. Ohne Angabe kommen sie nach ihrer Nummer, sonst wie in der Ansicht. |
| `{{#je Zeile; nur wo Anlagen}}` | Schreibt nur die Zeilen, die in dieser Spalte einen Wert haben, etwa die Zeilen mit einer Anlage. |
| `{{#wenn Status}}` ... `{{#sonst}}` ... `{{/wenn}}` | In einem Block: Die Zeilen vor `{{#sonst}}` werden für eine Zeile der Liste geschrieben, die in dieser Spalte einen Wert hat, die Zeilen danach für eine ohne Wert. `{{#sonst}}` kann wegfallen. |
| `{{#wenn Status ist beschlossen}}` ... `{{#sonst}}` ... `{{/wenn}}` | Dasselbe, aber nach dem Text des Werts gefragt: Die Zeilen vor `{{#sonst}}` werden für eine Zeile geschrieben, deren Wert dieser Text ist. `{{#wenn Anlagen ist nicht n/a}}` gilt für eine Zeile, deren Wert nicht dieser Text ist; eine Zeile ohne Wert ist er auch nicht. Gross- und Kleinschreibung und zusätzliche Leerzeichen zählen nicht, Anführungszeichen um den Text sind freiwillig. |
| `{{#wenn Zeilen}}` ... `{{/wenn}}` | Um einen Block herum: Was dort steht, etwa eine Überschrift, wird nur geschrieben, wenn der Block Zeilen hat. |
| `{{#leer n/a}}` | Ein Text, der in jeder Spalte für «kein Wert» steht. Ein Wert, der genau dieser Text ist, gilt als leer: Er wird nicht geschrieben, eine Zeile, in der nur solche Werte stehen, fällt weg, `{{#wenn Spalte}}` und `nur wo` sehen ihn als leer, und das PDF wird nicht danach durchsucht. Gross- und Kleinschreibung, zusätzliche Leerzeichen und die Art des Bindestrichs zählen nicht. Mehrere Texte trennst du mit `;`. |
| `{{#ohne Erstellt, Geändert}}` | Lässt diese Spalten im Dokument weg. Eine Spalte, die die Ansicht nicht hat, wird ohnehin nicht gedruckt: Das Tool sagt es und macht weiter. |

Auf Englisch heissen die Wörter `{{#each row; level from ...; sorted by ...; only where ...}}`,
`{{/each}}`, `{{#if ...}}` (mit `is` und `is not` für einen Vergleich), `{{#else}}`,
`{{/if}}`, `rows`, `{{#empty ...}}` und `{{#without ...}}`; beide gelten in jeder Sprache der Tools.

`{{#wenn}}`, `{{#sonst}}` und `{{/wenn}}` stehen je in einer eigenen Zeile. Hat ein
Punkt mehrere Zeilen in der Liste, etwa je eine Zeile des Protokolls, bekommt er
seine Überschrift nur einmal: Die Zeilen folgen mit derselben Nummer aufeinander,
und die Zeilen unter der Überschrift werden für jede von ihnen geschrieben. Zeigt
die Überschrift in einer späteren Zeile einen anderen Wert, steht er unter den
Zeilen dieser Zeile.

Für `Ebene aus` braucht die Vorlage keine Überschrift-Formatvorlagen: Zeigen ihre
Zeilen direkt nacheinander die Nummer, sind sie die Überschriften, die erste für
Ebene 1, die nächste für Ebene 2.

- **Leere Werte hinterlassen nichts.** Eine Zeile, deren Platzhalter für eine
  Zeile der Liste alle leer sind, fällt weg, etwa die Zeile eines Ergebnisses,
  wenn es keines gibt. Ein Tabulator am Zeilenende fällt mit weg. Eine
  nummerierte Überschrift bleibt, weil Word sie zählt.
- **Ausserhalb des Blocks** wird ein Platzhalter einmal geschrieben, auch in
  Kopf- oder Fusszeile: `{{Sitzung}}` nimmt den Wert der Zeilen, oder jeden, wenn
  sie sich unterscheiden.
- **Was du von Hand ausfüllst**, bleibt normaler Word-Text oder ein
  Inhaltssteuerelement (Registerkarte Entwicklertools). Das Tool fasst es nicht
  an.
- Ein Text mit **Absätzen und fetten Wörtern** behält sie, wenn sein Platzhalter
  allein in seiner Zeile steht.

#### Felder, die sich selbst ausfüllen

Eine Vorlage hat oft **Felder**: Inhaltssteuerelemente mit einem Titel, etwa
`Nummer`, `Datum`, `Ort` oder `Anwesende`, in die du in Word tippst. Das Tool kann
sie ausfüllen, damit nichts mehr zu tippen bleibt. Die Namen in diesem Beispiel
sind erfunden.

Beim ersten Mal mit einer Vorlage listet das Tool ihre Felder und fragt für jedes,
woher sein Text kommt:

| Quelle | Das Feld bekommt |
|---|---|
| Eine Spalte der Liste | Den Wert dieser Spalte. Gibst du einen Text an, nur was danach steht: `1234` aus `S#1234` bei `#`. |
| Ein fester Text | Den Text, den du tippst. |
| Bei jedem Lauf fragen | Was du bei jedem Lauf tippst, mit der letzten Antwort als Vorschlag: Enter nimmt sie. Bei einem Datum kannst du ein Format angeben; du tippst dann `3.12.2026`, und das Feld sagt `3. Dezember 2026`. |
| So lassen, wie die Vorlage es hat | Nichts: Du füllst es in Word von Hand aus. |

Mehrere Namen in einem Feld, etwa wer anwesend war, trennst du mit `;`: Jeder
bekommt eine eigene Zeile, mit dem Zeichen, mit dem die Zeilen der Vorlage
beginnen, etwa `- `.

Die Antworten liegen in einer kleinen Datei für diese Vorlage, in
`%LOCALAPPDATA%\gbj\office365_tools\fields`. Die Datei gehört zur Adresse der Vorlage,
die du angibst, und wird beim nächsten Mal ohne Nachfrage benutzt. Word öffnet sich
nur, wenn ein Feld so bleibt, wie die Vorlage es hat. Lösche die Datei, um wieder
gefragt zu werden.

Eine verschobene, umbenannte oder kopierte Vorlage hat eine andere Adresse und
darum noch keine Datei. Das Tool sucht zuerst in diesem Ordner. Hat eine früher
gespeicherte Datei jedes Feld der Vorlage, wird sie ohne Frage verwendet, und das
Tool sagt es; ihre Antworten gelten dann auch für diese Vorlage. Haben nur einige
Dateien einige der Felder, oder mehrere alle, listet das Tool sie auf und fragt, welche
gilt oder keine. Nach einem Feld, das die Datei nicht kennt, wird gefragt.

Um die Datei selbst auszufüllen, wähle bei der ersten Frage *Eine Datei öffnen und
selbst ausfüllen*. Jedes Feld steht dort mit leeren Schlüsseln:

```json
{
  "template": "C:\\Vorlagen\\Protokoll.dotx",
  "fields": {
    "Nummer":    { "source": "column", "column": "Sitzung", "after": "#" },
    "Datum":     { "source": "ask", "format": "d. MMMM yyyy" },
    "Ort":       { "source": "text", "text": "Rathaus" },
    "Anwesende": { "source": "ask" },
    "Vorsitz":   { "source": "none" }
  }
}
```

`source` sagt, woher der Text kommt, und der Text selbst steht nie darin:

- `column`: der Wert der Spalte, die in `column` steht; `after` ist freiwillig.
- `text`: der feste Text in `text`.
- `ask`: wird bei jedem Lauf gefragt; `format` ist freiwillig und schreibt ein
  Datum in dieser Form. Die letzte Antwort merkt sich das Tool in `last`.
- `none`: das Feld bleibt, wie die Vorlage es hat.

Steht ein Text dort, wo `source` hingehört, nimmt das Tool ihn als festen Text und
korrigiert die Datei.

#### Der Ablauf

1. Wähle die Word-Vorlage und füge ihre Adresse ein: die Adresszeile des
   Browsers, die Adresse der Datei oder einen Pfad auf deinem Computer. Ein
   Freigabelink (*Link kopieren*) lässt sich nicht öffnen. `<Template>` in
   `list-to-pdf.xml` nennt sie ein für alle Mal.
2. Das Tool liest Vorlage und Ansicht und sagt, was es tun wird: welche Spalten
   sich wiederholen, welche einmal geschrieben werden und welche die Vorlage nicht
   nennt. Nennt ein Platzhalter keine Spalte, sagt es das, listet die Spalten, die
   du verwenden kannst, und fragt nochmals nach der Vorlage.
3. Es erstellt aus der Vorlage ein **neues Dokument**, dort wo auch das PDF
   hinkommt, und schreibt in seine Felder, was [die Felder-Datei](#felder-die-sich-selbst-ausfullen)
   sagt. Ist jedes Feld ausgefüllt, öffnet sich Word nicht. Sonst öffnet es das
   Dokument: Fülle die Felder und leeren Zeilen aus, die noch übrig sind, lass die
   Platzhalter stehen, speichere und schliesse es. Dann drücke Enter. Ist ein Feld
   noch leer, fragt das Tool, ob es weitergehen soll. `q` bricht ab; das Dokument
   bleibt.
4. Hat die Liste von einem Punkt nur Unterpunkte, etwa `4.1` ohne `4`, wirst du
   nach seinem Titel gefragt.
5. Das Tool schreibt die Liste in eine Kopie deines Dokuments und macht das PDF.
   Diese ausgefüllte Kopie bleibt neben dem PDF, du kannst sie also noch in Word
   ändern. Dein Dokument bleibt, wie du es gespeichert hast: Starte das Tool
   nochmals mit seinem Pfad als Vorlage, um die aktuelle Liste nochmals
   hineinzuschreiben.

**Nichts aus der Liste geht verloren.** Jeder Wert jeder Spalte der Ansicht steht
im Dokument, ausser die Vorlage lässt die Spalte mit `{{#ohne}}` weg: Eine Spalte,
die die Vorlage nirgends nennt, steht unter jedem Punkt mit ihrem Namen, und das
Tool sagt es, bevor du etwas ausfüllst. Danach wird das fertige PDF nach jedem
Wert durchsucht, wie er in der Liste steht. Fehlt einer, sagt das Tool welcher und
rät, dich nicht auf die Datei zu verlassen.

Ein Wert, den die Vorlage nicht geschrieben hat, steht auch nicht im PDF. Das Tool
listet ihn mit seiner Zeile (die Nummer der Zeile in der Ansicht, wie SharePoint sie
liefert), dem Titel der Zeile, der Spalte, dem Anfang des Werts und der Adresse des
Listenelements, damit du es öffnen kannst. Der übliche Grund ist ein Platzhalter, der
für diese Zeile versteckt ist, etwa einer in `{{#wenn Spalte}}` für eine Zeile ohne
Wert dort, wenn die Spalte für sie sonst nirgends steht. Zeige die Spalte im Teil
`{{#sonst}}` oder ausserhalb der Bedingung, oder lass sie mit `{{#ohne Spalte}}` weg.
Das PDF selbst wird so gemacht, wie es ist.

Nummeriert Word eine Überschrift anders als die Liste, sagt das Tool es.

**Links bleiben Links.** Der Wert einer Link-Spalte und ein Link in Rich-Text wird
als anklickbarer Link geschrieben, blau und unterstrichen, mit seinem Text oder
seiner Beschreibung. Das PDF macht Word mit seinem eigenen Export, ohne zu drucken,
darum sind die Links auch im PDF anklickbar, und das Tool prüft, dass jeder davon im
PDF steht. Nur Adressen, die mit `http`, `https`, `mailto` oder `tel` beginnen,
werden zu Links; jede andere steht als Text, damit nichts in einer Liste Word eine
Datei öffnen oder etwas ausführen lassen kann. Ein Link in einer Kopf- oder
Fusszeile steht als Text, ein Bild wird zu seiner Beschreibung.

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
