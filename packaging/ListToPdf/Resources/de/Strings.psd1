@{
    # Texte von "SharePoint-Liste als PDF", Deutsch: der Startteil
    # (Start-ListToPdf.ps1) und das Skript, das druckt (Invoke-ListToPdf.ps1).
    # Ein Schlüssel pro Text; jeder Schlüssel gibt es in beiden Sprachen
    # (tests/Unit/Language.Tests.ps1 prüft das). {0}, {1} sind Platzhalter und
    # müssen in beiden Sprachen vorkommen. Ein Text über mehrere Zeilen wird
    # Zeile für Zeile gezeigt.
    #
    # Diese Datei bleibt UTF-8 mit Byte-Order-Mark: Windows PowerShell 5.1 liest
    # eine Datei ohne sie als ANSI und macht aus einem Umlaut Zeichensalat.

    'Tool.ListToPdf.Title'               = 'SharePoint-Liste als PDF'
    'Tool.ListToPdf.Description'         = 'Druckt eine SharePoint-Liste oder eine ihrer Ansichten als PDF, mit allem Text, den Links und den Personen.'

    # -- Start-ListToPdf.ps1 ---------------------------------------------------
    'ListPdf.Prompt.YesNo.DefaultYes'    = '[J/n]'
    'ListPdf.Prompt.YesNo.DefaultNo'     = '[j/N]'

    'ListPdf.Setup.Missing.Title'        = 'Ein Teil des Tools fehlt.'
    'ListPdf.Setup.Missing.Body'         = 'Nicht gefunden: {0}

Wenn du ein ZIP mit allem darin bekommen hast, wurde es wahrscheinlich
nur geöffnet statt entpackt: Entpacke den ganzen Ordner und starte es von
dort. Sonst starte es einfach nochmals; es holt sich eine frische Kopie.'

    'ListPdf.Settings.Unreadable.Title'  = '{0} konnte nicht gelesen werden.'
    'ListPdf.Settings.Unreadable.Body'   = '{0}

In der Datei stimmt etwas nicht - meistens fehlt eine spitze Klammer, oder
das schliessende Tag einer Einstellung passt nicht zum öffnenden.
Öffne die Datei im Editor und suche danach, oder lösche sie: Beim
nächsten Start wird eine frische angelegt.'

    'ListPdf.Settings.WrongFile.Title'   = '{0} ist keine Einstellungsdatei dieses Tools.'
    'ListPdf.Settings.WrongFile.Body'    = 'Die Datei muss mit <ListToPdf> beginnen und mit </ListToPdf> enden.'

    'ListPdf.Settings.Unknown.Title'     = 'In der Datei steht eine Einstellung, die ich nicht kenne.'
    'ListPdf.Settings.Unknown.Body'      = 'Unbekannt: {0}

Bekannte Einstellungen: {1}
Prüfe die Schreibweise - Gross- und Kleinschreibung zählt.'

    'ListPdf.Settings.Choice.Title'      = 'Die Einstellung <{0}> muss eine dieser sein: {1}.'
    'ListPdf.Settings.CurrentValue'      = 'Aktuell steht da: {0}'

    'ListPdf.Site.Question'              = 'Auf welcher SharePoint-Website liegt die Liste?'
    'ListPdf.Site.Help'                  = 'Kopiere die Adresse aus deinem Browser und füge sie hier ein. Es kann die
Adresse der Website sein (https://contoso.sharepoint.com/sites/team) oder
einer Seite darin, etwa der gewünschten Liste: Daraus wird die Website
genommen, und die Liste auch, wenn sie genannt ist. Rechtsklick fügt in
dieses Fenster ein.'
    'ListPdf.Site.Prompt'                = 'Adresse'
    'ListPdf.Site.Shown'                 = 'Website:  {0}'

    'ListPdf.SignIn.Missing.Title'       = 'Zum Drucken einer Liste musst du dich anmelden, und mir fehlen dafür Angaben.'
    'ListPdf.SignIn.Missing.Needed'      = 'Es fehlt noch:
'
    'ListPdf.SignIn.Missing.SiteUrl'     = '    <SiteUrl>       die Adresse der SharePoint-Website, beginnend mit
                    https:// (trage sie in list-to-pdf.xml ein)'
    'ListPdf.SignIn.Missing.ClientId'    = '    Anwendungs-ID   die Anwendung, mit der sich deine Organisation anmeldet.
                    Gesucht wird in dieser Reihenfolge:
                      1. <ClientId> in list-to-pdf.xml
                      2. die Umgebungsvariable gbj_client_id
                      3. das Standardprofil in config\profiles.json'
    'ListPdf.SignIn.Missing.Footer'      = '
Die Adresse kannst du selbst holen: Öffne die Website im Browser und
kopiere, was in der Adressleiste steht. Die Anwendungs-ID ist eine Zeile,
die hat, wer dir dieses Paket geschickt hat.'

    'ListPdf.ClientId.Found'             = 'Anwendungs-ID: {0}'
    'ListPdf.ClientId.From.Settings'     = 'aus list-to-pdf.xml'
    'ListPdf.ClientId.From.Environment'  = 'aus der Umgebungsvariable gbj_client_id'
    'ListPdf.ClientId.From.Profile'      = 'aus dem Standardprofil in config\profiles.json'

    'ListPdf.Pwsh.Missing.Title'         = 'PowerShell 7 ist auf diesem Computer nicht installiert.'
    'ListPdf.Pwsh.Missing.Body'          = 'Es ist ein kostenloser Download von Microsoft und das Einzige, was fehlt.

Installiere es einmal: Öffne das Startmenü, tippe cmd, drücke Enter und füge ein

    winget install --id Microsoft.PowerShell

oder lade es von https://aka.ms/powershell-release herunter.
Starte dann dieses Tool nochmals.'

    'ListPdf.Pnp.Title'                  = 'Zum Anmelden fehlt noch eine Komponente: PnP.PowerShell.'
    'ListPdf.Pnp.Body'                   = 'Es ist ein von Microsoft veröffentlichtes PowerShell-Modul, etwa 100 MB,
das einmal nur für dein Konto installiert wird. Es braucht Internet.'
    'ListPdf.Pnp.Question'               = 'Jetzt installieren? (dauert ein paar Minuten)'
    'ListPdf.Pnp.Declined.Title'         = 'Ohne Anmeldung kann keine Liste gedruckt werden.'
    'ListPdf.Pnp.Declined.Body'          = 'Um die Komponente später zu installieren, in PowerShell 7:

    Install-Module PnP.PowerShell -Scope CurrentUser'
    'ListPdf.Pnp.Installing'             = 'Installiere. Das dauert ein paar Minuten und sagt nichts, solange es arbeitet ...'
    'ListPdf.Pnp.Failed.Title'           = 'Die Komponente konnte nicht installiert werden.'
    'ListPdf.Pnp.Failed.Body'            = 'Meistens fehlt der Internetzugang, oder eine Vorgabe der Firma verbietet
das Installieren von PowerShell-Modulen. Zeige das, wer dir das Paket
geschickt hat.'
    'ListPdf.Pnp.Installed'              = 'Installiert.'

    # -- Invoke-ListToPdf.ps1 --------------------------------------------------
    'ListPdf.Run.Choice.Prompt'          = 'Nummer [{0}]'
    'ListPdf.Run.Choice.Invalid'         = 'Bitte tippe eine Nummer zwischen 1 und {0}.'

    'ListPdf.Run.Folder.Title'           = 'Das PDF kann nicht nach {0} geschrieben werden.'
    'ListPdf.Run.Folder.Hint'            = 'Wähle mit <OutputFolder> in list-to-pdf.xml einen anderen Ordner, oder prüfe, ob du dort schreiben darfst.'
    'ListPdf.Run.Target.Question'        = 'Wohin soll das PDF?'
    'ListPdf.Run.Target.Help'            = 'Enter: {0}. Oder tippe einen Ordner, oder füge die Adresse eines Ordners in einer SharePoint-Dokumentbibliothek ein.'
    'ListPdf.Run.Target.Prompt'          = 'Ordner oder Adresse'
    'ListPdf.Run.Target.Inside.Title'    = '{0} liegt in einer Kopie dieser Tools.'
    'ListPdf.Run.Target.Inside.Hint'     = 'Was in einer Liste steht, darf nicht beim Programm landen ({0}). Wähle einen anderen Ort.'
    'ListPdf.Run.Target.NotFolder.Title' = 'Das ist kein Ordner in einer Dokumentbibliothek: {0}'
    'ListPdf.Run.Upload.Uploading'       = 'Hochladen nach SharePoint ...'
    'ListPdf.Run.Upload.Done'            = 'Hochgeladen: {0}'
    'ListPdf.Run.Upload.Failed.Title'    = 'Das Hochladen hat nicht geklappt.'
    'ListPdf.Run.Upload.Failed.Kept'     = 'Das PDF liegt hier, lade es von Hand hoch: {0}'

    'ListPdf.Run.Connecting'             = 'Melde mich an bei {0} ...'

    'ListPdf.Run.Address.Site'           = 'Die Adresse liegt in der Website {0}; dort wird angemeldet.'

    'ListPdf.Run.Address.List'           = 'Die Adresse nennt auch die Liste ''{0}'', darum wirst du nicht nach der Liste gefragt.'

    'ListPdf.Run.Address.Sharing'        = 'Das ist ein Freigabelink, der nicht sagt, welche Liste gemeint ist. Daraus wird die Website {0} genommen, und du wirst nach der Liste gefragt. Um das zu überspringen, füge die Adresse der Liste selbst aus deinem Browser ein.'

    'ListPdf.Run.List.None.Title'        = 'Auf {0} gibt es keine Liste zum Drucken.'
    'ListPdf.Run.List.Missing.Title'     = 'Es ist keine Liste genannt, und ich darf nicht fragen. Trage ihren Namen bei <List> in list-to-pdf.xml ein.'
    'ListPdf.Run.List.Question'          = 'Welche Liste soll gedruckt werden?'

    'ListPdf.Run.View.Default'           = '(Standardansicht)'
    'ListPdf.Run.View.Question'          = 'Welche Ansicht von "{0}" soll gedruckt werden?'
    'ListPdf.Run.View.None'              = 'Diese Liste hat keine gespeicherte Ansicht zur Auswahl; alle ihre Spalten werden gedruckt.'

    'ListPdf.Run.Reason.Prompt'          = 'Warum exportierst du das? Es steht auf der ersten Seite. Enter lässt es weg'
    'ListPdf.Run.Width.Question'         = 'Die Breite einer Spalte ändern?'
    'ListPdf.Run.Width.Intro'            = 'Die Spalten und ihre Breiten:'
    'ListPdf.Run.Width.Which'            = 'Nummer der Spalte, die du ändern willst (Enter: drucken)'
    'ListPdf.Run.Width.New'              = 'Neue Breite von {0}, in Millimetern (40) oder als Anteil der Seite (25%). Enter behält sie'
    'ListPdf.Run.Width.Changed'          = '{0} (geändert)'
    'ListPdf.Run.Width.Invalid'          = 'Tippe Millimeter von 5 bis 400, oder Prozent von 5% bis 90%.'
    'ListPdf.Run.Step.Widths'            = 'Lesen der Spalten von ''{0}'''

    'ListPdf.Run.Printing'               = 'Drucke {0} ...'

    'ListPdf.Run.Empty.Title'            = '{0} hat keine Zeilen, darum wurde kein PDF geschrieben.'
    'ListPdf.Run.Empty.Hint'             = 'Wähle eine andere Ansicht, oder prüfe den Filter dieser Ansicht in SharePoint.'

    'ListPdf.Run.Unverified.Title'       = 'Das PDF wurde geschrieben, aber {0} Wert(e) darin nicht gefunden.'
    'ListPdf.Run.Unverified.More'        = '... und {0} weitere.'
    'ListPdf.Run.Unverified.File'        = 'Verlass dich nicht auf diese Datei: {0}'

    'ListPdf.Run.Done'                   = 'Fertig: {0} Zeile(n), {1} Spalte(n), {2} Seite(n).'
    'ListPdf.Run.NotFullyVerified'       = 'Das PDF konnte nicht zurückgelesen und geprüft werden, darum ist nicht bestätigt, dass alles darauf steht.'

    'ListPdf.Run.Failed.Title'           = 'Die Liste konnte nicht gedruckt werden.'

    'ListPdf.Run.Step.Connect'           = 'Anmelden'

    'ListPdf.Run.Step.Lists'             = 'Lesen der Listen der Website'

    'ListPdf.Run.Step.Views'             = 'Lesen der Ansichten von ''{0}'''

    'ListPdf.Run.Step.Print'             = 'Drucken von ''{0}'''

    'ListPdf.Run.Failed.Step'            = 'Es passierte beim: {0}'

    'ListPdf.Run.Failed.Where'           = 'Art des Fehlers: {0}. Wo, von innen nach aussen:'

    # -- Export-Template.ps1 and the questions around it --------------------
    'ListPdf.List.Question'              = 'Welche Liste?'
    'ListPdf.List.Help'                  = 'Füge die Adresse der Liste oder einer ihrer Ansichten ein, oder drücke Enter, um aus den Listen von {0} zu wählen.'
    'ListPdf.List.Prompt'                = 'Adresse'
    'ListPdf.Run.Address.View'           = 'Die Adresse nennt auch die Ansicht, darum wirst du nicht nach der Ansicht gefragt.'
    'ListPdf.Run.Format.Question'        = 'Was soll daraus werden?'
    'ListPdf.Run.Format.Table'           = 'Eine Tabelle der Ansicht'
    'ListPdf.Run.Format.Word'            = 'Eine eigene Word-Vorlage, ausgefüllt mit den Zeilen'
    'ListPdf.Run.Step.Word'              = 'eine Word-Vorlage mit {0} ausfüllen'
    'ListPdf.Word.Template.Question'     = 'Welche Word-Vorlage?'
    'ListPdf.Word.Template.Help'         = 'Füge ihre Adresse aus der Adresszeile des Browsers ein, oder einen Pfad auf diesem Computer. Die Adresse wird nicht gespeichert. Enter bricht ab.'
    'ListPdf.Word.Template.Prompt'       = 'Vorlage'
    'ListPdf.Word.Template.Needed'       = 'Es ist keine Vorlage genannt, und ich darf nicht fragen. Gib -TemplateUrl an.'
    'ListPdf.Word.Template.Cancelled'    = 'Keine Vorlage, darum wurde nichts erstellt.'
    'ListPdf.Word.Unmarked.Title'        = 'Die Vorlage markiert keine Stelle, die ausgefüllt werden kann.'
    'ListPdf.Word.Unmarked.Hint'         = 'Füge in Word Inhaltssteuerelemente (Registerkarte Entwicklertools) mit einem Titel ein, oder Textmarken (Einfügen, Textmarke) um die Zeilen, die ausgefüllt werden sollen. Starte das dann nochmals.'
    'ListPdf.Word.Shown.Keep'            = 'wie in der Vorlage'
    'ListPdf.Word.Shown.Ask'             = 'jedes Mal fragen'
    'ListPdf.Word.Shown.Today'           = 'heutiges Datum'
    'ListPdf.Word.Shown.Column'          = 'Spalte "{0}"'
    'ListPdf.Word.Shown.Confirm'         = '{0}, jedes Mal bestätigen'
    'ListPdf.Word.Shown.Rows'            = 'Zeilen {0} für jede Zeile der Liste'
    'ListPdf.Word.Shown.Typed'           = 'Zeilen {0} für jeden erfassten Eintrag'
    'ListPdf.Word.Shown.Asked'           = 'jedes Mal gefragte Zeilen: {0}'
    'ListPdf.Word.Field.Question'        = 'Was kommt in "{0}"? In der Vorlage steht: {1}'
    'ListPdf.Word.Field.Keep'            = 'Wie in der Vorlage lassen'
    'ListPdf.Word.Field.Ask'             = 'Mich jedes Mal fragen'
    'ListPdf.Word.Field.Column'          = 'Eine Spalte der Liste'
    'ListPdf.Word.Field.Today'           = 'Das heutige Datum'
    'ListPdf.Word.Field.Confirm'         = 'Soll ich es jedes Mal bestätigen lassen?'
    'ListPdf.Word.Column.Question'       = 'Welche Spalte?'
    'ListPdf.Word.Line.Question'         = 'Was wird mit Zeile {0} geschrieben?'
    'ListPdf.Word.Line.Out'              = 'Nichts: diese Zeile weglassen'
    'ListPdf.Word.Line.AsIs'             = 'Die Zeile, wie sie ist'
    'ListPdf.Word.Line.Fill'             = 'Die Teile der Zeile ausfüllen'
    'ListPdf.Word.Part.Question'         = 'Teil {0} von {1}, darin steht: {2}'
    'ListPdf.Word.Part.Keep'             = 'Text der Vorlage behalten'
    'ListPdf.Word.Part.Empty'            = 'Leer lassen'
    'ListPdf.Word.Part.Ask'              = 'Bei jedem Eintrag danach fragen'
    'ListPdf.Word.Block.Lines'           = 'Welche Zeilen gehören zusammen und wiederholen sich? Zum Beispiel 6-12 oder 5 (Enter: zurück)'
    'ListPdf.Word.Block.Invalid'         = 'Bitte tippe Zeilennummern von 1 bis {0}, die aufeinander folgen.'
    'ListPdf.Word.Block.NoColumn'        = 'Keine: eine Ebene'
    'ListPdf.Word.Block.LevelBy'         = 'Welche Spalte enthält Nummern wie 4 und 4.1, die die Überschriftenebene bestimmen?'
    'ListPdf.Word.Block.SortBy'          = 'Nach welchen Spalten sortieren? Nummern, die wichtigste zuerst (Enter: nach der Nummernspalte, oder wie in der Ansicht)'
    'ListPdf.Word.Section.Title'         = 'Abschnitt "{0}"'
    'ListPdf.Word.Section.Now'           = 'Jetzt: {0}'
    'ListPdf.Word.Section.Question'      = 'Was soll mit diesem Abschnitt geschehen?'
    'ListPdf.Word.Section.Rows'          = 'Zeilen für jede Zeile der Liste wiederholen'
    'ListPdf.Word.Section.Typed'         = 'Zeilen für jeden Eintrag wiederholen, den ich erfasse'
    'ListPdf.Word.Section.Ask'           = 'Zeilen wählen, nach denen jedes Mal gefragt wird'
    'ListPdf.Word.Section.Clear'         = 'Den Abschnitt wie in der Vorlage lassen'
    'ListPdf.Word.Section.Back'          = 'Zurück'
    'ListPdf.Word.Section.AskLines'      = 'Welche Zeilen? Zum Beispiel 2,3 (Enter: keine)'
    'ListPdf.Word.Section.AskRepeated'   = 'Nach Zeilen, die sich wiederholen, kann nicht zusätzlich gefragt werden; sie wurden ausgelassen.'
    'ListPdf.Word.Map.Title'             = 'Die Stellen der Vorlage:'
    'ListPdf.Word.Map.Field'             = 'Feld "{0}"'
    'ListPdf.Word.Map.Section'           = 'Abschnitt "{0}" ({1} Zeilen)'
    'ListPdf.Word.Map.Date'              = 'Schreibweise von Daten: {0}'
    'ListPdf.Word.Map.FileName'          = 'Name der Datei: {0}'
    'ListPdf.Word.Map.Prompt'            = 'Tippe eine Nummer oder einen Buchstaben zum Ändern (Enter: fertig)'
    'ListPdf.Word.Map.Date.Prompt'       = 'Datumsformat, etwa dd.MM.yyyy oder dddd, d. MMMM yyyy'
    'ListPdf.Word.Map.FileName.Prompt'   = 'Name, mit {template}, {today:yyyy-MM-dd} oder {Name eines Feldes}'
    'ListPdf.Word.Saved.Found'           = 'Deine gespeicherte Zuordnung für diese Vorlage und Liste: {0}'
    'ListPdf.Word.Saved.Change'          = 'Ändern? (Nein verwendet sie so, wie sie ist.)'
    'ListPdf.Word.Saved.Written'         = 'Für das nächste Mal gespeichert: {0}'
    'ListPdf.Word.Mapping.Needed'        = 'Nichts sagt, was wohin kommt, und ich darf nicht fragen. Starte das einmal mit Fragen, oder gib -MappingPath an. Gesucht: {0}'
    'ListPdf.Word.Question.Intro'        = 'Nun die Angaben zu diesem Lauf. Enter behält, was angezeigt wird.'
    'ListPdf.Word.Question.Line'         = '{0} [{1}]'
    'ListPdf.Word.Question.Lines'        = 'Tippe die Zeilen und zum Schluss eine leere Zeile. Eine leere Zeile sofort behält, was angezeigt wird.'
    'ListPdf.Word.Entry.Title'           = 'Einträge für den Abschnitt "{0}", ab Zeile {1}'
    'ListPdf.Word.Entry.Help'            = 'Erfasse so viele wie nötig. Lass den ersten Teil leer, um aufzuhören.'
    'ListPdf.Word.Entry.Part'            = 'Eintrag {0}, anstelle von "{1}"'
    'ListPdf.Word.Writing'               = 'Fülle die Vorlage mit {0} aus ...'
    'ListPdf.Word.Done'                  = 'Fertig: {0} Zeile(n), {1} Seite(n).'
    'ListPdf.Word.List.Unplaced'         = 'Sag zuerst, wohin die Liste kommt: Noch hat nichts davon eine Stelle in der Vorlage.'
    'ListPdf.Word.List.Question'         = 'Wohin sollen die Zeilen der Liste?'
    'ListPdf.Word.List.Section'          = 'In den Abschnitt "{0}" ({1} Zeilen)'
    'ListPdf.Word.List.End'              = 'An das Ende des Dokuments'
    'ListPdf.Word.List.Lines'            = 'Welche Zeilen zeigen einen Punkt? Für jede Zeile der Liste werden sie wiederholt. Enter nimmt {0}'
    'ListPdf.Word.List.LinesNone'        = 'Welche Zeilen zeigen einen Punkt? Zum Beispiel 6-12 oder 5 (Enter: zurück)'
    'ListPdf.Word.List.Column'           = 'Wohin kommt die Spalte "{0}"?'
    'ListPdf.Word.List.Below'            = 'Unter jeden Punkt, mit dem Namen der Spalte'
    'ListPdf.Word.List.AtEnd'            = 'An das Ende des Dokuments'
    'ListPdf.Word.List.Out'              = 'Im Dokument weglassen'
    'ListPdf.Word.List.Target'           = 'Zeile {0} [{1}], anstelle von: {2}'
    'ListPdf.Word.List.TargetPart'       = 'Zeile {0} [{1}], Teil {2}, anstelle von: {3}'
    'ListPdf.Word.Columns.Title'         = 'Die Spalten der Liste:'
    'ListPdf.Word.Columns.At'            = '"{0}": {1}'
    'ListPdf.Word.Columns.Field'         = 'Feld "{0}"'
    'ListPdf.Word.Columns.Line'          = 'Abschnitt "{0}", Zeile {1}'
    'ListPdf.Word.Columns.Number'        = 'nummeriert die Überschriften'
    'ListPdf.Word.Columns.Below'         = 'unter jedem Punkt'
    'ListPdf.Word.Columns.End'           = 'am Ende des Dokuments'
    'ListPdf.Word.Columns.Out'           = 'weggelassen'
    'ListPdf.Word.Map.List'              = 'Wohin die Liste kommt'

    'ListPdf.Site.Invalid'               = 'Das ist keine Adresse: {0}
Eine Adresse beginnt mit https://. Füge sie nochmals ein, oder drücke Enter zum Abbrechen.'
    'ListPdf.List.Invalid'               = 'Das ist keine Adresse: {0}
Eine Adresse beginnt mit https://. Füge sie nochmals ein, oder drücke Enter, um aus den Listen zu wählen.'
}
