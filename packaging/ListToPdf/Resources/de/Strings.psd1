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
    'ListPdf.Run.Choice.Prompt'          = 'Nummer (1-{1}, Enter = {0})'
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
    'ListPdf.Run.NotWritten.Intro'       = 'Nicht im Dokument und damit nicht im PDF (die Zeile ist ihre Nummer in der Ansicht, wie SharePoint sie liefert):'
    'ListPdf.Run.NotWritten.Item'        = 'Listenelement: {0}'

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
    'ListPdf.Word.Template.Help'         = 'Füge ihre Adresse aus der Adresszeile des Browsers ein, oder einen Pfad auf diesem Computer. Enter bricht ab.'
    'ListPdf.Word.Template.Prompt'       = 'Vorlage'
    'ListPdf.Word.Template.Needed'       = 'Es ist keine Vorlage genannt, und ich darf nicht fragen. Gib -TemplateUrl an oder nenne sie in der Einstellungsdatei.'
    'ListPdf.Word.Template.Cancelled'    = 'Keine Vorlage, darum wurde nichts erstellt.'
    'ListPdf.Word.Template.Columns'      = 'In der Vorlage steht eine Spalte als ihre Überschrift zwischen doppelten geschweiften Klammern. Diese Ansicht hat: {0}'
    'ListPdf.Word.Template.Block'        = 'Setze eine Zeile mit {{#je Zeile}} vor die Zeilen, die sich für jede Zeile wiederholen, und eine Zeile mit {{/je}} danach.'
    'ListPdf.Word.Plan.Title'            = 'Was die Vorlage mit den {0} Zeile(n) macht:'
    'ListPdf.Word.Plan.Block'            = 'Für jede Zeile wiederholt: {0}'
    'ListPdf.Word.Plan.Levels'           = 'Die Überschriften folgen den Nummern in "{0}".'
    'ListPdf.Word.Plan.Sorted'           = 'Sortiert nach {0}.'
    'ListPdf.Word.Plan.Where'            = 'Nur die Zeilen mit einem Wert in {0}.'
    'ListPdf.Word.Plan.Outside'          = 'Einmal geschrieben: {0}'
    'ListPdf.Word.Plan.LeftOut'          = 'Weggelassen: {0}'
    'ListPdf.Word.Plan.Empty'            = 'Gilt in jeder Spalte als leer: {0}'
    'ListPdf.Word.Plan.Absent'           = 'In der Vorlage weggelassen, aber nicht in dieser Ansicht, darum ohnehin nicht gedruckt: {0}'
    'ListPdf.Word.Plan.Below'            = 'Nicht in der Vorlage, darum unter jedem Punkt: {0}'
    'ListPdf.Word.Plan.Without'          = 'Um eine Spalte wegzulassen, nenne sie in der Vorlage: {{#ohne Spalte}}'
    'ListPdf.Word.Fields.Intro'          = 'Die Vorlage hat {0} Feld(er) zum Ausfüllen, etwa eine Nummer, ein Datum oder einen Namen. Sage einmal, woher jedes seinen Text bekommt; das wird für diese Vorlage gemerkt und beim nächsten Mal ohne Nachfrage benutzt.'
    'ListPdf.Word.Fields.How'            = 'Wie sollen die Felder ausgefüllt werden?'
    'ListPdf.Word.Fields.How.Here'       = 'Für jedes Feld hier festlegen'
    'ListPdf.Word.Fields.How.File'       = 'Eine Datei öffnen und selbst ausfüllen'
    'ListPdf.Word.Fields.Kept.Question'  = 'Eine davon verwenden?'
    'ListPdf.Word.Fields.Kept.Option'    = '{0}: {1} von {2} Feldern darin; gemacht für {3}'
    'ListPdf.Word.Fields.Kept.None'      = 'Keine davon: die Felder neu festlegen'
    'ListPdf.Word.Fields.Found'          = 'Früher gespeicherte Dateien haben Felder dieser Vorlage (sie hat {0}).'
    'ListPdf.Word.Fields.Used'           = 'Eine früher gespeicherte Datei gefunden und verwendet: {0} ({1} von {2} Feldern, gemacht für {3}). Die Antworten daraus gelten jetzt auch für diese Vorlage.'
    'ListPdf.Word.Fields.How.Later'      = 'Jetzt nicht: die Felder in Word ausfüllen'
    'ListPdf.Word.Fields.Edit'           = 'Die Datei ist {0}. Fülle sie aus, wie die Anleitung es beschreibt (https://gbj-ict.github.io/office365_tools/de/user/tools/), speichere sie und schliesse sie.'
    'ListPdf.Word.Fields.Edited'         = 'Drücke Enter, wenn sie gespeichert und geschlossen ist'
    'ListPdf.Word.Fields.Saved'          = 'Gespeichert in {0}. Beim nächsten Mal mit dieser Vorlage wird die Datei ohne Nachfrage benutzt; ändere sie dort.'
    'ListPdf.Word.Fields.Unreadable'     = 'Die Datei {0} lässt sich nicht lesen.'
    'ListPdf.Word.Fields.Question'       = 'Feld {0} (die Vorlage hat: {1}): Woher kommt sein Text?'
    'ListPdf.Word.Fields.Kind.Column'    = 'Eine Spalte der Liste'
    'ListPdf.Word.Fields.Kind.Text'      = 'Ein fester Text'
    'ListPdf.Word.Fields.Kind.Ask'       = 'Bei jedem Lauf fragen'
    'ListPdf.Word.Fields.Kind.None'      = 'So lassen, wie die Vorlage es hat'
    'ListPdf.Word.Fields.Column'         = 'Welche Spalte?'
    'ListPdf.Word.Fields.After'          = 'Nur der Teil nach einem Text, etwa nach # bei S#1234? Tippe diesen Text, oder drücke Enter für den ganzen Wert'
    'ListPdf.Word.Fields.Text'           = 'Der Text'
    'ListPdf.Word.Fields.Format'         = 'Ein Datum? Tippe das Format, etwa dddd, d. MMMM yyyy, oder drücke Enter für den Text, wie du ihn tippst'
    'ListPdf.Word.Fields.Ask'            = '{0} [{1}]{2}'
    'ListPdf.Word.Fields.Names'          = 'Namen mit ; getrennt'
    'ListPdf.Word.Fields.NotDate'        = '"{0}" ist kein Datum. Versuche es nochmals, etwa 26.11.2026.'
    'ListPdf.Word.Fields.Several'        = 'Die Spalte für {0} hat mehrere Werte; {1} wird genommen, nicht: {2}'
    'ListPdf.Word.Fields.Moved'          = 'In der Datei stand der Text dieser Felder dort, wo die Quelle hingehört. Er wird als fester Text genommen und die Datei korrigiert: {0}'
    'ListPdf.Word.Fields.Complete'       = 'Jedes Feld ist ausgefüllt, das Dokument muss darum nicht in Word geöffnet werden.'
    'ListPdf.Word.Fill.Title'            = 'Dein neues Dokument: {0}'
    'ListPdf.Word.Fill.Help'             = 'Es öffnet sich in Word. Fülle die Felder und leeren Zeilen aus und lass stehen, was zwischen {{ }} steht. Dann speichere und schliesse es.'
    'ListPdf.Word.Fill.Open'             = 'Es liess sich nicht für dich öffnen. Öffne es selbst: {0}'
    'ListPdf.Word.Fill.Prompt'           = 'Drücke Enter, wenn es gespeichert und geschlossen ist (q bricht ab; hast du es anderswo gespeichert, füge diesen Pfad ein)'
    'ListPdf.Word.Fill.Locked'           = 'Das Dokument ist noch offen. Schliesse es in Word und drücke dann Enter: {0}'
    'ListPdf.Word.Fill.NotDocument'      = 'Das ist kein Word-Dokument (.docx): {0}'
    'ListPdf.Word.Fill.Unfilled'         = 'Diese Felder sind noch nicht ausgefüllt: {0}'
    'ListPdf.Word.Fill.Continue'         = 'Ohne sie weitermachen? (Nein öffnet das Dokument nochmals.)'
    'ListPdf.Word.Fill.Stopped'          = 'Abgebrochen. Dein Dokument bleibt hier: {0}'
    'ListPdf.Word.Parent.Intro'          = 'Von diesen Punkten hat die Liste nur Unterpunkte. Gib jedem einen Titel, oder drücke Enter für Auslassungspunkte.'
    'ListPdf.Word.Parent.Prompt'         = 'Titel von Punkt {0}'
    'ListPdf.Word.Writing'               = 'Schreibe die Liste in das Dokument ...'
    'ListPdf.Word.Done'                  = 'Fertig: {0} Zeile(n), {1} Seite(n).'
    'ListPdf.Word.Filled.Kept'           = 'Die ausgefüllte Word-Datei: {0}'

    'ListPdf.Site.Invalid'               = 'Das ist keine Adresse: {0}
Eine Adresse beginnt mit https://. Füge sie nochmals ein, oder drücke Enter zum Abbrechen.'
    'ListPdf.List.Invalid'               = 'Das ist keine Adresse: {0}
Eine Adresse beginnt mit https://. Füge sie nochmals ein, oder drücke Enter, um aus den Listen zu wählen.'
}
