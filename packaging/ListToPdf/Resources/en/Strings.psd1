@{
    # Messages of "SharePoint list to PDF", English: the launch stub
    # (Start-ListToPdf.ps1) and the script that prints (Invoke-ListToPdf.ps1).
    # One key per message; every key exists in both languages
    # (tests/Unit/Language.Tests.ps1 checks that). {0}, {1} are placeholders and
    # must appear in both languages. A value of several lines is shown one line
    # to a line.
    #
    # Keep this file UTF-8 with a byte order mark: Windows PowerShell 5.1 reads
    # a file without one as ANSI and turns an umlaut into garbage.

    'Tool.ListToPdf.Title'               = 'SharePoint list to PDF'
    'Tool.ListToPdf.Description'         = 'Print a SharePoint list, or one of its views, to a PDF with all the text, links and people on it.'

    # -- Start-ListToPdf.ps1 ---------------------------------------------------
    'ListPdf.Prompt.YesNo.DefaultYes'    = '[Y/n]'
    'ListPdf.Prompt.YesNo.DefaultNo'     = '[y/N]'

    'ListPdf.Setup.Missing.Title'        = 'Part of the tool is missing.'
    'ListPdf.Setup.Missing.Body'         = 'Not found: {0}

If you were sent a ZIP with everything in it, it was probably opened
rather than extracted: extract the whole folder and start it from
there. Otherwise just start it again; it fetches a fresh copy.'

    'ListPdf.Settings.Unreadable.Title'  = '{0} could not be read.'
    'ListPdf.Settings.Unreadable.Body'   = '{0}

Something in the file is malformed - usually a missing angle bracket,
or a setting whose closing tag does not match its opening tag.
Open it in Notepad and look for that, or delete the file: the next
run puts a fresh one in its place.'

    'ListPdf.Settings.WrongFile.Title'   = '{0} is not a settings file of this tool.'
    'ListPdf.Settings.WrongFile.Body'    = 'It has to start with <ListToPdf> and end with </ListToPdf>.'

    'ListPdf.Settings.Unknown.Title'     = 'There is a setting in the file that I do not recognise.'
    'ListPdf.Settings.Unknown.Body'      = 'Unknown: {0}

Known settings: {1}
Check the spelling - the names are case-sensitive.'

    'ListPdf.Settings.Choice.Title'      = 'The setting <{0}> has to be one of: {1}.'
    'ListPdf.Settings.CurrentValue'      = 'It currently says: {0}'

    'ListPdf.Site.Question'              = 'Which SharePoint site is the list on?'
    'ListPdf.Site.Help'                  = 'Copy the address out of your browser and paste it here. It can be the
address of the site (https://contoso.sharepoint.com/sites/team) or of a
page in it, such as the list you want: the site is taken from it, and the
list too if it names one. Right-click pastes into this window.'
    'ListPdf.Site.Prompt'                = 'Address'
    'ListPdf.Site.Shown'                 = 'Site:  {0}'

    'ListPdf.SignIn.Missing.Title'       = 'Printing a list means signing in, and I am missing the details for that.'
    'ListPdf.SignIn.Missing.Needed'      = 'Still needed:
'
    'ListPdf.SignIn.Missing.SiteUrl'     = '    <SiteUrl>       the address of the SharePoint site, starting with
                    https:// (put it in list-to-pdf.xml)'
    'ListPdf.SignIn.Missing.ClientId'    = '    Application ID  the application your organisation uses to sign in.
                    Looked for, in this order:
                      1. <ClientId> in list-to-pdf.xml
                      2. the environment variable gbj_client_id
                      3. the default profile in config\profiles.json'
    'ListPdf.SignIn.Missing.Footer'      = '
The address you can fetch yourself: open the site in your browser and
copy what is in the address bar. The application ID is one line that
whoever sent you this package has.'

    'ListPdf.ClientId.Found'             = 'Application ID: {0}'
    'ListPdf.ClientId.From.Settings'     = 'from list-to-pdf.xml'
    'ListPdf.ClientId.From.Environment'  = 'from the environment variable gbj_client_id'
    'ListPdf.ClientId.From.Profile'      = 'from the default profile in config\profiles.json'

    'ListPdf.Pwsh.Missing.Title'         = 'PowerShell 7 is not installed on this computer.'
    'ListPdf.Pwsh.Missing.Body'          = 'It is a free Microsoft download, and it is the only thing missing.

Install it once: open the Start menu, type cmd, press Enter, and paste

    winget install --id Microsoft.PowerShell

or download it from https://aka.ms/powershell-release
Then start this again.'

    'ListPdf.Pnp.Title'                  = 'Signing in needs one more component: PnP.PowerShell.'
    'ListPdf.Pnp.Body'                   = 'It is a Microsoft-published PowerShell module, about 100 MB,
installed once for your account only. It needs internet access.'
    'ListPdf.Pnp.Question'               = 'Install it now? (takes a few minutes)'
    'ListPdf.Pnp.Declined.Title'         = 'Cannot print a list without signing in.'
    'ListPdf.Pnp.Declined.Body'          = 'To install the component later, from PowerShell 7:

    Install-Module PnP.PowerShell -Scope CurrentUser'
    'ListPdf.Pnp.Installing'             = 'Installing. This takes a few minutes and says nothing while it works...'
    'ListPdf.Pnp.Failed.Title'           = 'The component could not be installed.'
    'ListPdf.Pnp.Failed.Body'            = 'This is usually no internet access, or a company policy that
blocks installing PowerShell modules. Show this to whoever sent
you the package.'
    'ListPdf.Pnp.Installed'              = 'Installed.'

    # -- Invoke-ListToPdf.ps1 --------------------------------------------------
    'ListPdf.Run.Choice.Prompt'          = 'Number (1-{1}, Enter = {0})'
    'ListPdf.Run.Choice.Invalid'         = 'Please type a number between 1 and {0}.'

    'ListPdf.Run.Folder.Title'           = 'The PDF cannot be written to {0}.'
    'ListPdf.Run.Folder.Hint'            = 'Choose another folder with <OutputFolder> in list-to-pdf.xml, or check that you may write there.'
    'ListPdf.Run.Target.Question'        = 'Where should the PDF go?'
    'ListPdf.Run.Target.Help'            = 'Enter: {0}. Or type a folder, or paste the address of a folder in a SharePoint document library.'
    'ListPdf.Run.Target.Prompt'          = 'Folder or address'
    'ListPdf.Run.Target.Inside.Title'    = '{0} is inside a copy of these tools.'
    'ListPdf.Run.Target.Inside.Hint'     = 'What a list holds must not end up beside the program ({0}). Choose another place.'
    'ListPdf.Run.Target.NotFolder.Title' = 'This is not a folder in a document library: {0}'
    'ListPdf.Run.Upload.Uploading'       = 'Uploading to SharePoint ...'
    'ListPdf.Run.Upload.Done'            = 'Uploaded: {0}'
    'ListPdf.Run.Upload.Failed.Title'    = 'The upload did not work.'
    'ListPdf.Run.Upload.Failed.Kept'     = 'The PDF is kept here, upload it by hand: {0}'

    'ListPdf.Run.Connecting'             = 'Signing in to {0} ...'

    'ListPdf.Run.Address.Site'           = 'The address is inside the site {0}, which is what is signed in to.'

    'ListPdf.Run.Address.List'           = 'It also names the list ''{0}'', so you are not asked which list.'

    'ListPdf.Run.Address.Sharing'        = 'That is a sharing link, which does not say which list. The site {0} is taken from it, and you are asked for the list. To skip that, paste the address of the list itself from your browser.'

    'ListPdf.Run.List.None.Title'        = 'There is no list to print on {0}.'
    'ListPdf.Run.List.Missing.Title'     = 'No list is named, and I may not ask. Put its name in <List> in list-to-pdf.xml.'
    'ListPdf.Run.List.Question'          = 'Which list should be printed?'

    'ListPdf.Run.View.Default'           = '(default view)'
    'ListPdf.Run.View.Question'          = 'Which view of "{0}" should be printed?'
    'ListPdf.Run.View.None'              = 'This list has no stored view to choose from; all its columns are printed.'

    'ListPdf.Run.Reason.Prompt'          = 'Why are you exporting this? It is printed on the first page. Enter leaves it out'
    'ListPdf.Run.Width.Question'         = 'Change the width of any column?'
    'ListPdf.Run.Width.Intro'            = 'The columns and their widths:'
    'ListPdf.Run.Width.Which'            = 'Number of the column to change (Enter: print)'
    'ListPdf.Run.Width.New'              = 'New width of {0}, in millimetres (40) or of the page (25%). Enter keeps it'
    'ListPdf.Run.Width.Changed'          = '{0} (changed)'
    'ListPdf.Run.Width.Invalid'          = 'Type millimetres from 5 to 400, or a percentage from 5% to 90%.'
    'ListPdf.Run.Step.Widths'            = 'reading the columns of ''{0}'''

    'ListPdf.Run.Printing'               = 'Printing {0} ...'

    'ListPdf.Run.Empty.Title'            = '{0} has no rows, so no PDF was written.'
    'ListPdf.Run.Empty.Hint'             = 'Choose another view, or check the filter of this one in SharePoint.'

    'ListPdf.Run.Unverified.Title'       = 'The PDF was written, but {0} value(s) could not be found in it.'
    'ListPdf.Run.Unverified.More'        = '... and {0} more.'
    'ListPdf.Run.Unverified.File'        = 'Do not rely on this file: {0}'
    'ListPdf.Run.NotWritten.Intro'       = 'Not in the document, so not in the PDF (the row is its number in the view, as SharePoint lists it):'
    'ListPdf.Run.NotWritten.Item'        = 'List item: {0}'

    'ListPdf.Run.Done'                   = 'Done: {0} row(s), {1} column(s), {2} page(s).'
    'ListPdf.Run.NotFullyVerified'       = 'The PDF could not be read back to check it, so it is not confirmed that everything is on it.'

    'ListPdf.Run.Failed.Title'           = 'The list could not be printed.'

    'ListPdf.Run.Step.Connect'           = 'signing in'

    'ListPdf.Run.Step.Lists'             = 'reading the lists of the site'

    'ListPdf.Run.Step.Views'             = 'reading the views of ''{0}'''

    'ListPdf.Run.Step.Print'             = 'printing ''{0}'''

    'ListPdf.Run.Failed.Step'            = 'It happened while: {0}'

    'ListPdf.Run.Failed.Where'           = 'Kind of error: {0}. Where, from the inside out:'

    # -- Export-Template.ps1 and the questions around it --------------------
    'ListPdf.List.Question'              = 'Which list?'
    'ListPdf.List.Help'                  = 'Paste the address of the list or of one of its views, or press Enter to choose from the lists of {0}.'
    'ListPdf.List.Prompt'                = 'Address'
    'ListPdf.Run.Address.View'           = 'It also names the view, so you are not asked which view.'
    'ListPdf.Run.Format.Question'        = 'What should be made of it?'
    'ListPdf.Run.Format.Table'           = 'A table of the view'
    'ListPdf.Run.Format.Word'            = 'A Word template of your own, filled with the rows'
    'ListPdf.Run.Step.Word'              = 'filling a Word template with {0}'
    'ListPdf.Word.Template.Question'     = 'Which Word template?'
    'ListPdf.Word.Template.Help'         = 'Paste its address from the address bar of your browser, or a path on this computer. Enter stops.'
    'ListPdf.Word.Template.Prompt'       = 'Template'
    'ListPdf.Word.Template.Needed'       = 'No template is named, and I may not ask. Pass -TemplateUrl, or name it in the settings file.'
    'ListPdf.Word.Template.Cancelled'    = 'No template, so nothing was made.'
    'ListPdf.Word.Template.Columns'      = 'In the template, a column is written as its heading between double braces. This view has: {0}'
    'ListPdf.Word.Template.Block'        = 'Put a line with {{#each row}} before the lines to repeat for each row, and a line with {{/each}} after them.'
    'ListPdf.Word.Plan.Title'            = 'What the template does with the {0} row(s):'
    'ListPdf.Word.Plan.Block'            = 'Repeated for each row: {0}'
    'ListPdf.Word.Plan.Levels'           = 'The headings follow the numbers in "{0}".'
    'ListPdf.Word.Plan.Sorted'           = 'Sorted by {0}.'
    'ListPdf.Word.Plan.Where'            = 'Only the rows that have a value in {0}.'
    'ListPdf.Word.Plan.Outside'          = 'Written once: {0}'
    'ListPdf.Word.Plan.LeftOut'          = 'Left out: {0}'
    'ListPdf.Word.Plan.Empty'            = 'Counts as no value in every column: {0}'
    'ListPdf.Word.Plan.Absent'           = 'Left out in the template, but not in this view, so not printed anyway: {0}'
    'ListPdf.Word.Plan.Below'            = 'Not in the template, so written below each item: {0}'
    'ListPdf.Word.Plan.Without'          = 'To leave a column out, name it in the template: {{#without Column}}'
    'ListPdf.Word.Fields.Intro'          = 'The template has {0} field(s) to fill in, such as a number, a date or a name. Say once where each gets its text; that is kept for this template and used the next time without asking.'
    'ListPdf.Word.Fields.How'            = 'How shall the fields be filled in?'
    'ListPdf.Word.Fields.How.Here'       = 'Decide for each field here'
    'ListPdf.Word.Fields.How.File'       = 'Open a file and fill it in myself'
    'ListPdf.Word.Fields.Kept.Question'  = 'Use one of them?'
    'ListPdf.Word.Fields.Kept.Option'    = '{0}: {1} of {2} fields in it; made for {3}'
    'ListPdf.Word.Fields.Kept.None'      = 'None of them: decide the fields anew'
    'ListPdf.Word.Fields.Found'          = 'Files kept before have fields of this template (it has {0}).'
    'ListPdf.Word.Fields.Used'           = 'Found and used a file kept before: {0} ({1} of {2} fields, made for {3}). Its answers are kept for this template too.'
    'ListPdf.Word.Fields.How.Later'      = 'Not now: fill the fields in Word'
    'ListPdf.Word.Fields.Edit'           = 'The file is {0}. Fill it in as the user guide describes (https://gbj-ict.github.io/office365_tools/user/tools/), save it and close it.'
    'ListPdf.Word.Fields.Edited'         = 'Press Enter when it is saved and closed'
    'ListPdf.Word.Fields.Saved'          = 'Kept in {0}. It is used without asking the next time you choose this template; change it there.'
    'ListPdf.Word.Fields.Unreadable'     = 'The file {0} cannot be read.'
    'ListPdf.Word.Fields.Question'       = 'Field {0} (the template has: {1}): where does its text come from?'
    'ListPdf.Word.Fields.Kind.Column'    = 'A column of the list'
    'ListPdf.Word.Fields.Kind.Text'      = 'A fixed text'
    'ListPdf.Word.Fields.Kind.Ask'       = 'Ask me at every run'
    'ListPdf.Word.Fields.Kind.None'      = 'Leave it as the template has it'
    'ListPdf.Word.Fields.Column'         = 'Which column?'
    'ListPdf.Word.Fields.After'          = 'Only the part after a text, such as # in S#1234? Type that text, or press Enter for the whole value'
    'ListPdf.Word.Fields.Text'           = 'The text'
    'ListPdf.Word.Fields.Format'         = 'A date? Type the format, such as dddd, d. MMMM yyyy, or press Enter for the text as you type it'
    'ListPdf.Word.Fields.Ask'            = '{0} [{1}]{2}'
    'ListPdf.Word.Fields.Names'          = 'names separated by ;'
    'ListPdf.Word.Fields.NotDate'        = '"{0}" is not a date. Try again, for example 26.11.2026.'
    'ListPdf.Word.Fields.Several'        = 'The column for {0} holds several values; {1} is taken, not: {2}'
    'ListPdf.Word.Fields.Moved'          = 'In the file, the text of these fields stood where the source goes. It is taken as a fixed text and the file is corrected: {0}'
    'ListPdf.Word.Fields.Complete'       = 'Every field is filled in, so the document does not need to be opened in Word.'
    'ListPdf.Word.Fill.Title'            = 'Your new document: {0}'
    'ListPdf.Word.Fill.Help'             = 'It opens in Word. Fill in its fields and empty lines, and leave what stands between {{ }} as it is. Then save it and close it.'
    'ListPdf.Word.Fill.Open'             = 'It could not be opened for you. Open it yourself: {0}'
    'ListPdf.Word.Fill.Prompt'           = 'Press Enter when it is saved and closed (q stops; if you saved it elsewhere, paste that path)'
    'ListPdf.Word.Fill.Locked'           = 'The document is still open. Close it in Word, then press Enter: {0}'
    'ListPdf.Word.Fill.NotDocument'      = 'That is no Word document (.docx): {0}'
    'ListPdf.Word.Fill.Unfilled'         = 'These fields are not filled in yet: {0}'
    'ListPdf.Word.Fill.Continue'         = 'Go on without them? (No opens the document again.)'
    'ListPdf.Word.Fill.Stopped'          = 'Stopped. Your document stays here: {0}'
    'ListPdf.Word.Parent.Intro'          = 'The list holds only sub-items of these items. Give each a title, or press Enter for an ellipsis.'
    'ListPdf.Word.Parent.Prompt'         = 'Title of item {0}'
    'ListPdf.Word.Writing'               = 'Writing the list into the document ...'
    'ListPdf.Word.Done'                  = 'Done: {0} row(s), {1} page(s).'
    'ListPdf.Word.Filled.Kept'           = 'The filled Word file: {0}'

    'ListPdf.Site.Invalid'               = 'That is not an address: {0}
An address begins with https://. Paste it again, or press Enter to stop.'
    'ListPdf.List.Invalid'               = 'That is not an address: {0}
An address begins with https://. Paste it again, or press Enter to choose from the lists.'
}
