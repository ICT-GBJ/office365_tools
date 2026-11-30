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
    'ListPdf.Word.Template.Help'         = 'Paste its address from the browsers address bar, or a path on this computer. It is not saved. Enter stops.'
    'ListPdf.Word.Template.Prompt'       = 'Template'
    'ListPdf.Word.Template.Needed'       = 'No template is named, and I may not ask. Pass -TemplateUrl.'
    'ListPdf.Word.Template.Cancelled'    = 'No template, so nothing was made.'
    'ListPdf.Word.Unmarked.Title'        = 'The template marks no place that can be filled.'
    'ListPdf.Word.Unmarked.Hint'         = 'In Word, add content controls (Developer tab) with a title, or bookmarks (Insert, Bookmark) around the lines to fill. Then run this again.'
    'ListPdf.Word.Shown.Keep'            = 'as the template has it'
    'ListPdf.Word.Shown.Ask'             = 'ask each time'
    'ListPdf.Word.Shown.Today'           = 'todays date'
    'ListPdf.Word.Shown.Column'          = 'column "{0}"'
    'ListPdf.Word.Shown.Confirm'         = '{0}, confirmed each time'
    'ListPdf.Word.Shown.Rows'            = '{0} for each row of the list'
    'ListPdf.Word.Shown.Typed'           = '{0} for each typed entry'
    'ListPdf.Word.Shown.Asked'           = 'asked each time: {0}'
    'ListPdf.Word.Field.Question'        = 'What goes into "{0}"? The template says: {1}'
    'ListPdf.Word.Field.Keep'            = 'Leave it as the template has it'
    'ListPdf.Word.Field.Ask'             = 'Ask me each time'
    'ListPdf.Word.Field.Column'          = 'A column of the list'
    'ListPdf.Word.Field.Today'           = 'Todays date'
    'ListPdf.Word.Field.Confirm'         = 'Ask me to confirm it each time?'
    'ListPdf.Word.Column.Question'       = 'Which column?'
    'ListPdf.Word.Line.Question'         = 'What is written with paragraph {0}?'
    'ListPdf.Word.Line.Out'              = 'Nothing: leave this paragraph out'
    'ListPdf.Word.Line.AsIs'             = 'The paragraph as it is'
    'ListPdf.Word.Line.Fill'             = 'Fill its parts'
    'ListPdf.Word.Part.Question'         = 'Part {0} of {1}, which says: {2}'
    'ListPdf.Word.Part.Keep'             = 'Keep the templates text'
    'ListPdf.Word.Part.Empty'            = 'Leave it empty'
    'ListPdf.Word.Part.Ask'              = 'Ask me for it with each entry'
    'ListPdf.Word.Block.Lines'           = 'Which paragraphs belong together and repeat? For example 6-12 or 5 (Enter: back)'
    'ListPdf.Word.Block.Invalid'         = 'Please type paragraph numbers from 1 to {0}, next to one another.'
    'ListPdf.Word.Block.NoColumn'        = 'None: one level'
    'ListPdf.Word.Block.LevelBy'         = 'Which column holds numbers such as 4 and 4.1, which choose the heading level?'
    'ListPdf.Word.Block.SortBy'          = 'Sort by which columns? Numbers, the most important first (Enter: by the number column, or as the view has them)'
    'ListPdf.Word.Section.Title'         = 'Bookmark "{0}"'
    'ListPdf.Word.Section.Now'           = 'Now: {0}'
    'ListPdf.Word.Section.Question'      = 'What should happen with this section?'
    'ListPdf.Word.Section.Rows'          = 'Repeat some paragraphs for each row of the list'
    'ListPdf.Word.Section.Typed'         = 'Repeat some paragraphs for each entry I type'
    'ListPdf.Word.Section.Ask'           = 'Choose paragraphs to ask me about each time'
    'ListPdf.Word.Section.Clear'         = 'Leave the section as the template has it'
    'ListPdf.Word.Section.Back'          = 'Back'
    'ListPdf.Word.Section.AskLines'      = 'Which paragraphs? For example 2,3 (Enter: none)'
    'ListPdf.Word.Section.AskRepeated'   = 'Paragraphs that repeat cannot be asked about as well; they were left out.'
    'ListPdf.Word.Map.Title'             = 'The places of the template:'
    'ListPdf.Word.Map.Field'             = 'Field "{0}"'
    'ListPdf.Word.Map.Section'           = 'Bookmark "{0}" ({1} paragraphs)'
    'ListPdf.Word.Map.Date'              = 'How dates are written: {0}'
    'ListPdf.Word.Map.FileName'          = 'Name of the file: {0}'
    'ListPdf.Word.Map.Prompt'            = 'Number (1-{0}) or letter l, d, f to change it (Enter: done)'
    'ListPdf.Word.Map.Date.Prompt'       = 'Date format, such as dd.MM.yyyy or dddd, d. MMMM yyyy'
    'ListPdf.Word.Map.FileName.Prompt'   = 'Name, with {template}, {today:yyyy-MM-dd} or {name of a field}'
    'ListPdf.Word.Saved.Found'           = 'Your saved choices for this template and list: {0}'
    'ListPdf.Word.Saved.Change'          = 'Change them? (No uses them as they are.)'
    'ListPdf.Word.Saved.Written'         = 'Saved for next time: {0}'
    'ListPdf.Word.Mapping.Needed'        = 'Nothing says what goes where, and I may not ask. Run this once with questions, or pass -MappingPath. Looked for: {0}'
    'ListPdf.Word.Question.Intro'        = 'Now the details of this run. Enter keeps what is shown.'
    'ListPdf.Word.Question.Line'         = '{0} [{1}]'
    'ListPdf.Word.Question.Lines'        = 'Type the lines, and an empty line when done. An empty line right away keeps what is shown.'
    'ListPdf.Word.Entry.Title'           = 'Entries for bookmark "{0}", from paragraph {1}'
    'ListPdf.Word.Entry.Help'            = 'Add as many as you need. Leave the first part empty to stop.'
    'ListPdf.Word.Entry.Part'            = 'Entry {0}, in place of "{1}"'
    'ListPdf.Word.Writing'               = 'Filling the template with {0} ...'
    'ListPdf.Word.Done'                  = 'Done: {0} row(s), {1} page(s).'
    'ListPdf.Word.List.Unplaced'         = 'First, say where the list goes: nothing of it has a place in the template yet.'
    'ListPdf.Word.List.Question'         = 'Where should the rows of the list go? A bookmark is a part of the template.'
    'ListPdf.Word.List.End'              = 'To the end of the document'
    'ListPdf.Word.List.Lines'            = 'Which paragraphs show one item? They are repeated for each row. Enter takes {0}'
    'ListPdf.Word.List.LinesNone'        = 'Which paragraphs show one item? For example 6-12 or 5 (Enter: back)'
    'ListPdf.Word.List.Column'           = 'Where does the column "{0}" go?'
    'ListPdf.Word.List.Below'            = 'Below each item, with the columns name'
    'ListPdf.Word.List.AtEnd'            = 'At the end of the document'
    'ListPdf.Word.List.Out'              = 'Leave it out of the document'
    'ListPdf.Word.List.Target'           = 'Paragraph {0} [{1}], in place of: {2}'
    'ListPdf.Word.List.TargetPart'       = 'Paragraph {0} [{1}], part {2}, in place of: {3}'
    'ListPdf.Word.Columns.Title'         = 'The columns of the list:'
    'ListPdf.Word.Columns.At'            = '"{0}": {1}'
    'ListPdf.Word.Columns.Field'         = 'field "{0}"'
    'ListPdf.Word.Columns.Line'          = 'bookmark "{0}": {1}'
    'ListPdf.Word.Columns.Number'        = 'numbers the headings'
    'ListPdf.Word.Columns.Below'         = 'below each item'
    'ListPdf.Word.Columns.End'           = 'at the end of the document'
    'ListPdf.Word.Columns.Out'           = 'left out'
    'ListPdf.Word.Map.List'              = 'Where the list goes'

    'ListPdf.Site.Invalid'               = 'That is not an address: {0}
An address begins with https://. Paste it again, or press Enter to stop.'
    'ListPdf.List.Invalid'               = 'That is not an address: {0}
An address begins with https://. Paste it again, or press Enter to choose from the lists.'
    'ListPdf.Word.Shown.Heading'         = 'heading {0}'
    'ListPdf.Word.Shown.Headings'        = 'headings {0} to {1}'
    'ListPdf.Word.Shown.Paragraphs'      = 'paragraphs {0}'
    'ListPdf.Word.Name.Paragraph'        = 'paragraph {0}'
    'ListPdf.Word.Name.Under'            = 'under {0}, paragraph {1}'
    'ListPdf.Word.Lines.Legend'          = 'First the number to type here (it counts the paragraphs of the bookmark; these are not Word''s line numbers), then Word''s own number, the text and the style.'
    'ListPdf.Word.List.Headed'           = 'Bookmark "{0}": from "{1}" to "{2}"'
    'ListPdf.Word.List.One'              = 'Bookmark "{0}": one paragraph, "{1}"'
    'ListPdf.Word.List.Plain'            = 'Bookmark "{0}": {1} paragraphs'
    'ListPdf.Word.List.Outline'          = 'The headings in "{0}", numbered as Word shows them:'
    'ListPdf.Word.List.Headings'         = 'Which of them show one item of the list? Type a number, or first-last, such as 6-7. Enter takes {0}'
    'ListPdf.Word.List.HeadingsNone'     = 'Which of them show one item of the list? Type a number, such as {0}, or first-last (Enter: back)'
    'ListPdf.Word.List.NoHeading'        = 'No headings have the numbers "{0}". Type them as the list above shows them.'
    'ListPdf.Word.List.Heading'          = 'Heading {0}, in place of: {1}'
    'ListPdf.Word.List.Under'            = 'Under {0}, paragraph {1} [{2}], in place of: {3}'
    'ListPdf.Word.List.UnderPart'        = 'Under {0}, paragraph {1} [{2}], part {3}, in place of: {4}'
}
