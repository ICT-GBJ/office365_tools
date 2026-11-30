# Tools at a glance

What is in the box, and how to start each tool. Details for each one are in the
[detailed guides](../sandbox/README.md).

## Three ways to use the tools

**Double-click a single tool.** For people who do not use PowerShell. You get a
launcher file for one tool, for example `Check-Upload.cmd`, double-click it, and
answer a few questions. The tool starts straight away.

**Double-click `Office365-Tools.cmd`.** Also for people who do not use PowerShell.
You get this file when you receive several tools. A window opens with every
available tool, each with a short description. Click the tool you want to start.
Today these are **SharePoint list to PDF** and the **Upload checker**; new tools appear in this window by themselves.
At the bottom left, the **Language / Sprache** box changes the language.

**PowerShell.** For everything else. Open PowerShell 7 in the repository folder
and start a script, or use the commands directly.

After a tool has finished, the window asks what next: the same tool again, the
other one, the main menu, or close. It closes only when you choose close. You
sign in once: the sign-in is kept while the window is open and removed when you
close it from this question or from the menu. If you close the window with the X,
the sign-in stays stored on your computer until the next time you close it
properly; `pwsh packaging/Clear-SignIn.ps1` removes it at once.

## SharePoint list to PDF (double-click)

Prints a SharePoint list, or one of its views, to a PDF you can keep, send or
print. It only reads; it never changes anything in SharePoint.

1. Double-click `List-To-Pdf.cmd`. With `Office365-Tools.cmd`, click
   **SharePoint list to PDF** in the window instead.
2. The first time it asks for an address. Copy it out of your browser and paste it.
   It can be the address of the site, or of a page in it: if you copy the address
   of the list you want, the site is taken from it, and the list too, so you are not
   asked which one. A page that is not a list, such as the home page of the
   site, names no list, so you are asked. Put the address in `list-to-pdf.xml` and it
   stops asking. Your copy of that file is in `%LOCALAPPDATA%\gbj\office365_tools`
   (paste this into the address bar of Explorer). The first run puts it there,
   moving the one beside the launcher if there is one, and says so. With the
   site in the file and no list named, you are still asked for the address of a
   list or of one of its views; Enter lets you pick from the lists of the site.
3. Sign in with your work account, then pick the **list** and the **view** from
   numbered lists. The views are the stored selections of that list, named as the
   view picker in SharePoint names them; Enter takes the default view. In
   `list-to-pdf.xml` you can name a view instead, and it is not asked.
   The rows come in the view's order. To sort them yourself, name the columns in
   `<SortBy>`, the most important first, for example
   `Chapter no., Section`. Numbers inside a text sort as numbers (2
   before 10), and rows with nothing in a column come last.
   To keep sub-items together, name the number column in `<GroupByNumber>`:
   4, 4.1 and 4.2 are then printed under one heading for 4.
4. Choose what to make of it: a **table**, as described here, or your own
   **Word template** (see below). `<Format>` in `list-to-pdf.xml` stops the
   question. For a table, type why you are exporting it, or press Enter to leave that out. The reason goes
   on the first page.
   Then it asks whether to change the width of columns. Answer `y` to see every
   column with its width, pick one by its number and type the new width in
   millimetres (`40`) or as a part of the page (`25%`); Enter on the number prints.
5. You are asked where the PDF goes. Enter puts it into
   `Documents\Office365-Tools\Reports`; you can type another folder, or
   paste the address of a folder in a SharePoint document library to upload it
   there (then no copy stays on the computer). A folder inside a copy of these
   tools is refused, so that what a list holds never ends up beside the program.
   `<OutputFolder>` in `list-to-pdf.xml` names a place and stops the question. The
   folder opens when the PDF is ready; a file already in SharePoint is not
   replaced, the new one gets the time added to its name.

The first page says what was exported, when, by whom (your name, from the
sign-in) and why. The paper is A4 landscape; `list-to-pdf.xml` also offers A3, A5,
Letter, Legal and portrait. A list with many text columns reads better on A3.

How each kind of column is printed:

| Column in SharePoint | On the page |
|---|---|
| Single line of text, Choice, Number, Currency, Calculated | The text as the list shows it. Several choices are separated by `;`. |
| Multiple lines of text, plain | The full text, with its line breaks. |
| Multiple lines of text, enhanced rich text | The text with its paragraphs, bullets and numbers. Links inside it are clickable. Emoji are printed. |
| Date and time | The date, and the time when there is one. |
| Yes/No | Yes or No. |
| Person or Group | The display name. Several people are one name to a line. The name opens an email to that person; a group has no address. |
| Lookup, Managed metadata | The value, or the values separated by `;`. |
| Hyperlink, Picture | The description, or the address when there is none. It is a clickable link. |
| Attachments, Content type | Not printed, unless the view contains them. |

Colours from SharePoint (conditional formatting, coloured choices) are not carried
over: the table has a grey header row and every second row is shaded.

Every column is as wide as its content needs, up to 70 mm for a short one; the
long text columns share the rest of the page. All the text is on the page: long
texts wrap and may continue on the next page, nothing is cut off. After printing,
the tool reads the PDF back and checks that every value is in it. If one is
missing it says so and tells you not to rely on the file. A view with no rows
writes no PDF.

Needs PowerShell 7 (the launcher says how to get it) and, for the sign-in, the
application ID of your organisation. A list a person cannot read in SharePoint
cannot be printed.

### A Word template of your own

The list can fill a Word template, such as the one your minutes or your letters
are written with. The tool knows nothing about your template or your list: you
say once what goes where. Making the PDF needs Word on your computer.

**What a template has to mark.** The tool can only fill places the template
marks:

| Mark it in Word with | The tool can put there |
|---|---|
| A content control with a title (Developer tab) | A column, an answer you type, today's date, or the template's text |
| A bookmark around lines (Insert, Bookmark) | Lines repeated for each row of the list or for entries you type; single lines asked each time |
| A bookmark across cells of a table row | The row, repeated |

**The run.**

1. Choose the Word template and paste its address: the address bar of the
   browser, the file's own address, or a path on your computer. A *Copy link*
   sharing link cannot be opened. The address is not saved.
2. The first time, the tool asks **where the rows of the list go**: into which
   section, or to the end of the document. A section is a part of the template
   with a bookmark. Then which of its headings show one item, typed as the
   numbers Word shows, such as `6-7` (it proposes them when the template shows an
   item more than once),
   which column holds numbers such as 4 and 4.1, and for **each column** where it
   goes: into one of those lines, below each item under its name (Enter), or
   nowhere. You do not have to change your template for this: its bookmarks are
   the sections.
3. Then it lists the places of the template and where each column ends up. A
   field named like a column takes that column; every other field is asked for.
   Type the number of a place to change it, `l` to choose again where the list
   goes, and press Enter when done. For other sections, say which lines repeat
   and what each of their parts takes (a part is what a tab stop separates, or a
   cell of a table row), or which lines to ask about. An item that only has
   sub-items is given a heading whose title you are asked for.
4. Your choices are saved for this template and list and offered the next time.
5. Answer the questions of the run; Enter keeps what is shown. For entries you
   type, leave the first part empty to stop.

The saved choices are XML files in
`%LOCALAPPDATA%\gbj\office365_tools\mappings`. You never have to write one; a
colleague can be given a copy. They name your list's columns, so keep them with
your own files. When the template or the view changes, the tool says what no
longer fits and asks for it again.

**Nothing of the list gets lost.** Every value of every column of the view is
in the document, unless you chose to leave the column out: a column without a
place of its own is written below its item, and the tool names it. The finished
PDF is then searched for every value, taken from the list itself. If one is
missing, the tool says which and tells you not to rely on the file.

The columns offered are those of the view. The template decides the layout and
the numbering; where Word numbers a heading otherwise than the list, the tool
says so. Links in rich text become plain text, and a picture becomes its
description.

## The Upload checker (double-click)

Checks a folder **before** you upload it to SharePoint, and checks **afterwards**
that everything arrived. It only looks; it never changes anything.

1. Double-click `Check-Upload.cmd`, or drag the folder you want checked onto it.
   With `Office365-Tools.cmd`, click **Upload checker** in the window instead.
2. Pick the folder, then choose what to do: check before uploading, check that
   it arrived, or both.
3. Read the report in `Documents\Office365-Tools\Reports`. Red means fix it before uploading.

Checking before uploading needs no sign-in. Checking afterwards asks you to sign
in with your work account.

## The PowerShell tools

Start every script like this, from the repository folder:

```powershell
pwsh ./scripts/<name>.ps1
```

Scripts that talk to SharePoint need a connection to your tenant (see "Before
the first run" below). Some need a few details, such as which library or list;
run `Get-Help ./scripts/<name>.ps1 -Full` to see them. Scripts that change data
say so in their help, and the ones that can preview a change accept `-WhatIf`.

| I want to... | Start | Changes data? |
|---|---|---|
| Check one or all libraries for problems and get reports | `Invoke-LibraryAudit.ps1` | No, read-only |
| Check a folder before uploading it, or that an upload arrived | `Test-Upload.ps1` | No |
| Find Document Sets whose files no longer carry their metadata | `Test-DocumentSetSync.ps1` | No, read-only |
| Push each Document Set's metadata down onto its files and folders | `Repair-DocumentSetSync.ps1` | Yes, try `-WhatIf` first |
| Add every Document Set that is missing to an overview list | `Sync-DocumentSetRegister.ps1` | Only after you approve a plan file |
| Print a list to PDF and check that every value made it into the file | `Export-ListToPdf.ps1` | No, writes a PDF and a report |
| Create list items on a recurring date, such as every second Sunday | `New-ListItemDateSeries.ps1` | Only after you approve a plan file |
| Rename a choice value in every item that still holds the old one | `Update-SpoFieldValue.ps1` | Yes, try `-WhatIf` first |
| Copy a list's columns to another list (not lookup, managed metadata or calculated columns) | `Copy-ListSchema.ps1` | Only with `-Apply` |
| Browse and edit content types and columns from a menu | `Manage-ContentType.ps1` | Yes, after you confirm each change |
| Set up the sign-in for your organisation (administrator, once) | `Register-PnPApplication.ps1` | Registers an application in your tenant |

Every script explains itself: `Get-Help ./scripts/Test-Upload.ps1 -Full`.

## Before the first run

You need PowerShell 7 and, for anything that talks to SharePoint, an application
ID for your organisation. Whoever administers your tenant registers it once and
gives you the ID. See [Authentication](../sandbox/authentication.md) for how.

## Language

The tools speak English or German. See [Language](language.md).
