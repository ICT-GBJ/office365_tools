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
are written with. You write into the template where the list goes. The tool makes
a new document from it, you fill in what only you know in Word, and the tool then
writes the list into your document and makes the PDF. It knows nothing about your
template or your list. Making the PDF needs Word on your computer.

#### Prepare the template once

Type **placeholders** where values of the list should appear: the heading of a
column between double braces, exactly as the view shows it, such as
`{{Subject}}`. The lines that repeat for each row go between a line with
`{{#each row}}` and a line with `{{/each}}`:

```text
{{#each row; level from Item no.}}
{{Subject}}                          style Heading 1
{{Subject}}                          style Heading 2
{{Text}}                             style of your text
{{Result}}                           style of your results
{{Item no.}}   [tab]   {{Owner}}     style of your reference line
{{/each}}
```

Each line keeps the style you give it, so the layout and the numbering stay yours.

| You write | The tool does |
|---|---|
| `{{Subject}}` | Writes the value of that column. A column can be named by its heading or its internal name. |
| `{{Day:dd.MM.yyyy}}` | Writes a date in that format. Without one, dates are written as Windows writes a short date. |
| `{{#each row}}` ... `{{/each}}` | Repeats the lines between them for every row. In a table, put the first in the first cell and the second in the last cell of a row, and the row repeats. |
| `{{#each row; level from Item no.}}` | A number such as `4` or `4.1` chooses the heading: `4` gets the line in Heading 1, `4.1` the one in Heading 2. Headings that follow each other share the lines below them. |
| `{{#each row; sorted by Day, Subject}}` | Sorts the rows. Without it they come by their number, or else as the view has them. |
| `{{#each row; only where Files}}` | Writes only the rows that have a value in that column, such as the rows with an attachment. |
| `{{#if Status}}` ... `{{#else}}` ... `{{/if}}` | Inside a block: the lines before `{{#else}}` are written for a row that has a value in that column, the lines after it for a row that has none. `{{#else}}` can be left out. |
| `{{#if Status is Decided}}` ... `{{#else}}` ... `{{/if}}` | The same, asking for the text of the value: the lines before `{{#else}}` are written for a row whose value is that text. `{{#if Files is not n/a}}` is for a row whose value is not that text, and a row without a value is not it either. Case and extra spaces do not count, and quotes around the text are optional. |
| `{{#if rows}}` ... `{{/if}}` | Around a block: what stands there, such as a heading, is written only if the block has rows. |
| `{{#empty n/a}}` | A text that stands for no value, in every column. A value that is exactly this text counts as empty: it is not written, a line that has only such values is left out, `{{#if Column}}` and `only where` take it as no value, and the PDF is not searched for it. Case, extra spaces and the kind of dash do not count. For several texts, separate them with `;`. |
| `{{#without Created, Modified}}` | Leaves these columns out of the document. A column the view does not have is not printed anyway: the tool says so and goes on. |

In German the words are `{{#je Zeile; Ebene aus ...; sortiert nach ...; nur wo ...}}`,
`{{/je}}`, `{{#wenn ...}}` (with `ist` and `ist nicht` for a comparison), `{{#sonst}}`,
`{{/wenn}}`, `Zeilen`, `{{#leer ...}}` and `{{#ohne ...}}`; both work in any language of the tools.

Each of `{{#if}}`, `{{#else}}` and `{{/if}}` stands in a line of its own. An item
that has several rows in the list, such as one line of minutes each, gets its
heading once: the rows follow each other with the same number, and the lines
below the heading are written for each of them. A value that the
heading shows differently in a later row is written below that row's lines.

A template needs no heading styles for `level from`: where its lines show the
number one after another, they are the headings, the first line for level 1 and
the next for level 2.

- **Empty values leave nothing behind.** A line whose placeholders are all empty
  for a row is left out, such as the line of a result where there is none. A
  tab left at the end of a line goes too. A numbered heading stays, because Word
  counts it.
- **Outside the block** a placeholder is written once, also in a header or footer:
  `{{Meeting}}` takes the value the rows have, or each of them when they differ.
- **What you fill in by hand** stays as normal Word text or as content controls
  (Developer tab). The tool does not touch it.
- A text with **paragraphs and bold words** keeps them when its placeholder is
  alone in its line.

#### Fields that fill themselves

A template often has **fields**: content controls with a title, such as `Number`,
`Date`, `Place` or `Present`, that you type into in Word. The tool can fill them,
so that nothing is left to type. The names in this example are made up.

The first time you use a template, the tool lists its fields and asks for each
where its text comes from:

| Source | The field gets |
|---|---|
| A column of the list | The value of that column. If you give a text, only what follows it: `1234` from `S#1234` for `#`. |
| A fixed text | The text you type. |
| Ask me at every run | What you type at every run, with the last answer offered: Enter takes it. For a date you can give a format; you then type `3.12.2026` and the field says `3. December 2026`. |
| Leave it as the template has it | Nothing: you fill it in by hand in Word. |

Several names in one field, such as who was present, you separate with `;`: each
gets a line of its own, with the mark the lines of the template start with, such
as `- `.

The answers are kept in a small file for this template, in
`%LOCALAPPDATA%\gbj\office365_tools\fields`. It belongs to the address of the
template you give and is used without asking the next time. Word is opened only if
a field is left as the template has it. Delete the file to be asked again.

A template that was moved, renamed or copied has another address, so it has no file
yet. The tool looks in that folder first. If a file kept before has every field of
the template, it is used without a question and the tool says so; its answers are
kept for this template too. If only some files have some of the fields, or several
have all, the tool lists them and asks which to use, or none. A field the file does
not know is asked for.

To fill the file in yourself, choose *Open a file and fill it in myself* at the
first question. Every field is there with its keys empty:

```json
{
  "template": "C:\\Templates\\Minutes.dotx",
  "fields": {
    "Number":  { "source": "column", "column": "Session", "after": "#" },
    "Date":    { "source": "ask", "format": "d. MMMM yyyy" },
    "Place":   { "source": "text", "text": "Town hall" },
    "Present": { "source": "ask" },
    "Chair":   { "source": "none" }
  }
}
```

`source` says where the text comes from, and the text itself never stands in it:

- `column`: the value of the column named in `column`; `after` is optional.
- `text`: the fixed text in `text`.
- `ask`: asked at every run; `format` is optional and writes a date in that form.
  The tool keeps the last answer in `last`.
- `none`: the field stays as the template has it.

If a text stands where `source` belongs, the tool takes it as a fixed text and
corrects the file.

#### The run

1. Choose the Word template and paste its address: the address bar of the
   browser, the file's own address, or a path on your computer. A *Copy link*
   sharing link cannot be opened. `<Template>` in `list-to-pdf.xml` names it once
   and for all.
2. The tool reads the template and the view and says what it will do: which
   columns repeat, which are written once, and which the template does not name.
   If a placeholder names no column, it says so, lists the columns you can use and
   asks for the template again.
3. It makes a **new document** from the template, beside where the PDF goes, and
   writes into its fields what [the fields file](#fields-that-fill-themselves)
   says. If every field is filled, Word is not opened. Otherwise it opens the
   document: fill in the fields and empty lines that are left, leave the
   placeholders as they are, save and close it. Then press Enter. If a field is
   still empty, the tool asks whether to go on. `q` stops; the document stays.
4. Where the list holds only sub-items of an item, such as `4.1` without `4`, you
   are asked for its title.
5. The tool writes the list into a copy of your document and makes the PDF. That
   filled copy is kept beside the PDF, so you can still change it in Word. Your
   document stays as you saved it: run the tool again with its path as the
   template to write the current list into it once more.

**Nothing of the list gets lost.** Every value of every column of the view is in
the document, unless the template leaves the column out with `{{#without}}`: a
column the template names nowhere is written below each item under its name, and
the tool says so before you fill in anything. The finished PDF is then searched
for every value, taken from the list itself. If one is missing, the tool says
which and tells you not to rely on the file.

A value that the template did not write is not in the PDF either. The tool lists
it with its row (the number of the row in the view, as SharePoint lists it), the
title of the row, the column, the start of the value, and the address of the list
item, so that you can open it. The usual cause is a placeholder that is hidden for
that row, such as one inside `{{#if Column}}` for a row that has no value there,
where the column stands nowhere else for it. Show the column in the `{{#else}}`
part or outside the condition, or leave it out with `{{#without Column}}`. The PDF
itself is made as it is.

Where Word numbers a heading otherwise than the list does, the tool says so.

**Links stay links.** The value of a Hyperlink column, and a link in rich text, is
written as a link that can be clicked, in blue and underlined, with its text or
description. The PDF is made by Word's own export, not by printing, so the links
are clickable in it too, and the tool checks that every one of them is in the PDF.
Only addresses starting with `http`, `https`, `mailto` or `tel` become links; any
other is written as text, so nothing in a list can make Word open a file or run
anything. A link in a header or footer is written as text, and a picture becomes
its description.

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
