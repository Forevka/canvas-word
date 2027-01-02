# Changelog

All notable changes to **`@forevka/wordcanvas`** are documented here.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [0.20.0] — 2027-01-02

An editor in Ukrainian, numbered sources by the alphabet, and Word files that follow their styles. It goes with `@forevka/wordcanvas-server` 0.6.0,
which exports in the same way. Update both: an older server numbers sources as they are cited, and says some things in a Ukrainian document in English.

### Added

- **A numbered list of sources can go by the alphabet.** For IEEE, Vancouver and ДСТУ 8302:2015, "Sources" and the bar of a
  selected list offer it: the list is sorted and numbered from 1, and the numbers in the text follow. Ukrainian sources come first, by the
  Ukrainian alphabet (ґ after г, і after и), then others in Cyrillic letters, then those in Latin ones. It is kept in the document for everybody and in the
  Word file. As cited stays the default. In the builder: `citationStyle("dstu", { order: "alphabet" })`, in .NET `CitationOrder.Alphabet`.
  Word has no such list, so its fields are locked there (see "Changed"). Update `@forevka/wordcanvas-server` too, or its exports number as cited.
- **The interface can speak another language.** `language: "uk"` is the first: it comes with the package and is only loaded where it is chosen. All of the
  editor is in Ukrainian then: bars, menus, dialogs, panels, messages, and what a screen reader is told. What is written into a document follows the document.
  Any other language, or your own words for single texts, go in as a table: [docs/EMBEDDING.md](docs/EMBEDDING.md#the-language-of-the-interface). English stays the default and
  looks as before.

### Changed

- **A saved Word file leaves the look of text to its styles.** Every paragraph and every word used to say its font, size and spacing once more, so a
  style that was changed in Word changed nothing. Now they say only what differs from the style, as in a file of Word itself. Nothing looks different after
  saving, and files are smaller. Where it isn't certain that it looks the same everywhere, as under some table styles, it is still said.
- **A changed style reaches the styles based on it.** "Normal" in another font takes headings, captions and table text along, as far as they don't
  say otherwise and nothing was formatted by hand there. In text of the style itself a changed property is set everywhere, as before, but the others
  are left alone: a bold word stays bold when only the font changes. "Update style to match selection" no longer takes a link or a field into the style.
- **New contents are called "Зміст" in a document in Ukrainian**, in place of "Table of Contents".
- In a document in Ukrainian, a reference to a place says "вище" or "нижче", and one whose target is gone "[посилання не знайдено]". An empty list of sources or
  of captions says so in Ukrainian too. Update `@forevka/wordcanvas-server` with it, or its exports say it in English.
- **Word leaves citations and the list of sources alone where it can't make the same.** Word has no ДСТУ 8302:2015 and no numbered list by the
  alphabet: on updating its fields it put (Smith, 2018) in the place of [6] and took the numbers off the list. In these files the fields are locked now, and
  stay as they were saved. A source that is added in Word shows as Word writes it, such as (Зима, 2019), until the file is opened here. Ctrl+Shift+F11
  unlocks a field in Word. In all other styles the fields stay open.

### Fixed

- **A picture in the middle stays there in Word**, where the text has a first line indent. It stood half of that indent too far right.
- Citations and lists of sources that somebody locked in Word stay locked after they were opened and saved here.
- In ДСТУ 8302:2015, "с. 12" no longer turns into "p. 12" after Word saved the file and marked its text as English.
- **A numbered heading in the middle is there with its number**, as in Word: "CHAPTER 1. BRIDGES" as a whole, also over several lines, on the right, in a
  table, and while it is still empty. The number used to stay at the left.
- **A number that is longer than its place no longer lies on the title**, as with "CHAPTER 1." or "РОЗДІЛ 1." in a level without a hanging indent: the title goes
  to the next tab stop, as in Word. And such a number starts at the margin and not a little in front of it, where the level says so. A number that fits its
  place stays where it was.
- **The title comes right behind its number where the document says so** (a space or nothing in place of a tab), however long the number gets. It used to
  start at a fixed place, so a long number ran into it or a short one left a gap. Close tabs with an older editor after updating: one that saves
  a document as Word which this version imported can write an indent for such a list that Word doesn't allow.
- **"Page break before" of a style** is read from Word files, written into them, and goes again when a paragraph gets another style. A paragraph that is
  told not to begin a page although its style does stays where it is.
- **Deleting an empty line no longer changes the look of the next one.** What comes after it keeps its style, its number and its new page. The same goes
  for paragraphs that are selected from their start and deleted, but not while suggesting: there, what is left takes the
  look of the first one once the deletion is accepted.
- **A table at the end of a chapter leaves a line below it** to go on writing. The table used to take the last empty line, and only the next heading
  was left.
- "Update style to match selection" and a new style from the selection no longer make every paragraph of that style begin a page because this one did.
- The list of keyboard shortcuts opened partly outside of the window, so that its button to close couldn't be seen.

## [0.19.0] — 2027-01-01

Phones, tablets and trackpads: every corner of a page can be reached, zooming stays where your fingers are, text can be selected with a finger, and
the tools are in a bar above the keyboard. The server stays at 0.5.1, which works with it.

### Added

- **Selecting with a finger, on phones and tablets.** Hold a word to select it, and pull one of the two handles to select more: over lines and pages, and
  cell by cell in a table. At the edge it scrolls. A menu at the text has Cut, Copy, Paste and Comment, and behind "..." what a right click offers. Tap
  where the caret is to paste there. Who only reads can copy and search. With a mouse nothing changes, also on a laptop with a touch screen.
  On these devices the menu takes the place of the small bar with fonts and colours beside a selection; your own buttons of `floatingToolbar` move into it.
  `touch` switches it off, chooses what the menu has, or adds buttons of your own: [docs/EMBEDDING.md](docs/EMBEDDING.md).
- **A bar for fingers in place of the ribbon, on phones and tablets.** On a phone a document opens to be read, with one low bar at the top. The pencil or a
  double tap starts writing: then the tools one needs most are above the keyboard, and a tap on them keeps the keyboard and the selection. A tablet has
  them at the top. Everything else of the ribbon is behind "...", by search and by the names of its tabs, with the tabs, buttons and omissions of
  `customizeRibbon` and `features`. Who only comments or reads gets what they may do. The rulers and the status bar make room for the text; the page and
  the zoom are shown while you scroll. With a mouse nothing changes, also on a laptop with a touch screen. `touch.bar: false` keeps the ribbon.
- **On a phone the text gets large enough to read when you begin to write**, and the whole page is back when you are done. If you zoomed yourself, your
  zoom stays. `touch.bar.zoomsToWrite: false` switches it off.
- **With that bar everything that opens is made for fingers.** Lists, colours, panels and dialogs have buttons of at least 44 points, and small grey text
  is darker. On a phone a dialog has the whole width and ends above the keyboard; on a tablet it can be moved with a finger. Messages appear above the
  bar, not over it. Where the host has chosen dark, all of this is dark as well, with enough contrast to read it.
- Colours, and the buttons that were only a sign such as "×" or "‹", have names for screen readers.

### Fixed

- A page wider than the view could not be scrolled to its left side. All of it can be reached now, at every zoom.
- Zooming with two fingers keeps what is between them there, also sideways, and moves along with them. The same goes for the mouse wheel with
  Ctrl, and for a trackpad, which now zooms smoothly instead of in large jumps, in Safari too.
- Zoomed far in, pages stayed blank on an iPhone, because their canvases were larger than Safari allows. No canvas is over that limit any more, all together
  need far less memory, and text is as sharp as before.
- Pulling down at the top of a document no longer makes the browser load the page again. A page around the editor scrolls as before.
  In an iframe the page around it has to see to that: [docs/EMBEDDING.md](docs/EMBEDDING.md) says how.
- On a tablet that is turned upright, the page fits the width again.
- Handles of pictures and the markers of the rulers can be dragged with a finger. Fields no longer make an iPhone zoom in. The button that deletes pages
  under "Organize pages" is there without a mouse.
- The keyboard, comments and menus of fields open in the right place when the page is scrolled sideways.
- `data-theme="dark"`, set by your page, stays when a second editor is made or the first is made again. It used to become light.
- A word that is still being composed, as every word is on an Android keyboard, is no longer mixed up with what is cut, formatted or undone in the middle
  of it. Before, the text could be damaged, and somebody else in the document could get a different one.
- After a while in the background, a lost connection is taken up again as soon as the tab is seen.

## [0.18.0] — 2026-12-31

Captions with the punctuation that a document asks for, and references that stay when Word updates its lists. It goes with
`@forevka/wordcanvas-server` 0.5.1, which exports with the same fixes. They can be updated in any order.

### Added

- **Captions can read "Figure 2.1. A bridge" or "Figure 2.1 – A bridge".** The dialog asks what stands between the number of the chapter and
  that of the caption (a hyphen or a full stop), and before the text (a colon, a full stop or a dash). It begins with what the document's
  captions have already, also those of a Word file. In the builder: `caption(…, { numberSeparator: ".", titleSeparator: ". " })`, in .NET
  `NumberSeparator` and `TitleSeparator`. Without them a caption stays "Figure 2-1: A bridge".
- In a document in Ukrainian the caption dialog offers "Рис." and "Таблиця" first, with full stops: "Рис. 2.1. Міст".

### Fixed

- A label with a full stop, such as "Fig.", keeps it when it is offered again, and goes on with the numbers of the captions that have it.
  Before, the second one was offered as "Fig" and began again at 1. The same goes for such labels from a Word file. In a Word file its
  sequence is now called `Fig.` as Word calls it, so that captions added there go on too. Documents that have `Fig_` go on with that.
  An editor before 0.18.0 in the same document doesn't count on after `Fig.`: reload tabs that are still open.
- When Word updated a table of contents or a list of captions in a file of ours, cross-references could turn into "Error! Reference source not
  found.": Word deletes the bookmarks that the old entries pointed to, and ours could point to one that somebody had named, as with `bookmark`
  in the builder. Now entries only point to `_Toc…` bookmarks of their own, also those that `generateToc` makes. A file that was saved before
  is put right by opening it here and saving it again, if its entries end in a tab and a page number. Entries without them
  stay as they are, except the first of a list that has no others. What Word has already deleted doesn't come back.
- An entry for a caption in a text box keeps its page number when the file is saved.

## [0.17.1] — 2026-12-30

Your own avatars for people in the editor.

### Added

- **`avatar`** draws people in comments, where a comment is written and in the @-mention list: with their photo, or with any avatar library.
  It returns the address of a picture or an element, or nothing for the initials that are shown without it. See
  [Showing people your way](docs/EMBEDDING.md#showing-people-your-way). New types: `AvatarRenderer`, `AvatarContext`.

### Changed

- Screen readers no longer read the initials beside a name.

### Fixed

- The initials of a name that starts with an emoji or another character of two parts are no longer a broken character.

## [0.17.0] — 2026-12-30

Pictures of pages, for lists of documents. They come from `@forevka/wordcanvas-server` 0.5.0. Nothing changes in the editor itself.

### Added

- **Server: `GET /docs/:id/pages/:page/image`** gives a page of a document as a PNG, so that people see in a list what each document
  looks like before they open it. It looks like the page of the PDF, takes the right to read, and has an `ETag` that changes with the
  document. `X-Page-Empty: true` tells a page on which nothing is to be seen. Only as much of a long document is laid out as the page takes, and one picture is drawn at a time, in the processes
  for files, so it doesn't hold up those who write. See [the server's README](backend/README.md#show-a-page-as-a-picture). The server package has a new dependency for it,
  `@embedpdf/pdfium` (PDFium as WebAssembly, 7 MB, with MIT, BSD and Apache licences); nothing has to be installed on the machine.
- **`exportPage(doc, page)`** from `@forevka/wordcanvas/export` gives one page as a PDF of its own, without laying out all of a long document.
- Browsers can read the headers `ETag` and `Retry-After` of the server's answers from another origin.

### Fixed

- **Server: a font server that sends a font very slowly, or without end, no longer holds up exports.** The whole font has to be there
  within `FONT_FETCH_TIMEOUT_MS` (10000), which used to count for the headers only, and `FONT_FETCH_MAX_BYTES` (10 MB) also ends
  the download of one that doesn't say how large it is.
- **Server: a process for files that couldn't be started, as when the machine has no memory left, no longer takes its place with it.** After two
  of them no file was opened or exported until a restart.

## [0.16.0] — 2026-12-29

A version history that people can read, and a clear message when tracked changes of a Word file couldn't be kept. It goes with
`@forevka/wordcanvas-server` 0.4.0: update the server first, or both together.

### Added

- **The version history shows by day what people did in one go**: who, from when to when, and about how much. It also says what was restored
  or replaced by a Word file. It used to have a line for every single edit; those are still there, behind an arrow. Opening a line shows the
  document as it was, with the changes of that time marked. From there you can compare it with the document of today, name it or restore it.
  With an older server the lines have no amounts, and an older version can't be named. Deletions that were only suggested, and suggestions
  that somebody accepted or rejected, aren't in the history yet.
- **Opening a Word file says which tracked changes couldn't be kept**, how many and where. Hosts get it as `changes-accepted` in the import's
  `warnings`, with `count` and `places`, and with the new event `imported` ([IMPORT.md](docs/IMPORT.md)).
- **Suggestions in tables within tables** can be accepted and rejected.
- `showComment(threadId, { caret: true })` also puts the caret at the comment.

### Changed

- Restoring a version asks first, and says who else has the document open.
- Readers and commenters are no longer offered the order of pages, styles and the editing of bookmarks, which did nothing for them.
- Rounded corners, arrows and slanted shapes are drawn with the proportions of Word, so some documents look slightly different.

### Fixed

- **A comment that somebody answers while it is being resolved stays open.** Somebody whose page still has an older editor can go on hiding
  such an answer until they load the page again.
- Webhooks report that a suggestion in a table within a table was settled also when somebody else settles another one at the same time.
- You are always told when others take away what you had typed but hadn't saved yet, also in paragraphs you had joined.
- With a selection, a right-click on a picture in it keeps the selection, so that it can be copied.
- **Tracked changes in Word files:** "Accept all" no longer keeps deleted text in tables within tables. Changes that can't be read no longer
  leave empty or divided paragraphs, deleted parts of an equation no longer come back as text, and tracked formatting in added rows stays.
- Word files without styles keep their default font and spacing, and stay without styles when they are saved.
- **Word opens saved files again whose shapes came with only some of their handles**, such as the size of an arrowhead without its width, from
  another program or a host. The missing ones get their usual value, and so does a handle that is given as a formula (`shape-handle` in
  `warnings`).
- Word opens saved files in which a bookmark of the author has a name like one of ours.
- A shape's gradient stays in the file. On screen and in a PDF it is one color.
- A picture alone in a table cell of a Word file keeps its size. It was enlarged and cut off.
- Upright brackets, small signs and squared units use the font for East Asian text, which now also loads with two editors on a page.

## [0.15.0] — 2026-12-29

What you type isn't lost any more when somebody deletes the place you are typing at, footnotes and comments come along when you paste
from Word, and more of a Word file's tracked changes stays as it is. It goes with `@forevka/wordcanvas-server` 0.3.1.

### Added

- **`showComment(threadId)`** opens the document at a comment, for example from a link in a notification. It answers `false` if there is
  no such comment, or if the user may not see it ([EMBEDDING.md](docs/EMBEDDING.md)).
- **Names from a Word file say "from the file".** Anybody can write any name into a file. `isFileAuthor(author)` tells these names from
  people who signed in, for hosts that show authors themselves.
- The server says how long a token still lasts (`expiresIn`), so a wrong clock on the user's computer no longer matters. Tokens of a few
  seconds are renewed in time, too.

### Fixed

- **Typing where somebody has just deleted the row or paragraph.** The letters went into the next row, or were gone. Now they are kept and
  offered in a message, also for words composed with an input method (Japanese, Chinese and others). Closing the tab asks first while
  such text is only in a message, and after closing or copying the message, typing goes on in the document.
- The first key after the editor gets the focus is no longer lost.
- **Pasting from Word** keeps footnotes, endnotes and comments. They became plain text, or were left out. A picture pasted into the first
  paragraph no longer leaves an empty line above it.
- Undoing a reply resolves the comment again if the reply had opened it, but not if somebody else has answered since.
- A copied text box keeps the page number that it shows.
- **Tracked changes in Word files** stay tracked in headers, footers, footnotes, endnotes and text boxes, in tables within tables, and in
  a part of a cross-reference. They were accepted when the file was opened. Those in a table within a table stay in the file but can't be
  accepted or rejected here yet. Some are still accepted, and the import's `warnings` say so: those in the headers of earlier sections and
  in text boxes in tables, and paragraphs added or removed in a table within a table.
- Files with tracked changes in tables that are nested three deep open again, and those with tracked formatting in such a table can be saved.
  A tracked row that begins with a table, a picture, a text box or an equation is accepted, rejected and saved as that row.
- If the tracked changes of a file can't be read at all, it opens with them accepted (`tracked-changes` in `warnings`).
- **Vertical text** has room again after a file was saved and opened, and a height or width that somebody chose in Word stays theirs.
- **PDF:** arrows, check marks, bullets and the like from Word's Symbol and Wingdings fonts are drawn. They were empty boxes.
- The rows of a table in a header keep their heights, and a closed header shows its marks beside a page number.
- Word files keep the fonts for East Asian and Hebrew text, entries for an index in more places, and controls that go away once they are filled in.
- Shapes: colors by name and from the theme, the star, and decimal tabs are as in Word.
- Formulas: numbers stay whole in LaTeX, and bold signs stay bold in Word files.

## [0.14.2] — 2026-12-28

### Fixed

- **Comments and tracked changes from Word have the right time.** Word writes the time on the author's clock into the file, and newer
  versions also say what that was in UTC. Only the first was read, so a comment written in Word at 12:00 in Berlin came in as if it had been
  12:00 UTC. The UTC time is read now, and written when you save a Word file, so the time stays the same when a document goes back and forth.
  Files without it, such as those from older versions of Word, are read as before. In a file saved here, Word itself may still show the
  UTC time for those comments and changes.

## [0.14.1] — 2026-12-28

### Fixed

- **Fields that the editor doesn't work out stay fields** when a Word file is saved, with what Word last put there: DOCPROPERTY, FILENAME,
  AUTHOR, LISTNUM and the like, entries for an index (XE), and page numbers behind the number of a chapter in a table of contents.
  They became plain text, or were gone if they showed nothing. What you type at such a field goes beside it, and "Replace" leaves it as it is,
  since Word writes its text anew.
  Some are still read as text: those locked in Word, those with a tracked change in a part of what they show, those with braces of their own
  in the instruction, and results of several paragraphs, such as an index.
- Text typed right behind a field that shows nothing was hidden, a paragraph with nothing else disappeared, and the search didn't find
  words with such a field between them.
- **Vertical text of several lines is no longer cut off in Word**, or here after opening the file again, in a table whose columns fit
  their contents or the page. Word makes such a column as wide as one line, so the file now says how wide it is on the page.

## [0.14.0] — 2026-12-28

This version is for people who write long and shared documents: a thesis, a report, a contract. The most important, in short:

- **For scientific work:** sources, citations and bibliographies, captions with lists of figures and tables, cross-references,
  numbered headings, chapter names in headers, two columns for a part of a page, and formulas that take as much room as in Word.
- **For the office:** headers and footers in new documents, watermarks, mail merge, comparing two documents, export as a web page,
  Markdown or text, and pages that end where they end in Word.
- **For working together:** suggestions for tables, sections, links and how paragraphs look, a version history that brings suggestions
  back, and two people who can write at the same spot.
- **Word files:** many that Word called damaged after saving here open now, and much that was lost on the way is kept: pictures
  of other kinds, form fields, embedded objects, tracked changes, the margins of text boxes.

**Before you update:**

- Existing documents get other line and page breaks, as lines are now as high as in Word. See "Changed".
- Update the server before the editor. With a new editor and an old server, a comment that is opened again is closed after a reload.
- Upgrading a server needs `migrate`, which only adds a table and columns: a 0.13 server runs on the same database, so you can go back.
  It doesn't show what is new in documents, such as watermarks and sources, and a copy that it makes lacks them ([DEPLOY.md](docs/DEPLOY.md#going-back-to-an-earlier-server-version)).

### Added
- A content control's placeholder that was typed over shows again when the text is deleted, and what is typed has the colour of its paragraph. The builder's `caption` can make its words a placeholder.
- A content control can be one that goes away once its content is edited (`temporary`, Word's `w:temporary`): what is typed over its placeholder is ordinary text, with paragraphs, lists and pictures. The placeholder of a caption is one.
- **Insert, Date** (and Alt+Shift+D) puts in today as your own language and country write it, as a date that updates or as text.
- **Centimetres** for the ruler and for page, margin and object sizes, unless your country uses inches. A length can be typed with its unit (2.5 cm, 1"), and File, Settings changes it. The field dialog is in plain words.
- **`focus()`** puts the keyboard into the text, so people can type as soon as a document is open.
- **`setDocumentTitle()`** tells the editor that the document has another name. Downloads kept the name from the time it was opened.
- **Japanese and Traditional Chinese are no longer boxes in a PDF.** A second part of Noto Sans SC (6,603 characters,
  about 1.5 MB compressed) is fetched only for a document that has one of them (in the editor, once it has stood for a second); other documents
  fetch nothing more.
  Japanese is drawn with the Chinese shapes of its characters. Korean still needs a font of yours, and is warned about.
  The package is 3.2 MB larger for it (the font once for the browser, once for Node), 19 MB in all.
- **Sources, citations and bibliographies.** Under **References**, "Citation" (Ctrl+Alt+C) finds a source by a word or
  two and cites it, with pages, words around it, several sources at once, or without the author. Right beside a
  citation it adds to that one: "(Smith, 2020; Jones, 2021)". "Bibliography" lists
  what is cited. Both follow by themselves when text, sources or the style change, also with several people writing.
  Copied into another document, citations bring their sources along. Seven styles: APA 7, MLA 9, Chicago
  (author-date), Harvard, IEEE, Vancouver and ДСТУ 8302:2015. "Sources" adds, edits, merges and deletes them, and
  imports BibTeX, RIS and CSL-JSON. A citation whose source is gone is underlined in red, and "Sources" lets you
  choose another for it. In a .docx they are Word's own sources, citations and bibliography, both ways.
- **Headers and footers in a document that has none.** A double-click in the top or bottom margin begins one, and so do
  Insert ▸ Header and Footer, the "/" menu, and the menu of the right button or the menu key; Escape goes back to the text. One that nothing was put
  into doesn't stay. Insert ▸ Page Number puts the number into the header, the footer or the text.
- **Pictures, shapes and tables in headers and footers** can be inserted there, chosen with a click, made larger and deleted. Until
  now these commands did nothing there. What can't be in a header, such as a page break or a footnote, says so.
- **The chapter's name in headers and footers**: double-click one, right-click, Insert Field ▸ Chapter name. Each page shows its own, or
  its number, as Word's STYLEREF does, on screen, in print and in the PDF. `chapterField()` in the builder,
  `ChapterField()` in .NET. Where a name takes two lines, all pages of the section leave room for them.
- The `citations` option: `lookup` finds a source by a DOI, an ISBN or a title, `library` is a list that you keep for
  the user, and `styles` and `defaultStyle` choose among the styles ([EMBEDDING.md](docs/EMBEDDING.md#citing-sources)).
- `@forevka/wordcanvas/citations`: the formatter and the BibTeX, RIS and CSL-JSON readers, in the browser and on Node.
- Builder: `sources()`, `citationStyle()`, `bibliography()` and `citation()`, also in the .NET package.
- **Columns for part of a page.** A continuous section break starts the next section right below, with its own columns
  and side margins, so a title can go across the page with two columns under it (#262). Columns that end on the page
  are made equally long. Insert ▸ Section Break is a menu now (next page, continuous, even page, odd page), and Layout ▸
  Columns gives one, two, three, left or right to the selected text, the section, or everything from the caret on.
  With formatting marks on, a break says what kind it is; Backspace after it or Delete before it removes it.
- **Watermarks**: Layout ▸ Watermark puts DRAFT, CONFIDENTIAL, your own text or a picture behind the text of every page, on screen
  and in the PDF. In a `.docx` it is Word's own watermark, both ways. `watermark()` in the builder, `setWatermark()` in the
  document editor, `Watermark()` and `PictureWatermark()` in .NET.
- **Page number format of a section**: 1, i, I, a or A, in Page layout beside the number to start at. It shows in headers,
  footers, the table of contents and page references, and is Word's own setting in a `.docx`, both ways. A page number
  field with a format of its own keeps that. `pageNumberFormat` in the builder, `PageNumberFormat` in .NET; `getPages()`
  gives each page's number as it is printed as `label`.
- **Word count.** The status bar shows the words, and those of the selection ("120 of 5,400 words"). Click it, or Review ▸
  Word count, for pages, words, characters, paragraphs and lines, for what to count, and to set a **goal**, which is saved
  in the document (`Document.wordGoal`, `wordGoal()` in the builder) and drawn as a line in the status bar. Chinese and
  Japanese are counted by character, as in Word. A list of sources is counted unless you turn that off. Notes, headers and footers are no longer counted unless you ask.
- **Print**: File ▸ Print and Ctrl+P open the print dialog on the PDF, also in read-only mode, and `print()` does so from your
  code. `view.print: false` turns the first two off.
- **Shortcuts from Word**: links (Ctrl+K), alignment (Ctrl+L/E/R/J), headings (Ctrl+Alt+1 to 6, 0 for normal text), font size
  (Ctrl+Shift+> and <, Ctrl+] and [), sub- and superscript, strikethrough, case (Shift+F3), clear formatting (Ctrl+Space),
  lists, indents, footnote, endnote, comment, and replace (Ctrl+H). Ctrl+/ lists them. A shortcut of your own `commands` on
  the same keys wins. Headings 3 to 6 are added to the styles when first used.
- **Paste** makes lists, headings, tables and spacing of what Word, Google Docs, Excel and web pages put on the clipboard, in one
  step of undo. Cells of a spreadsheet go into the cells of a table, an address over selected text makes it a link, and
  Ctrl+Shift+V or the context menu paste without formatting. Pictures can be pasted and dropped; one that the clipboard only
  has the address of is left out, with a notice, because the editor makes no request to other sites.
- **While you type**: `->`, fractions, addresses that become links, and `---` with Enter for a line, next to the quotes, dashes, signs
  and lists there were. Each change is a step of undo of its own, which gives back what was typed, and has a switch in
  Settings; `behavior.autoformat` sets what is on at first. `3)` starts a list at 3. Raised ordinals (1st) are off.
- **Leave features out**: `features: { captions: false, citations: false, watermark: false, mailMerge: false, compare: false }` takes them out of the ribbon and of
  every menu, and `setFeatures()` changes that later. Documents that have them stay as they are. `onFeatureUsed` tells you,
  once for each, that somebody used one. See [EMBEDDING.md](docs/EMBEDDING.md#leaving-features-out).
- **Export as a web page, Markdown or plain text**: File ▸ Export ▸ More, and `exportText("html" | "md" | "txt")`. The web page is
  one file with its styles, pictures and equations in it. Markdown has footnotes, tables and equations as LaTeX, and a
  picture's description in its place. `view.exportText: false` removes the button.
- **PDFs have a title, author, subject, keywords and language**, from the Word file or the text.
- **Going through comments and suggestions**: Review has New comment, which takes the word at the caret if nothing is selected,
  previous and next for both, and accept or reject and go to the next.
- **Spelling, from one mistake to the next**: F7, or Review ▸ Proofing ▸ Spelling, goes through the whole document and offers
  corrections for each. It is there if you gave `spellcheck`, whose `check` then gets words that aren't on screen too.
- **Language of the text**: Review ▸ Proofing sets it for the selection or the paragraph, for spellcheck, and
  can keep text out of spellcheck (`CharStyle.noProof`, Word's "Do not check spelling", `noProof()` in the builder).
- **Compare**: see what is different in another version of a document, with tables, notes, headers and footers, moved
  paragraphs and formatting. Review ▸ Compare takes a Word file or an earlier version, the version history has
  "Compare with now", and hosts have `compareWith()`. The result is a view of its own, and can be saved as a Word file in
  which every difference is a tracked change.
- **Mail merge**: the new **Mailings** tab writes one letter to many people. Recipients come from a CSV, TSV or Excel file,
  from cells copied out of a spreadsheet, or are typed in. Fields and rules ("if Title is empty, then …") go into the
  text, the preview shows the letter of each recipient without touching the document, and the letters come out as one
  Word file or PDF with page numbers of their own, or as separate files in a zip. All of it happens on the page: the
  list is never sent anywhere and isn't saved in the document.
- **Mail merge fields**: `MERGEFIELD` fields of a Word file, also within conditions, headers and notes, are shown as
  «Name» on a light background and written back as fields. `mergeField()` in the builder and `MergeField()` in .NET.
- **Server: webhooks about comments and suggestions**: `comment.created`, `comment.replied`, `comment.resolved`,
  `comment.reopened`, `suggestion.created` and `suggestion.resolved`. They say who did it, in which document and thread,
  the text and the passage it is about, and who else took part, so that you know whom to notify. Suggestions are
  counted per person and sent once they have stopped (`suggestionQuietMs`, `SUGGESTION_QUIET_MS`). `"*"` subscribes to
  every event. Existing webhooks get what they got before. All events have an `id` now, the same each time one is sent.
- **Server: `GET /docs/:id/text`** gives the plain text and the number of words, for a search index.
- **Server: `POST /docs/:id/copy`** (`copyDocument()`) makes a new document from an existing one or one of its versions.
- **Server: `GET /docs/:id/info`** and `POST /docs/info` tell a backend the size of documents, their versions, the last
  change and how many have them open.
- **Server: webhooks reach a receiver that was away.** One that fails is tried six times within about 13 minutes instead
  of three times within three seconds, also after a restart of the server. `Retry-After` is honoured, and a 4xx other
  than 408 and 429 is final. The log of deliveries says when the next try is (`retryAt`). If your `.env` has
  `WEBHOOK_MAX_ATTEMPTS=3` from the example, remove it. Customers whose receivers don't answer don't hold up others, and
  nothing is tried again for a deleted document. `mayDeliver` lets your code hold back the webhooks of a customer.
  See [the server's README](backend/README.md#webhooks).
- [AUTH.md](docs/AUTH.md#guests) says how to let in guests without an account.
- **Server: readers who see only the present.** The token claims `history: false` and `comments: false` (also for
  `authorize` and `restrict`) close removed text, versions and activity, and the comments. Until now everybody who may
  read a document could fetch those. The editor hides what it has no right to. See
  [AUTH.md](docs/AUTH.md#without-the-history-or-the-comments); upgrade every server and editor before you use them.
- **Captions.** References ▸ "Insert caption" (also in the menu of a picture, shape or table) numbers a figure, table,
  equation or a label of your own, with the chapter's number if headings have one. "Number This Equation" puts "(1)" at
  the right margin. Numbers are worked out while the page is laid out, so inserting, moving or deleting a caption
  renumbers the rest for everybody at once, and no two people send competing changes.
- **Lists of figures, tables and equations**, any number of them beside the table of contents, with leader dots, page
  numbers and Ctrl+click. "Update" in the References tab updates them too.
- **Cross-references** to headings, numbered items, captions, notes and bookmarks: as text, number, page, or
  "above/below". They follow what they refer to, and read "[reference not found]" when it is gone.
- **Numbered headings in one click**: References ▸ "Number headings" (`1, 1.1`, `I., A.` or `Chapter 1, 1.1`).
- All of these are read from and written to `.docx` as Word's own fields and lists, and are in the `DocumentBuilder`
  (JavaScript and .NET): `caption()`, `listOfCaptions()`, `numberHeadings()`, `equation(…, { numbered: true })`, and
  `crossReference()` with `"number"` and `"position"`.

- **Version history** is under File too, and hosts can open it with `showHistory()`.
- Server: **`minProtocol`** (`MIN_PROTOCOL`) closes tabs that still have an old editor, with a message to reload. Leave it at
  1 until all of your editors are updated ([DEPLOY.md](docs/DEPLOY.md#closing-tabs-with-an-old-editor)).
- **Form fields of older Word forms.** Check boxes, text fields and drop-down lists (FORMCHECKBOX, FORMTEXT, FORMDROPDOWN) can be
  ticked, filled in and chosen from, and are the same fields in the file that is saved, so that Word's form still works. Before,
  the boxes and lists were missing without a word, and what was filled in was only text.

### Changed
- **Tables made here have lines.** A new table has Word's "Table Grid" (half a point, all sides), and so do pasted
  rows, tables from the builder (`borders: {}` for none) and the example document. Before, the screen showed a light
  grid and the saved .docx had no lines. Tables made before get the lines too, on screen, in the PDF and when saved.
- **A table without lines prints without any.** The PDF and print drew light grey ones round its cells. The screen marks
  such cells with a dotted grid (`theme.grid`, `"transparent"` to hide it).
- **The editor is about 30 kB smaller to download** (gzipped). The example document, which only an editor with no
  `docId` shows, and the Font, Paragraph, Settings, keyboard shortcuts, Size & Position, contents options and content
  control windows and the command palette are loaded apart from it; the windows as soon as the browser is idle.
- **Existing documents get other line and page breaks: lines are now as high as in Word.** They were mostly too low,
  by how much depending on the font and the line spacing, and a spacing below single did nothing. So a page held other lines than in
  Word. A line is now as high as Word makes it for the font that the document names, also where another one is drawn in its place
  (Verdana, Segoe UI, Aptos, Consolas and others), times the line spacing. What a spacing adds is below the text, and may
  reach past the end of the page; "at least" adds above the text; "exactly" has the text at the same place in every font.
  Superscripts count with their full size, raised text with where it stands, bullets with their own font, and spaces and tabs not at all.
  All of it is measured in Word. The editor, the PDF and the server do the same.
- **Tables and pictures have no space of their own around them any more**: it was 9 pt above and below, and in Word there is
  none. A picture, shape, equation or chart now has the space before and after and the line spacing of its paragraph, which a
  `.docx` brings along and gets back (`spacing` of the block). One that you insert has those of the paragraph it is put in at,
  and none where a program builds it. The lines of a table count in the height of its rows, as in Word, so a table with
  thick lines is higher than before, and a page can hold other rows. Custom blocks of your own keep their space.
- **Pages of Word files begin where Word begins them.** A page break in a paragraph of its own ends the page before, instead of
  leaving an empty line at the top of the next, and is written to the `.docx` as the break it was (`pageBreakOnly`). A header or
  footer that is higher than its margin takes exactly its own height from the text: it was 4.5 pt more, and empty lines
  at the top of a footer lay under the text. Hidden text whose paragraph mark isn't hidden leaves an empty line (`markShown`). A
  small picture or line has a line of at least the height of text, and thick outlines and shadows have their room
  (`effectAbovePx`, `effectBelowPx`). Space before a paragraph also counts at the top of a column that begins below something else.
  Line spacing is kept exactly: rounded, it put the end of a page up to 2 pt too low.
- **Headers and footers are half an inch from the edge of the paper** if they don't say otherwise, as Word and the saved file have it. They were in
  the middle of the margin, and a tall one at the edge, where most printers can't print. And each page's text begins below that page's
  own header: with a different first page, all pages left room for the tallest one.
- **Letters are as far apart as in Word.** Word kerns text only where the file asks for it (`w:kern`, "Kerning at/above" in the
  font dialog), and draws no ligatures. Here every text was kerned, so pairs such as "AV" and "To" were closer together, lines up to 6 pt
  narrower than in Word, and some ended at another word. Now `kerningMinPx` decides, in the editor, in PDFs and on a server alike.
  Where text is kerned, that goes on across a space (". A", " T" and " W" in Arial and Times New Roman), which lines didn't count on.
  New documents have it on, like those of Word, in the editor, `blankDocument()` and the builder's default styles; with a `stylesheet` of
  your own, set `kerningMinPx: 1.33` in its default style for it. Text that isn't kerned says so in the `.docx` where its styles are.
  Custom fonts in WOFF files keep their kerning. A `.docx` made here now names its document defaults, though they are empty: without them
  a new Word used its own, kerned the text, and ended some lines at another word than here.
- **A line no longer ends at a space beside a non-breaking space**, as in Word, before it or after.
- **Several spaces in a row, and those at the start of a paragraph, take their room**, as in Word. They were drawn as one space
  and none. At the end of a line spaces still take no room.
- **The caret follows a space or a tab that you type at the end of a line.** It stood still until the next letter came, as if nothing had been typed.
  As in Word it goes on into the margin when the line is full or aligned to the right. The End key, a click behind the text and
  a selection reach the last of these spaces, and formatting marks show them. In an empty paragraph that is centred or aligned to the right, the caret
  stands where the text will begin, and not on the left. A line of the layout tree has these places in `trail`.
- **Justified text reaches the right edge.** Its lines ended one gap short of it, since the space at the end of the line was given its part
  of the room. And as in Word, a line of justified text gets one more word when its spaces need to give no more than a quarter of their
  width for it, and less than half of what they would gain without it. Only in files of Word 2013 and later (compatibility mode 15).
- **A row with lines of its own** (`w:tblPrEx`) has these and not the table's: lines appeared where Word draws none, and each such
  row was half a point too high.
- **The cells of a row share the largest margins that one of them has**, above and below, as in Word, so their texts begin at the
  same height. The least height of a row doesn't include them, and an exact height only the upper one: such rows are higher than
  before when cells have margins above or below.
- **Tables of a `.docx` stand where Word puts them.** The margins of the cells also come from the table's style: none where that isn't
  based on the default one, and half a point where the file has no table style: here they were always 0.19 cm left and right, so cells had more lines than in Word. A table that is
  wider than the text stays so, up to 22 inches, and stands out on the right, or on both sides when it is centred: it was
  made as wide as the text. A table with fixed columns and no width is as wide as these, and in such a table the widths of the cells
  count before those of the grid. With AutoFit, the width of a cell is what it gets when there is room, and no longer the least that it takes:
  such tables could run off the page. A table whose file names neither a layout nor a width goes by its cells and their content, as with
  AutoFit; it was as wide as the text here, and saving gave it fixed columns, in which Word could cut off a picture. A line that a cell lacks
  though the table has one there stays away after saving. In files of Word 2010 and before (compatibility mode below 15), and in those that name no mode, a table's indent
  is that of its text, so its edge lies further left by the margin of the first cell, and it is written so as well.
  A column with AutoFit is never narrower than its longest word, unless the longest words don't fit on the page together: then each column gives up
  the same part. Words were cut into letters there. Cells with widths in percent make the table as wide as one of them needs for
  its share, where they always filled the page, and the columns without a width share what is left. Text of several formats no longer
  wraps in a column that is exactly as wide.
  `preferredWidth` can be more than 100 %, and in percent it also counts with AutoFit to Window, which sets it back when chosen in the menu.
- **Equations have the same size here and in Word.** What was written to a `.docx` didn't say how large an equation is, or said it where Word doesn't
  look: one that you make here has 16.5 pt and had that of the text in Word, also after you had resized it. From a file it is read
  where Word looks, and without a size an equation is as large as the text of its paragraph; it always had 16.5 pt. Those in a file saved by an earlier
  version are now as large here as they were in Word all the time, but one that was resized keeps its size.
- **Formulas typed in Word look here as there.** Word keeps what is typed in one go together, such as "2a+b", and its letters stood upright here,
  without space around the signs. A fraction in one line has its stroke, and normal text in a formula stays that when saved.
- **Formulas take as much room as in Word**, so that lines and pages with them end where Word's do: letters, fractions, roots, sums, integrals,
  brackets, braces, matrices and the space between them have Word's size and place. A formula with nothing beside it on its line is large and
  in the middle, also when it is in the text of a paragraph. The numbers of equations written with `#` in Word stand at the margin. A new
  equation is as large as the text at the caret. Functions such as sin, and limits of a sum or an integral that stand where they usually
  don't, stay so in a `.docx`.
- **A page number in a list of figures, or a date, keeps its look when Word updates it.** It took that of the default style. Lines with
  fields in text smaller than usual, as in tables of contents, were also higher in Word than here.
- **A line between columns is as long as the longest column**, and there is none beside an empty one, as in Word. It went down to the end of
  the page.
- **Footnotes and endnotes stand where Word puts them**, so pages with notes can hold other lines than before. The number is raised, right in
  front of the text, without an indent. A footnote that doesn't fit below its number goes on at the bottom of the next page, at least two
  lines on both; before, the text with its number moved. Above the notes is one line of the default style. On a page with footnotes
  the line spacing of the last line and the space after it have to fit, too. Endnotes begin right below the text and no longer at the bottom of the page or on
  one of their own, and go on over as many pages as they need. In the `.docx` a note's number looks like its text. Behind that of a note made here comes a space, on the page too; notes from a file
  have what the file has there. Endnotes made here are counted 1, 2, 3 in Word as well: it showed i, ii, iii. An indent of the note's own stays, and with a tab after the number that stands where the line begins.
  A note longer than a page, or several in one line that are, no longer lose their beginning above the page's edge. A space that a note begins with is kept in a `.docx`.
- **Entries of a table of contents are as wide as in Word**: they ended half an inch before the page number and took more lines. If the last line
  leaves no room for the number, that stands on a line of its own.
- **Table rows go on on the next page, as in Word**, if something of every cell fits on the first. Up to now only rows taller than a page
  did, and a table with merged cells moved whole to the next page. Rows with "Allow row to break across pages" off, an exact height, or text kept with the
  next stay whole, and a table's header no longer stands alone at the end of a page. A heading above a table stays with the first lines of its first row.
- **Laying out a document comes to an end whatever sizes are in it.** A margin, a line or a height larger than the page could add pages until the memory was full, or
  stop with an error. After 100 pages in a row without any content, all that is left goes on one.
- **An empty paragraph that ends a section stays on the page before it when that is full**, as in Word. It made an empty page.
- **The space between two paragraphs is the larger of the space after the first and the space before the second**, as in
  Word. Up to now it was both together, so pages can hold more than before. In a `.docx` with "Don't use HTML paragraph
  auto spacing" it stays both, and the setting is kept (`sumParagraphSpacing`). Automatic space is 14 pt, and none between
  the items of a list or at the edges of a cell. Contextual spacing works in table cells, headers and footers too. A
  paragraph with "page break before" has no space above it in documents of Word 2013 and later.
- The toolbar has a **References** tab (table of contents and notes, which were under Insert) and a **Review** tab.
- The ribbon item `insert.pages.section-break-next-page` is now `insert.pages.section-break`, a menu.
- **Word files keep every section**, when they are opened and when they are saved: how it starts, its page size, margins,
  columns, borders, line and page numbers, headers and footers. Until now many were merged with the last one, so a
  portrait page could turn landscape and a section break could become a page break or disappear. A report made of many
  sections may have other page breaks than before: each section starts its page, as in Word.
- **Citations of Zotero, Mendeley and EndNote stay as they are**, also in notes, tables, text boxes and headers. Until now
  a paragraph kept only one of them, notes none, and the saved field went around the whole paragraph, so the next refresh in
  Word replaced the text there. They can be moved and copied, and are deleted as one piece. In a document that an earlier
  version stored, such a field is written only if its code says which words it was, and otherwise left out: cite again there.
  What EndNote and Mendeley Cite keep in the file besides is kept too. A list of sources stays theirs when it is cut and
  pasted whole, compared, or changed with suggestions that Word accepts or refuses. What you write between its entries is
  part of the list, as in Word, and is gone with the next refresh. A field of yours (`resolveField`) within a sentence
  can be updated now, and the sentence stays.
- **Line breaks in Word files stay line breaks** (Shift+Enter). Opening a file made a paragraph of each line, so addresses,
  poems and list items lost their indents and spacing, and the next save had them as paragraphs. Fields and tracked
  changes with a line break stay whole too. Documents that are stored already stay as they are. The warning
  `soft-breaks` is gone.
- **Word's own list of sources** keeps its placeholders and a style that the editor doesn't have, which is shown as APA here.
- **Page borders** made here have the same distance from the edge in Word. They were at the very edge of the sheet there.
- **Notes**: two endnotes at the same place stay two; the second was lost. A note's number that isn't raised in the Word file isn't here either.
- `# ` at the start of a line no longer makes a heading unless it is turned on in Settings or `behavior.autoformat`.
- Enter at the end of a heading, title or caption goes on with normal text.
- The **command palette** opens with Ctrl+Shift+P or Alt+Q: Ctrl+K is for links now.
- The collaboration protocol is version 2, for the operations `setWordGoal`, `setWatermark`, `setTocList`, `setSource`,
  `setCitationSettings`, `setStyle` and `setDefaultStyle`. Update the server before the editor. A tab that still has
  0.13 open doesn't know these, so the server gives it the whole document anew after such a change; what was typed there stays.
- `getAuthToken` has to answer within 30 seconds ([AUTH.md](docs/AUTH.md)). If yours waits for somebody to sign in, return
  `""` and do that on `authError`.
- What is typed right before or after a field isn't part of the field any more.
- Server: `POST /admin/webhooks` refuses events that don't exist, and `PATCH /admin/webhooks/:id` can change `events`.
- Server: people who can only read or comment aren't added to the list of users any more.
- Server, for your own code: `WebhookDispatcher.onReviewOp` takes the whole envelope, and `close` returns a promise.
- Server, if you have a `ChangeStore` of your own, this is all that changed in it since 0.1.0:
  - new: `getBrief`, `getDocumentInfo`, `setWebhookEvents`, `updateDelivery`, `claimRetries`, `openReviewBatch`,
    `claimReviewBatches`, and for restoring a version `getNamedVersion`, `appendWithReview` and `held`
  - `getBrief` returns title, creator, a `revision` that every edit, comment and suggestion changes, and `created`, which
    tells a document from a deleted one of the same id. `created` may be left out: then people who may not see the
    history have to open the document again after a lost connection
  - `recordDelivery` gets `retryInMs`: when to try again, or null. Delivery records have a `retryAt`
  - `getReviewSnapshot` takes a second argument: no overlay of a later version than that
  - note the `PROTOCOL_VERSION` with each snapshot and overlay you store. If an older server can run on the same data after
    the upgrade, `getSnapshot` and `getReviewSnapshot` have to leave out what it stores from then on, except version 0, and
    `putSnapshot` and `putReviewSnapshot` have to replace it. Otherwise the watermarks, sources and goals that it doesn't
    know are lost
  - `appendReviewOp` gets `seen`, and answers null instead of storing if there are newer ops than that one. One that doesn't
    look at it works as before: two servers can then take a reply to a thread that is just being deleted. The same goes for
    `head`, and what is done to a suggestion while a version is being restored

### Fixed
- **Arrow up and down in a table go to the cell above or below.** They went to the one before or after, so that what was typed next
  was in another column. From outside, the caret comes into the column that it stands at.
- **In a header row that is repeated on each page, the caret stays where one writes.** It was shown on the last page of the table.
- **"Select all" means everything.** A picture above the first line or below the last was left out, and so missing in a copy. The button
  left out a table at the top. In a document with footnotes, what was selected could be neither deleted nor typed over.
- **What is typed in a table with placeholders stays in its cell.** In a cell without a content control of its own, or after the
  first letter over a placeholder that goes away, it went into the placeholder of another cell.
- **A link ends where its text does.** Everything that was typed after a link at the end of a line belonged to it, the next paragraphs
  too. In a saved Word file links are blue and underlined now, as they are here; one that isn't in the file it came from stays as it was.
- **A picture in a table cell is as large in a Word file as one sees it.** One wider than its cell was made smaller here only, and
  cut off in Word.
- **The Tab key puts in a tab.** Outside lists and tables it left the document, and what was typed next was lost or pressed a
  button. As in Word, at the start of a paragraph it indents the first line and then the whole paragraph, Shift+Tab
  takes that back, several selected paragraphs are indented together, and a numbered heading becomes one of the next level.
  Ctrl+Tab puts a tab into a cell, where the browser doesn't take it for itself. Escape and then Tab still leaves the document.
- The ribbon is equally high under every tab. Home was 12 pixels higher, so the page moved when the tab changed and a click landed a line off.
- **A page number is one thing.** Backspace after one left "{page" in the text, typing over a double-clicked one gave "{pageX", and
  copying gave "{page}". It goes, is selected and is passed by the arrow keys as a whole now, also the number of pages and
  the date in headers and footers. What is copied, and a text, HTML or Markdown file, has the number that stands on the page.
  Change case leaves it alone, it counts as one digit, and screen readers and suggestions call it "page number".
- Where a heading had suggestions, the table of contents ran the old and the new words together, also in the PDF, and went on
  doing so after "Accept all". Now the contents, cross-references and lists of figures say what will be there once all is
  accepted, as in Word, and so does the Headings pane; a file or print without the suggestions has its headings as they are
  there. Words suggested to go aren't counted any more.
- **One button updates the contents.** "Recalculate TOC page numbers" left renamed and new headings out, and "Insert / update table of
  contents" beside it could take the look of contents that came with a file. Now "Update contents" asks: "Everything" brings in headings
  and captions that are new or have changed, line by line, and "Page numbers only" leaves the words. Where contents from a file would
  have to be listed anew, it says so first. "Insert contents" is a button of its own. Their ids for `customizeRibbon` are
  `references.contents.update-contents` and `references.contents.insert-contents`.
- **A PDF or print went out with an outdated table of contents or list of figures, and nobody was told.** The PDF and Print buttons
  ask first now, with "Update" and "Leave as it is"; somebody who can only read gets a note. Documents that were opened from a
  .docx with an earlier version aren't asked about. The numbers of notes in a heading are no longer in the contents, as in Word.
- **A picture in a line of text no longer divides its paragraph in the saved file.** A letterhead with a logo beside its text came back
  as two or three paragraphs, which moved the pages. It is written as one again, with the line breaks beside the picture, as long as the
  picture and the text stay side by side and look alike. On the page the picture still has a line of its own.
- **"Page break before" on a paragraph with a picture in its line** came back on each of its parts, and every save added a page break.
  In front of a picture it was lost, or moved to the text behind it. A floating picture in front of a page break stays on its page.
- **The box "Open | Resolve" no longer covers the line above while you write in commented text.** It comes with a click and
  goes with the next key, and no longer comes where the commented words are gone.
- **You see at a glance which comments are open.** Resolved ones kept their colour in the text. Now only their grey dot at the
  edge stays, and the Review pane still lists them and goes to them.
- **A reply to a comment that was resolved meanwhile opens it again.** It went unseen into the resolved one. Everybody also has the
  replies in the same order now: until a reload, your own came before those of others that were sent earlier.
- **Two people who write at the same spot no longer get their letters mixed**, such as "BAravo lpha": each one's text stays in one
  piece, one after the other. Also in tables, headers and notes. The server has to be updated too; a tab that still
  has an older editor can get its own text divided until it is reloaded. A selection no longer grows by what somebody else writes right behind it.
- Somebody else's caret no longer stands some letters too far to the right after they typed fast.
- **GIF and WebP pictures were grey boxes in a PDF and in print.** They are drawn now when the PDF is made in the browser; on a server they
  still are boxes, with the warning `image-format-unsupported`. PNGs with a small palette and transparency, with one transparent colour, or
  interlaced with few colours came out wrong, on a server too.
- **When a picture can't be drawn in a PDF, in print or in letters, the editor says so.** Letters also say which characters no font has.
- A font pasted from Word or a web page is named without quotation marks, and the inspector shows a font that its list lacks.
- Letters as files are named after a column that differs in every row, or numbered, not after whatever column comes first.
- Typing over the first words of a paragraph, right up to a cross-reference, lost the first letter and put the rest behind the
  reference; before a page or merge field, what was typed became part of the field. The same went for "Replace" and
  `replaceText` of `DocumentEditor`, there right behind a field too. All of it stays where it was typed now.
- **A saved .docx lost the margins of its text boxes, and their text moved to the middle.** Both are written back as they came, also from
  older (VML) text boxes. The page here and the PDF draw them too.
- **"Insert image" and the other Insert commands did nothing while a picture or drawing was selected.** A new picture now takes the
  selected one's place, with its width and wrapping. Everything else goes behind the object and its caption, or says why it can't.
  A picture or table inserted at the start of a paragraph, or in an empty one, no longer leaves an empty line above it.
- Text with character scaling is broken into lines at the width it is drawn with, no longer at its unscaled width. The
  scaling widens or narrows the letters but not the letter spacing, as in Word, on screen, at the caret and in PDF.
- **Lines switched off in a table of a table style stay off.** A table with "Table Grid" and no lines got the full
  black grid after one save. What the table, a cell or the style's header row, total row, columns and stripes say
  of lines is now read as Word reads it, and written as "none" where the style would draw one.
- **EMF, WMF and TIFF pictures of a .docx were left out, and gone in the file that was saved.** They stay in the document now, with a box
  that says what they are, and are there again in Word.
- Bars and braces over or under a part of a formula were saved as a short dash or a small brace in the middle.
- **The hat, tilde, arrow or dot over a letter stood in the middle of it in Word.** `\overline`, `\underline`, `\overbrace` and `\underbrace` work in LaTeX, and are what a formula from Word is written with.
- In a formula from Word, P(A|B) could become P(A,B), a bar below could move above, and text that Word shows could be invisible. A bookmark, comment or spelling mark in one became a "?" in the saved file.
- Numbers in front of a letter, as in ¹⁴C, stay in front of it. They were shown and saved behind it.
- "Edit equation…" and then "Apply" without a change leaves the formula as it was. It could lose spaces and the way equations are aligned.
- "Cut" without a selection deletes nothing. It took the letter before the caret.
- **Formulas can be copied and pasted**, between documents, to and from Word and from web pages: they were a character that
  shows nothing, or missing. As plain text they are LaTeX. An object such as a formula of MathType can be moved and copied
  in its document; anywhere else its name is pasted.
- **A selected picture, shape, text box, chart or equation can be cut and copied**, with Ctrl+C, in the menu and the ribbon: nothing
  happened, and the old clipboard was pasted. A picture is there as a PNG too, for programs that take only that. Pasting while
  one is selected puts it behind that one.
- Footnotes and endnotes in the same paragraph no longer change the text beside them when both get other numbers and one
  gets longer, from 9 to 10.
- **Formulas of MathType and other embedded objects of a .docx were left out, and gone in the file that was saved.** They stay
  in their line now, as a box of the same size that says what they are, and can be opened in Word again. Together they can have 2 MB in
  a document; beyond that, and for linked objects, their picture stays, with a warning. ActiveX controls are still left out.
  A comparison sees when one was replaced by another. Addresses and files outside of the document that an object leads to, such as
  a picture on a server, are removed when it is opened, with the warning `embedded-address-removed`. What is in the object itself isn't
  looked at (see [DEPLOY.md](docs/DEPLOY.md#files-from-strangers)).
- When the connection dropped while comments and suggestions were still loading, they stayed away until the next
  reconnection, or the editor stopped with "the server has an older version of this document".
- When comments and suggestions couldn't be loaded, though the connection was fine, the review pane said that there were none.
  Now it says that they can't be loaded, and the editor tries again by itself until they are there.
- **Restoring a version brings back its suggestions.** After "Accept all", going back to a version from before it left what
  had been inserted and deleted side by side as plain text ("six weeksthree months"), with nothing to say so. Now they are open suggestions
  again, for everybody, also in versions stored by 0.13. Later suggestions go, and comments stay on their words. The preview shows
  the suggestions, "Compare with now" no longer counts them as changes, and Ctrl+Z takes the restore back. What there was before
  a restore is kept as a named version, with its suggestions. A document that was
  already restored this way can be put right by restoring the same version once more. Who accepted or rejected something
  before they heard of a restore is told that it wasn't saved, and none of the text that came back is deleted by it.
  Known limit: text that wasn't saved yet, as it was typed offline, is lost if the restored version doesn't have its paragraph.
- **Writing goes on when somebody restores a version.** The caret stays between the same words. Before, it kept its number of
  letters, and what one typed landed inside another word. If the version doesn't have the paragraph, one goes on at the end
  of the nearest one above; before, there was no caret any more, and what one typed was lost.
  The same goes for text boxes and headers, and for the text one goes back to from a header.
  What wasn't saved yet goes between the same words, too, not to where the same number of letters is in the restored text.
- **Selected cells stay selected while others write.** Before, the first letter of anybody else ended that, and Delete then took
  letters from the first cell only. It does end when somebody puts a row or column of theirs in between.
- **Suggestions and comments stay marked while a header is written.** Before, the first letter in a header or footer took all
  marks from the text until the document was loaded again, and deleted words read as if they were still agreed. What is
  suggested in a header now has its mark outside of editing it, too, unless there is a page number in the same paragraph.
- **A picture or text box that was dragged to the right in Word is at the right.** With text flowing beside it, it was put at
  the left, or on a line of its own if its paragraph was centered. The text begins beside it on that side now, on screen and
  in the PDF. Its exact distance is only kept for Word, as before, and in table cells it still goes to the left.
- **What a Word file can't mark is said.** Suggestions in headers, footers, notes, text boxes and paragraphs with fields to fill
  in are written into a .docx as if they were accepted. That was only in the browser's console; now there is a message.
- **A comment for a picture doesn't go somewhere else.** Who may only comment can't select a picture. "New comment" after a click
  on one went to the text that was selected before. Now it says to select the caption.
- **Text of yours that is lost is shown to you.** When somebody restored a version without the paragraph you were typing in, or
  deleted that paragraph, before your text was saved, it was gone, and the editor said that all was saved. Now a message says
  who did it and shows the text, with a button to copy it.
- **Server: a document with tens of thousands of edits no longer uses up the memory** when it is opened for the first time after
  an update of the server, or when an early version of it is restored. Others don't have to wait for it either.
- Hebrew and Arabic typed in the editor are saved marked as written from the right, so that Word orders them, and the
  numbers and signs among them, as seen here.
- Text whose font comes from the theme is saved referring to the theme again, until another font is chosen. Text merged or pasted into a document with another theme is saved with the names of its fonts, and a Japanese or Chinese font that is chosen is now set for the Japanese or Chinese text too. Japanese
  headings opened and saved kept their look in Word only so.
- Spaced Arabic on a justified line with non-breaking spaces no longer starts outside the margin on screen.
- Word refused a saved file in which a bookmark ended inside a content control for plain text, a date or a choice, behind
  some of its text. Such a control is now written as one for rich text. A bookmark that only begins in one leaves it as it is.
- A run in an East Asian font such as MS PMincho keeps it for its East Asian text when saved; it took the document's
  default, such as MS Mincho.
- The page field of a text box in the text was shown as `{page}`, on screen and in the PDF.
- Page numbers and the other tokens in text boxes of headers and footers were shown as `{page}`, on screen and in the PDF.
- A `$` in a font name no longer breaks the styles of a saved file, and one in the namespaces of a chart or SmartArt no
  longer breaks the drawing that is put back.
- **Saving no longer joins right-to-left text with its neighbours.** Runs that differ only in their direction became one
  when a document was opened, so Word showed the saved file with the words in another order. The same went for runs
  that differ only in their character style.
- **Character spacing is drawn.** Expanded and condensed text took up its spaced width but was drawn without the
  spacing, on screen, in print and in the PDF, so condensed text ran into what followed and underlines and highlights
  stuck out. Arabic and other joined scripts are stretched to their width, so their letters stay joined.
- **Right-to-left text keeps the spaces between words**, on screen, in print and in the PDF: one space of a line
  was lost and the line stood a space away from its margin. In the PDF, words in one stretch of text also stay in
  their order, brackets face the right way, and numbers in Arabic digits read from the left.
- Hebrew and Arabic in list labels, behind a tab of a left-to-right paragraph and in field results was printed backwards
  in the PDF, and a number in such a field result came out turned around.
- Spaced Hebrew letters lay over each other in the PDF in fonts that shift letters into place.
- Non-breaking spaces of justified lines were widened on screen, so those lines ran past the margin. They keep their
  width, as in Word.
- Undoing a tick, a choice or a date in a content control that somebody else had changed since left both in it, such as two boxes. What
  the other one has set stays now.
- **Enter after a page break no longer starts another page.** After Ctrl+Enter every new paragraph had a page break of its own.
  The same goes for a column break, for pasting several lines there, and for a picture or table put into that paragraph.
  "Page break before" isn't repeated either, whether it comes from a Word file or from a style.
- **A Word file that is opened and saved keeps its pages in Word.** Many moved: a report of 81 pages had 90 after
  correcting one letter, and its table of contents was wrong. What was lost, or came back a little different: indents and tabs of
  lists, padding, lines and widths of tables and their rows, the size of empty lines, line spacing to the last digit, "Keep with
  next" where a style says it and the text doesn't, where a page or section break stands in its paragraph, how text runs
  around a picture and where that hangs, and Word's compatibility settings. A picture beside the text no longer divides its paragraph.
- Word opens every file with content controls that we save. It refused those in which one for plain text, a choice, a date or a
  checkbox had several paragraphs, a picture, a note, a comment or a field in it, as other programs write them. Such a
  control is saved as rich text now, and the export's warnings say so. The same goes for one that is bound to data. Nor did Word
  open a file with a comment on a paragraph that has such a control.
- Nothing is lost beside a formula any more. Of a paragraph with a display formula only the first formula was read; its text, the number of the formula, its bookmarks and other formulas were gone, without a warning. As in Word, the formula has a line of its own where nothing else is on that line, and is in the text elsewhere. Numbers after `#` in an equation array, and the places where equations are aligned, are kept.
- Text is read wherever it stands in a Word file: in table rows and cells with a content control around them (a control around a cell is kept, inside of it), in custom XML, in text that was moved or has a direction of its own, behind phonetic guides, in tables in text boxes and in MACROBUTTON fields. All of it was lost silently. Where text still can't be shown, a warning says so: in cells that are merged with the one above, in WordArt, in old equation fields and in fields without an end.
- Saving a Word file warns when somebody's own text stands inside a reference list of Zotero, Mendeley, EndNote or a similar program, which replaces it when it next refreshes the list.
- A paragraph that makes room for a footnote no longer leaves a single line of itself at the top of the next page.
- **A line or shape in a header no longer pushes the text off the pages.** One in front of or behind the text, such as the line
  down the side of a letterhead, was given room in the header: a letter of one page had 54, all without its text. It
  takes none now and stands where the file puts it, under the text of the page. Where a header or footer is too tall
  itself, 40 % of the page is shown of it, as in Word, and the text keeps the rest. While you edit it, all of it is there.
- A picture or shape that text runs beside takes no height in a header or footer either: it stands where the file has it, such as
  two logos side by side, with the header's text beside it, and the text of the page runs round what hangs out of the header.
- Shapes and pictures in old Word files (VML) float where the file puts them. They stood in the text and took its room.
- **Text in tables in headers and footers shows.** In a footer all of it was missing, in a header some or all, on screen and in the PDF.
- **Vertical text in a table cell is there however it is aligned.** Centred or right-aligned, it stood far off the page, on
  screen and in the PDF. It also takes the height that its row has, as in Word, and is broken to that, where it made the
  row as tall as the text is long; and the cell's own alignment moves it across. Where Word would cut it, it is cut in files
  opened from Word only: in other documents the row is as high as the text needs,
  at least 2 cm if it has no height of its own, and is saved with that height for Word.
- Page numbers in headers and footers have the size and the font of the text around them in Word.
- A turned picture or shape in line with the text has room for its corners, as in Word. In saved files Word no longer cuts them off.
- SVG pictures show in Word. They were saved as PNG files, which Word shows as an empty frame; files saved so are read rightly now.
- Page numbers that start anew are read also from files of programs that write this apart from the numbers' format.
- **Word called some files damaged that were saved here.** Those with the short document id that some programs write (`w14:docId`),
  and those with a link in a footnote or an endnote. Documents that are stored already are written right from now on.
- A paragraph that switches off the automatic spacing of its style (`w:beforeAutospacing="0"`) has no 14 px of space more after
  saving. Nor does one whose automatic space was changed here.
- What Word reads in spite of its own schema is written as that says: one `w:rFonts` in a style, and the order in
  table styles, compatibility settings and bracketed equations.
- The highlight of a character style shows in Word, too. It is written as shading: Word leaves out the other there. (In paragraph
  styles and the document's defaults it does draw one.) A character style that has both looks as in Word, which draws the shading.
- **Links that a file has as fields are links** (`HYPERLINK "https://…"`, as older versions of Word and other programs write them). They were plain text here and in what was saved.
- The space that Word puts into a citation before its bracket is no longer lost: "Smith (1993)" became "Smith(1993)".
- A footnote or an endnote with a mark of its own, such as an asterisk, keeps it and isn't counted. It showed a number and the mark.
- A content control that holds only the number of a note no longer loses the note when the file is opened.
- A note's number of which one digit is bold no longer makes a .docx that Word refuses to open.
- What stands before the number in a note's text, such as the bracket of "(1)", stays before it, on the page and in the saved file. "(1) Text" became "1() Text".
- A content control for plain text around the text of a note no longer makes a .docx that Word refuses to open: the note's number comes into it, so it is saved as rich text, with a warning.
- Content controls in the text that have nothing in them stay in the file, and can be filled in from code. They were gone on saving.
- Bookmarks and comments beside a content control, or on a part of one, stay where they are. They grew over all of it with each
  saving. Of a control that holds only text they have all or nothing, as Word opens no file with others.
- The page numbers in a table of contents stay those of Word when the file is saved, until something that moves them is
  written before them. Before, they became those of our pages. A table of contents that isn't filled yet stays one.
- New documents open in today's Word, not in the compatibility mode of 2007. An opened file keeps the mode it has.
- **Backspace, Delete, Enter, typing, cutting and pasting work with every selection in a table.** With several paragraphs
  of a cell, a text box or a footnote selected, or text from outside a table into it, they did nothing. With several
  cells, Delete empties them all, and typing replaces what is in the first, as in Word.
- **Tables with rows that begin later or end earlier than others keep their form** when a Word file is opened, edited and
  saved. The cells of such a row moved to the left, and where that left no room, text was lost. New rows and columns leave
  out the same places as those beside them. When such a row was added or deleted as a tracked change, it stays one in Word.
  A file whose tables claim to be extremely wide no longer takes much memory. Up to 1,000 columns are kept as they are.
- A cell that Word shows by itself, because no merged cell of its width is right above it, is no longer merged with the one above,
  which lost its text. The line below a merged cell is that of its last row, as in Word.
- The rows of a table that have lines or padding of their own in a Word file are shown with them.
- A table in a Word file that doesn't say how wide its columns are, or says it of fewer or more than it has, is as wide as in Word.
  Its columns were all alike and filled the page. A row that leaves out more columns than there are no longer makes the others narrow.
- A Word file with a picture or a table in a field that we don't know no longer gets two empty lines more with every save.
- Word files that don't say which paragraph style is the default, such as those of OnlyOffice, get the style named "Normal" for
  it, as in Word. Their text had the wrong font, line spacing and paragraph spacing.
- **Sections, page setup and breaks can be suggested.** While suggesting, these were changed right away: rejecting an Enter at
  the end of a landscape section lost the section with its header, also in PDF and print before anybody had decided, and a
  rejected section break stayed. Now rejecting gives the document as it was. The Review pane calls them "Page layout".
  What can't be suggested, such as the borders of a table, is still changed right away, and the editor says so.
- **Deleted paragraphs, tables, pictures and table rows stay on the page, struck through**, until the deletion is accepted, as in Word.
  They used to vanish at once, and only the Review pane had their text. Clicking one offers to accept or reject it.
  They don't count as words, and Find, copying and the PDF leave them out. A deleted column is still a line in the margin.
  Deleted list items keep the number they had, struck through too. New tables and table rows have a bar beside them, and what is in them is underlined.
- A suggested new table row is marked: a bar beside it, and what is in it underlined. The bar used to be beside the whole table.
- **How paragraphs look can be suggested**: style, alignment, indents, spacing and lists. A rejected heading used to stay a
  heading, with only its text as before. In a .docx these are Word's own tracked changes, both ways.
- **The Review pane shows the text of an insertion**, says of a note that it is one and what it says, and lists suggestions in the
  order of the text. Before, an insertion and a deleted note had an empty card, and rows and joined paragraphs came last.
- The spelling check reads a word that is suggested to go and the one suggested instead as two, and no longer marks them as one wrong word.
- **A suggestion that deletes a whole paragraph, table, row or column says so, with the deleted text.** The Review pane called it
  "Formatting" and showed no text. A short line in the margin marks the place. New and joined paragraphs, rows, columns and
  pictures have their own names, too.
- Changing case, deleting a footnote and pasting over table cells changed the text right away while suggesting. Now they are suggestions.
- **Rejecting a format gives every word the look back that it had.** Mixed text used to become all like its first letter, also in Word.
- While suggesting, holding Delete or Backspace went on striking the same letter. Now it goes on to the next, and it is
  one suggestion.
- **Replace got stuck on the first match while suggesting**, so "Buyer" became "ClientClient". Find and Replace now pass over text
  that is suggested as deleted, and Replace goes on behind what it has put in.
- **The page follows the caret.** After Ctrl+End, the arrow keys or typing somewhere else than you had scrolled to, the caret was
  out of view. Whatever moves it by keyboard now brings it into view, also where the page around the editor scrolls,
  and above a phone's keyboard. Page Up and Page Down take the caret along, and select with Shift. What somebody else
  writes no longer scrolls your page.
- A click below a table went into the table if a row of exact height cut off some of its text.
- `destroy()` takes the editor's messages away at once. They stayed on the page for up to 8 seconds. One that holds a comment
  which couldn't be saved still stays, until it is closed.
- Ctrl+Delete and Ctrl+Backspace delete a word. They did nothing.
- **Paragraphs and sections moved while suggesting were gone in Word**, whether the change was accepted or rejected there, and opened
  here again the text was doubled. A saved .docx now has them at both places, as Word's own moves where it can show them so, and
  a page break that came or went with a suggestion is tracked too. That also holds where several people moved, divided and joined
  the same text one after the other, and for rows, tables and pictures that one added and another deleted.
- **Pictures, text boxes and equations added or deleted while suggesting** are tracked in a saved .docx, and read from one. A deleted
  picture was back in Word as if nobody had touched it, and rejecting an added one there left an empty paragraph, as did a pasted table
  and several pasted paragraphs.
- **Where paragraphs were joined or divided while suggesting**, Word gave the text the format of the wrong one: a heading whose Enter was
  rejected became plain text. The format is tracked with it now. So are page breaks and column breaks, which stayed in Word when
  rejected, and what was added or deleted at the very end of the document no longer leaves an empty paragraph.
- **A suggested heading that is rejected in Word** kept the heading's font, size and colour. Bold, red or other words in it had the
  wrong look as well; Word gets those wrong on its own, so they are in the .docx as deleted and added. Text whose look was changed
  twice went back to the one in between.
- **Rejecting a suggested move puts the text back between the same two paragraphs** as before, also when paragraphs in front of it were
  added, divided or deleted since. It went by the number of its place, so it could end up in the middle of other text. Where several
  moves are about the same paragraphs, rejecting them one by one, other than from the newest to the oldest, can still leave a
  paragraph in another place. "Reject all" puts everything back.
- **Tracked changes were lost when a .docx with bookmarks in its headers or notes was opened**, two more each time it was saved and
  opened again. Deleted words were normal text then, without a warning. All of them stay now, and so do bookmarks that have the
  same number in the file. What can't be kept as a suggestion is always said in a warning.
- **A .docx in which only the end of a picture's paragraph was deleted, with changes tracked, couldn't be opened.**
- **Tracked changes, bookmarks and the ends of comments behind a text box in the same paragraph were lost** when a .docx was opened.
  Tracked changes inside a text box are accepted, and a warning says so now.
- **Text that was deleted twice with changes tracked, such as a word and then its sentence, came back in part** in a saved .docx, where
  it is in a header, a note or a paragraph with a content control.
- Page breaks that were added or deleted in Word with changes tracked are accepted, and a warning says so. A deleted one came back as
  normal content. A warning also names fields of which Word tracks only a part. Of two comments with the same id, in a damaged file, both stay.
- **A paragraph next to a deleted or added one got the style of that one in a saved .docx**, once the change was accepted or rejected in
  Word, if the file had come from Word with that change. Bookmarks in a deleted heading are on it again, too.
- **Text deleted while suggesting in a header, a footnote or beside a content control was normal text again in a saved .docx**. Word's
  tracked changes can't be written there yet, so these changes are saved as accepted, as the warning says.
- Changed formatting in a table row that was deleted in Word stayed when the deletion was rejected here.
- A paragraph moved within a suggestion was taken for a new one: when its style was changed after that, rejecting didn't give the old one back.
- Two rows deleted by two people beside a merged cell came back from Word as one. If a deleted row has the beginning of a cell that is
  merged over more rows, Word deletes the cell's text with it when that is accepted; saving warns about it (`review-merged-cells`).
- **Links added, changed or removed while suggesting** stayed in Word when rejected there. The old text is now in the .docx as deleted and
  the new as added, which is right either way.
- **Formulas added or deleted in a line** are tracked in a saved .docx: rejected in Word, an added one stayed. One that somebody added or
  deleted in Word is a suggestion here too; it was taken for normal content without a word.
- Chinese, Arabic and Hebrew text could keep the line breaks of the font that the browser shows until its own has come, so its
  lines and pages differed from the PDF and from what others saw. It is measured anew when its font is there.
- **₴ was missing in PDFs with Times New Roman and Cambria**, and so were other characters that a font lacks. Text after one could
  overlap. They now come from another of our fonts, the same one on screen, in the browser's PDF and in the server's. What none
  has is a □, and `character-missing` among the warnings of the export says which; the editor tells people.
- **Word's tick bullet ✔ was missing in PDFs**, with ✗ ❖ ➢, Roman numerals like Ⅳ and others. A small font (23 kB) has them now. ✅ and ❌ look
  like ✔ and ✘ in green and red, on screen and in PDFs, instead of the computer's own.
- In justified lines of PDFs, spaces next to text in a stand-in font were lost, and figures with a narrow or non-breaking space,
  like 12 500 and 30 %, were printed on top of each other.
- **Ukrainian, Russian and Greek in Cambria and Georgia** were never bold or italic in PDFs, and lines ended elsewhere than on screen,
  where the computer's own font was used. Both take Times New Roman now, so such documents can break lines differently than before.
  Our Cambria and Georgia have no Cyrillic of their own. Word's have, so lines can still end elsewhere than in Word.
- Soft hyphens inside a line were printed as hyphens in PDFs.
- Rejecting several suggestions that delete and divide the same paragraphs puts the text back where it was.
- **Deleted paragraphs came back in the wrong order** when a suggestion that deletes several was rejected, and so did the PDF, print
  and Word show them before anybody had decided. This also puts right what is stored already.
- **What was typed right behind a suggested deletion was lost** when the deletion was accepted, and it was missing in the final
  view, the PDF and Word. Suggesting "60 days" for "30 days" was enough, if the new words were typed at the end. The same went for
  text that somebody else typed behind or within a suggestion, also when an insertion was rejected. Now only typing on in your
  own suggested insertion is part of it. In documents stored before, words that were suggested there are safe too. Update the server first,
  then the editor; a tab that is still open from before accepts and rejects as it did, until it is reloaded.
- Undoing a deletion brings back the suggestions that the text was in, not only the text, and redoing a suggested word covers
  all of it, not only its first letter.
- Accepting or rejecting a suggestion does so for all of its text, also when somebody has divided the paragraph since: the
  text stayed, and only the mark went.
- Undo of a change to a source takes back only that, and leaves what somebody else has corrected in it since. Redoing the deletion
  of a source keeps it if somebody has cited it meanwhile. "№ 5" and "5" are one number when looking for doubles.
- Ctrl+Enter in a new comment only sends it. It also replaced the commented text with a page break.
- **Deleting over several paragraphs is one suggestion.** It was up to seven in the Review pane, and rejecting them from the top
  put the paragraphs in another order. Now they are accepted and rejected as one, also in documents stored before.
- Rejecting a suggested change at the end of a paragraph, such as a removed section break, joined paragraphs or a deleted section,
  puts it back in the right place when somebody has pressed Enter in that paragraph since, or joined it to another.
- Two people who reject the same joined paragraphs at once divide them once. There was an empty paragraph more. Update the
  server for this.
- **Suggestions in a paragraph, table row or column that is deleted come back with it.** After undoing or rejecting the deletion,
  text that was only suggested in there was normal text, and rejecting everything left it in the document. The same is true in Word.
  When a suggestion covers such text and other text, too, a decision about it is for the text on the page; the rest stays suggested.
- **Comments and bookmarks are on their words again when deleted text comes back**, by undo, redo or refusing a suggested
  deletion, for everybody, whoever undoes it and whatever others typed meanwhile. The text came back whole, but a comment on it
  stood at the next paragraph or in the middle of the words, without its highlight. Update the server for this. Redoing a
  comment also puts it where its words are now.
- **Footnotes and endnotes have the right numbers again whenever one goes, comes or moves**: with Backspace, cut, paste, a moved page,
  undo, or a suggestion that is accepted or rejected. Only the menus did that. They are right as well when two people add or delete
  notes at the same moment.
- After accepting or rejecting a suggestion the caret is in the text, also when its paragraph is gone.
- **Two people who update the contents or a list of figures at the same moment** no longer get every entry twice. An
  update also leaves the entries alone that are right already, and does nothing if all are. Two people who move the same
  page at once no longer get it twice either, unless one of them has just changed it.
- **Typed text could disappear for everybody**, without a word about it. It took two people who joined the same two
  paragraphs, each into the other, before they saw each other's change; what one of them typed next was dropped. Rare on a
  good connection, less so on a slow one. Update the editor and the server together: both work this out.
- **Text typed right after the number of a footnote or endnote is no longer lost.** It became part of the number: the next note
  put in above overwrote it, deleting the note deleted it, and the Word file didn't have it. The same went for text after a formula
  or a symbol. Documents that have such text get it back when they are opened or exported; what is stored stays as it is.
- **Changing a table no longer brings back its old text.** Shading, borders, merging, pasting cells, a picture in a cell, and
  undoing a new or deleted column put the whole table back as it was for the person who did it. What others had typed in it
  was gone for everybody, and so was one's own text after rejecting a suggested column. Now only what was changed changes, and
  two people can change the same table at once. A row and a column added at the same time no longer leave a cell missing, and
  a row, column or block that two people deleted and both put back is there once. Update the editor and the server together.
- **Rows and columns come and go beside merged cells as they should.** Deleting a row or column that a merged cell goes through
  makes the cell smaller, and a new one there makes it larger; before, the table got a gap, or the wrong cell was deleted. A
  cell that begins in the deleted row or column stays, with its text. As in Word, "Insert row below" in a cell over several rows adds
  one under the first of them, and "Delete column" in a cell over several columns deletes them all. The same in suggestions, which Word gets and gives back, and in `insertTableRowAt` and `deleteColumnByHeader` of the `DocumentEditor`.
- A deleted row whose suggestion is rejected comes back with each cell in its column, also when columns were added or deleted meanwhile.
- A row that was added or deleted with Word's tracked changes in the middle of a merged cell is a suggestion here, too. Before, it was accepted.
- **A page moved in "Organize Pages" keeps what others type on it.** Before, the page went to its new place as it was for the
  person who moved it, and undoing the move brought back the old text, too. When two people moved the same page, it was there
  twice. Comments and bookmarks on it now stay on it, and a suggested move is accepted or rejected as a whole. `moveBlock` of
  the `DocumentEditor` does the same. The page also stays
  in one piece when somebody divides a paragraph on it at that moment.
- **The settings of a table row stay**: its height, "Repeat as header row" and "Keep row together". Before, typing a letter
  into the row took them away, and so did shading, borders, merging, a picture in a cell, and adding or deleting a column.
- **Fields in headers and footers are kept.** Opening and saving a Word file turned all but page numbers into plain text: chapter
  names, dates, file names, references, merge fields. A file saved with 0.13.0 or before has lost them; insert them again there.
- A stored document with something malformed in it, such as an empty place in the list of blocks, a bookmark that points
  nowhere or text where a number belongs, opens, and can be edited and exported. Before, one such value could keep
  everybody from opening it. The server refuses operations that lack what they need, or that would do this to a document,
  and puts a new document or file right before it stores it.
- Two people who change different things about the same section, such as its margins and its orientation, both keep their
  change. Undo leaves alone what somebody else changed there since.
- A new paragraph, picture, table or caption goes where it was put, also when somebody else divides, joins or deletes
  paragraphs further up at the same moment. So does something deleted that undo puts back.
- When two people deleted the same paragraph, picture, table or row and both undid it, it was there twice. Now it comes back once.
- A new table row or column no longer counts as a note when the text beside it begins with a note's number, and text typed right
  before a new note keeps its color and font. Two people who each delete one of the last two columns of a table leave one.
- The page border can be taken off a section when the last section of the document has one.
- A table row that is taller than a page continues on the next page, line by line in all its cells. Before, the rest of
  it was on no page. One that may not break begins on a new page first.
- The text of a tall merged cell went on below the page if the last row of the table had been deleted.
- Text beside a picture keeps to the margin when it has an indent and is centred or aligned right, and goes below a
  picture that leaves no room for a few letters.
- A line no longer ends in the middle of a word where its formatting changes ("Auth|or5"), nor before a closing bracket or
  full stop in bold, or the number of a note. As in Word, a word is only divided after a hyphen or dash, and in scripts
  without spaces: no longer at a slash or a bracket within it.
- Text after a tab near the end of a line goes to the next line together with its tab, instead of being cut within a word
  and running out of the margin. Text at a right, centre or decimal tab stays within the margins.
- Paragraphs that are all set to "Keep with next" no longer take a page each: when they are more than a page together, they
  begin on a new page and then follow each other, as in Word.
- Page numbers are Word's where a section starts at a number of its own: when it begins in the middle of a page, that page counts as
  its first. When it is to begin on an even page and starts at an odd number, or the other way round, the number goes up by
  one, and there is no empty page before it.
- A footnote whose number stands beside a picture is shown.
- A file that asks for an impossible number of columns, or for impossible margins or page numbers, no longer stops the
  editor or the export.
- Column breaks are saved to `.docx`.
- **Tables are as wide in Word as they are here**: in columns, on landscape pages, in cells of other tables and in headers. All
  were written 15.9 cm wide, so they ran off the page or stayed too narrow. Their cells have the same padding, too. A table from
  a Word file keeps its widths to the twip, and after dragging a column Word shows it where it was put.
- A cross-reference keeps the look of the text around it when Word updates it. It took the size of the caption or heading.
- The published types have everything that the builder can do, such as `tableOfContents()`, `listDefinition()`, `field()`,
  options of rows, and `listCleared` and the other properties of the model that they left out. `shapeGroup()` right after a
  paragraph no longer throws.
- Bars, hats, arrows and other accents of an equation stand right over their letters, and a bar is as wide as what is under
  it. They floated a line above, and made room for that.
- Tab stops count from the margin, as in Word, and no longer from the paragraph's indent; in a paragraph with a hanging
  first line the indent is a stop itself. Text after a tab in an indented paragraph moves to where Word has it.
- The borders of a paragraph lie as far from its text as in Word and take as much room: what the file says is kept
  (`spacePx` of a border, `w:space`), and a new border has Word's 1 pt above and below and 4 pt at the sides. They took 4 px on
  every side, also where there was no line, and lost their distance on saving. Borders and shading of a list item or a
  hanging paragraph begin at its number or first line; in a table cell and a header the lines take room too.
- Neighbouring paragraphs with the same borders and indents stand in one box, as in Word, and the space between them is
  filled too. Each had a box of its own. The line for between them (`between`) is drawn, and a box that goes on
  on the next page is open there.
- A paragraph of a header or footer wraps within its indents. It ran past the right one, and with a left indent past the
  margin.
- After a click on a heading, page, object or bookmark in the navigator, what you type goes there. It went nowhere until
  you had clicked into the text, or into the navigator's filter.
- A heading whose number was taken off doesn't get it back when the `.docx` is opened again. In the builder,
  `clearList()` after `withStyle("Heading1")` makes one without a number, such as "Contents" or "Preface"; that of a
  bibliography never has one.
- An empty line between two line breaks is as high as they are, not as the first text of the paragraph.
- The text for search has a space for a line break. Before, the words on both sides were one.
- A header for the first page or for even pages only no longer takes the footer off those pages in the saved `.docx`.
- A header or footer of a section's own is saved. Before, it was lost, and Word refused the file when the document had none.
- Roman and letter page numbers in headers and footers stay so when a `.docx` is opened.
- "Keep with next" works in table rows, as in Word: a row stays with the next one when the first paragraph of its first
  cell says so.
- A page or section break next to a table of contents is no longer repeated on every entry (builder), and stays when the
  table is updated.
- In a Word file, a section with no header of its own before the first header no longer gets an empty line for one.
- A first page (or even pages) for which a Word file asks for a different header, and has none, is shown without one.
- The ribbon cuts nothing off in a window that is too narrow for it: the groups at the right become buttons that open them.
- Before the first click, the ribbon shows the font, size and style that the document begins with, and `currentFormat()` gives them.
  It said Calibri and no size. A font that the editor doesn't have is shown by its name, no longer as the one before.
- In a low window, the preview of a citation lay over the list of sources. It is now right below the source that was chosen.
- The samples in the style gallery were drawn twice, one over the other, and a screen reader read them out.
- Dialogs no longer say "Enter a name." or "Could not parse" before anybody has typed.
- **After a dialog or a drop-down closes, typing goes on in the text**, however it was closed: before, the keyboard was often
  lost until the next click. A click on a tab of the ribbon, a ruler or the status bar no longer takes it away either.
- **Keys pressed while writing a comment no longer reach the document.** Ctrl+Enter, which sends it, also put a page break in
  place of the text commented on, Ctrl+X cut that text, Ctrl+Z undid the document, and the arrow keys moved the caret there.
  A right-click in the box has the browser's menu, to paste and correct.
- **The Enter that closes a dialog no longer goes on into the text**, where it replaced what was selected, as in the goal of
  the word count. And Ctrl+F in a dialog of your page no longer opens the search behind it.
- **Two keys from your page to the text.** Tab first reaches "Skip to the document", and the ribbon is a single Tab stop:
  the arrow keys go along its tools and between its rows. So are the tabs of the navigator. Before, the text came after
  more than 70 stops.
- **More of the editor works without a mouse.** The "/" menu takes the first letters of a name ("/table", Enter), and Escape
  leaves a plain "/". The arrow keys go past the font list, open it, and choose colours, table sizes and headings in the
  navigator. The menu key also replies to a comment, and opens the header or footer of the page. Every dialog takes the
  keyboard when it opens. Ctrl+/ lists how to get around.
- The ribbon's drop-down menus work with the arrow keys and Escape, and a screen reader hears that they are menus.
- "Save" isn't offered while the server saves by itself, only when that fails, to download a copy. Hosts with an `onSave`
  keep it.
- The Review panel no longer tells people who can only comment or read to do what they can't.
- **Find** looks in headers, footers and text boxes too, and goes there. The bar fits on a phone, its buttons work with Enter, and
  Replace isn't offered in viewing mode. Going to a comment or suggestion works from within a header.
- Suggestions can't be accepted or rejected while viewing, or by someone who may only comment, in the Review pane or by
  `acceptSuggestion` and the like. The server refused it anyway.
- Undoing a rejected insertion, or an accepted deletion, brings back the suggestion, not only its text.
- Text copied from a PDF's table of contents had each page number before its entry.
- **Cut and paste keeps notes, comments and suggestions.** Text that was cut and pasted elsewhere lost its footnotes, its
  comments, and who had suggested what. Now they move with it, copies bring them along, also into another document or tab,
  and one undo takes a paste back. On a server that knows its users, a suggestion that you copy is yours where you paste it; nobody
  is told of a copied comment, or mentioned again. While suggesting, what you paste is a suggestion like any other. Other programs get
  none of it: no comments, and no text that somebody suggested to delete.
- **Tables and texts that are linked in Word stay linked.** A linked Excel table, or text from another file, lost its link when the
  document was opened (the fields LINK and INCLUDETEXT, INCLUDEPICTURE with a file on the computer, and DATABASE around a table).
- **No field that acts by itself when Word opens the file gets into one**: DDE and DDEAUTO are saved as the text they show, and
  INCLUDEPICTURE with an address on another computer as its picture, with the warning `field-as-text`.
  What is pasted brings only fields that the editor makes itself, those of add-ins such as Zotero, and those the document has.
- A field of the host around a table alone got an empty paragraph above and below it with each time the document was saved.
- **Copied text has suggestions as made.** A price that somebody suggested to change from 1500 to 1800 was copied as "15001800".
- **Copied text is in Word what it is here.** Selecting all of a document with a footnote lost every heading, list and table; now footnotes and endnotes come along, and Word takes them for notes. Numbered headings stay headings with their numbers, a list goes on with the right one, "1.1" and "a)" stay as they are, and a list that begins at a deeper level has no empty items above. A table of contents has its page numbers. Headings and lists in table cells are kept, and so are tables that a selection begins or ends in. Hidden text isn't copied. As plain text, lists have their numbers, too.
- Text that is selected from within a table, or into one, is copied without the cells that aren't marked. They came along with their whole row. A selection from note to note no longer brings a note that was deleted.
- **Copied text can't carry code from a document along**: a font name with a quotation mark could, and so could a link that begins with `javascript:`. Fonts with a space in their name arrive, too.
- Cutting text says so if there was hidden text in it that isn't copied, not even for pasting it
  in the editor, as from one cell to another.
- **Copied tables keep their looks in Word**: lines, shading, column widths, row heights, cell margins, and where the table and its text stand.
- **A new table** has the caret in its first cell. It was below the table.
- **Tab in the last cell of a table** goes to the first cell of the new row. It went to the last one, where the next Tab made another row.
- **Pasted tables keep the padding of their cells, the height and colour of their rows and their indent**, and one from right to left has
  its first column on the right. White text on a coloured row stays white. Widths in percent count too when some cells don't have one.
  A dark cell with dark text, which had white between them on the page, comes without its colour.
- **Pasted tables keep their lines, shading and column widths, and stay centred or on the right**, from Word, Google Docs, Excel and other documents here. A table without lines in Word has none here either, columns under merged cells are as wide as they were, and widths in percent stay in percent. A row of empty cells no longer appears below a table whose cells don't line up.
- Double lines of a table are as thick in Word when copied, and double on a web page that is saved.
- A paragraph style such as "Table heading" or "Table heading 1" made headings, in the outline, tables of contents, for screen readers, and in what is saved as a web page or Markdown. Only one whose name begins with "Heading" does now.
- Copying more than a paragraph lost tables, pictures, lists and headings. Dropping a file on the page made the browser leave it.
- The list buttons turn off a list with a numbering or bullet of its own, instead of giving it the default one.
- Enter in the link dialog replaced the selected text with a new paragraph instead of making the link. A bare domain gets
  `https://`, and a caret in a link changes or removes the whole of it.
- Exporting from the server works whatever letters the title has: it failed for titles with letters outside Latin-1, an
  emoji or a line break. The file keeps its full name (`filename*`), hyphens too. The dashboard can upload such files.
- Word couldn't open a .docx with a footnote or endnote that was added in the editor or by the builder.
- In a saved .docx, a section in the middle of a document had no headers and footers, and the page size and margins of
  an empty Word document unless it had its own.
- A line break within a paragraph (Shift+Enter) made a .docx that Word couldn't open.
- A saved .docx with suggestions in a heading could have a table of contents that pointed nowhere.
- People with the role `comment` get a toolbar with what they can use, not one in which nothing works. **Review** has a
  **New comment** button. Who can only view or comment no longer gets the floating bars for formatting.
- The menus of the toolbar have the toolbar's font, on pages with another one of their own too.
- The editor starts on plain http too. It stopped without a message, since browsers have no `crypto.randomUUID` there.
- Server: somebody with the role `comment` could edit and delete comments that came with a Word file.
- Server: undoing the deletion of a comment sent its `comment.mention` webhook again.
- Server: exporting a document with thousands of suggestions held up everybody else. Accepting and rejecting them
  happens in the separate processes now. Titles and version names with a NUL character were answered with 500; control
  characters are taken out of them. Many comments at once no longer load the document once for each.
- Server: a reply to a comment that somebody had just deleted was confirmed and then lost, as were a new text for it and
  resolving it. They are answered with 409 now, and the editor gives people back what they wrote.
- Server: a change with many thousands of steps, thousands of comments without an edit in between, or a comment made on a
  very old version made the document slow to open for everybody, and more than some 125,000 steps in one change kept its
  comments from loading at all. Snapshots are also written after 2,000 steps, and a comment that comes late is stored
  where its text is by then. If that text is gone, the answer is 409.
- With line spacing above single, the line through deleted text sat so low that the text looked underlined, and the lines under inserted and
  misspelled words were too low as well. Text that is raised or lowered was struck through near its top, on screen and in the PDF.
- A connection that gave no answer while somebody was writing was shown as "Saving…" for about 40 seconds; it is given up after 15.
  Back after more time away than a token lasts, the editor waited up to half a minute more before it connected.
- When a shared document couldn't be opened, the message went away after eight seconds and an empty page stayed. It stays too now, says when
  reloading may help, and leaves `?collab` in the address then. After a loss of access the message no longer speaks of a token.
- An edit by somebody else at the moment a document was opened could stop the connection until the page was loaded again.
- Text with a NUL character or half an emoji could not be stored in Postgres, and the editor sent it again without end. Such
  characters are replaced now.
- While a server can't save, for example because its database is full or being moved, the editor says "Not saved. Trying
  again…" and saves everything by itself once it can, however long that takes. After some three minutes it also offers a copy.
- Word no longer drops the bookmarks of a table of contents, whose page numbers became "Error! Bookmark not defined."
  when it updated them, as on export to PDF. Contents that come after their headings have bookmarks at all.
- A list set in a paragraph style is written to `.docx`.
- A comment or reply that the server refuses isn't lost: it is back where it was written, with the reason, to be sent again.
  Who may not comment any more finds the text in a message that stays, with "Copy text". The refused comment no longer stays
  on the page, nor does a thread stay resolved for only one person. The new event `refused` tells your app, with the text,
  and `settled`, a promise that resolves once the user has sent it again, copied or discarded it: wait for it before you
  replace the editor. For a copy of the document with its comments and suggestions, use `exportDocx({ tracked: "keep" })`.
- **Bold on one word and italic on another** of the same paragraph, by two people at the same time, both stay, and undoing
  one leaves the other. So do two styles made at once, and undo no longer takes away styles that others made. On the same
  words, undoing your bold also takes back what others have set there since.
- **An edit of more than 16 MB could not be saved, nor anything after it**: undoing the deletion of a column in a table of
  some thousand rows was enough. The editor sent it again without end and said "Saving…". It takes another way now. One that
  is too large for the server too, or that the server refuses, comes with a message that offers a copy, or to undo that change
  and go on with the rest. What was sent along with it, as after writing without a connection, is saved. A tab with 0.13 gets a message as well.
- "Saving…" no longer stays for ever when two people undo the same thing at the same time.
- A server that takes the connection and never answers no longer leaves the editor waiting for good: it tries again after 30 seconds, and says
  after a few tries that it is offline. A document of which nothing arrives for 60 seconds gives `loadError`.
- A closed editor no longer stays in memory. An app that opens one document after another on the same page, without
  loading it again, kept all of them: 340 MB after 50 openings of an 84-page document, 38 MB now.
- The Styles, Pages and Objects lists at the side were still those of the document before when another one was opened.
- Nor does a document that `setDocument` or an opened file replaces: each left about 4 MB, 800 MB after 200 short ones.
  Ctrl+wheel no longer jumps after it, and the styles on the Home tab are those of the new document at once.
- Enter, and undoing it, take the browser about half the work in a long document: the text for screen readers was laid
  out anew each time, one word a line.
- A reply being written survives what others do meanwhile, and a comment stays with the text it was begun on. Who can only
  read is no longer offered Reply and Resolve, which did nothing.
- A .docx with a table cell that says it covers a billion columns ended the tab or the import worker.
- A small .docx that unpacks to gigabytes, or holds more than the memory can take, is refused with a message, and with 422
  by a server (413 before). It ended the import. `runImport` takes `limits`, and its error has the code `TOO_LARGE`. A picture
  of more than 268 million pixels is left out, and can't be inserted. A PDF has an empty frame for a PNG whose data unpacks to more
  than its pixels, or can't be read: with one the export ran out of memory or never ended. Very many line breaks in a paragraph,
  or empty sections, no longer stop a file from opening.
- The server stops within seconds of storing the last edit. It waited for browser connections that were never used, and up to 30
  seconds for a sleeping tab, so it could be killed instead. A request that is still running, such as a long PDF, gets 20 seconds.
- The server answers 400 to an edit, comment or suggestion that can never be stored: Postgres refuses its content, or our own
  code fails on it each time. It said 500, as when the database is away, so an editor sent it again and again, and nothing
  written after it was saved. If what is stored can't be read, or memory runs out, it still says 500. One for a document that
  was just deleted gets 404. What was stored already is confirmed when it is sent again, also if the sender may only read by now.

## [0.13.0] — 2026-12-25

Before upgrading a server, back up its database: this version changes it, and the version before can't run on it
afterwards ([DEPLOY.md](docs/DEPLOY.md)).

### Added
- **Server: taking access away reaches open connections.** Their credential is checked again every minute
  (`recheckMs`, `AUTH_RECHECK_MS`; 0 turns it off). `restrict` and `authorize` are told so (`recheck`), and get the
  `route` a request leads to. A `session.role` event says when somebody's rights changed while a document was open.
- **Spellcheck**, off by default. The `spellcheck` option (or `setSpellcheck()`) takes a `check` function that returns
  the wrong words among those it is given, so you choose the engine and where text goes. Misspelled words are
  underlined, and a right-click offers corrections, "Ignore All" and "Add to Dictionary". Only words on pages in view are
  asked about. `@forevka/wordcanvas/spellcheck` has `localSpellcheck()`, which checks in the browser with Hunspell
  dictionaries from your own server, so no text leaves the page.
- **Files from Word lose much less.** Much of what the editor doesn't understand is kept and written back: charts and SmartArt
  (shown as a labelled box), document properties, custom XML with content controls bound to it, the theme, list levels
  that restart or are tied to a style, floating tables, page grids and vertical alignment, and how styles are listed.
  [`docs/FIDELITY.md`](docs/FIDELITY.md) says how much of a file survives, and CI holds it.
- **Alternative text** of pictures and shapes is read, written, edited ("Alt Text…" in the context menu) and spoken.
- **Screen readers follow the caret**: the letter, word or line it comes to, headings, list items, table cells and
  pages. Alt+F10 goes to the toolbar, where the arrow keys work, and Escape comes back. Escape and then Tab leaves the
  document. Tabbing into the document sets the caret.
- **Context menus and toolbar menus work by keyboard**: the menu key or Shift+F10 opens one at the caret, arrows and
  letters move in it, Enter chooses, and Escape goes back.
- The floating toolbar's font colour button offers Word's standard colours, like its highlight button does (#263).
- **Word's tracked changes and comments.** A document reviewed in Word opens with every comment, reply and tracked
  change, with their authors and dates, and the toolbar's DOCX button writes them back the way Word does.
  What `onSave` gets stays a clean file, unless you set the new `saveTracked: "keep"`.
  `exportDocx({ tracked })` takes `"reject"` (as before, the default), `"accept"` or `"keep"`. The server's `/upload`
  keeps them too (`?tracked=accept` for the old behaviour) and `export.docx?tracked=keep` returns them (not with a webhook's
  download link), with an `X-Export-Warnings` header for what could not be written. In the
  `import` entry, `{ tracked: true }` returns them as `review`; without it, changes are accepted as before, now with
  a warning. In .NET: `ImportDocx(bytes, keepReview: true)` and `ExportDocx(TrackedChanges.Keep)`.
- **The collaboration server is a package, [`@forevka/wordcanvas-server`](backend/README.md).** Run it with
  `npx wordcanvas-server`, as a Docker image, or mount it in your own Node app with your own login check.
- Server: several instances through Redis, images in S3-compatible storage, a trash with restore, usage events
  and errors (`onEvent`, `onError`), a database `migrate` command, and test and resend for webhooks.
- Server: files are imported and exported in separate processes with limits on time, memory and size, so a damaged
  or malicious one can't stop everybody else.
- `POST /docs` with just an id and a title creates an empty document, so a backend no longer has to build one.
- [`docs/PROTOCOL.md`](docs/PROTOCOL.md) describes the collaboration protocol, which now has a version. An editor
  that is too old for a server is told so instead of reconnecting forever.
- **Your app decides who can open a document.** With `AUTH_MODE=token` the server only accepts tokens your
  backend signs, naming a user, a document and a role (`read`, `comment`, `write`). The new `getAuthToken`
  option supplies them. See [`docs/AUTH.md`](docs/AUTH.md) and `examples/embed-auth`.
- **The editor reconnects.** Edits and comments made while the connection is down are kept and sent when it
  returns; what others did meanwhile, comments included, is fetched. Closing the tab with unsent edits asks first.
- **Version history.** The Activity panel can name the current version, show the document as it was after any
  edit, and restore it. Restoring adds a change, so it can be undone the same way.
- Events `connectionChanged`, `authError` and `loadError`.
- Server: namespaces, expiring export links in webhooks, `DOCUMENT_RETENTION_DAYS`, custom `authorize`.
- **Embed contract, checked in CI.** [`docs/EMBEDDING.md`](docs/EMBEDDING.md) states what embedders can
  rely on. A new CI job installs the packed npm tarball in an empty project, blocks all outside network
  access, and checks mounting, typing, DOCX/PDF export, two editors on one page and teardown, along with
  the empty dependency list and a download-size budget.
- **`manageUrl: false`** stops the editor from reflecting a share in the host page's address bar.
- Public API snapshot (`frontend/api-surface.txt`), verified by `npm run typecheck`.

### Fixed
- Making everything in a long document bold while suggesting is faster: with 178 pages it took 4.5 seconds, and takes just over 1.
- Typing in long documents is faster: the status bar counted every word of the document again at each key. With 3,000
  paragraphs a key takes 12 ms instead of 20.
- **Different headers and footers on even pages** work with files from Word. The setting was read and written under a
  wrong name, so Word ignored ours and we ignored Word's.
- A picture in a header can't be replaced by one from the text any more when a file is saved.
- Footnotes and endnotes have their number when the file is opened in Word.
- Bold and italic Arabic and Hebrew text is bold and italic in Word.
- A highlight in a colour that Word's highlighter doesn't have is no longer lost, but written as shading. Shading of
  text is read.
- The outline level of a style survives, so headings in custom styles stay headings.
- The Pages, Objects and Styles panels can be scrolled when their list is longer than the panel (#263).
- `setKnownUsers()` stays in effect when another document is opened.
- An import without `tracked` drops deleted table rows and joins paragraphs whose break was deleted, as Word does when
  accepting, and keeps text that was moved.
- Rejecting a joined paragraph divides it in the right place even if its text has changed since. A suggestion that ends
  where its paragraph is divided can still be decided.
- A bookmark after a line break or an image in the same paragraph keeps its place.
- In a pane narrower than the page, as on a phone, a document no longer opens scrolled past its first lines.
- **Bundled apps no longer grow by 60 MB.** Vite 8 copied the built-in fonts to every place that uses them. Each font
  is now a module of its own, and the export worker gets them from the page instead of carrying a second set. The
  package is a third smaller, and so is what a visitor downloads to edit and export.
- **The published types now work with `"moduleResolution": "nodenext"`**, which Node projects commonly use.
- Comments sent through the REST API reach people who have the document open, and trigger mention webhooks.
- A webhook endpoint that never answers no longer holds up its delivery forever.
- **Collaborators could end up with different documents, and a document could become impossible to open.**
  Typing near someone else's edit, or in a paragraph they removed or merged, could diverge; some
  combinations made every later attempt to open the document fail. Clients now always follow the server's
  history, and an edit whose target is gone does nothing. Documents that no longer opened do again.
- **Concurrent restyling no longer discards text typed meanwhile**, and typing follows a paragraph that
  someone splits or merges.
- **Images added during a live session** now reach collaborators, server exports and later visitors.
- **Turning a list off** (or clearing any other paragraph setting) now reaches collaborators and the server.
- **Undo** takes back your own edit even when others have edited around it.
- **Comments** stay on their text when made during someone else's edit, and server exports place suggestions
  correctly after later edits. Comments made before sharing are now shared too.
- **The save indicator** says "Saved" only once the server has everything (#259).
- A document that can't be opened shows an empty, view-only page instead of the sample document.
- **Several editors on one page no longer interfere with each other (#260).** Dialogs, the command palette,
  Escape and the page-level shortcuts (Ctrl+S/F/K, Ctrl+/, Ctrl+F1) now belong to one editor; before, a
  dialog in one editor closed another's, and a shortcut fired in all of them.
- **Published typings were missing documented API.** The options `commands`, `contextToolbars`,
  `floatingToolbar`, `cjk`, `develop` and `organizePages`, the function `registerBlockType`, and the handle
  methods `runCommand`, `setCustomBlockData`, `setDecorations`, `clearDecorations` and
  `invalidateDecorations` can now be used from TypeScript.
- **`destroy()` before the editor finished loading** now cancels the mount. It used to be ignored, leaving
  an orphaned editor (React StrictMode).

### Changed
- **The server refuses to start in production without `AUTH_MODE`.** Set `AUTH_MODE=open` to keep the previous
  behaviour: anyone with a document id can edit it. `deploy.ps1` does this for existing deployments.
- **Upgrade the server together with, or before, the editor.** Run database migrations V7 and V8. Collaborators
  on an older editor should reload.
- **Inspector information architecture: collapsible sections, live summaries, and a scope breadcrumb
  (Move 2).** With all four section families present the panel could get long, so it is now structured:
  every section is a **collapsible disclosure**, and a **collapsed header still shows a live one-line value
  summary** of its own state (Text → `Calibri · 12 · Bold`, Paragraph → `Left · Single · 0/0 pt`, Page →
  `A4 · Portrait · 2.5 cm`, Table → `3×4 · Grid`, Object → `640×480 · Square wrap`) — collapsing costs the
  controls, never the information. **Default expansion follows the selection's tightest scope** (caret in
  text → Text; caret in a cell → Table; image/shape → Object; nothing → Page), so "Page hidden by default"
  is a consequence rather than a special case; a **manual toggle wins and persists** (localStorage). Sections
  render **by containment (Page → Table → Paragraph → Text)** under a **breadcrumb scope trail**
  (`Page › Table › Cell › Paragraph › Text`, applicable levels only) whose crumbs **change the selection to
  that scope** (Table → whole table, Paragraph → the paragraph, Page → clear). Verified in both the `ribbon`
  and `minimal` chrome presets.
- **Import fidelity badge: the permanent `✓ Word-faithful` success state was dropped (Move 3).** A standing
  success indicator asserts the default assumption still holds, which trains the eye to ignore that region
  and makes the *warning* state less noticeable — and it was unearned (a never-imported document showed a
  green check for a check that never ran). The badge now renders **nothing** (no element, so it occupies no
  header width) for a never-imported document and for a clean import; it appears **only** as `⚠ N notes`
  (with its unchanged click-through panel) when an import actually preserved-but-adapted something. Silence
  is the intended signal on a clean import — there is no toast or replacement confirmation. Internally,
  `importWarnings` is now `null` until an import completes, distinguishing "no import yet" from "clean
  import".
- **Navigator: one panel with a 48px icon rail replaces four navigation surfaces (S1).** The Outline
  (in-flow pane), Bookmarks (window-fixed drawer), page organizer (modal) and object lists were four
  different UIs in three paradigms. They are now one left-docked Navigator with a rail of five tabs:
  **Headings** (the full outline — collapse/filter/levels/pages/drag-reorder), **Pages** (jump to a page
  + open the reorder overlay), **Objects** (images / shapes / tables / equations, click to reveal),
  **Styles** (hover-preview, apply, select all instances), and
  **Marks** (bookmarks, add/rename/delete/go-to). It is resizable, dark-mode-themed, and survives narrow
  viewports (the rail is only 48px). The Bookmarks drawer is gone; `View ▸ Show` becomes `View ▸
  Navigator` with shortcuts that open the Navigator on the Headings or Marks tab.

### Added
- **In-editor Settings surface, with a Theme control (FIX 2).** Application *preferences* — as opposed to
  document-authoring commands — had no home, so each new one (document identity, save state) had been bolted
  onto the header ad hoc, the same accretion that produced the phone-width overflow. There is now one
  **Settings** surface, reachable from **File ▸ Settings** (Word's "File ▸ Options" convention — deliberately
  *not* a top-level ribbon tab, which is for authoring commands) and from the **Ctrl+K command palette** as
  "Settings" (required because the `minimal` chrome has no File tab). It opens a draggable, surface-managed,
  dark-mode-aware dialog built on the shared dialog shell. It carries an **Appearance ▸ Theme —
  Light / Dark / Match system** control (precedence **user preference > host-set `data-theme` > OS**,
  persisted in `localStorage` as `cw:pref:theme`, with the host-controlled `data-theme-auto` path preserved).
  **The dark theme is not offered to end users yet** — it needs polish — so the Theme control is currently
  **hidden and the editor defaults to Light** (it no longer follows the OS into an unpolished dark theme). All
  dark-theme CSS stays live (it keys on `data-theme="dark"`, which is simply not set), a host can still pin
  `data-theme="dark"` deliberately, and re-enabling the picker + OS-follow is a one-line flag
  (`THEME_UI_READY`) once dark is ready. New embedder option **`settings`** (`{ enabled?, theme?, chrome? }`)
  hides the whole surface or an individual pane. The dialog is structured as groups so future preferences
  slot in without a redesign.
- **Settings ▸ Appearance ▸ Toolbar — Ribbon / Minimal, switchable at runtime (FIX 2b).** The chrome preset
  (row 24) was embedder-only, so an end user could never reach the quiet Minimal command bar. It is now a
  user control in Settings, and — the technical crux — switching applies **at runtime**: the full ribbon and
  the minibar are both always built, so a swap is a pure show/hide that **preserves all editor state** —
  caret/selection, undo/redo history, open Navigator and Inspector panels and their expanded sections,
  scroll position, zoom, and the dirty/save state (verified in the browser across a ribbon→minimal→ribbon
  round-trip, including that undo still reverts the pre-switch edit). The choice persists (`cw:pref:chrome`)
  and, when the pane is available, overrides the embedder's `chrome` default; hiding the pane
  (`settings.chrome: false`) hands the choice back to the embedder. The `chrome` constructor option remains
  the initial default (still `'ribbon'`).
- **Quiet chrome preset — `chrome: 'ribbon' | 'minimal'` (Move 1).** A new constructor option demotes the
  ribbon from *the* architecture to one switchable skin. `'minimal'` hides the ribbon body + tab strip and
  shows a quiet ~44px command bar in the header row: the document identity + save state and quick-access
  undo/redo (already there), plus a compact cluster — style picker, the six core formatting commands
  (bold / italic / underline / strikethrough / bulleted / numbered), an insert **＋** menu
  (table / picture / page break / TOC / footnote / more…), and a **⋯** overflow that opens the command
  palette. Everything else reaches the user through the contextual bar, the Inspector and the command
  palette. The classic tabbed ribbon remains the **default** (`'ribbon'`) so existing embeds and enterprise
  migrations are unaffected. The offline example accepts `?chrome=minimal` to preview it.
- **Inspector — a right-docked, selection-aware property sheet (Move 2).** A new **Inspector**
  panel (toggle in the ribbon's right cluster) edits the selection's properties **live**, with no Apply
  button — every control is one undoable edit. This first instalment ships the **Text** section (font family,
  size, bold/italic/underline/strikethrough, all-caps/small-caps) and the **Paragraph** section (alignment,
  line spacing, space before/after), reading current values from the caret and swapping to an "object
  selected" note when an image/shape is picked. It docks in-flow like the Review pane (overlays on narrow
  viewports) and is dark-mode themed. The **Page/Section**, **Table** and **Object** sections land in the
  entries below, so this release ships all four families; until each Inspector section reaches parity with
  its dialog, the existing dialog stays as the advanced fallback.
- **Inspector — Page/Section section.** When the caret is in body text the Inspector now also shows a **Page**
  section: paper size (Letter/A4/Legal/Custom), orientation, one-tap margin presets (Normal/Narrow/Wide),
  numeric page margins in inches, and column count (1–3) — all applied live to the caret's section as one
  undoable edit. The Page Layout dialog remains the advanced fallback for page borders, page colour,
  header/footer distance and line numbering.
- **Inspector — Table section.** When the caret sits in a table the Inspector adds a **Table** section:
  cell vertical alignment, cell text direction (horizontal / rotate 90° / 270°), row height (auto / at
  least / exactly), the two row flags (keep together, repeat as header), table preferred width (full /
  percent / inches), table alignment and table indent — each applied live to the caret's cell or its table
  as one undoable edit. The Borders & Shading dialog remains the advanced fallback for cell/table borders
  and shading.
- **Inspector — Object (image / shape) section.** Selecting an image or drawing shape now fills the
  Inspector with an **Image** / **Shape** section: size (width × height in px), wrap (inline vs. float),
  alignment and rotation — each applied live to the selected object as one undoable edit, routed to
  `setImageProps` / `setShapeProps` by kind. Backed by a new `editor.getSelectedObjectProps()` accessor
  (normalized size/align/wrap/rotation for the selected image or shape). Fill, stroke and geometry stay on
  the object's floating toolbar, and the Shape Size & Position dialog remains the advanced fallback for
  exact anchor offsets. With this, all four Inspector section families (Text/Paragraph, Table, Page/Section,
  Object) are in place.
- **Markdown input rules + `/` block inserter (S4).** Fast writers can shape a document from the keyboard:
  typing `# ` / `## ` / `### ` (up to `######`) at the start of a paragraph converts it to Heading 1–6,
  `- ` or `* ` starts a bulleted list, and `1. ` / `1) ` starts a numbered list — the prefix is consumed
  and the block transforms. Heading rules fire only when that heading style exists, so text is never
  stripped without a conversion. Pressing **`/` on an empty paragraph** opens the same `＋ Insert` block
  menu (headings, lists, table, page break, TOC, footnote, shapes) — the keyboard door into the inserter —
  while a `/` typed mid-text or in a form field is left alone.
- **Styles as a first-class panel (S2).** A new **Styles** tab in the Navigator rail lists every paragraph
  and character style as a live card (a real swatch rendered in the document's fonts, plus a usage count).
  **Hover a style to preview it on the document** — the caret's paragraph(s) restyle live and revert exactly
  when the pointer leaves, without ever touching the undo stack (a "transient" apply + a snapshot restore).
  **Click to apply** (one undoable edit). **Right-click** for *Select all instances* (jumps to the first and
  flashes every occurrence), *Update to match selection* (redefine the style from the caret), and *Rename
  everywhere*. When the caret sits on locally-formatted text, a **"Direct formatting" chip** offers to clear
  the overrides back to the paragraph's style. Built on new command/query primitives (`applyNamedStyle`/
  `applyCharStyle` gained a transaction-origin arg; `restoreParagraphsCmd`, `styleInstanceRanges`,
  `hasDirectFormattingAt`).
- **Import fidelity badge (Move 3).** The moat — that a .docx goes in and comes out faithfully — is now
  visible. A passive badge sits with the save state in the ribbon, showing **⚠ N notes** when opening a
  .docx adapted something. (It originally also carried a standing **✓ Word-faithful** success state; that
  was dropped later in this same release — see the entry above for why.) Clicking it expands a
  plain-language list of exactly what was
  preserved-but-adapted (e.g. "Embedded OLE objects are not imported", "Soft line breaks became paragraph
  breaks"), driven by the importer's existing per-decision warnings (`ImportResult.warnings`). The panel is
  surface-managed (Escape / outside-click closes) and dark-mode themed. No competitor in the browser can
  show this, because none keep the fidelity.
- **Bookmark cross-references + in-document links (B7).** Bookmarks finally have a consumer. The
  hyperlink dialog gains a **"This document"** mode — a bookmark picker that writes an `#anchor` link
  (round-tripping as `w:hyperlink w:anchor`) — so you can link to a place in the document, not just a URL.
  And two new cross-reference fields join the field constructor (right-click ▸ Insert Field): **REF**
  (shows the bookmarked text) and **PAGEREF** (shows the bookmark's page). They are first-class typed
  fields — `FieldSpec` gains `REF`/`PAGEREF` variants — so they export as real complex fields, re-import
  faithfully (a TOC entry's own `_Toc…` PAGEREF stays a regenerable TOC entry, not a frozen reference),
  and refresh via **Update Field** (REF re-reads the bookmark text, PAGEREF re-resolves its page through
  layout). The `DocumentBuilder.crossReference()` / C# `CrossReference()` composer and the flagship sample
  document both demonstrate them.
- **Drag-to-reorder headings in the Outline (O1).** Dragging a heading in the outline pane now moves its
  whole section — the heading plus every block up to the next same-or-shallower heading, children
  included — to the drop position, with a blue drop-line indicator. It reuses the same block-range move
  Organize Pages uses (`reorderPageGroupCmd`), so it never splits content. Drop in the top half of a
  heading to place the section before it, the bottom half to place it after.
- **Keyboard-shortcuts cheat sheet — `Ctrl+/` (A3).** A dialog listing the editor's shortcuts, grouped
  (Formatting, History, Breaks, Clipboard, Lists, Application) with per-platform `⌘`/`⌥`/`⇧` key caps.
  The editing chords are read from `KEYMAP_ENTRIES` — a declarative list co-located with the keymap
  handler — so the sheet can't silently drift from what the keys do; embedder commands with a keybinding
  are appended live. Surface-managed (Escape/×-closable), dark-mode themed.

### Fixed
- **Keyboard shortcuts were entirely broken under non-Latin keyboard layouts (P0).** Every shortcut matched
  on `KeyboardEvent.key`, which carries the *layout-produced character*, not the physical key — so on a
  Ukrainian/Russian/Greek/Hebrew/… layout the physical Z key emits `'я'` and matched nothing, leaving
  Ctrl+Z/Y (undo/redo), Ctrl+B/I/U, Ctrl+S, Ctrl+K, Ctrl+F, Ctrl+A, Ctrl+/ and **every embedder-registered
  chord** silently dead. Matching is now a hybrid via a single `keyMatches` helper in `commands.ts` (backing
  `chordMatches` and every site): the produced character wins when it is **ASCII** (so a deliberate
  Dvorak/AZERTY remap still gets the keycap letter), falling back to the physical `KeyboardEvent.code`
  (e.g. `KeyZ`) only when the produced character is **not ASCII**. Named keys (Enter, arrows, F-keys) stay
  layout-independent; a missing/empty `code` (some virtual keyboards, older browsers) degrades to key-only
  rather than throwing. Bare character triggers (typing `/` to open the slash menu) remain `key`-based by
  design. Covered by regression tests synthesising Cyrillic/Dvorak events (`commands.test.ts`,
  `input/keymap.test.ts`, `input/objectKeyboard.test.ts`), since the bug is invisible on a Latin layout.
- **Ribbon header split into two rows so the tab strip stops moving.** The document-identity cluster
  (filename + save state + the fidelity `⚠ N notes` chip) and the quick-access undo/redo cluster used to sit
  **inline before** the File/Home tabs, so the tabs' x-position depended on filename length, on
  `Saved` vs `Unsaved changes`, and on whether the fidelity chip was present — File and Home are
  muscle-memory targets, and the document was deciding where they lived. The header is now the Word /
  Google-Docs two-row structure: **row 1** carries document title + save state and the quick-access cluster
  on the left, the mode controls (Editing/Suggesting/Viewing, Inspector, Review, collapse chevron) plus the
  fidelity chip on the right; **row 2** is the tab strip **alone**, with File pinned at the true left edge
  (`x = 0`) and nothing variable-width before it. The title ellipsises rather than pushing anything.
  Regression (browser, no-jsdom): the File tab's left offset is `0` and **identical** for a short vs a long
  filename and for saved vs unsaved state, at every width and both pointer types; the identity row and tab
  strip each add **zero** horizontal overflow, so `wordcanvas-root.scrollWidth == clientWidth` at 390/500px
  still holds (R0). The `minimal` chrome preset has no tab strip, so it stays a single compact bar (its
  now-empty row 2 is dropped and the minibar rides the identity row).
- **Phone-width horizontal overflow in the ribbon header + status bar (R0/P0).** The header row's pinned
  clusters — document identity, quick-access undo/redo, and the mode/Inspector/Review controls — were each
  fixed-width, non-shrinking flex children, so at a phone width their combined ~690px spilled past the
  strip's box (`overflow-x: visible`) and dragged the whole editor — status bar and canvas included —
  ~300px sideways. The status bar's info + zoom clusters overflowed the same way. At ≤760px the tab strip
  now contains that overflow (scrolls horizontally instead of widening the root) with the identity cluster
  shrinking to an ellipsis, and the status bar lets its info cluster shrink/ellipsize while the zoom + view
  controls hold their size. `wordcanvas-root.scrollWidth` now equals `clientWidth` at 390 and 500px, at
  both fine and coarse pointers; desktop (1512) is unchanged.
- **Ribbon buttons have unique, descriptive accessible names (C6/A2).** The a11y tree contained three
  buttons named "A", two named "ab", and glyph-as-icon buttons (`AB`/`Ab`/`ab`, `LTR`/`RTL`) whose only
  accessible name was the ambiguous glyph. Every ribbon button (icon, text-glyph, colour swatch,
  split-button, custom) now carries an explicit `aria-label` set to its descriptive tooltip, and the
  decorative glyph spans are `aria-hidden`; the enable-loop keeps the name in step with the tooltip. All
  104 ribbon buttons now have a non-empty, meaningful name (e.g. the two "A" buttons announce "Grow font"
  / "Shrink font", the two "ab" buttons "Strikethrough" / "Double strikethrough"). The visual size-tier /
  single-icon-family redesign (V6) is left as a separate design pass.
- **Floating chip / menu placement (L3–L5).** The right-click context menu could grow taller than the
  viewport and run off the bottom with unreachable items — it now caps its height to the viewport and
  scrolls (L5). The empty-paragraph "＋ Insert" chip was centered above the caret, overlapping the line
  of body text above it; it now sits in the left margin gutter beside the empty line (new "gutter"
  placement mode) (L4). The TOC "Update table of contents" chip's sticky behaviour (surviving caret
  changes / Escape) was already resolved — confirmed it now dismisses when the caret leaves the TOC or on
  Escape (L3).

### Added
- **Fit-width zoom + responsive narrow layout (R1–R4).** The editor defaulted to 100% zoom regardless of
  viewport and had no handling for the 760–1100px band. Now: the zoom defaults to **fit-width** whenever
  the page can't fit at 100% (and stays fit-to-width as you resize until you zoom manually); the **outline
  pane auto-collapses** below ~1000px so it and the page stop fighting for width (and reopens, with
  hysteresis, once there's room — unless you toggled it yourself); and the **tab strip gains an overflow
  "⋯" menu** when the tabs don't fit, so Table/View/Developer never silently vanish.
- **Dark mode across the shell chrome (V2).** Emulating `prefers-color-scheme: dark` previously produced
  a pixel-identical page — the dark rules keyed off `:root[data-theme]`, which nothing ever set. The
  editor can now drive `:root[data-theme]` from the OS colour scheme (live, and marked so a host that
  manages the attribute itself keeps control), and a full dark stylesheet themes the ribbon, tab strip,
  buttons, style gallery, status bar, outline/review panes, drawers, the command palette, popovers,
  context menu, and dialogs (generically via `[role="dialog"]`). The page canvas keeps following its own
  theme preset — dark chrome around a light document, as in Word's dark mode. **Not user-reachable in
  this release:** the editor ships defaulting to Light with the Theme control hidden (`THEME_UI_READY`)
  until dark is polished — see the Settings entry above. A host can still pin `data-theme="dark"` itself.
- **Command palette — `Ctrl+K` / `Cmd+K` (Move 1).** A VS-Code-style palette lists every enabled ribbon
  command by name (plus any embedder commands), so all ~145 actions are reachable in one keystroke
  without hunting through tabs — and it doubles as keyboard-first shortcut discovery. Type to filter,
  arrow keys to move, Enter to run; each entry shows which tab it lives on. Registered with the surface
  manager, so it shares the one Escape / z-order.
- **Outline pane upgrade (O2–O6).** The navigation pane was a flat list of buttons that expressed depth
  only through indentation. It now has: collapse/expand chevrons on any heading with a sub-tree; a live
  filter box; real level styling (H1–H3+ differ in weight, size, and colour, not just indent); a page
  number for every heading (via a new `Editor.getBlockPage()`); a current-section highlight; and a
  drag-to-resize right edge, so long headings are never unrecoverably truncated (full text also on hover).

### Fixed
- **UI polish sweep (V3, V4, V5, L6).**
  - **Selection highlight** was too pale to locate (opacity 0.24) — raised to 0.36.
  - **Locale decimal commas** no longer leak into numeric fields: Chromium localizes `type="number"`
    display/parse by the OS locale, so a fractional font size or page width showed `10,5` / `8,5` and
    rejected a typed `.` in comma-decimal locales. The ribbon font-size input and every dialog (via the
    shared dialog shell) now carry `lang="en"`, forcing a dot decimal everywhere.
  - **Style-gallery previews** flashed blank sample rows before their canvas painted — each card now shows
    a plain-text `AaBbCc` fallback that the async canvas sample overlays.
  - **Find bar:** the inputs were unlabelled and the whole-word toggle read as a literal `⌈W⌋`. Inputs get
    accessible names, the match-case/whole-word buttons are real `aria-pressed` toggles (and `W` instead
    of `⌈W⌋`), the match counter is an `aria-live` region reading "No matches" instead of `0/0`, and on
    narrow screens the bar sits above the status bar instead of over it.

### Changed
- **No more native `prompt()` / `alert()` (2.8, B5).** The six browser modals that broke the editor illusion
  are replaced with real in-app UI. Bookmark **add** and **rename** now use a styled dialog with live
  validation of the OOXML name rules (start with a letter or `_`, then letters/digits/`_`, ≤ 40 chars,
  unique) — a `prompt()` could neither enforce nor explain them. The drop-down content-control's list
  items use the same dialog. Right-click **Insert / Edit Hyperlink** now opens the *same* styled link
  popover the ribbon uses (via a new `onEditLink` editor hook), so there is one hyperlink UI instead of
  two. Share-failure, document-open-failure, and "place the caret in a content control first" messages
  now surface through the non-blocking notice toast instead of `alert()`. New reusable `ui/inputDialog`
  (built on the surface-managed dialog shell).
- **Ribbon cleanup — contextual tabs replace the permanent Table tab and the disabled-button graveyard
  (C3, C5, C7).** The always-present **Table** tab (ten buttons enabled even in a plain paragraph) and the
  15 permanently-disabled contextual buttons on **Insert** (13 shape, 2 image) are gone. In their place,
  three Word-style **contextual tabs** — *Table Tools*, *Picture Tools*, *Shape Tools* — appear only when
  the caret is in a table or an image/shape is selected, driven by a small predicate wired into
  `syncToolbar` (tinted so they read as selection-scoped). The disabled `Sort` stub ("not supported by
  the engine yet") is removed, and the Styles gallery is pinned to a whole number of cards so its
  horizontal scroll never rests on a clipped half-card.

### Fixed
- **Overlapping dialogs / panels / find bar are now arbitrated by one surface manager (L1).** The floating
  dialogs (Font, Paragraph, Page Layout, Style Manager, …) and the find/replace bar had no coordination:
  each dialog installed its own capture-phase Escape and each surface chose its own z-index, so opening
  Manage Styles, then Ctrl+F (the find bar appeared **behind** it at z-index 10), then Review left three
  surfaces mutually occluding, with ambiguous Escape behavior. A new `ui/surfaceManager` (mirroring how
  `contextToolbar` arbitrates the floating bars) now owns z-order (newest on top), exclusivity (opening
  one dialog evicts any other open dialog), and a single Escape that closes the topmost surface. Wired in
  at the shared `dialogShell` and the find bar, so every dialog is covered.

### Added
- **Off-screen ARIA text mirror of the document for screen readers (A1).** Canvas-rendered text was
  invisible to assistive technology — the editor exposed only the IME proxy (an empty
  `role=textbox "Document editor"`), so a screen-reader user could not read a word. The editor now
  maintains a visually-hidden DOM mirror of the whole document: one node per paragraph (with
  `role=heading` + `aria-level` for headings and nested `table`/`row`/`cell` structure), kept in sync
  with the model. The editable textbox `aria-owns` the mirror and points `aria-activedescendant` at the
  paragraph under the caret; a non-collapsed selection marks the covered nodes `aria-selected` and a
  debounced `aria-live` announcement summarises it. Typing patches only the affected node, so the mirror
  adds no per-keystroke full rebuild.
- **Quick-access toolbar: Undo / Redo / Save, always visible (C1).** Undo and Redo — the two most-used
  commands in any editor — were buried in the File tab, two clicks deep and invisible from the default
  Home tab. They now sit in a small quick-access cluster pinned to the ribbon header (next to the
  document title), reachable from every tab, alongside a Save button. Undo/Redo grey out when their
  stacks are empty, driven by two new `Editor.canUndo()` / `Editor.canRedo()` accessors.
- **Document identity + live save state in the chrome (C2).** The ribbon now shows, pinned top-left, the
  document title and a live save-state indicator (coloured dot + label), so a user can answer "what is
  this file, and is my work safe?" without opening a menu. The title comes from a new `documentTitle`
  option, else the opened `.docx` filename, else "Untitled document". **`Ctrl+S` / `Cmd+S` is now bound**
  (previously it fired the browser's "Save page" dialog — an actively harmful outcome): with a host
  `onSave` it saves through that pipeline (`Saving…` → `Saved HH:MM`); offline with no save target it
  downloads a `.docx` copy and says so; online it reports the automatic sync. When there is no
  persistence target the indicator degrades honestly ("Not saved" / "Unsaved changes") rather than
  claiming "Saved". Dirty tracking is driven off the editor's recorded-change head, so caret moves don't
  mark the document dirty.

### Fixed
- **Responsive breakpoint no longer forces the phone layout onto touchscreen laptops (R0/B1/B2).** The
  responsive stylesheet keyed its whole mobile layer on `@media (pointer: coarse), (max-width: 760px)`,
  and the coarse arm had no width bound — so any device whose primary pointer is coarse (touchscreen
  ThinkPad/XPS/Surface/iPad-with-keyboard, at any resolution) got the phone layout: ribbon captions
  hidden, the ribbon overflowing horizontally, the Outline overlaying the page, and — worst — opening
  the Bookmarks/Activity drawer painted an opaque `position: fixed` panel over the **entire viewport**
  that swallowed all pointer events until the tiny `×` was found. The layer is now split by concern:
  layout collapse keys on viewport **width** only (`max-width: 760px`, plus the existing container-width
  `.compact` ribbon path), while touch **hit-target** growth keys on `any-pointer: coarse` bounded to
  small screens. So a wide touchscreen laptop now renders the full desktop layout.
- **Right-docked drawers (Bookmarks, Activity) are scoped to the editor pane.** They were
  `position: fixed` to the window, covering the ribbon's Editing-mode select and Review button and — in
  an embed — the host page's own chrome. They are now `position: absolute` inside the work area, below
  the ribbon and above the status bar.

## [0.12.0] — 2026-07-22

### Added
- **Custom fonts for the `WordCanvas.ClearScript` .NET host.** The C# ClearScript bindings can now
  register custom fonts, so a document that references a non-bundled family is measured and
  PDF-subset-embedded as *itself* instead of being substituted to a bundled metric clone — parity with
  the browser/Node `fonts` config. Because bare V8 can't fetch face URLs, the host supplies the raw
  TTF/OTF **bytes** directly (the same model as the bundled fonts): a `CustomFont` carries the family,
  required vertical metrics (`FontSizing` — ascent/descent, so layout/pagination stays deterministic),
  and per-style bytes (`Regular` required; `Bold`/`Italic`/`BoldItalic` optional, falling back to
  regular). Register them via `WordCanvasEngineOptions.CustomFonts` (preferred — applied to every engine
  a `WordCanvasEnginePool` builds) or `WordCanvasEngine.RegisterCustomFont` / `ClearCustomFonts`. PDF and
  DOCX export both honour them (the DOCX path uses them for TOC page-number pagination). WOFF/WOFF2 is
  not supported (fontkit/pdfkit need uncompressed SFNT bytes), matching the browser path.

## [0.11.0] — 2026-07-22

### Added
- **Drawing shapes — control-surface parity (issue #244, C1–C4 / D2).** A pass over the UX-analysis
  findings so every shape action is reachable from the ribbon **and** the floating toolbar **and** the
  right-click menu:
  - **Fill & Outline in the right-click menu (C1).** Recolouring a shape via right-click now works —
    the menu's **Fill…** / **Outline…** entries open the *same* shared colour popovers the ribbon and
    floating toolbar use (wired through two host hooks, `onShapeFillMenu` / `onShapeOutlineMenu`,
    anchored to the shape).
  - **"Behind / In front of text" everywhere, disambiguated (C2).** The layer-vs-text control (Word's
    "Behind Text" / "In Front of Text") was reachable *only* from the right-click menu; it's now on the
    **floating toolbar** and the **ribbon** too. It's relabelled **Move Behind Text** / **Move In Front
    of Text** to separate it from the shape z-order controls, which are relabelled **Bring to front /
    Send to back (among shapes)** — the two "depth" concepts no longer read as duplicates.
  - **Add text on the ribbon (C3).** The **Add or edit text** gesture is now on the ribbon Shape group,
    matching the floating toolbar and right-click menu.
  - **Converged floating-bar styling (C4).** The image, shape and table floating bars now share one
    base class (`cw-ctxbar` + a `cw-iconbar` modifier) instead of drifting on per-bar CSS; the object
    bars also pick up the shared dark-theme treatment for free.
  - **Popover select styling (D2).** The outline popover's width/dash `<select>`s use the popover's own
    class system (`.cw-pop .pop-row`) instead of inline styles, so they match the swatch grid.
- **Drawing shapes — precision authoring: angle readout + Size & Position dialog (issue #244, B1/B2).**
  Two precision affordances for selected shapes. (1) **Live angle readout while rotating (B1):** dragging
  the rotate handle now shows a small badge above the object with the current angle in whole degrees; it
  turns **green** when the angle lands on a **15° multiple** (the Shift-snap grid, or any free-drag round
  angle), so hitting an exact angle no longer means eyeballing it. (2) **“Size & Position…” dialog (B2):**
  a draggable, non-blocking panel (reusing the Page-Layout dialog shell) with numeric **width / height**,
  **rotation**, and — for a floating (anchored) shape — **X / Y offset** fields, in inches or cm. Apply
  commits **one** undoable `setShapeProps` (size + rotation + anchor offset folded into a single op). It's
  reachable from the ribbon **Shape** group **and** the shape **right-click menu** (via a new
  `onEditShapeSizePosition` editor hook); X/Y stay disabled with an explanatory note for in-line shapes,
  whose position is layout-driven.
- **Drawing shapes — keyboard operation & screen-reader support (issue #244, E1–E4).** The drawing-shape
  suite is now usable without a mouse and audible to assistive tech:
  - **E1 — keyboard-operable Insert-shape gallery.** The Shapes preset picker's cells are now
    `role="button"` with a **roving tabindex**: the gallery is one Tab stop, **arrow keys** move focus
    among the cells (Home/End jump to the ends), and **Enter/Space** inserts. Opening the popover moves
    focus onto the first cell so it's drivable straight away.
  - **E2 — arrow-key nudge.** With a shape object selected, the **arrow keys** move it **1px** per press
    (**10px** with **Shift**) via `moveAnchoredShape`, **clamped to the page** (a small overhang is
    allowed). Anchored shapes only; the arrows still navigate text when no object is selected.
  - **E3 — object focus cycle.** **F6** (**Shift+F6** backward) steps a keyboard user **into the drawing
    layer** and cycles through every selectable object (image / shape / equation / custom) in document
    order; once in the layer, **Tab / Shift+Tab** walk between objects, from where they can be
    nudged (E2), rotated, or deleted. **Escape** returns to the text.
  - **E4 — screen-reader announcements + accessible name.** The editor speaks a **live-region
    announcement** on shape **select** (`"Rectangle: Title, selected"`), **move** (`"Rectangle moved to
    120, 80 pixels"` — once, on the drag/nudge **commit**), and **rotate** (`"Rectangle rotated to 45
    degrees"`, or `"rotation removed"` at 0°); and the selection frame becomes a **named `role="img"`
    node** carrying the shape's **accessible name** — its friendly geometry label (`Rectangle`, `Rounded
    rectangle`, `Right arrow`, `Group of 3 shapes`, or a generic `Shape` for freeform geometry) plus any
    **text-box text** (capped).

  Editor-a11y / input only — no model/OOXML change; the full DOM-selection canvas mirror stays a
  milestone-6 item.
- **Drawing shapes — multi-select → Group / Ungroup (issue #244, F5).** Grouped shapes could be
  rendered and round-tripped but never *authored* in the editor. Now: **Shift/Ctrl-click** a second (and
  further) shape to build a multi-selection — the newest is the handle-bearing primary, the rest show a
  dashed outline — then **Group** collapses them into one `ShapeGroup` container (OOXML `wpg:wgp`) whose
  box is their bounding box, with each member mapped into the group's child coordinate space so moving or
  **resizing the group transforms every member as one**. **Ungroup** flattens a group back into its child
  shapes at their exact page positions and sizes. Both are single, fully-reversible undo steps, and both
  are reachable from **every** surface — the ribbon **Shape** group, the right-click menu, and the shape's
  floating toolbar (the PR #9 reachability bar). Group authoring reuses the existing shape
  select/resize/anchor/z-order machinery (the group *is* a shape); no new model or OOXML — it produces the
  same `wpg:wgp` the importer/builder already handle.
- **Drawing shapes — widened preset gallery with categories + recently-used (issue #244, A3).** The Insert
  → Shapes gallery grew from a flat 8-item grid into **categorised** sections — **Lines**, **Basic Shapes**
  and **Block Arrows** — and gained seven presets: **pentagon, hexagon, 5-point star, parallelogram,
  trapezoid, up arrow, down arrow** (all standard DrawingML `a:prstGeom` presets, so they round-trip
  losslessly). A **"Recently used"** row (persisted) surfaces the last shapes you inserted. Each preset is
  drawn faithfully by the canvas **and** PDF painters, imported (whitelisted so its `a:avLst` adjust
  survives), authorable from the `DocumentBuilder` and the C# bindings (`ShapePreset` enum), and shown in
  the default document + C# showcase (schema-validated by `ooxml-validate`).
- **Colour pickers — theme colours + recent colours (issue #244, D1).** The shared colour popover (shape
  fill, shape outline, font colour, highlight) now shows a **Theme colours** row and a persisted **Recent
  colours** row beneath the standard palette, for parity with the rest of the editor's pickers. (The theme
  row is the Office **default** theme; surfacing an imported document's own `a:clrScheme` palette needs
  runtime plumbing and is deferred.)
- **Object rotate handle + image rotation (issue #236).** The object selection frame now carries a
  **rotate handle** — an arc-arrow pinned just outside the frame's right edge (shapes **and** images).
  Dragging it rotates the object about its center: the angle tracks the pointer, **Shift** snaps to 15°
  increments, and **Escape** cancels. The whole drag previews via a CSS `transform: rotate()` on the
  frame (no per-frame relayout) and commits **one** undoable op on pointer-up (`setShapeProps` /
  `setImageProps` `{ rotation }`). Shapes already supported `rotation`; **images gain rotation as a
  net-new field** (`ImageBlock.rotation`, degrees) with a **full round-trip**: the canvas + PDF painters
  rotate the bitmap about its box center (composing with crop/clip), export emits `pic:spPr` `a:xfrm@rot`
  (degrees → 60000ths) and import reads it back. Authorable from the `DocumentBuilder`
  (`.image(src, { …, rotation })`) and the C# bindings (`ImageOptions.Rotation`), and demonstrated by a
  rotated image in the default in-editor document and the C# showcase.
- **Drawing shapes — in-editor text-box authoring (issue #235).** Text boxes could previously only be
  *edited* (double-click an existing one) — there was no gesture to *create* one; they came only from
  the builder or import. Now: the Insert → Shapes gallery has a **Text Box** entry that inserts a
  rectangle with an empty editable body and drops the caret **inside** so you type immediately; and any
  **top-level, text-less** shape can gain a body on the fly — **double-click** it, or use **Add text**
  on the shape's floating toolbar / right-click menu — which starts an empty `wps:txbx` body and enters
  editing. A shape nested inside a table cell stays **read-only** (its text box isn't in the locatable
  paragraph space — #219/#230). An empty, never-typed-into text box round-trips losslessly as a
  `wps:txbx` carrying a single empty `w:p` (no new OOXML — it reuses the existing text-body mapping).
- **Drawing shapes — grouped shapes (issue #206, Part 8 / #221).** A `ShapeBlock` can now be a
  **group container** (`ShapeBlock.group` — OOXML `wpg:wgp`): a box that draws its **member shapes**
  composed under a shared group transform instead of a preset path. The members live in the group's
  child coordinate space (`a:chOff` / `a:chExt`), so selecting, dragging or **resizing the group moves
  and scales every member as one object** — it reuses the shape selection / resize / wrap / anchor /
  z-order machinery verbatim (the group *is* a shape). **Nested groups** are supported (a member may
  itself be a group, emitted as `wpg:grpSp`). Import parses `wpg:wgp` (recursively); export emits bare
  DrawingML `wpg:wgp` (no VML / `mc:AlternateContent`), **schema-validated** by the `ooxml-validate`
  gate. Authorable from the `DocumentBuilder` (`.shapeGroup({ widthPx, heightPx, children: [...] })`)
  and the C# bindings (`.ShapeGroup(new ShapeGroupOptions { … })`), and demonstrated by a small
  two-box-and-arrow flow-diagram group in the default in-editor document and the C# showcase. It
  round-trips losslessly to `.docx` (member geometry, position, fill/outline and text boxes all
  survive). Entering a group to select an individual member is a follow-up.
- **Drawing shapes — legacy VML import (issue #206, Part 5 / #218).** Older `.docx` files that predate
  DrawingML draw their shapes with `w:pict` → VML (`v:rect` / `v:oval` / `v:roundrect` / `v:line` /
  `v:shape` + `v:textbox`) instead of `w:drawing` → `wps:wsp`. These used to be **dropped**; they now
  import **read-only** into the same `ShapeBlock` model — geometry (element tag or the `v:shape`
  MSO shape-type from `@o:spt` / the `_tNNN` shapetype id), size (`@style` width/height and a line's
  `@from`/`@to` box), fill (`@fillcolor` / `filled`), stroke (`@strokecolor` / `@strokeweight` /
  `stroked` — a bare shape gets VML's default black 0.75pt border), and a `v:textbox` body (→
  `ShapeBlock.text`). The `filled`/`stroked` toggles accept every VML boolean spelling
  (`f`/`false`/`0`/`no`/`off`). Import is one-way: a VML-sourced shape **re-exports as modern DrawingML
  `wps`** (there is no VML writer — the intentional VML→DrawingML normalization, documented in
  `docs/OOXML_COVERAGE.md`). The legacy `w:pict` warning is relaxed so recognized VML shapes no longer
  warn; a VML group (or several shapes in one `w:pict`) flattens to the first shape with a
  `vml-group-flattened` warning, and genuinely unmodelled pict content (WordArt, the drawing canvas)
  still warns (`pict-skipped`).
- **Drawing shapes — freeform custom geometry (issue #206, Part 7 / #220).** A `ShapeBlock` can now
  carry a **freeform path** instead of a preset: `geometry.custom` holds a list of path segments
  (`moveTo` / `lineTo` / `cubicBezierTo` / `close`) in **normalized box coordinates** (0–1), the escape
  hatch for shapes that aren't one of the presets. The canvas and PDF painters trace the path (fill +
  stroke), so a custom shape renders identically on screen and in export. It round-trips **losslessly**
  to `.docx` as `a:custGeom` / `a:pathLst` / `a:path` (import parses `a:moveTo` / `a:lnTo` / `a:cubicBezTo`
  / `a:close`, normalizing point coords against the path design space; export re-emits them, schema-valid).
  Authorable from the `DocumentBuilder` (`.shape(preset, { path: [...] })`) and the C# bindings
  (`ShapeOptions.Path` + the `ShapePathSegment.MoveTo/LineTo/CubicBezierTo/Close` factories); the default
  in-editor document and the C# showcase demonstrate a five-pointed star drawn as a freeform path. Presets
  remain the common case — custom geometry is opt-in.
- **Drawing shapes — editable text boxes (issue #206, Part 6 / #219).** A shape's text box body
  (`ShapeBlock.text`) is now **editable**: **double-click** a text box — or select the shape and press
  **Enter** — to drop the caret inside, then type, select, and format exactly like body text. **Escape**
  pops back to selecting the shape as an object; clicking outside the box commits. The box is a **closed
  sub-flow**: arrow keys, Home/End, Ctrl+A, and click-to-caret stay within it (they never wander into or
  out of the box), mirroring how a table cell scopes its own content. All the existing paragraph/run ops
  (insert / delete / **Enter to split** / **Backspace to merge** / formatting) target the nested
  `wps:txbx` paragraphs by addressing them through their location path, so **undo/redo round-trips** and
  edits **persist losslessly** back through `wps:txbx` on save. Caret and selection geometry route into
  the box through a scoped layout index that shifts the box's nested paragraphs (laid out in the shape's
  local frame) into absolute page coordinates. The default in-editor document's text box is now editable.
- **Drawing shapes — positioning parity (issue #206, Part 4 / #217).** Shapes gain the image's
  positioning surface: **square text-wrap** (the shape floats at the left/right margin per its align and
  text flows around it), **absolute float anchoring** (a `wp:anchor` shape that sits **behind** or **in
  front of** the text without occupying flow space), and **z-order** (bring-to-front / send-to-back over
  a stacking space **shared with images**). `ShapeBlock` reuses the `ImageBlock` `anchor` shape verbatim
  and adds `wrap`; the new `setShapeLayer` / `bringShapeToFront` / `sendShapeToBack` / `moveAnchoredShape`
  commands mirror their image counterparts. Every control is reachable from **all three** surfaces — the
  floating shape context toolbar (wrap + front/back), the contextual **Shape** ribbon group, **and** the
  right-click shape menu (Wrap Text ▸ In Line / Square / Behind Text / In Front of Text, Align, Bring to
  Front, Send to Back). Anchored shapes drag-move and resize to the full page width. It all round-trips
  losslessly to `.docx` (`wp:anchor` + `wp:wrapSquare` / `wp:wrapNone`, `@relativeHeight` / `@behindDoc`),
  validated against the OOXML schema, and the default in-editor document + C# showcase demonstrate a
  square-wrapped shape, overlapping z-ordered shapes, and behind-/in-front-of-text shapes. Square wrap is
  also authorable from the `DocumentBuilder` (`.shape(preset, { wrap: "square" })`) and the C# bindings.
- **Drawing shapes — text boxes (issue #206, Part 3).** A `ShapeBlock` can now carry a **text box
  body** (`ShapeBlock.text` — a nested paragraph flow, like a table cell), rendered **read-only** inside
  the shape box and round-tripping **losslessly** to `.docx` as `wps:txbx` → `w:txbxContent`. The text
  is laid out at the box's fixed width (respecting the `wps:bodyPr` insets), vertically centered, clipped
  to the box, and painted identically on canvas and in the PDF export. Import parses `wps:txbx` into the
  model; export re-emits it (schema-valid, `txbx` before `bodyPr`). Authorable from the `DocumentBuilder`
  (`.shape(preset, { text: [...] })`) and the C# bindings (`ShapeOptions.Text`), and demonstrated by a
  text box in the default in-editor document and the C# showcase. Editable caret-in-box editing follows
  in Part 6 (see `docs/SHAPES_PLAN.md`).
- **Drawing shapes — geometry & style breadth + fill/outline UI (issue #206, Part 2).** The `shape`
  block gains five more preset geometries — **rounded rectangle, triangle, diamond, right arrow and
  left arrow** (on top of Part 1's rectangle / ellipse / line) — plus **dashed outlines** (solid / dash
  / dot / dash-dot / long-dash via `a:prstDash`), **rotation** (`a:xfrm@rot`, degrees), and
  **`a:avLst` adjust-handle passthrough** (`geometry.adjust`) so parametric presets round-trip their
  guide values. **Fill** and **Outline** (colour, width, dash) are now editable from **both** the
  shape's floating context toolbar **and** the contextual **Shape** ribbon group, reusing the same
  colour popover as font-colour / highlight; the Insert → Shapes gallery lists every preset. New XML
  is validated against the OOXML schema and the canvas + PDF painters draw each geometry (and its dash
  / rotation) identically. Authorable from the `DocumentBuilder` (`.shape(preset, { …, rotation,
  adjust, stroke: { dash } })`) and the C# bindings (`ShapePreset`, `ShapeDash`, `ShapeStroke.Dashed`,
  `ShapeOptions.Rotation`/`.Adjust`), demonstrated in the default in-editor document and the C#
  showcase. Text boxes, float/wrap positioning, VML import and grouped/freeform shapes follow in
  Parts 3–9 (see `docs/SHAPES_PLAN.md`).
- **Drawing shapes — `ShapeBlock` foundation (issue #206, Part 1).** A new `shape` document-model
  block draws a DrawingML preset geometry (**rectangle / ellipse / line**) with a **solid fill** and a
  **solid outline**, in the text flow like an image. Shapes are click-selectable, drag-resizable
  (8-handle frame), alignable (left/center/right) and deletable, reachable from **both** an Insert →
  Illustrations **Shapes** gallery **and** a floating shape context toolbar + a contextual **Shape**
  ribbon group. They round-trip losslessly to `.docx` as **bare DrawingML** (`wp:inline` →
  `a:graphicData` → `wps:wsp`; no VML / `mc:AlternateContent`) — validated against the OOXML schema —
  and render identically on canvas and in the PDF export. Authorable from the `DocumentBuilder`
  (`.shape(preset, opts)`) and the C# bindings (`.Shape(ShapePreset, ShapeOptions)`), demonstrated in
  the default in-editor document and the C# showcase. Geometry & style breadth, rotation, text boxes,
  float/wrap positioning, VML import and grouped/freeform shapes follow in Parts 2–9
  (see `docs/SHAPES_PLAN.md`).
- **Header/footer hover affordance — "Edit" button + area outline.** Pointing at a header or footer
  margin band now reveals a Word-style overlay: a dashed outline with a soft tint delineating the band
  **area** (so it reads as distinct from body content), a corner **Header**/**Footer** label, and an
  **✎ Edit** button that enters band-edit mode on click — a discoverable path alongside the existing
  double-click, which is unchanged. Purely a DOM overlay mounted on the page element (no canvas repaint,
  no model op — same layer as the object-selection frame); it only appears on an idle pointer over a band
  and never while a band is already open or an object is selected (and never in read-only view mode), so
  it doesn't block caret placement or the double-click. Clicking **Edit** drops a caret at the band's
  start (parity with double-click). Backed by a new `input/bandHoverController` (with a testable
  `bandRegionRect` geometry helper) wired into the hover pass. Editor-side only — no `.docx`/model change.
- **Drag-to-resize equations.** Display equations can now be resized like images — select one and drag
  its frame handles; the whole equation (glyphs, fractions, spacing) scales uniformly. Backed by a new
  `EquationBlock.scale` field (default 1, clamped to [0.25, 4]), a `setEquationScale` op + container-aware
  `setEquationScaleCmd`, and a one-line layout change (the equation is measured at `baseSize · scale`, so
  its box tracks the resize with no extra geometry). The scale round-trips through `.docx`: it rides on the
  equation paragraph's run font size (`w:pPr/w:rPr/w:sz`), schema-valid and read back on import (an unscaled
  equation emits byte-identical XML to before). Also exposed on the `DocumentBuilder` (`equation(latex,
  { scale })`) and the C# bindings (`EquationOptions.Scale`). Resolves the deferred equation-resize follow-up
  from the contextual-toolbars work.
- **Footnote/endnote context toolbar.** A new **note** bar (priority 24 — between the comment and
  TOC bars) appears when the caret sits on a footnote/endnote reference marker: **Go to note** jumps
  the caret into the note body and scrolls it into view, **Delete** removes the marker *and* its body
  and renumbers the remaining notes of that kind — in a single undoable step. Collapsed-caret only (a
  text range still gets the format bar). Backed by a new `deleteNoteCmd(kind, id)` command, a
  position-based `noteAtPosition(doc, pos)` detector, and editor accessors `noteAtCaret()` /
  `goToNote(kind, id)`. Completes the batch of built-in bars from the previous entry. See the
  [`context-toolbars`](./examples/context-toolbars) example (now seeds a footnote).
- **More contextual toolbars — equation, comment/suggestion, TOC, list-item, empty-paragraph.**
  Five new built-in context bars on the priority-based manager: an **equation** bar (29 — Edit /
  align / Delete when an equation is selected), a **comment/suggestion** bar (26 — Accept/Reject a
  tracked change, Open/Resolve a comment thread when the caret is inside one), a **TOC** bar (22 —
  Update table of contents), a **list-item** bar (18 — Promote / Demote / Remove list), and a
  Notion-style **empty-paragraph** ＋ insert menu (16 — Heading / list / Table / Page break / TOC /
  Footnote). The four caret bars show on a collapsed caret only (a text range still gets the format
  bar). Backed by new editor accessors (`getSelectedEquationRect`, `editSelectedEquation`,
  `reviewAtCaret`, `caretInToc`, `caretInEmptyParagraph`). See the
  [`context-toolbars`](./examples/context-toolbars) example. (The footnote/endnote bar landed
  separately — see the entry above; drawing-shape and equation-resize are tracked as follow-up issues.)
- **Contextual floating toolbars — one framework, priority-based.** The two hand-wired floating
  mini-toolbars (image + text selection) are now unified under a single manager that shows the one
  most-relevant bar for whatever the caret/selection is on. Built-ins: the **image** bar (priority
  30), a new **table** bar (28 — merge / insert & delete rows & columns, shown when 2+ cells are
  selected), a new **hyperlink** bar (25 — Open / Edit / Copy / Remove, shown when the caret sits in
  a link), and the **text format** bar (20). Highest priority wins, so a selected image beats a text
  selection and a text *range* inside a link still shows the format bar. A new **public
  `contextToolbars` option** lets an embedder register their own context bars: each spec has a
  `when(ctx)` predicate over a `ToolbarContext` (format flags incl. `inTable`/`inContentControl`,
  selection, `hasRange`, `linkUrl`, anchor helpers), `buttons` (the same custom-button shape as
  `floatingToolbar` / the ribbon), an optional `priority` (default 15), and an optional `anchor(ctx)`.
  New editor accessors back it: `linkAtCaret()` (+ position-based `linkAtPosition`) and
  `getCellSelectionRect()`. See the [`context-toolbars`](./examples/context-toolbars) example.
- **Floating format toolbar (Word's selection mini-toolbar).** Selecting text now pops a compact
  toolbar just above the selection with the most-used character formatting — font family, font size
  (grow/shrink + presets), **Bold / Italic / Underline / Strikethrough**, text colour, highlight, and
  clear-formatting — so common edits don't require a trip to the ribbon. It anchors to the selection's
  start line, flips below when there's no room above, clamps to the viewport, tracks scroll/zoom, and
  hides on Escape, when the selection collapses, or when the selection scrolls out of view. Pressed
  state and the font/size readout mirror the ribbon. Edit-only (never shown in view-only mode) and
  mutually exclusive with the image mini-toolbar. **Fully configurable** via the `floatingToolbar`
  constructor option: pass `false` to hide it, or an object to set `enabled`, `onCaret` (also show at a
  bare caret, not only over a range), and `buttons` — pick and reorder the built-in controls (`"font"`,
  `"fontSize"`, `"bold"`, `"italic"`, `"underline"`, `"strikethrough"`, `"color"`, `"highlight"`,
  `"clearFormat"`, `"|"` separators) and add your own custom buttons (same `{ id, icon|label, tooltip,
  onClick, active }` shape and `RibbonActionContext` as a custom ribbon button). See the
  [`floating-toolbar`](./examples/floating-toolbar) example.
- **Reverse builder — `.docx` → DocumentBuilder code (`@forevka/wordcanvas/codegen`).** The inverse
  of `./builder`: `docxToBuilderCode(bytes)` (and the pure `emitBuilderCode(doc)`) generate editable
  TypeScript that calls the fluent `DocumentBuilder` API to reconstruct a document, so a doc authored
  visually becomes a **code template** a developer maintains and parameterizes. Runs reproduce exactly
  through the generic `.text(text, patch)` delta (same `resolveStyle` baseline the builder resolves),
  and stylesheet / list definitions / table styles reproduce verbatim. Fields the fluent API cannot
  yet express are **reported** in a structured `uncovered` list (node path + field + note) rather than
  dropped silently — the backlog for growing the builder. In the editor, develop mode adds an
  **Export builder code** button to the Developer ribbon tab. See [CODEGEN.md](./CODEGEN.md).
- **`ParagraphBuilder.listItem(listId, level)` — per-paragraph list membership.** The single-paragraph
  counterpart to the story-level `.list()`, for a list item that carries formatting `.list()` can't
  express (rich multi-run text, a named style, its own spacing/indent). Bridged in C#
  (`ParagraphBuilder.ListItem`). The first "frequently-used patch" the reverse builder's coverage
  report drove into the builder API.
- **Round-trip fidelity for Word's `w14`/`w15` identity metadata.** Five OOXML members that were
  previously dropped on import now survive a Word → edit → Word cycle:
  - **`w14:paraId` / `w14:textId`** — Word's persistent per-paragraph ids (what comment threads and
    co-authoring anchor to) are preserved on `Paragraph.paraId`/`.textId` and re-emitted. A source
    `<w:p>` that splits on a soft break gives its id to the first piece only, and export **de-dups**
    so a copy/pasted paragraph never emits a colliding id; new paragraphs emit none (Word assigns one
    on its next save).
  - **`w14:checkedState` / `w14:uncheckedState`** — a checkbox content control's exact checked/
    unchecked **glyph** (symbol font + code point) is preserved on `SdtProps.checkedSymbol`/
    `.uncheckedSymbol` instead of falling back to a default mark. Authorable via the builder
    (`.checkbox(true, { checkedSymbol, uncheckedSymbol })` / C# `Checkbox(…, checkedSymbol:, uncheckedSymbol:)`).
  - **`w15:docId`** — the document's persistent identity GUID (`settings.xml`) is preserved on
    `Document.docId` and re-emitted (declaring the `w15` namespace); the older `w14:docId` variant is
    also accepted on import.
- **Round-trip fidelity for Word's `wp14` drawing identity.** `wp14:anchorId` / `wp14:editId` on a
  floating/inline image's `wp:anchor`/`wp:inline` (the drawing-world analog of `w14:paraId`) are
  preserved on `ImageBlock.drawingId` and re-emitted (declaring the `wp14` namespace); export
  **de-dups** so a copy/pasted image never repeats an id.

### Fixed
- **TOC — "Update table of contents" in the floating bar now actually updates (and drops the link look).**
  Two fixes to updating an imported TOC: (1) the floating bar's button called the page-number-only recalc,
  which looks for a literal `\t<number>` in each entry — but imported entries have that stripped (the
  number is paint-live), so it silently did nothing. It now runs the same full regeneration as the
  right-click **Update Field (TOC)** (Word's F9). (2) Regenerating sampled each entry's character style
  verbatim, including the underline + blue that Word's `Hyperlink` character style puts on TOC entries, so
  an updated TOC read as underlined blue links. When the sampled run is a link, its underline and link
  colour are now dropped, so regenerated entries read as normal TOC text — matching a freshly generated
  TOC.
- **TOC — the caret inside a Table-of-Contents entry no longer pops the hyperlink toolbar.** A generated
  TOC's entries carry an internal `\l` bookmark hyperlink, so placing the caret in one surfaced the link
  bar (Open / Edit / Copy / Remove) as if it were a user-editable link. That internal link is structural
  (part of the field), so the link bar now defers to the TOC bar ("Update table of contents") when the
  caret is inside a TOC entry. Real hyperlinks outside a TOC are unaffected.
- **Tables — the row-resize grip no longer steals the caret in a thin row.** The drag-to-resize hit zone
  was a fixed ±6px band around every row's bottom edge, so in a short row the grips of its top and bottom
  boundaries met in the middle and left nowhere to click a caret onto the text. Each grip now reaches into
  an adjacent row by at most `(rowHeight − 6) / 2`, reserving a 6px caret band at the row's centre; tall
  rows keep the full ±6px reach, so ordinary rows are no harder to grab.
- **Import — a geometry-identical section break no longer page-breaks just because a downstream
  "continuous" break restarts numbering (Effective Age table).** A footer-only Next Page break flows
  (doesn't page) unless the following section is genuinely distinct. The "would this section's own
  property (page-number restart / line numbering) bleed backward if we flow the break?" check scanned to
  the next section break of *any* type — including a `continuous` one whose properties we drop anyway. A
  downstream continuous page-number restart therefore forced an earlier, geometry-identical break to
  materialize and page-break, pushing the following content (e.g. the **Effective Age and Economic Life**
  table) onto its own page — off the Flood Map page where Word keeps it. The bleed check now considers only
  page-type breaks (the only ones whose properties are actually retained), so the earlier break flows.
- **Import — a titled section behind a "continuous" break now starts a new page (Flood Map / Zoning).**
  Generated reports open some chapter titles (e.g. **FLOOD MAP**, **ZONING**) with a `w:sectPr` of type
  `continuous` and close them with a page-type break that carries distinct geometry (landscape / page-number
  restart). The importer's backward-attribution — which page-breaks such a title so it doesn't dangle at the
  bottom of the previous page — ran only when that closing break *flowed*; a **distinct** closing break
  (materialized as a section carrier) skipped it, so the title was stranded at the bottom of the preceding
  page while its body and figure spilled onto near-empty following pages. The page break is now attributed
  in both cases, so the title opens a fresh page as it does in Word.
- **Layout — section break no longer fires late after a hidden paragraph (stranded TOC heading).** A
  fully-hidden paragraph (a `w:vanish` bookmark anchor, common at the top of generated reports) is dropped
  from the layout measure pass, so the internal `measured[]` array is shorter than the document's block
  list. The pagination walk advanced sections by comparing the *measured* index against a *document* block
  index, so every skipped hidden paragraph made the following **Next Page** section break fire one block
  too late — stranding the section's first block on its own page. The most visible symptom: a
  "TABLE OF CONTENTS" heading landed alone on one page while its entry list started on the next (Word keeps
  them together). The walk now advances sections by each measured entry's true document index. Affects both
  the editor and headless PDF render.
- **Drawing shapes — rotate handle avoids the right-edge collision (issue #244, B3).** The rotate handle
  is pinned just outside the frame's **right** edge, so a shape hard against the **right page margin**
  pushed it off-page and on top of the `e` midpoint handle. It now **flips to the left** edge when the
  right-side handle would spill past the page, keeping it on-page and clear. (The shape floating-toolbar
  was already page- and ribbon-clamped by `placeSelectionBar`.)
- **Drawing shapes — selection handles adapt to tiny shapes (issue #244, B4).** A sub-~24px shape or
  image used to be **smothered by its own resize handles** — nothing lower-bounds a shape/image's size on
  insert or import, so the eight 8px handles piled on top of each other and the box vanished underneath.
  The selection frame now **thins the handle set to fit the box** (purely in the overlay, no model change):
  the crowded **edge-midpoint handles drop out per axis** — the `n`/`s` pair when the box is too narrow,
  the `e`/`w` pair when it's too short — leaving the four corners, and on a box tiny on either axis the
  **corner handles shift diagonally outward** so the shape itself stays visible and grabbable. Handles
  re-expand to the full eight as the box grows back past the thresholds.
- **Drawing shapes — rotated text bodies and lossless centered square wrap (issue #206 fidelity / #232).**
  Two documented corners of the shapes feature now close. (1) A **rotated** shape used to paint its
  geometry tilted but its text-box body **upright** — the canvas and PDF painters now apply the same
  rotation-about-centre transform to the text sub-flow, so the label rotates *with* the box (the
  sub-flow still lays out in the local frame; rotation stays paint-only). (2) A **center-aligned
  square-wrap** shape used to export **inline** (reverting #231's WYSIWYG special-case), so its
  `wrap:"square"` flag was lost on re-import (it became an in-flow block). It now **floats mid-column**
  with text wrapping on **both** sides (Word's `wrapText="bothSides"`) and exports as a `wp:anchor` +
  `wp:wrapSquare` aligned `center`, so render, export and re-import all agree and the wrap survives
  losslessly. The two caveats are removed from `docs/OOXML_COVERAGE.md` and the README.
- **Context toolbars: appear on cell selection, and never hover over the ribbon.** Two fixes to the
  contextual floating-toolbar framework: (1) selecting 2+ table cells now shows the table bar
  immediately — the cell-selection setter skips the heavy change broadcast (it fires per drag-move), so
  the toolbars are now refreshed on the selection-change hook too, instead of only appearing after the
  next scroll; (2) a bar whose anchor scrolls up behind a fixed ribbon now hides (and never flips up
  over the ribbon) — the manager passes the scroll container's top as the viewport's usable top, which
  `anchorInView` and `placeSelectionBar` honour.
- **Wrapping the first of two consecutive images no longer makes it vanish.** Turning an image into a
  square (text-wrap) float registers a float and does not advance the flow cursor, so following content
  flows beside it. But the layout engine's image-placement branch — unlike the table/equation/custom
  branches — did not drop below an active float first, so a float immediately followed by another
  **block image** placed the second image at the float's un-advanced `y`, painting it directly over the
  floated image and hiding it ([#201](https://github.com/Forevka/canvas-word/issues/201)). A block image
  is atomic and cannot flow beside a float, so it now drops below any active float before placing —
  matching how tables, equations, and custom blocks already behave.
- **Inline images no longer gain an unclickable vertical gap in Word.** An exported inline image lived
  in a `w:p` whose `w:pPr` carried only `w:jc`, so in Word the image paragraph inherited the default
  paragraph spacing from `Normal` (space-after plus a line multiplier — e.g. 1.5×). That opened a
  vertical gap around the image (most visible between the two consecutive images in the showcase's
  "Miscellaneous OOXML" section) that the editor never shows, since it lays an image out at exactly its
  pixel height with no paragraph spacing ([#198](https://github.com/Forevka/canvas-word/issues/198)).
  The image paragraph is now pinned to zero before/after and single (`w:line="240"`, `w:lineRule="auto"`)
  line spacing, so Word renders it flush — matching the canvas and the spacing-less `ImageBlock` model.
- **Exported `.docx` files now open in Microsoft Word.** Word validates every part against the strict
  OOXML `xsd:sequence` and rejects the whole document on the first violation; lenient consumers (Google
  Docs, LibreOffice) and our own order-independent importer did not, so several latent violations shipped
  unnoticed ([#180](https://github.com/Forevka/canvas-word/issues/180)). Three distinct classes were fixed:
  - **Element ordering** ([#191](https://github.com/Forevka/canvas-word/issues/191)). Children of
    `w:pPr`, `w:rPr`, `w:tcPr`, `w:sectPr`, `w:sdtPr` and `settings.xml` were emitted grouped by concern
    rather than in schema order (e.g. `w:tabs` after `w:spacing`, `w:shd` before `w:tcBorders`, `w:type`
    last in `w:sectPr`, `w:defaultTabStop` after `w:evenAndOddHeadersAndFooters`, content-control `w:lock`
    after the type element). A new schema-order normalizer sorts each property element's children to the
    canonical ECMA-376 sequence before emitting; a latent duplicate `w:bidi` in `w:pPr` is also gone.
  - **Display equations** ([#193](https://github.com/Forevka/canvas-word/issues/193)). A block equation
    was written as a bare `m:oMathPara` directly under `w:body`, which the schema forbids. It is now
    wrapped in a `w:p` (how Word stores it); the importer reads an `m:oMathPara` inside a `w:p` back to a
    display equation, so it round-trips.
  - **Colors** ([#193](https://github.com/Forevka/canvas-word/issues/193)). A 3-digit CSS hex color such
    as `#fff` was written as the invalid `w:val="fff"`; it now expands to the required 6 digits
    (`ffffff`). Applies to every color attribute (run color, shading fill, borders, page color).
  Export is now validated against the real schema (Open XML SDK) on the showcase document. No editor
  feature is stripped — this is correct OOXML for every document, so no "Word compatibility mode" is needed.
- **`wp14` percentage-positioned floating images no longer snap to the top-left corner on import.**
  Word wraps a floating object's percentage position (`wp14:pctPosHOffset`/`pctPosVOffset`) in an
  `mc:AlternateContent`, pushing the absolute `wp:posOffset` down into the `mc:Fallback` — so it is no
  longer a direct child of `wp:positionH`/`positionV`. The offset reader only looked at direct
  children, read nothing, and defaulted the position to `0`. It now recovers the `mc:Fallback`
  absolute offset (the percentage itself is not yet modeled), so a behind/in-front-of-text float lands
  where Word placed it.
- **Drawing shapes — insertion & safety UX fixes (issue #244, from the shapes UX analysis).** Seven
  interaction gaps around inserting and handling shapes now close (editor-only — no model/OOXML change):
  - **Inserting a shape selects and reveals it (A1).** Insert → Shapes (and the inline ＋ menu) now
    **selects the new shape and scrolls it into view**, so its resize handles and floating toolbar are
    armed immediately — previously the shape dropped at the caret unselected and off-screen, reading as
    "nothing happened."
  - **Insert-at-caret no longer corrupts a field/TOC/SDT (A2).** Dropping a shape (or any block) with
    the caret inside a Table-of-Contents, a field, or a content control used to **split and break** it.
    The insert is now **redirected to just after** the structured region instead of splitting the flow.
  - **Shapes are reachable from the inline ＋ menu (A4).** The empty-paragraph insert menu gains a
    **Shape ▸** submenu (the eight presets + Text Box), so inline-menu users discover shapes too.
  - **Anchored shapes can't be dragged off-page and lost (F2).** A committed drag-move now **clamps to
    the page**, keeping a grabbable sliver on-screen (applies to anchored images too).
  - **Clipped shape text shows an overflow indicator (F3).** When a text box's text is taller than its
    box (hard-clipped, no shrink-to-fit), the canvas draws a small "more below" marker; the check keys on
    the last **painted** line, so a box whose glyphs fit shows nothing (no false indicator; not printed to PDF).
  - **Cell-nested shape text explains why it's read-only (F4).** The right-click menu now shows a
    **disabled** "Text editing unavailable inside a table cell" entry instead of silently omitting it.
  - **Stale "read-only text box body" comments corrected (F6)** — top-level text boxes are editable
    (#235); only cell-nested ones are read-only.

## [0.10.2] — 2026-07-19

### Added
- **`handle.setCustomBlockData(id, data)` — update a custom block's data + re-render.** An undoable
  op that replaces a registered custom block's JSON `data` and bumps only that block's revision (no
  full-document rebuild). It's the ergonomic primitive for **asynchronous data** — `measure`/`paint`
  are synchronous (layout/paint run once per frame), so you fetch in your own async code and feed the
  result into the block: insert it in a loading state, then `setCustomBlockData(id, { state: "ready",
  … })` when the data arrives. Previously this required `setDocument`, which resets the whole document
  (drops undo/scroll). Backed by a new `setCustomBlockData` op/command (mirrors `setEquation`, with an
  inverse for undo). `examples/custom-block/` gains an “Insert async chart (loading → data)” button
  demonstrating the flow.

## [0.10.1] — 2026-07-19

### Fixed
- **PDF export no longer crashes on the browser main thread / StackBlitz.** Exporting a document to
  PDF failed with `TypeError: Cannot set property document of #<Window> which has only a getter`
  whenever the measure host ran on a thread with a real `document`: the inline main-thread path taken
  for PDF export of a **registered custom block** (see 0.10.0), and the StackBlitz WebContainer
  worker (whose export-worker global is `Window`-like). `installMeasureHost` assigned its DOM-free
  stub to `globalThis.document` unconditionally, but `window.document` is a read-only accessor with no
  setter. It now tolerates a read-only `document` (keeping the real one) while still routing pretext's
  width measurement through the fontkit `OffscreenCanvas` shim, so exported metrics are unchanged.
  Regression test simulates the getter-only `document`.

## [0.10.0] — 2026-07-19

### Added
- **Custom blocks render in PDF — a Canvas2D→pdfkit vector shim.** A registered custom block's
  `paint(ctx, box, data)` now renders into PDF (previously it reserved space + warned). The SAME
  `paint` is replayed through a pure-JS shim (`export/pdf/canvasToPdf.ts`) that implements the common
  Canvas2D surface — paths, `fillRect`/`strokeRect`, `arc`/`roundRect`/beziers, `fill`/`stroke`/
  `clip`, `fillText`/`measureText`, gradients, transforms, `globalAlpha` — and forwards each call to
  pdfkit as **crisp vector** ops. Being pure JS (no native canvas, no WASM) it runs **headlessly**:
  the Node backend and the bare-V8 ClearScript host render custom blocks with no extra wiring. In the
  browser editor, whose PDF export runs in a worker with no registry, a document containing a
  registered custom block is exported **inline on the main thread** so the block can paint. A block
  whose `paint` needs ops the shim can't translate (shadows, filters, pattern fills) can set
  `pdf: "raster"` — a reserved seam for a future headless-canvas (CanvasKit) rasterizer; until it
  ships, a `"raster"` block reserves its space and warns. Embedder `paint()` is sandboxed (clipped to
  the box, save/restore-balanced, errors caught) so a plugin bug can't corrupt the page. Real-pdfkit
  integration tests + shim unit tests.
- **Public decoration/overlay API at document coordinates (#175).** New `EditorHandle`
  methods — `setDecorations(specs)`, `clearDecorations()`, `invalidateDecorations()` — let an
  embedder draw custom paint-only overlays anchored to document positions: `highlight` (fill under
  text), `underline`, `box`, and `badge` (a marker at a `DocPosition`). Specs are described in
  document space (a `DocSelection` range or a `DocPosition`); the editor resolves them against the
  live layout via `geometry.selectionRects`/`caretRect` and re-resolves after every edit, so they
  stay anchored and follow reflow — and, like the track-changes overlays, it never measures text or
  re-breaks lines (paint-never-measures preserved). The resolver lives in the DOM-free
  `decorations.ts` with injectable geometry (unit-tested); the renderer gains one `setDecorations`
  scheduler method + two paint passes (under-text fills, over-text lines/boxes/badges) mirroring the
  review overlay feed. Decorations can be **interactive**: a spec with an `onClick` intercepts the
  click (instead of placing a caret) and shows a pointer cursor on hover, like a comment pin — the
  renderer hit-tests them via `decorationAt` and the input layer dispatches to the source spec. New
  `examples/decorations/` demonstrates it.
- **Public block-type registry — `registerBlockType` (#176).** Add a NEW document block type via a
  single `{ measure, paint, toOOXML? }` registration instead of hand-editing the ~8 dispatch sites
  that enumerate the built-in block union. A custom block is **canvas-drawn** and **atomic**: it
  measures to one box and paginates like an image/equation, lays out anywhere blocks go (body, table
  cells, header/footer bands), and its `data` is plain JSON so snapshot serialize/paste is free
  (deep-cloned on paste). It's a **first-class editor object** — click to select (a plain,
  non-resizable frame), Delete or right-click ▸ Delete to remove, with full undo/redo (wired through
  `hitTestCustom`/`objectRect` and a generalized `removeBlockObject`). A block in the model is
  `{ kind: "custom", customType, data, id, revision }` (new `CustomBlock`); the registered
  `paint(ctx, box, data)` gets a canvas context translated + clipped to the block's box. Wired
  through the engine (body + table-cell + band measure/placement, atomic gap logic), the layout tree
  (`PlacedBlock.custom`), the canvas painter, and both exporters — with the embedder `measure()`,
  `paint()`, and `toOOXML()` calls each guarded so a plugin bug can't crash layout/paint/export.
  A custom block has no native OOXML, so `.docx` export is lossy unless the type supplies
  `toOOXML(data)` — otherwise it emits a placeholder paragraph with a `custom-block-dropped` warning
  (PDF reserves the height and warns `custom-block-not-rendered`). An unregistered `customType`
  paints a visible dashed placeholder. New `examples/custom-block/` (a bar-chart block). By design a
  custom block's content is drawn (no internal caret) and its size is `measure()`-driven (no
  interactive resize); it never originates from an imported `.docx`.
- **Public command + keymap registry — the `commands` option (#174).** An embedder can now
  register named commands and bind keyboard shortcuts to them without forking the core — the
  additive counterpart to `customizeRibbon`. Each `EditorCommand` is `{ id, label?, keybinding?,
  run(ctx) }`; the handler `ctx` is the *same* `CommandContext` (== `RibbonActionContext`) a custom
  ribbon button gets, so a macro is interchangeable between a keystroke, a button, and the new
  `handle.runCommand(id)`. Keybindings use `Mod+Shift+K` syntax (`Mod` = Ctrl on Windows/Linux, ⌘ on
  macOS, so one binding is cross-platform); the built-in editing chords (Ctrl+B/I/U/Z/Y, Ctrl+Enter)
  always take precedence, and duplicate ids / conflicting chords are dropped with a `console.warn`
  (first registration wins). Pure chord parsing/matching/conflict logic lives in the DOM-free
  `commands.ts` (unit-tested like `ribbon.ts`); wiring is one `keydown` listener on the editor
  container, tied to teardown. New `examples/command-registry/` demonstrates it end-to-end.
- **Linked ("Link to File") images — `a:blip r:link` (#172).** Images whose bytes live
  OUTSIDE the document (a `TargetMode="External"` relationship targeting a URL) were dropped on
  import: the DrawingML parser only read `r:embed`, so a document whose images are all external
  (e.g. S3 URLs) loaded with no images at all. `parseDrawing` now falls back to `r:link` and stamps
  the URL onto a new `ImageBlock.externalSrc`; the editor displays it (the canvas loads the URL
  directly), export re-emits `a:blip r:link` + an External relationship instead of packing bytes,
  and `externalSrc` survives serialize (which blanks the runtime `src`) so it rehydrates on reload.
  Authorable via the builder (`.image(url, { linked: true })`) and C# (`ImageOptions.Linked`), with
  round-trip/serialize tests, showcase coverage, and `OOXML_COVERAGE.md` updated.
- **Host-owned resolver to embed linked images in headless PDF (C# ClearScript).** The bare-V8 host
  has no `fetch`, so linked images render as placeholder boxes in headless PDF. `WordDocument`
  gains `LinkedImageUrls()` and `ExportPdf(LinkedImageResolver)` / async / `Stream` overloads: the
  host supplies the bytes for each external URL with its own `HttpClient` (proxy / headers / TLS /
  timeout) and its own concurrency cap — the engine never fetches. DOCX export is unaffected (it
  re-emits `r:link`). A `linkedimg` benchmark verifies the resolver-fed PDF is byte-identical to the
  same image embedded directly.
- **Export warning when a linked image can't be embedded due to CORS.** The browser lets the editor
  *display* a cross-origin image (drawing needs no CORS) but blocks *reading* its bytes for export
  unless the host sends `Access-Control-Allow-Origin`. Client-side PDF/DOCX export now reports an
  `image-external-unfetchable` warning (in `ExportResult.warnings`, so embedders and the `onSave`
  hook see it) listing how many linked images couldn't be fetched, and the editor raises a visible
  toast — so an image that shows on screen but exports as a gray box is no longer a silent surprise.
  The fix is on the image host (add the origin to its CORS allowlist), not the library.
- **Round-trip fidelity for run proofing language `w:lang` (issue #168).** `w:lang`
  (`@w:val`/`@w:eastAsia`/`@w:bidi`) — which Word emits on nearly every run and in
  `docDefaults`/styles, making it the highest-frequency previously-dropped property — now
  round-trips as `CharStyle.lang` (a `RunLang` value object). Decoded on runs, character
  styles, and `w:rPrDefault`, cascaded through the style resolver (docDefaults bake onto each
  run), and re-emitted via the shared run serializer; runs with different language tags no
  longer merge. Round-trip-only — no layout/paint effect (in Word it drives spell-check,
  hyphenation, and CJK font resolution). Exposed on the `DocumentBuilder` (`.lang({ val,
  eastAsia, bidi })`) with a C# binding mirror, sampleDoc, showcase, and round-trip/decode/
  cascade tests. `OOXML_COVERAGE.md` updated.
- **Round-trip fidelity for the remaining East-Asian `w:pPr` toggles (issue #167).** `w:wordWrap`,
  `w:topLinePunct`, `w:autoSpaceDE`, and `w:autoSpaceDN` — the East-Asian paragraph toggles that sit
  beside `w:kinsoku`/`w:overflowPunct` in the schema and that #161 left out — were unmodeled (dropped
  on import, never re-emitted). They now round-trip as optional `ParaStyle` booleans via the same
  on/off seam (explicit `w:val="0"` preserved so an OFF can override an inherited `true`), with
  `DocumentBuilder` methods (`.wordWrap()`/`.topLinePunct()`/`.autoSpaceDE()`/`.autoSpaceDN()`), C#
  binding mirrors, showcase, and round-trip/decode tests. Round-trip-only — no layout behavior. Also
  adds `OOXML_COVERAGE.md`, a living tree of which WordprocessingML elements/attributes the
  import/export pipeline covers.
- **Round-trip fidelity for four low-frequency CJK / hyphenation toggles (issue #161).** `w:snapToGrid`
  (run + paragraph), `w:suppressAutoHyphens`, `w:kinsoku`, and `w:overflowPunct` (paragraph) were
  previously unmodeled — silently dropped on import and never re-emitted. They now round-trip as
  optional booleans on `ParaStyle` (and `CharStyle.snapToGrid` for runs), decoded via the shared
  on/off path (an explicit `w:val="0"` survives as `false` so it can override an inherited `true`) and
  re-emitted whenever defined. This is pure byte-fidelity preservation with no layout behavior —
  matching the issue-#62 minor-props pattern (`w:mirrorIndents`, `w:adjustRightInd`,
  `w:suppressLineNumbers`); the engine's existing kinsoku line-breaking is unchanged and unrelated to
  the editor's canvas "snap to grid" view aid. Exposed on the `DocumentBuilder`
  (`.snapToGrid()`/`.suppressAutoHyphens()`/`.kinsoku()`/`.overflowPunct()` on a paragraph, and
  `.effects({ snapToGrid })` on a run) with C# binding mirrors and showcase coverage.
- **"Organize Pages" — visual page reordering.** A new Layout → Pages button opens a slide-sorter
  overlay of live page thumbnails: drag a page to reorder, delete a page, double-click to jump to it,
  or focus a page and press `Ctrl`+Arrow to move it by keyboard (units are focusable, expose an
  `aria-label`, and get a focus ring; the delete button is reachable on focus). Enabled by default;
  hide it with the new `organizePages: false` WordCanvas option. Because pages are computed by layout
  (not stored like a PDF's), the movable unit is a page-break/section-delimited group, so reordering
  only re-sequences whole blocks — it never splits a paragraph or corrupts a section. Groups that
  render on the same page-run (e.g. a section whose tables spill onto the next group because a
  section break is swallowed by a hidden separator paragraph) merge into one unit and move together;
  a trailing section-break paragraph is left in place so other sections don't reflow; and a
  layout-verified pass pins a break only where a group actually merged, so no stray blank pages
  appear. Verified on a 43-page multi-section report: reordering keeps the page count stable, moves
  grouped content together, and doesn't split the Table of Contents.

### Changed
- **One dialog shell for the editor's floating dialogs (no visual change).** The Font, Paragraph,
  Borders & Shading, Page Layout, Field Constructor, Content-Control Inspector, Style Manager, and
  TOC Properties dialogs each hand-rolled the same backdrop + modal + header(title, ×) + body + foot
  DOM, the Escape/×-to-close wiring, the teardown `AbortController`, and the floating-panel setup.
  That scaffold now lives in one `createDialogShell` (`ui/dialogShell.ts`); each dialog keeps its own
  CSS (widths and backdrop shades intentionally differ per dialog) and its full public API, so the
  rendered DOM — class names, header order, badges, the Page Layout unit dropdown — is unchanged.
  Verified live: all eight dialogs mount, drag by the header, and close via Escape and ×.
- **Single-sourced OOXML mappings (no behavior change).** The border-edge → WordprocessingML
  encoding — previously copy-pasted five times across the docx exporter (cell/table borders,
  paragraph borders twice, run border, conditional table-style borders) — is one shared
  `borderEdgeXml` in the exporter's mappings module (the file that exists to prevent exactly this
  drift, which had already happened once). Word's 16 highlight colors were hand-maintained as two
  separate literal maps that had to stay mutual inverses (importer name→hex, exporter hex→name);
  the canonical map now lives in shared (`HIGHLIGHT_HEX`) with the inverse derived. The `w:shd`
  fill element and the `w:pBdr` emitter are shared instead of open-coded per site, and the
  paragraph-property import mapping is one `applyParaProps` core backing both the full-style and
  style-patch mappers (mirroring `applyRunProps`), so a new `w:pPr` field can no longer land in one
  and drift from the other.
- **DocumentBuilder: uniform warn-and-continue for invalid input.** `.effects({ widthScalePct })` /
  `.effects({ fitTextPx })` out of range and `.image()` without positive dimensions no longer THROW
  mid-chain — they record a warning (`effects-width-scale-invalid`, `effects-fit-text-invalid`,
  `image-size-invalid`) in `builder.warnings` and skip the invalid value/block, matching what
  `.withStyle()`/`.list()`/`.spacing()` always did. One contract for the whole fluent surface: a bad
  value can't abort a long chain, and every problem lands in the same diagnostics channel.
- **DocumentBuilder output is run-canonical.** Consecutive same-style `.text()` calls now coalesce
  into one run at author time. The merge requires the two styles to be STRUCTURALLY IDENTICAL —
  stricter than the editor's own merge criterion, which skips fields like `charStyleId`/`rtl` — so
  field/SDT/footnote/character-style/equation boundaries can never collapse. Builder output no
  longer violates the model's "adjacent equal-styled runs are merged" invariant until first edited.

### Fixed
- **DocumentBuilder diagnostics and provenance.** `.defaultStyle()` with an unknown id emits its own
  `default-style-missing:<id>` code — it previously shared `style-missing:<id>` with
  `.withStyle()`, and the dedup-by-code warning channel silently swallowed whichever fired second.
  `.withStyle()` now records explicit-key provenance on the runs it patches (like direct
  formatting), so a styled value that equals the resolved default survives table-style band baking.
  `.pageField()`/`.numPagesField()` accept a `style` option like every other field emitter (bold
  footer page numbers no longer need the raw `.field()` escape hatch). The default builder id seed
  is 10 random base36 chars (was 4 — ~1.7M values hit birthday-collision odds at a few thousand
  documents, which matters now that `mergeDocuments` folds builder outputs together).
- **Collab: suggestions/comments authored while briefly disconnected are no longer dropped.**
  Outbound review ops now queue while the socket is closed and drain on reconnect — the same
  guarantee core edits always had (receivers causal-hold on `dependsOnSeq`, so late delivery is
  safe).

### Performance
- **Session memory & bundle size.** The content-addressed media store no longer grows without bound:
  each editor mount registers a retention provider, and replacing the open document (docx open /
  `setDocument`) evicts bytes and revokes `blob:` URLs nothing references anymore — the undo-safe
  moment, since a replacement rebuilds the editor and its history. (With several concurrent mounts
  the store conservatively keeps everything, and destroying a mount doesn't evict — a remount may
  still rehydrate the same document.) The equation editor and symbol picker — click-driven dialogs
  that pulled the whole LaTeX toolchain (parser, serializer, symbol tables) into the initial editor
  chunk — now load lazily on first use, like the WebMCP polyfill and agent chat (~28 kB moved out of
  the critical path). Undo coalescing no longer re-copies the accumulated inverse-op array on every
  keystroke (O(n²) array churn across a typing burst): an open typing run appends amortized O(1) and
  folds back once when the run closes. Child-document editors (style previews) reuse the shared
  measuring engine instead of allocating a throwaway layout engine per mount.
- **Keystroke / repaint hot path — structural page diffing + font-string memoization.** `setTree`'s
  per-page change detection no longer `JSON.stringify`s every mounted page on every relayout (typing
  re-serialized 2–4 full pages per keystroke, and per frame during IME composition / column drags);
  it now compares pages structurally with identity short-circuits, so unchanged pages compare in
  O(blocks) via the engine's cache-shared line/table/band objects without descending into fragments —
  same over-inclusive "any difference repaints" safety. `charStyleToFont` — called per fragment on
  every layout, paint, and hit-test pass — is now memoized per (font registry, CharStyle object), and
  the canvas painter memoizes each run's `RunPaint` decision per style and skips redundant `ctx.font`
  assignments across same-styled fragments.
- **Pointer hot path — page-local hit-testing + one probe pass per frame.** Geometry queries
  (`hitTest`, `linkAt`, `pointOnText`, `inlineEquationAt`) scanned every line in the document per
  call; the line index is page-ordered, so they now binary-search the target page's contiguous span
  and touch only its lines — a click/hover on page 90 of a long report no longer walks pages 0–89
  (and the table-cell pin no longer walks the whole document even in table-free docs). Both hover
  `mousemove` handlers (resize/link/object affordances; content-control adornments + inspector) are
  coalesced to at most one probe pass per animation frame on the latest pointer position, so
  high-polling mice no longer run 6–8 geometry probes several times per frame. `locateParagraph` —
  probed per hover pass and per command dispatch — is now an O(1) lookup against a per-document
  location index (same WeakMap-on-identity contract as the paragraph index) instead of a full
  body + bands + notes walk.
- **DOCX import/export throughput on media- and text-heavy documents.** Importing a docx re-parsed
  the whole zip container once per distinct image (fflate's filtered `unzipSync` re-scans the central
  directory every call — O(images × entries)); media parts now inflate in ONE batched pass on the
  first media access, with the old per-part extraction kept as a fallback for containers with a
  corrupt media entry (a docx whose images are never resolved still pays nothing). Export no longer
  re-deflates already-compressed JPEG/PNG media bytes — `word/media/*` entries are stored at level 0
  (Word stores media essentially uncompressed too), while the XML parts keep default compression.
  `decodeRunProps`/`decodeParaProps` — the hottest import path, ~26 linear child scans per run bag —
  now index each property bag's children once and probe O(1).

### Added
- **C# `WordCanvasEnginePool` — safe engine reuse for multi-threaded hosts (ClearScript bindings).** A thread-safe,
  concurrency-bounded pool of `WordCanvasEngine` instances for ASP.NET Core / worker hosts, where the single-isolate
  engine must never be shared across threads. Register it as a singleton; `UseAsync`/`Use` lease one engine to one
  caller at a time (offloading the synchronous V8 pump to a thread-pool thread) and reuse engines across requests, so
  the bundle-load + font-install cost is paid once. `maxConcurrency` caps parallel work — bounding V8 heap and thread
  pressure at once — and the per-engine `WordCanvasEngineOptions` is fully configurable (bundle/fonts path, heap
  limit). Faulted engines are disposed rather than re-pooled; `PrewarmAsync` optionally pre-builds engines (bounded so
  it never exceeds `maxConcurrency` live engines). New README section documents the pattern.

## [0.9.0] - 2026-07-02

### Added
- **Merge / append documents — across TS/npm and C#.** A pure model
  `mergeDocuments(dest, source, opts)` / `mergeAll(docs, opts)` (shared) folds one document after another,
  reconciling every id space (blocks/cells, named + table styles, list definitions, content controls, fields,
  footnotes/endnotes, bookmarks) so the parts can't collide or alias; media dedupes by content hash. Style
  reconciliation has two modes (`useDestination` / `keepSource`); a section seam (`nextPage`/`evenPage`/`oddPage`
  keeps each part's own geometry + bands, `continuous`/`none` flow inline). Exposed on `@forevka/wordcanvas/query`
  (`mergeDocuments`/`mergeAll` + `DocumentEditor.append`, one undoable step via a new coarse `setDocument` op) and
  in C# (`WordDocument.Append(other, MergeOptions)`, `WordCanvasEngine.Merge(params…)`, unioning the embedded-image
  maps). Also `DocumentEditor.setSectionFooter`/`setSectionHeader`/`setSectionBand` (and C#
  `WordDocumentEditor.SetSectionFooter`/`SetSectionHeader` via a `StoryBuilder` callback) for a post-merge
  per-section footer pass. **Templating:** `DocumentEditor.replaceSdtContent(sdtId, source, opts)` /
  C# `WordDocument.ReplaceSdtContent` swaps a block-level content control's entire content with another
  document (reconciling all id spaces + media, preserving the control's ancestry) — find control "X" (e.g.
  C# `GetSdtsByTag`/`GetSdtsByAlias`, now also exposed) and fill it with a rendered section. New
  `examples/merge-docs` (TS/Vite) + `WordCanvas.Example.MergeReport` (C# — render
  parts in a loop, fold with explicit `MergeOptions`, per-section footers) demos + a table+logo footer recipe in
  the showcase; published
  `query.d.ts` (+ parity guard) and `builder.d.ts` (inline fields / bookmarks / footnotes on `ParagraphBuilder`)
  extended. See `MERGE_PLAN.md`.
- **C# `WordDocumentEditor.SetParagraphStyle(blockId, ParaStylePatch)` (ClearScript bindings).** Closes the last
  C#↔TS edit-parity gap — patch a paragraph's style (alignment, indents, spacing, breaks, outline level, direction,
  tab stops) from .NET, reusing the builder's existing `ParaStylePatch` record. Thin wrapper over the JS
  `setParagraphStyle` (no bundle change); the showcase patches the first paragraph.
- **C# query getters — fields / bookmarks / notes / lists / styles / location / text (ClearScript bindings).**
  Mirrors the TS read surface into .NET: `WordDocument.GetFields`/`GetField`/`GetFieldsByName`, `GetBookmarks`/
  `GetBookmark`, `GetFootnotes`/`GetEndnotes`, `GetListItems(listId)` (resolved markers), `GetStyles`/`GetStyleById`,
  `GetBlockPath(id)`, `PositionOfText(needle)`, `RangeText(startBlockId, startOffset, endBlockId, endOffset)`,
  `GetSdtValue(id)`, and `IndexOnPage(blockId)`. Backed by new `queryBridge` mappers (`queryFields`/`queryBookmarks`/
  … → flat DTO records); the C# showcase now prints field/style/bookmark/footnote counts and exercises
  position/range/value/block-path. Also adds a **regex overload** `ReplaceAllText(pattern, replacement, flags)`
  (via a `newRegExp` entry helper) so the .NET editor can reach the JS `RegExp` branch; the bridge parity guard now
  also validates `_engine.Api` calls made from `WordDocumentEditor`.
- **C# `WordDocumentEditor` completion — SDT value/unwrap + edit ergonomics (ClearScript bindings).** Mirrors the
  TS edit facade so the .NET write surface matches: `SetSdtValue` (dropDown/comboBox select), `RemoveSdt(id,
  deleteContents?)` (unwrap), and the ergonomic bulk/structural edits `ReplaceAllText`, `SetStyleByName`,
  `MoveBlock`, `InsertTableRowAt`, `DeleteColumnByHeader`. Thin wrappers over the existing JS `DocumentEditor`
  methods (no bundle change), covered by the bridge parity guard; the C# showcase now selects a dropdown value,
  find/replaces, and moves a block.
- **C#↔JS bridge parity guard + C# SDT nesting query completion (ClearScript bindings).** A new TS test
  (`csharpBridgeParity.test.ts`) scrapes the `InvokeMethod`/`GetProperty` names the C# bindings call
  (`WordDocumentEditor` → a real `DocumentEditor` member; `WordDocumentQuery` → a wired JS bridge fn) and fails
  `npm test` if a JS method is renamed/removed out from under the C# side (which CI otherwise wouldn't catch,
  since it doesn't build .NET). Also completes the C# SDT nesting surface with `WordDocument.GetSdtAncestors(id)`
  / `GetSdtDescendants(id)` (pure LINQ over the flattened `SdtInfo` list, no bridge round-trip).
- **`walkRuns` run-level traversal + nested-cell ancestry (`@cw/shared` + `@forevka/wordcanvas/query`).** A new
  `walkRuns(doc, visit)` primitive visits every run with its paragraph, run index, and full enclosing content-control
  chain (`RunContext`) — the run-level companion to `walk`. `BlockContext` also gains a `cellPath` (full `CellRef[]`
  ancestry outer→inner) that is present only for a block nested in a table-within-a-cell (≥2 cells deep), so
  single-cell blocks keep their existing `{ container, cell }` shape — additive, no breaking change.
- **Edit-facade ergonomics on `DocumentEditor` (`@cw/shared` + `@forevka/wordcanvas/query`).** Higher-level
  one-undo edits: `replaceAllText(pattern, replacement)` (find/replace across every paragraph — string replaces
  all, RegExp per run; matches spanning a style boundary are preserved), `setStyleByName(blockId, styleName)`
  (resolve a human style name → styleId and bake the resolved paragraph + run formatting plus the reference),
  `moveBlock(blockId, toIndex)` (reorder a top-level body block), and table edits `insertTableRowAt(tableId,
  rowIndex, cellTexts?)` / `deleteColumnByHeader(tableId, headerText)`.
- **Range / text addressing helpers (`@cw/shared` + `@forevka/wordcanvas/query`).** `rangeText(doc, selection)`
  returns the text a selection covers (a single-block range slices that block; a multi-block range spans top-level
  body blocks joined by newlines; endpoints auto-ordered), `positionOfText(doc, needle)` returns the first
  `DocPosition` of a substring in reading order (target an edit without hand-computing offsets), and the
  layout-backed `indexOnPage(pages, blockId)` reports a block's page index + order within a `getPages` map.
- **Document query getters: fields, bookmarks, notes, list items, styles, block location (`@cw/shared` + `@forevka/wordcanvas/query`).**
  Rounds out the read surface beyond paragraphs/tables/sections: `getField`/`getFields`/`getFieldsByName`/`getFieldBlocks`
  (custom + built-in fields and their result region), `getBookmark`/`getBookmarks`, `getFootnotes`/`getEndnotes`
  (note stories by ref id), `getListItems(listId)` (paragraphs bound to a list, in body reading order, each with its
  **resolved marker** — mirrors the layout engine's numbering pass, purely), `getStyles`/`getStyleById`, and
  `blockPath(id)` ("where is this block" — its container/cell/note context). Published on the npm `/query` subpath
  with hand-written types (`BookmarkEntry`/`NoteStory`/`ListItem` + `FieldDef`/`NamedStyle`/`BookmarkRange` re-exports),
  guarded by the parity check.
- **SDT value select + unwrap (`@cw/shared` + `@forevka/wordcanvas/query`).** Rounds out the content-control edit
  surface: `getSdtValue(doc, id)` reads a control's value in the shape its `type` implies (`text`, plus `checked`
  for checkboxes and the resolved `selected` value for dropDown/comboBox); `DocumentEditor.setSdtValue(id, value)`
  selects a dropDown/comboBox option (by listItem value then display; comboBox allows free text; dropDown requires
  a listed option); and `DocumentEditor.removeSdt(id, { deleteContents? })` removes a control by **unwrapping** it —
  stripping its id from every member run and body block path so **nested controls survive**, then deleting its
  props (keeping the "every path id has a props entry" invariant), optionally deleting the wrapped content too.
- **C# SDT (content control) query + edit parity (ClearScript bindings).** The templating surface now reaches
  .NET. Query: `WordDocument.GetSdts()` returns the whole control forest flattened — each `SdtInfo` carries its
  type/tag/alias/checked/placeholder, its nesting links (`ParentId`/`ChildIds`/`Path`/`Depth`), and the text it
  encloses — plus `GetSdt(id)`, `GetSdtRoots()`, `GetSdtChildren(id)`. Edit: `WordDocumentEditor.SetSdtText(id, text)`
  (fill a field, nesting-preserving), `SetCheckbox(id, checked)`, and `SetSdtProps(id, SdtPropsPatch)` (tag/alias/
  placeholder/date-format/locks; `type` stays fixed). Backed by a `querySdts` JS bridge fn; the C# showcase now
  lists the document's controls and fills/toggles them.
- **SDT (content control) editing on `DocumentEditor` — the write half of templating (`@cw/shared` + `@forevka/wordcanvas/query`).**
  Fill and update content controls headlessly, over the same op engine (undo/redo for free): `setSdtProps(id, patch)`
  (merge alias/tag/checked/list/locks, preserving `type`), `setCheckbox(id, checked)` (checkbox controls), and
  `setSdtText(id, text)` — the killer "fill this field" primitive: replaces the text of a control occupying a single
  paragraph (inline or block-level), preserving the control's ancestry so **nested controls survive**, and clearing
  any placeholder flag in the same undoable step. Multi-block controls throw (edit those by block id). Published on
  the npm `/query` subpath and guarded by the parity check.
- **SDT (content control) query API — the primary templating surface (`@cw/shared` + `@forevka/wordcanvas/query`).**
  Content controls are how documents get templated, so the query layer now treats them first-class, including
  **nested controls** (an SDT inside another — membership is an ordered `sdtPath` ancestry, so nesting is native).
  Flat lookup: `getSdt(id)`, `getSdts()`, `getSdtsByTag(tag)`, `getSdtsByAlias(alias)`. Nesting tree:
  `getSdtNodes()` (each node carries `parentId`/`childIds`/`path`/`depth`), `getSdtRoots()`, `getSdtChildren(id)`,
  `getSdtAncestors(id)`, `getSdtDescendants(id)`. Content: `getSdtBlocks(id)` (block-level members) and
  `sdtText(id)` (the enclosed text — the "read the value" half of a template round-trip, covering block-level
  and inline membership, nested controls included). Exposed on the npm `/query` subpath with hand-written
  types (`SdtMatch`/`SdtNode`, guarded by the compile-time parity check).
- **C# in-place edit surface `WordDocumentEditor` (ClearScript bindings).** `WordDocument.Edit()` opens a
  stateful editor over a JS `DocumentEditor` in V8 (the write half of WordprocessingDocument-style access):
  `SetParagraphText`, `InsertText`/`DeleteText`/`ReplaceText`, `RemoveBlock`, `InsertParagraphAfter`/
  `InsertParagraphBefore`, and `Undo`/`Redo`/`CanUndo`/`CanRedo`. `ToDocument()` returns a handle over the
  edited model (preserving embedded image bytes) to query or export. The C# showcase now edits, undoes,
  redoes, and round-trips a change through docx.
- **C# read-only query surface on `WordDocument` (ClearScript bindings).** An imported or built document
  can now be inspected from .NET — the read half of WordprocessingDocument-style access: `GetParagraphs()`
  (every paragraph with its container/table-cell/note location, style name, outline level), `FindText(needle)`,
  `GetSections()` (per-section page geometry + block range), and `GetPages()` (runs a layout pass in V8 and
  reports the block ids on each page — "what's on page N"). Backed by a JS query bridge on the ClearScript
  entry; results marshal into `ParagraphInfo`/`SectionInfo`/`PageInfo` records. The C# showcase now imports
  its own exported docx and prints a query summary.
- **Page query + public `@forevka/wordcanvas/query` subpath.** A new package export exposes the document
  query + edit API to embedders: the traversal/find helpers, `DocumentEditor`, section enumeration, and a
  new layout-backed **`getPages`** / `pageOfBlock` — the answer to "what's on page N" (pages don't exist in
  the model; `getPages` runs a layout pass and returns a serializable per-page map of placed block ids +
  geometry, honoring `pageNumberStart`). Hand-written self-contained types ship in `types/query.d.ts`.
- **Document edit facade `DocumentEditor` (`@cw/shared`).** A headless, ergonomic editing layer over the
  `applyOp` operation engine — the rough analog of mutating a .NET `WordprocessingDocument` and saving.
  Holds a mutable `doc` (every edit swaps in a new immutable value via structural sharing), translates
  high-level calls into the existing typed ops, and keeps an undo/redo stack for free from the engine's
  inverses. Methods: `setParagraphText`, `insertText`/`deleteText`/`replaceText` (UTF-16 offsets),
  `setParagraphStyle`, `insertParagraph` (before/after a top-level block; clones the reference style
  minus structural markers and mints an id), `removeBlock`, plus `undo`/`redo`/`canUndo`/`canRedo` and
  `find`/`getParagraph` conveniences. Not the interactive editor's Command/caret machinery — plain data,
  usable from Node, the browser, and the C# bindings.
- **Document query API (`@cw/shared`).** A read-only traversal layer over the document model, the
  rough analog of .NET's `WordprocessingDocument` descendant queries: `walk` (visit every block,
  descending into table cells, header/footer bands, and note bodies), `getParagraphs`/`getTables`/
  `getImages`, `findParagraphs` (substring or RegExp, reporting each match's container/cell/note
  context), `getBlockById` with typed `getParagraphById`/`getTableById`/`getImageById` narrowers,
  `textOf` (block plain text; tables join cells with tabs, rows with newlines), and `getSections`
  (per-section page geometry with the top-level block range each covers). Pure and DOM-free; page-level
  queries are not here (pages exist only after layout).

### Changed
- **`effectiveSection`/`resolveSections` moved into the shared model core** (`@cw/shared`) from the
  layout engine, so the editor, the exporter, and the new query API resolve sections identically. The
  layout engine re-exports them, so existing importers are unaffected; `resolveSections` now also
  reports each section's `index` and `startBlock`.

## [0.8.1] — 2026-07-01

### Fixed
- **Inline bookmarks no longer drift or grow across a `.docx` open → save → open cycle.** A bookmark
  whose boundary fell in the middle of a run used to snap to the run's *end* on export (the writer
  only emitted bookmark markers between runs). Once import coalesced the bookmarked run with an
  adjacent same-style run, the bookmark expanded to swallow it — its span grew on every save until it
  hit the run boundary. The writer now splits a run at an interior bookmark offset so the marker lands
  on the exact character. Separately, the importer counted a footnote/endnote reference as zero-width
  when resolving bookmark offsets, but the model paints the reference's number (1+ chars), so a
  bookmark positioned after a note reference drifted one character early; the importer now shifts
  bookmark offsets past note-reference and inline-equation expansions. The default showcase document
  now survives repeated export→open→export as a stable fixed point.

## [0.8.0] — 2026-07-01

### Performance
- **Caret navigation on large documents is dramatically faster.** The document data-access
  helpers — `paragraphsOf`/`blockById`/`blockIndexOf`, body-vs-band membership, and the selection
  controller's caret-navigation paragraph list — used to re-walk the entire block tree (body +
  table cells + the six header/footer bands + footnotes/endnotes) and allocate a fresh array on
  *every* call, several times per keystroke. They are now memoized per immutable document identity
  via `WeakMap<Document, …>` caches (an id→paragraph index, an O(1) band-id set, and a cached
  navigable-paragraph list); because every edit returns a new `Document`, the cache auto-invalidates
  with no bookkeeping. On a ~3,300-paragraph appraisal report this cut the per-arrow-key data-access
  work from ~8 ms to ~0.03 ms (≈240×); editing and rendering share the same index. Behaviour is
  unchanged.

### Changed
- **Removed duplicated ribbon controls.** The Home ▸ Font hyperlink button was dropped (Insert ▸
  Links is the single, Word-canonical entry point for hyperlinks), and the two adjacent Home ▸
  Paragraph "shading" / "borders" buttons — which opened the identical Paragraph dialog covering
  both — were collapsed into one "Borders & shading" button.

### Fixed
- **Hebrew text no longer renders as tofu ("x") in PDF export.** Only CJK and Arabic had bundled
  fallback faces, so Hebrew runs fell through to a Latin metric-clone that lacks Hebrew glyphs and
  exported as `.notdef` boxes. A bundled **Noto Sans Hebrew** fallback (single Regular face, OFL 1.1)
  now joins the CJK/Arabic fallbacks: Hebrew runs are script-split onto it automatically so they
  measure, render, and subset-embed with a real face out of the box. On by default; opt out with
  `cjk: { hebrewFallbackFont: "" }`, or override with a registered custom family.
- **A cropped image that fails to decode no longer blanks the rest of the PDF page.** The PDF
  renderer clips to the crop window before drawing the image; if the image bytes were undecodable
  (e.g. an SVG, which pdfkit can't rasterize) the draw threw *after* the clip was applied but
  *before* it was restored, so the clip leaked and every following element on the page — body text,
  header, and footer — was clipped away and rendered invisible (white-on-white). The clip is now
  always restored (even on a decode error), so a bad image degrades to a placeholder box without
  affecting the rest of the page.
- **The showcase document's demo images now appear in PDF export.** They were SVG data URIs, which
  pdfkit can't decode, so they exported as gray placeholder boxes (and, for the cropped one,
  triggered the clip leak above). They are now a bundled raster (PNG) tile. General SVG support in
  the exporter is tracked in issue #116.
- **Arrow keys no longer stall next to a page-number field or hidden run.** With the caret just
  before a `PAGE`/`NUMPAGES` field (e.g. "Page 1 of 3") — or before a bookmarked run that follows
  hidden (`w:vanish`) text, as in the sample document — pressing ◀/▶ appeared to do nothing for
  several presses. Such runs occupy multiple model offsets but paint at a single point: a token
  field collapses its whole `{page}` range onto one resolved glyph (via `offsetMap`), and a hidden
  run lays out zero-width. Caret movement stepped one *model* offset per press, so it walked those
  dead offsets one at a time while the visible caret sat still. Horizontal movement now skips over
  offsets that resolve to the same painted caret point, so a single press always moves the caret
  past the field/hidden run (matching Word); ordinary text navigation is unchanged.
- **Line numbering no longer bleeds across a dropped section break on import.** A document with a
  line-numbered section (`w:lnNumType`) preceded by a plain, geometry-preserving Next Page break
  reopened with line numbers printed beside *every* line from page 1 — the whole document looked
  like it had become one numbered block. Line numbering (and page-number restart) are per-section
  OWN properties that never inherit, but the importer flowed the geometry-preserving break instead
  of keeping it, merging the unnumbered lead-in into the following numbered section so its property
  bled backward. Such a break is now preserved whenever the section it closes differs from the
  following section (the next `w:sectPr`, or the body `w:sectPr` for the last one) in line numbering
  or page-number restart; footer-only Next Page breaks with matching properties still flow.
- **Rows/columns added via the context menu now inherit the table's cell formatting.** Insert →
  Row Below / Column Right created cells with no borders, shading, or margin, so they fell back to
  the engine's bare defaults (light grid, no fill, default padding) instead of matching the table.
  Table-level defaults (`w:tblBorders`/`w:shd`/`w:tblCellMar`) are baked onto every cell at
  import/build time, so a new cell now copies the neighbouring cell's borders/shading/margin/vAlign/
  textDirection/noWrap/fitText/hideMark (content, merges, and preferred width are not copied).
- **The caret now follows the text angle inside vertical-text (`w:textDirection` tbRl/btLr) cells.**
  Previously the insertion caret in a rotated cell was drawn as an upright vertical bar — as if
  the text were horizontal. `caretRect` now reports the cell's ±90° rotation and the renderer
  rotates the caret bar about its center, so it sits horizontally across the column to match the
  rotated text. Horizontal cells are unaffected; remote-collaborator carets keep their upright bar
  (their name flag must stay upright).
- **Table column-resize grips now line up correctly on right-to-left (`w:bidiVisual`) tables.**
  Under `w:bidiVisual` the grid mirrors about its width (model column 0 paints at the right),
  but the column-boundary hit-test walked `colWidths` left-to-right from the table's left edge
  as if LTR — so the draggable grips appeared off the visible separators ("out of order") and
  mapped to the wrong model column, and the drag pushed the wrong way. The hit-test now mirrors
  the boundary x about the grid (keeping `boundaryIndex` in model order) and the drag flips its
  delta sign for bidiVisual. `w:tblInd`/alignment were never the cause (the offset is already
  folded into the table's rendered x); rows are unaffected by column mirroring.
- **PDF export: non-Latin symbols (✓ U+2713, ☒ U+2612, ballot boxes, dingbats) now render
  as real glyphs instead of `.notdef`/tofu.** The root cause was that the export resolved one
  bundled face per run with no per-glyph fallback; characters outside that face silently
  produced the missing-glyph box. The fix adds a **per-glyph fallback** in the EXPORT path
  only (on-screen path is unchanged): `glyphFallback.ts` (`segmentByFace`) splits any text
  string into face-homogeneous segments — ASCII stays in the fast path, non-ASCII code
  points that the primary face lacks are routed to **StixTwoMath** (the bundled math/symbol
  font, which covers the full dingbat and miscellaneous-symbols Unicode ranges including
  ✓ ☐ ☑ ☒). The split is applied in BOTH `fontkitContext.ts` (measurement) and
  `paintBlock.ts` `paintLine` (painting) so reserved widths always match painted glyph
  positions. Fallback faces are subset-embedded in the PDF (`renderPdf.ts`). NotoSansSC
  is intentionally excluded from the per-glyph fallback chain: CJK text is pre-routed
  by `scriptSplitRuns` and the `cjk.fallbackFont: ""` opt-out must not be bypassed.
  Latin-only output is byte-identical (the ASCII fast path is unchanged). Closes #104.

### Added
- **Arabic text in PDF export (issue #105).** Arabic text now renders with correct
  contextual joining forms (initial/medial/final/isolated letter shapes) and
  right-to-left visual order in PDF export instead of `.notdef`/tofu. A **Noto Sans
  Arabic** Regular face (~240 KB, SIL OFL 1.1) is bundled alongside the existing
  CJK (Noto Sans SC) fallback; `scriptSplitRuns` in `layout/prepareCache.ts` now
  splits runs at Arabic ↔ non-Arabic script boundaries (Unicode ranges U+0600–06FF,
  0750–077F, 08A0–08FF, FB50–FDFF, FE70–FEFF) and retargets those sub-runs to the
  Arabic face. fontkit's `layout()` applies GSUB contextual substitution (joining)
  when measuring and when pdfkit embeds the glyphs, so the export is both shaped and
  metrically consistent with the on-screen canvas render. The fallback is on by
  default (mirrors the CJK default-on approach); pass `cjk: { arabicFallbackFont: "" }`
  to opt out. The sampleDoc already exercises Arabic RTL paragraphs. Deferred:
  Hebrew and other RTL scripts (Syriac, Thaana) do not yet have a bundled fallback
  face; they will render correctly on systems that have a matching font registered
  with the browser, but will be tofu in PDF export until a corresponding subset is
  added.


- **Vertical cell text (`w:textDirection` `tbRl`/`btLr`) — real 90° rotation.** Cells
  whose text direction is `tbRl` (top→bottom, columns right→left) or `btLr` (bottom→top,
  columns left→right) now render rotated instead of flowing horizontally. The layout
  engine measures a rotated cell in a swapped frame — the laid-out text length drives the
  **row height** and the stack of line heights drives the **column width** — so a vertical
  header column auto-sizes narrow and tall (AutoFit), exactly like Word (`measureTable` /
  `placeTable` in `layout/engine.ts`, new `PlacedTableCell.rotation`). The canvas renderer
  (`paint/renderer.ts`) and PDF exporter (`export/pdf/paintBlock.ts`) wrap the cell's
  content in a matching `translate`+`rotate`, so canvas and PDF agree. Caret placement and
  click hit-testing inverse-rotate through the cell so clicking into a vertical cell lands
  the caret correctly (`layout/geometry.ts`). Round-trip and the existing UI are unchanged
  (the model/import/export already preserved the value). The East-Asian upright variants
  (`tbRlV`/`tbLrV`) degrade to the same 90° clockwise rotation without per-glyph
  uprighting; `lrTb`/`lrTbV` stay horizontal. Known limitations: the caret renders as a
  vertical bar (placement is correct, orientation is not) and per-grapheme selection inside
  a rotated cell is approximated by a containing box. A `tbRl`/`btLr` demo table is in the
  showcase (`model/sampleDoc.ts`).
- **Insert → Symbol (editor UI).** A new **Symbol** button on the Insert ribbon tab
  opens a floating symbol picker: choose a symbol font (Symbol, Wingdings, Wingdings 2,
  Wingdings 3, Webdings) and click a glyph from the Private-Use grid, with a
  "recently used" row persisted in `localStorage`. Picking inserts a run carrying the
  existing `CharStyle.symbol` marker (`{ font, char }`) with its `text` set to the
  decoded glyph and `fontFamily` set to the symbol font, via a new `insertSymbolCmd`
  in `editor/commands.ts` (mirrors the insert-equation/insert-field path, undoable).
  The model field and `w:sym` docx round-trip already shipped — this only adds the
  authoring UI.
- **Font dialog + caps / small-caps / double-strike ribbon toggles (editor UI).**
  The previously-disabled Home-tab "Text effects" launcher now opens a real, draggable
  **Font dialog** (`ui/fontDialog.ts`) that authors the run-level `CharStyle` fields that
  already round-trip but had no UI: all-caps (`w:caps`), small caps (`w:smallCaps`), double
  strikethrough (`w:dstrike`), underline **style** + **color** (`w:u/@w:val` + `@w:color`),
  baseline raise/lower (`w:position`), width scaling (`w:w`), character spacing, the kerning
  threshold (`w:kern`), the emphasis mark (`w:em`), the `outline`/`shadow`/`emboss`/`imprint`
  effects, and the fit-text width (`w:fitText`). Apply routes a single `Partial<CharStyle>`
  patch through `setCharStyle` (one undoable edit over the selection / pending typing-style).
  Caps, small caps, and double strikethrough also get quick toggles beside B/I/U (via
  `toggleCharStyle`), and `currentFormat()` now reflects all of these so the toggles light
  up and the dialog opens seeded from the caret. Editor-only — no model, import/export, or
  C# change.
- **Page Layout dialog — section start & line numbering controls.** The Page Layout
  dialog's Layout pane now exposes the section-start type (`w:sectPr/w:type`: New page /
  Even page / Odd page → `SectionPatch`/`SectionProps.breakType`) and a line-numbering
  group (on/off, count-by, start-at, restart per page/section/continuous, and distance
  from the text edge → `lineNumbering`). Both seed from the caret's section and pack
  into `applyPageSetup`, which writes them onto the terminating section-break paragraph
  or `doc.section` with full undo. The model fields and `.docx` round-trip already
  shipped (#82); this wires the editor UI to them.
- **Insert → Endnote (editor UI).** A new ribbon button under Insert → References
  (next to Insert → Footnote) inserts an endnote at the caret: it places a
  superscript reference run carrying the existing `endnoteRef` field and creates an
  empty note body in `Document.endnotes`, dropping the caret into that body for
  immediate typing — mirroring the footnote command. Later endnote references are
  renumbered in the same transaction so the marker text stays in document order, and
  the whole insertion is a single undo step. Endnote bodies are now editable like
  footnote bodies (the content ops, paragraph split/merge, and the `setEndnote` op
  locate paragraphs inside `Document.endnotes`). The endnote model and `.docx`
  round-trip already shipped; this wires up authoring from the editor only.
- **Table Properties UI — cell/row/table-level formatting (editor).** The existing
  Table Properties dialog (right-click a table cell → *Borders & Shading…*) now exposes
  the table model fields that previously round-tripped but had no editor control: cell
  **vertical alignment** (`w:vAlign` top/center/bottom) and **text direction**
  (`w:textDirection`), **row height** (`w:trHeight` at-least/exact) plus **keep-together**
  (`w:cantSplit`) and **repeat-as-header-row** (`w:tblHeader`) toggles, table **indent**
  (`w:tblInd`), and the table-level **default borders / shading / cell margins**
  (`w:tblBorders` / `w:shd` / `w:tblCellMar`). Quick **context-menu** items cover cell
  alignment and the row toggles. Each edit applies live over the selected cells/rows with
  its own undo step, backed by new selection commands (`setCellVAlignCmd`,
  `setCellTextDirectionCmd`, `setRowHeightAtSelectionCmd`, `setRowPropsCmd`,
  `setTablePropsAtSelectionCmd`) that reuse the `setTableStructure` / `setRowHeight` ops
  and one new table-level `setTableProps` op. Editor-only — the model, import/export, and
  C# bindings already shipped, so `.docx` round-trips are unchanged.
- **Paragraph dialog (editor UI) — borders & shading, line-spacing rule, contextual
  spacing & paragraph flags.** The previously-disabled **Paragraph shading** and
  **Paragraph borders** ribbon buttons (Home ▸ Paragraph) and a new **Line Spacing
  Options…** entry in the line-spacing menu now open a draggable Paragraph dialog
  (`ui/paragraphDialog.ts`) wired to the existing `ParaStyle` fields over the selection
  (one OK = one undo step, via `setParaProps`). It covers paragraph **borders**
  (per-edge top/right/bottom/left/between with a color/width/style spec, reusing the
  table border-picker pattern) + **shading** fill, the line-spacing **rule** (multiple
  / at-least / exactly → `lineRule` + `lineHeightPx`), **contextual spacing**,
  **widow/orphan control**, **vertical text alignment** (`textAlignment`
  top/center/bottom/baseline), **mirror indents**, **suppress line numbers**, and
  **adjust right indent**. Controls are seeded from the caret paragraph via the new
  `editor.currentParaStyle()`. Editor-UI only — the model fields and `.docx`
  round-trip already shipped; no model/import/export or C# change.
- **Interactive image crop (editor UI).** A selected image's context menu gains a
  **Crop** entry that enters crop mode: the full source is shown dimmed behind a
  bright, draggable window with 8 handles (mirroring the image-resize handles). The
  whole session previews purely in the DOM overlay — `Esc`, a click away, or
  selecting another object commits the new insets as a single undoable op (the same
  one-step protocol as drag-to-resize / drag-to-resize-row-height). A **Reset Crop**
  entry (shown only when the image is cropped) clears it. Crop writes the existing
  `ImageBlock.crop` field (OOXML `a:srcRect`, round-trip shipped in #63) via a new
  `setImageCropCmd` reusing the `setImageProps` op — no model/import/export change.
- **Minor run typography & effects (`CharStyle` w:rPr extras).** A grouped set of
  lower-frequency run properties now round-trip and (where visual) paint: double
  strikethrough (`w:dstrike` → `doubleStrikethrough`, two rules), baseline
  raise/lower (`w:position` → `positionPx`, distinct from sub/superscript — it shifts
  without shrinking the font), character width scaling (`w:w` → `widthScalePct`, which
  horizontally stretches/condenses glyphs and is reserved in layout so neighbours don't
  overlap), a kerning threshold (`w:kern` → `kerningMinPx`), emphasis marks (`w:em` →
  `emphasisMark`), the `outline`/`shadow`/`emboss`/`imprint` text effects, a run border
  (`w:bdr` → `runBorder`, reusing the `CellBorder` value type), and a fitText width
  (`w:fitText` → `fitTextPx`). Import parses each, export re-emits them, and `styleEq`
  compares them so styled runs never merge with plain ones. Double strike, position, and
  width scaling paint in both the canvas renderer and PDF export; the remaining effects
  degrade gracefully (preserved, painted as normal text) per the OOXML grouping.
  Authorable from the builder (`paragraph(...).effects({ … })`) and the C# bindings
  (`ParagraphBuilder.Effects(RunEffectsOptions)` + the `EmphasisMark` enum), and
  demonstrated in the default sample document and the C# showcase. Runs without any of
  these fields serialize and paint exactly as before — no drift.
- **Minor paragraph properties (`ParaStyle.widowControl` / `suppressLineNumbers` /
  `textAlignment` / `mirrorIndents` / `adjustRightInd`).** Five lower-frequency `w:pPr`
  children now parse, export, and round-trip through `.docx` where before they were
  silently dropped: `w:widowControl` (widow/orphan control — Word's default ON, honored
  by the pagination engine so an explicit `w:val="0"` lets a lone first/last line break
  across a page boundary), `w:suppressLineNumbers`, `w:textAlignment` (vertical alignment
  of the glyphs within each line box — `top`/`center`/`bottom` hug the respective edge of
  a tall line while `baseline` rides the shared baseline, honored by the layout engine),
  `w:mirrorIndents`, and `w:adjustRightInd`. Authorable via the builder
  (`paragraph(...).widowControl(false).textAlignment("bottom").suppressLineNumbers()
  .mirrorIndents().adjustRightInd()`) and the C# bindings (`ParagraphBuilder.WidowControl`,
  `.SuppressLineNumbers`, `.TextAlignment(LineVAlign)`, `.MirrorIndents`, `.AdjustRightInd`),
  and demonstrated in the default showcase document.
- **Miscellaneous OOXML round-trip — symbols, image crop, in-cell floating images & default
  tab stops (#63).** A grouped backlog of previously-dropped Word features now round-trips:
  - **Symbol characters (`CharStyle.symbol`, OOXML `w:sym`).** Inline symbol-font runs carry
    their font + hex code point (e.g. Wingdings `F0E0`) instead of being dropped or flattened
    to a stray Private-Use character. The run's text is the decoded glyph (painted in the symbol
    font); export re-emits `w:sym`. Authorable via `paragraph(...).symbol(font, charHex)` and the
    C# `ParagraphBuilder.Symbol(font, charHex)`.
  - **Image cropping (`ImageBlock.crop`, OOXML `a:srcRect`).** DrawingML crop insets (1/1000 of a
    percent) are parsed into 0..1 fractions, painted (canvas source-rect crop; PDF clip + scaled
    draw), and re-emitted as `a:srcRect`. Authorable via the `image()` `crop` option and the C#
    `ImageOptions.Crop` / `ImageCrop` record.
  - **Floating images inside table cells.** Anchored (`wp:anchor`/`wrapNone`) images inside a
    `w:tc` are preserved as cell `ImageBlock`s instead of being dropped (cells previously kept
    only paragraphs/tables).
  - **`settings.xml` (`Document.defaultTabStopPx` + `Document.compatSettings`).** `w:defaultTabStop`
    is honored at layout — a `\t` past the last explicit tab stop now advances by the document's
    interval instead of a fixed 0.5in constant — and `w:compat/w:compatSetting` triples round-trip
    verbatim. Authorable via `DocumentBuilder.defaultTabStop(px)` / C# `DefaultTabStop(px)`.
  All four are demonstrated in the default showcase document and the C# showcase, with docx
  round-trip + layout tests.
- **Drag-to-resize table row height.** A horizontal grip on each table row's bottom
  edge can now be dragged to set that row's height, mirroring the existing
  column-width resize interaction. The pointer shows a `row-resize` cursor and an
  accent guide over a grabbable boundary; the drag previews live (each frame
  relayouts the table) and commits one undoable step on drop, writing the dragged
  pixel height into `TableRow.height` as `{ value, rule: "atLeast" }` by default (an
  existing `exact` rule is preserved). Layout still floors an `atLeast` row at its
  content height, so a row never drags below its content. Column grips win at a cell
  corner, so the two interactions never collide. Editor-UX only — it reuses the
  `TableRow.height` model (and thus the `.docx` round-trip) added previously; built
  on a new `setRowHeight` op with an undo inverse.
- **Minor & advanced table properties (issue #61).** Tables and cells now carry a set of
  previously-dropped OOXML properties. Table-level: `TableBlock.indentPx` (`w:tblPr/w:tblInd`)
  indents the whole table from the leading margin, and `TableBlock.bidiVisual`
  (`w:tblPr/w:bidiVisual`) lays the columns out in **right-to-left** visual order (grid column
  0 paints at the right edge) — both honored by the layout engine; `TableBlock.overlap`
  (`w:tblOverlap`) plus `caption`/`description` (`w:tblCaption`/`w:tblDescription` alt text)
  round-trip as metadata. Cell-level: `TableCell.textDirection` (`w:textDirection` — vertical
  text), `noWrap` (`w:noWrap`), `fitText` (`w:tcFitText`), and `hideMark` (`w:hideMark`) all
  round-trip through `.docx` (parsed in `documentParser`, emitted from `documentXml` in
  `CT_TblPrBase`/`CT_TcPr` child order). Authorable via the builder
  (`.table(rows, { indent, bidiVisual, overlap, caption, description })` and cell
  `{ textDirection, noWrap, fitText, hideMark }`) and the mirrored C# bindings
  (`TableOptions` + `CellOptions`/`CellSpec`, new `CellTextDirection`/`TableOverlap` enums),
  and demonstrated in the default showcase document. (Floating positioned tables `w:tblpPr`
  and conditional-band cell margins `w:tblStylePr/w:tcMar` remain out of scope for this pass.)
- **Endnotes (`Document.endnotes` + `CharStyle.endnoteRef`).** Endnotes now round-trip
  alongside footnotes: `endnotes.xml` and `w:endnoteReference` markers import into a
  per-document note store (previously dropped on import), export back out with their own
  content-type override, relationship, and part, and lay out at the **end of the document**
  under a separator rule (Word's "end of document" placement — the counterpart to the
  page-bottom footnote area). Reference markers auto-number in document order, render in the
  canvas and PDF, and notes collect on continuation pages as needed. Authorable via the builder
  (`paragraph(...).endnote("…")` / callback form) and the C# bindings (`ParagraphBuilder.Endnote(…)`),
  and demonstrated in the default showcase document.
- **Section break parity (`evenPage`/`oddPage`) + line numbering (`w:lnNumType`).** Section
  breaks now carry an OOXML `w:sectPr/w:type` of `nextPage` (the default), `evenPage`, or
  `oddPage` (`Paragraph.style.sectionBreak.type`): an even/odd break forces the new section's
  first page onto an even/odd page number, with the layout inserting a blank filler page when
  the running page count has the wrong parity (Word's behavior). Sections can also enable line
  numbering (`SectionProps.lineNumbering` / `SectionPatch.lineNumbering`, OOXML `w:lnNumType` —
  `countBy`/`start`/`restart` `continuous`/`newPage`/`newSection`/`distance`), printing a number
  in the margin beside each body line; previously the break type was silently flattened to
  `nextPage` and `w:lnNumType` was dropped on import. Both parse, round-trip through `.docx`,
  and render in the canvas renderer and PDF export. Authorable via the builder
  (`sectionBreak({ breakType, lineNumbering })`, `pageSetup({ lineNumbering })`) and the C#
  bindings (`SectionBreakOptions.BreakType`/`LineNumbering`, `PageSetup.LineNumbering`), and
  demonstrated in the default showcase document.
- **Paragraph borders & shading (`ParaStyle.borders` + `ParaStyle.shading`).** A whole
  paragraph can now carry a border box (OOXML `w:pBdr` — `top`/`right`/`bottom`/`left`,
  plus a round-tripped inter-paragraph `between` edge) and a background fill (paragraph-level
  `w:shd`), where previously only table **cell** shading/borders were supported. Each border
  edge reuses the table `CellBorder` value type (color + width + `single`/`double`/`dashed`/
  `dotted`). Both round-trip through `.docx` (`w:pPr/w:pBdr` + `w:pPr/w:shd`) and render
  pixel-exact in the canvas renderer and PDF export — the fill paints beneath the text (under
  selection/search highlights, like cell fills) and the box hugs the paragraph between its
  indents; the border line widths are reserved in the surrounding block gaps. It renders in
  every paragraph context (body, floats, table cells, headers/footers, footnotes). Authorable
  via the builder (`paragraph(...).borders({...}).shading("#rrggbb")`) and the C# bindings
  (`ParagraphBuilder.Borders(ParaBorders.All(...))` / `.Shading(...)`), and demonstrated in
  the default showcase document.
- **Paragraph contextual spacing (`ParaStyle.contextualSpacing`).** Paragraphs flagged
  with OOXML `w:contextualSpacing` now drop their before/after spacing against an
  adjacent paragraph of the **same style** — Word's default for list styles, so
  same-style runs (list items, verse stanzas) sit tight while the run's outer edges
  keep their spacing. Previously the flag was ignored, so imported lists over-spaced.
  Parsed in `props.ts`, baked through the style cascade onto the concrete paragraph,
  re-emitted on export both as direct paragraph formatting (`paraCoreXml`) and as a
  paragraph-style delta (`partialPPrXml`); the layout engine suppresses the spacing
  between adjacent same-`namedStyle` paragraphs. Authorable via the builder
  (`ParagraphBuilder.contextualSpacing()`) and the mirrored C# bindings
  (`ParagraphBuilder.ContextualSpacing` / `ParaStylePatch.ContextualSpacing`);
  demonstrated in the default sample document and the C# showcase.
- **Table row properties (`TableRow.props` — `w:trPr`).** Rows now carry their own
  OOXML row properties, previously dropped entirely (`TableRow` was just `{ cells }`):
  `height` (`w:trHeight`) pins a fixed/minimum row height — `rule: "atLeast"` grows the
  row with its content, `rule: "exact"` forces the height (taller content clips);
  `cantSplit` (`w:cantSplit`) keeps a row whole across a page break — the paginator is
  row-atomic (it only ever breaks a table between rows, never inside one), so this
  invariant already holds for every row and the flag round-trips for `.docx` fidelity; and
  `repeatHeader` (`w:tblHeader`) re-draws the leading contiguous header rows at the top
  of every page a table continues onto. All three round-trip through `.docx` (parsed in
  `documentParser`, emitted from `documentXml` as `w:trPr`) and drive the layout engine
  (`measureTable` honors the height; `placeTableChunked` repeats the header band as its
  own contiguous placed block per continuation page). Authorable via the builder
  (`TableBuilder.row(cells, { height, heightRule, cantSplit, header })`) and the mirrored
  C# bindings (`RowOptions` + `RowHeightRule`); demonstrated in the default sample
  document and the C# showcase.
- **Run case transforms (`CharStyle.caps` + `CharStyle.smallCaps`).** All-caps
  (OOXML `w:caps`) and small-capitals (`w:smallCaps`) now parse, model, render and
  round-trip — common on headings and styles. The model text is untouched; the
  layout bakes the transform into throwaway display runs (uppercasing every letter,
  and for small caps splitting the originally-lowercase letters into reduced-size
  sub-runs), so the canvas renderer and the PDF painter draw the transformed glyphs
  with no painter-specific code. The transform is offset-transparent — it preserves
  the UTF-16 length per code point — so the caret, hit-testing and measurement land
  on the uppercased glyphs. Parsed in `props.ts` (a `w:rPr` toggle, including the
  style-cascade XOR), emitted in `styleProps.ts`, transformed in the layout prepare
  cache. Authorable via the builder (`.caps()` / `.smallCaps()`) and the mirrored C#
  bindings (`Caps` / `SmallCaps`); demonstrated in the default sample document and
- **Fixed line spacing (`ParaStyle.lineRule` + `lineHeightPx`).** Line spacing can now
  be a fixed point height, not just a multiplier of the font size. OOXML
  `w:spacing/@w:lineRule="exact"` pins every line box to `lineHeightPx` (taller glyphs
  clip); `"atLeast"` floors the height there but lets a taller line grow. Previously
  both were dropped on import (with a `line-rule-exact` warning) and re-exported as
  `auto`. Now parsed in `import/docx/props.ts` (the `w:line` value read as twips, not
  240ths), honored in the layout engine's line-metrics (so it drives pagination), and
  re-emitted with the correct `w:lineRule` on export — a full round-trip. Authorable via
  the builder (`SpacingOptions.lineRule` / `.lineHeightPx`) and the mirrored C# bindings
  (`LineRule` enum on `SpacingOptions`); demonstrated in the default sample document and
  the C# showcase.
- **Run-level round-trip fidelity — character tracking, theme tint/shade, and CS/EA
  font slots.** Three details Word stores on a run now survive a full `.docx`
  round-trip. (1) **Character tracking** (`w:spacing`): the importer reads run-level
  `w:spacing` into `CharStyle.letterSpacingPx` — export already emitted it, so authored
  tracking was lost inbound until now. (2) **Theme tint/shade** (`w:themeTint` /
  `w:themeShade`): a theme color with a tint/shade now resolves to its actual lighter
  /darker shade instead of flattening to the flat base hue (applied per RGB channel in
  `theme.ts`). (3) **Complex-script & East-Asian font slots** (`w:rFonts/@w:cs` and
  `@w:eastAsia`, plus their themed variants): captured into the new
  `CharStyle.fontFamilyComplexScript` / `fontFamilyEastAsia` (only when they name a face
  distinct from the Latin slot, since Word writes `w:cs = w:ascii` for plain Latin runs),
  emitted back from `documentXml`. Authorable via the builder (`fontComplexScript()` /
  `fontEastAsia()`, plus the existing `letterSpacing()`) and the mirrored C# bindings
  (`ParagraphBuilder.FontComplexScript` / `FontEastAsia`, `CharStyle.FontFamilyComplexScript`
  / `FontFamilyEastAsia`); demonstrated in the default sample document and the C# showcase.
- **Table cell vertical alignment (`TableCell.vAlign`).** Cells can now align their
  content to the `top` (default), `center`, or `bottom` of the cell box via OOXML
  `w:tcPr/w:vAlign` — previously content always hugged the top regardless of the
  source `w:vAlign`. The layout engine offsets the cell's block stack by the slack
  between the content height and the (often taller) painted cell box, so it is most
  visible in a tall `rowSpan` cell or beside a tall sibling row. Round-trips through
  `.docx` (parsed in `documentParser`, emitted from `documentXml` after `w:tcMar` per
  `CT_TcPr`; an explicit `top` normalizes to absent). Authorable via the builder
  (`CellSpec.vAlign` / `CellOptions.vAlign`) and the mirrored C# bindings
  (`CellVAlign` enum); demonstrated in the default sample document and the C# showcase.
- **Underline style & color (`CharStyle.underlineStyle` + `CharStyle.underlineColor`).**
  Underlines now carry their OOXML line style (`w:u/@w:val` — `double`, `thick`, `dotted`,
  `dash`, `dotDash`, `dotDotDash`, `wave`) and an optional color (`w:u/@w:color`, incl.
  theme colors resolved at import). Previously `w:u` round-tripped as a boolean and always
  re-exported as `w:val="single"`, painting only a solid line. Import parses the real
  `w:val` (folding Word's heavy/long variants onto the nearest base style) and resolves a
  themed underline color through `theme1.xml`; export emits the true `w:val` + color; both
  the canvas renderer and PDF painter draw double/dotted/dashed/dot-dash/thick/wave rules
  and honor the underline color (hyperlink affordances still paint a plain rule in the link
  color). Authorable from the builder (`.underline(true, { style, color })`) and the C#
  bindings (`Underline(on, style, color)` / `CharStyle.UnderlineStyle`/`UnderlineColor`),
  demonstrated in the default showcase. Runs without a style/color serialize and paint
  exactly as before — no drift.
- **Table-level default borders / shading / cell-margins round-trip (`TableBlock.defaultBorders`
  / `defaultShading` / `defaultCellMargin`).** A table's `w:tblPr/w:tblBorders` (including the
  interior `insideH`/`insideV` edges), `w:tblPr/w:shd` default fill and `w:tblPr/w:tblCellMar`
  default cell padding were parsed on import and cascaded onto cells, but **never re-emitted at
  the `tblPr` level** — only the resolved per-cell `w:tcBorders`/`w:shd`/`w:tcMar`. A
  Word→edit→Word cycle therefore dropped the table-wide defaults. The model now retains them and
  export hoists them back into `w:tblPr` (respecting `CT_TblPrBase` child ordering:
  `tblBorders → shd → tblLayout → tblCellMar`), so they survive the round-trip while per-cell
  overrides still win. Authorable via the builder (`.table(rows, { borders, shading, cellMargin })`,
  mirrored in the C# `TableOptions` + `TableBorders`), shown in the default showcase document, and
  covered by an import→export→re-import test. Tables without these fields serialize byte-identically.
- **Table width & alignment (`TableBlock.preferredWidth` + `TableBlock.align`).** Fixed
  tables can now be narrower than the page and positioned within it, instead of always
  spanning the full content width (the only previous escape was AutoFit to Contents).
  `preferredWidth` sizes the whole grid — `{type:"pct"}` as a percentage of the content
  width or `{type:"px"}` as an absolute width, clamped to `[ncols × 24px, contentWidth]`
  and applied in fixed layout only; the columns keep their proportions. `align`
  (`left`/`center`/`right`) shifts the table within its band **whenever it is narrower
  than the page**, so it also aligns AutoFit-to-Contents tables. Both round-trip through
  `.docx` (`w:tblPr/w:tblW` as `dxa`/`pct` + `w:tblPr/w:jc`) and render pixel-exact in
  PDF export (shared layout engine). Reachable from three surfaces: the right-click
  **AutoFit & Size** submenu (quick 25/50/75/Full presets + alignment), the standalone
  ribbon's AutoFit dropdown, and the **Table Properties → Table size** section (free-form
  value in % or inches + alignment). New ops `setTablePreferredWidth` / `setTableAlign`;
  commands `setTablePreferredWidthAtSelectionCmd` (also pins the table to fixed layout)
  and `setTableAlignAtSelectionCmd`. Tables without these fields serialize and lay out
  byte-identically — no export drift.
- **CJK (Chinese) text in export.** A subset of **Noto Sans SC** (OFL; ~3,755 common
  GB2312 Level-1 hanzi + ASCII + CJK punctuation, ~1.4 MB) now ships as a built-in
  fallback face (`NotoSansSC`). CJK runs are script-split onto it automatically, so
  Chinese text no longer renders as `.notdef`/tofu (the "x" boxes) in PDF export — it
  works with **zero configuration** across the editor, the browser export worker, and
  the headless backend (`/render.pdf`). The face is a single Regular (every style maps
  to it), registered like the bundled math font; the editor loads it **lazily** and
  re-lays-out when it arrives (new `Editor.refreshFonts()`), so Latin-only documents
  pay no first-paint cost. `CjkConfig.fallbackFont` now defaults to it; set a custom
  font's family to override, or `""` to opt out (keeps the browser's on-screen system
  fallback, CJK then tofu in PDF). DOCX is unchanged — it writes the document's own
  family and Word substitutes its CJK font. Builds on the existing CJK line-breaking
  and `scriptSplitRuns` fallback machinery.
- **Mathematical equations (MathML).** First-class math, MathML-native end to end:
  - **Display & inline equations.** Block equations (`EquationBlock`) sit on their own
    line (left/center/right aligned); inline equations ride inside a text line via a
    `U+FFFC` sentinel run carrying `CharStyle.equation`, so every caret / selection /
    offset invariant is preserved.
  - **STIX Two Math typesetting.** The bundled STIX Two Math font (OFL), driven by the
    font's real OpenType **MATH** table constants (extracted at build time), typesets
    fractions, radicals, sub/superscripts, n-ary operators, matrices, accents, and
    growing delimiters. Identifiers remap to the Mathematical Alphanumeric block so
    italic / bold / blackboard / script glyphs are true glyphs (no faux slant).
  - **Visual editor (MathML or LaTeX).** A floating equation editor with a template /
    symbol palette and a live canvas preview; accepts Presentation MathML or a common
    LaTeX subset, switchable both ways. Insert via the ribbon (Insert → Equation) or
    right-click → **"Edit Equation…"** on any existing equation; Display/Inline toggle
    and alignment controls.
  - **`.docx` round-trip (OMML).** Equations import from and export to OMML — display
    `m:oMathPara` and inline `m:oMath`, including under/over limits, `m:scr` script
    variants (double-struck / fraktur / script / sans-serif / monospace), `mspace`
    widths, and hyperlinked inline equations. PDF export paints equations vectorially
    (with run-style decorations and links).
  - The default showcase document gains a **"Mathematics — MathML equations"** section.

### Fixed
- **Nested bullet glyphs no longer render as tofu in PDF export.** The default
  bullet levels are `•`/`◦`/`▪` (`shared/src/model/lists.ts`), but `◦` (U+25E6
  WHITE BULLET) and `▪` (U+25AA BLACK SMALL SQUARE) are absent from the bundled
  PDF Latin font subset, so the PDF painter drew `.notdef`/tofu for the nested
  levels (the on-screen canvas was fine because the browser's system font has the
  glyphs). The three standard bullets now paint as **vector shapes** (filled disc /
  hollow ring / filled square) in BOTH the canvas renderer and the PDF painter via a
  shared `bulletShapeFor` geometry, so they no longer depend on font glyph coverage
  and look identical on screen and in the export. Numbered and custom-glyph markers
  still paint as text. (#99)
- **Paragraph border (`w:pBdr`) no longer overlaps the text.** A paragraph border box
  was stroked exactly at the text content edges with no border-to-text padding, so a
  wide or `double` rule straddled the glyphs (visible with the showcase's left-only
  double orange border). The decor box is now expanded **outward** by a small
  border-to-text padding (default ~4px) on every side in **both** painters
  (`paint/renderer.ts` canvas + `export/pdf/paintBlock.ts` PDF), derived from a single
  shared `paraDecorBox` helper so canvas and PDF stay pixel-identical. The padding is
  reserved in layout (`paraDecorFor` + the body-flow block-gap reservation) so adjacent
  content can't collide with the box, and the shading fill (`w:shd`) now matches the
  padded box so it reaches the border. Shading-only paragraphs keep their text-edge box
  (no padding) and render byte-identically. No model/import/export change.
- **PAGE / NUMPAGES field inside a table now updates when the table moves pages.**
  Moving a table to a new page (e.g. a `Ctrl+Enter` page break before it) left a
  body PAGE field in one of its cells showing the old page number until an unrelated
  edit — typically a column resize — happened to bust the table's measurement cache.
  The per-page token-resolution pass rewrote the `{page}` fragment's text **in place**
  on `LineBox` objects that the line/table caches alias, baking the resolved number
  into the cache; a later layout that reused the cache verbatim (table revision + width
  unchanged) then re-painted the stale number, since the cached fragment already read
  `"1"` and no longer matched the `{page}` token. Resolution is now **clone-on-write**:
  any line carrying a page field is copied before substitution, so the cached `{page}`
  token stays pristine and the field re-resolves correctly on every pass. The same
  latent staleness affected body paragraphs whose PAGE field reflowed across a page.
- **Nested display equations (table cells / header-footer bands) are now editable.**
  The `setEquation` / `setEquationAlign` ops and the editor lookups (`setEquationAlignCmd`,
  the right-click menu, object-selection delete) only scanned top-level `doc.blocks`, so
  a display `EquationBlock` imported into a table cell or a header/footer band — e.g. from
  a `.docx` `m:oMathPara` in a cell — couldn't be edited / aligned / deleted (the op threw
  "not found"). They now resolve equations through a container-aware locator
  (`locateEquation`/`locateBlock`, the generalization of `locateImage`) that searches the
  body, every band story, and table cells in either; layout already rendered them there.
- **Enter inside a block-level content control.** Pressing Enter in a paragraph or
  table cell wrapped by a block-level SDT (e.g. a "section" control) was swallowed —
  the guard treated every control at the caret as inline. Now only *inline* controls
  block the split; block-level controls hold multiple paragraphs (like Word), and the
  new paragraph inherits the control (`splitParagraph` carries the block `sdtPath` to
  the tail, with the merge inverse restoring it so undo round-trips).
- **Caret / selection on multi-run RTL paragraphs.** Lines store their fragments in
  visual order, so on a bidi-reordered line with more than one run the flattened line
  index took its start/end offset from the visually-, not logically-, first/last
  fragment. The caret jumped to the previous line and whole-paragraph selection broke
  on RTL paragraphs mixing runs (e.g. Arabic text with embedded `PAGE`/`DATE` fields).
  The line index now derives each line's logical span from the min/max offset across
  its fragments. (Single-run and LTR lines are unaffected.)
- **Tab stops in RTL paragraphs.** Tab-stopped lines were always laid out left-to-right
  from the left margin, so in an RTL (`w:bidi`) paragraph the stops measured from the
  wrong edge and the cells ran the wrong way (the tabs-on-an-RTL-line case was left in
  logical order). An RTL tab line is now reflected about the content box: stop positions
  are measured from the **right (start) edge**, tab cells fill **right-to-left**, and
  right/center/decimal alignment plus leaders and tab arrows mirror with them. Each cell
  keeps its own embedding level, so RTL-script cells right-anchor and caret / hit-testing
  take the bidi path. The LTR fast path is byte-identical. (Issue #6.)

## [0.7.5] — 2026-06-25

### Added
- **CJK & bidirectional (RTL) text.** The layout engine now lays out East-Asian and
  right-to-left scripts the way Word does — all measured on canvas:
  - **CJK line-breaking & kinsoku** work out of the box (between Han/Kana characters
    with no spaces, no line-start/-end punctuation), via the pretext analyzer.
    `WordCanvas({ cjk: { locale: "ja" | "ko" | "zh" } })` tunes locale-specific
    breaking; `cjk.fallbackFont` (a registered `fonts` family) routes CJK runs to a
    known font for consistent measurement, PDF/DOCX export, and embedding.
  - **Bidirectional layout (UAX #9).** New `ParaStyle.direction` (`"ltr"`/`"rtl"`,
    OOXML `w:bidi`) and `CharStyle.rtl` (`w:rtl`). RTL paragraphs reorder runs into
    visual order, right-align by default, and mirror left/right indents; caret,
    hit-testing, selection rectangles, and Left/Right arrow keys all follow the
    visual order. List markers hang in the mirrored right-side gutter, justified
    RTL lines fill edge-to-edge, and left/right indents mirror. A **LTR/RTL**
    toggle was added to the ribbon's Paragraph group, and `w:bidi`/`w:rtl`/`w:jc`
    round-trip through `.docx`.
  - The default showcase document gains an **"International text — CJK &
    bidirectional"** section demonstrating all of the above.
  - *Implementation note:* the bidi reorder reuses pretext's Unicode Bidi
    Algorithm via two small, documented patches under `/pretext-patch`
    (applied by `patch-package` on `postinstall`).
- **Inspector: ergonomics.** Keyboard navigation in the trees (↑/↓ move, →/←
  expand/collapse, Enter reveals), a right-click context menu (copy block id / JSON
  / label, reveal), a **Follow caret** toggle that scrolls the tree to the node
  under the caret as you edit, and toolbar buttons to copy the **Document** /
  **LayoutTree** JSON or **load** a Document JSON snapshot.
- **Inspector: History tab (edit log).** A new tab streams the recorded change log
  — each entry's origin (typing/command/paste/undo/redo), op summary, and time —
  click to inspect its ops; Undo / Redo buttons step the document from the panel.
- **Inspector: Probe tab (hit-test readout).** A new tab shows, live under the
  pointer, exactly what the input layer resolves there — the page point, caret
  position (block id + offset), content-control chain, field, and table cell — with
  a Freeze chip to pin a reading. New `Editor.setInspectorProbe(active)` +
  `onInspectorProbe` callback + `InspectorProbe` type.
- **Inspector: Layout tab (geometry tree).** A new tab renders the laid-out geometry
  — pages → placed blocks → lines → fragments, and tables → rows → cells → blocks —
  each node showing its position/size and highlighting its exact painted rect on
  hover (fragment-precise). New `{ kind: "rect" }` inspector target.
- **Inspector: Problems tab (model validator).** A new tab runs a pure model walk
  and lists integrity problems grouped by severity — dangling content-control /
  field / style / list / table-style / bookmark / TOC / footnote references,
  duplicate block ids, and unused content controls / fields — each linking to the
  offending block. The tab shows an error+warning count badge.
- **Inspector: canvas layout overlays.** The develop-mode panel gains a row of
  toggle chips that draw the layout structure directly on the page — block boxes,
  line boxes, inline-fragment boxes, baselines, table cell boxes, the content
  margins, and a per-page info badge — for debugging "why does this render like
  that." Drawn from the live layout tree on every repaint (survives scroll/zoom),
  cleared when the panel closes. New `Editor.setDebugOverlay(kind, on)` + a paint
  channel. The inspector panel was also refactored into a tabbed shell (Model tab
  today; Layout / Problems / History to follow).
- **Wrap a selected image in a content control (picture content control authoring).**
  The *Rich text content control* ribbon button and a new *Wrap in Content Control*
  image right-click entry now act on a selected image, tagging the image block with a
  fresh control id (nesting-aware — it appends to any existing ancestry) and
  registering the control. Previously content controls could only be authored around
  a text selection, so picture content controls could only arrive via import. The
  control's frame + breadcrumb appear immediately, and *Content control properties*
  and *Remove content control* work on the image's control too (the ribbon exposes the
  active control via `Editor.activeContentControlId()`). `removeContentControl` now
  strips block-level membership off image blocks (top-level and in table cells), so
  wrap/unwrap round-trips cleanly. Works for an image anywhere it's selectable —
  body or table cell.
- **Develop mode via the `develop` constructor option (`develop: true`).** Reveals a
  dedicated **Developer** ribbon tab whose *Inspect document tree* button opens a
  floating, draggable, devtools-Elements-style panel over the parsed `Document`
  model. The tree covers body blocks → runs, tables → rows → cells, header/footer
  bands, footnotes, and the side-tables (styles, lists, table styles, content
  controls, fields, bookmarks). **Content-control and field membership is
  reconstructed as tree structure** — body/cell-level SDTs show as `SDT ->
  paragraph -> runs`, and inline fields as `Field -> run` — instead of flat
  paragraphs/runs. Hovering a node paints a highlight box over its region on the
  canvas (paragraphs, runs, images, **table rows and cells**, content controls, and
  fields all resolve to their painted rects); hovering the page reveals the matching node
  in the tree (reverse sync); clicking selects + scrolls to it (cells and images
  included); selecting shows the node's properties + raw JSON. A filter box narrows
  the tree. It's a pure debugging aid,
  gated twice over: the tab only exists when the flag is set, and nothing dev-related
  runs until the panel is opened from it (the canvas↔tree hover signal is dormant
  otherwise). The editor surface gains `setInspectorHighlight(blockId | null)` and
  `setInspectorActive(active)` with an `onInspectorHover` callback, and the paint
  layer a `setInspectorRects` overlay channel. The panel is draggable by its header
  and **resizable** (drag the bottom-right corner). Off by default; leave it off for
  production embeds. The dev harness (`npm run dev` / `dev:online`) and the
  **offline embed example** opt in with `?devMode=true` in the URL; the constructor
  builder example exposes a `develop` toggle.
- **Content-driven autofit tables (`TableBlock.widthMode`).** Tables can now size
  their columns from cell content instead of only the fixed
  `colFractions × content-width` model. Two modes, exposed under the **Table →
  AutoFit** ribbon menu: *AutoFit to Contents* measures each cell's min (widest
  unbreakable token) and max (natural unwrapped) width, solves the grid with the
  CSS automatic-table-layout algorithm, and lets the table **shrink below the page
  width** to fit; *AutoFit to Window* solves the same way then fills the available
  width. Column-spanning cells distribute their demand across the columns they
  cover; per-cell preferred widths (`w:tcW`) clamp a column's content min/max up to
  the preference. Hovering a column border now **highlights the boundary** with a
  vertical accent guide (over a soft grab-zone band) so the resize affordance is
  discoverable; dragging it **cancels autofit** and pins the table back to fixed
  widths (Word's behavior). The default sample document now
  includes an AutoFit-to-Contents table. The mode round-trips through `.docx`
  (`w:tblLayout` + `w:tblW` + `w:tcW`) and renders pixel-exact in PDF export (which
  replays the layout engine). **Export is hint-based** — the writer emits
  `w:tblLayout="autofit"` and relies on Word re-autofitting from the `w:gridCol`
  snapshot rather than writing the solved widths; import is conservative (a table
  adopts autofit only when it explicitly declares it, so existing fixed-proportional
  imports never shift). See *Known limitations* in `README.md`.
- **Custom fonts via the `fonts` constructor option.** Embedders can now supply their
  own fonts, loaded from URLs at runtime, instead of being limited to the bundled
  metric clones: `fonts: { fonts: [{ family, faces: { regular, bold?, italic?,
  boldItalic? }, sizing: { ascent, descent } }], disableBuiltin?: string[] }`. A
  custom family is stored in the model, listed in the toolbar, and rendered as
  itself (never substituted to a clone) across all three contexts that must agree
  for page-accurate layout — the editor canvas, the client-side export worker, and
  the headless Node backend. The required `sizing` (ascent/descent as fractions of
  em — the same role the bundled clones' baked metrics play) is what keeps the
  editor, the browser export, and a server-side export paginating **identically**.
  `disableBuiltin` hides built-in families from the toolbar by their original name
  (e.g. `"Calibri"`) while keeping them loaded and resolvable, so a loaded `.docx`
  that still references them renders. PDF subset-embeds the actual faces used; DOCX
  writes the custom family name. **Backend:** server-side export honors a document's
  saved font config (persisted at `POST /docs`), and `POST /render.pdf` accepts a
  `fonts` part — the server fetches the faces and **caches them on disk** (keyed by
  URL) so they're reused across renders. TTF/OTF only (WOFF/WOFF2 rejected); a missing
  bold/italic/bold-italic face falls back to the regular face in both the editor and
  the exporters. Custom-font state is **per-instance**: each editor mount and each
  export job owns its own registry (threaded onto the export call, not a shared
  module slot), so multiple `WordCanvas` instances with different fonts — and
  concurrent export jobs — never cross-contaminate. The backend font fetcher is
  **bounded** (http/https only, optional host allowlist, timeout, and size cap) to
  prevent SSRF/abuse, and `POST /docs` validates the `fontsConfig` before storing it.
  See `FONTS.md` for the design.
- **New `custom-fonts` example** (`examples/custom-fonts`, served at
  `/examples/custom-fonts`): a no-build offline embed that self-hosts PT Serif (4
  faces) via the `fonts` option, hides the built-in Calibri from the toolbar, and
  exports a PDF with the custom faces embedded.

### Changed
- **Incremental relayout & repaint (large-document responsiveness).** Editing,
  dragging, and resizing on long documents no longer pay the cost of a full
  re-layout and full-canvas repaint per frame. Relayout now reuses cached
  per-page header/footer layout across passes, memoizes top-level table
  measurement by `(revision, width)`, and `afterMutation` skips redundant work on
  transient drag/composition frames; repaint targets only the pages that actually
  changed instead of every live page. Image resize is previewed in a lightweight
  DOM overlay during the drag and committed to the model once on release. Behavior
  is unchanged — the document lays out and paints identically — but interaction
  stays smooth as documents grow. See `perf/baseline.md` for measured results.

### Fixed
- **Images inside table cells can now be resized and aligned.** Selecting an image
  that lives in a table cell — the usual shape of a content-control report template,
  where a `w:sdt` wraps a table and the picture sits in a cell — drew the selection
  frame and resize handles, but dragging a handle or clicking an alignment button did
  nothing. The image-props command (resize, align, wrap) and the live resize-preview
  both looked only at top-level body blocks, so a cell image was silently inert even
  though the underlying op (and every other image command: delete, layer/z-order,
  move) already resolved images in cells. Both paths now use the cell-aware
  `locateImage`, so in-cell images resize and align like any other.
- **Smooth image-resize dragging (no more lag inside large tables).** The resize
  handle ran a full relayout on every `pointermove`. For a top-level image that's a
  few milliseconds and keeps up, but an image in a big table makes each relayout far
  heavier than the gap between move events, so previews queued up and the image
  trailed the cursor by a fraction of a second. Resize previews are now coalesced to
  one per animation frame (the same per-frame throttle pinch-zoom already used), so
  the image stays glued to the handle regardless of table size; the final committed
  size is unaffected. Table **column-boundary drags** were throttled the same way —
  they ran a transient relayout per `mousemove` and lagged identically on big tables.
- **Selecting an image inside a content control now shows that it's in one.** When a
  control's only content was an image, selecting the image (object selection clears
  the text caret, which is what drove the chrome) left no frame, no breadcrumb, and a
  greyed-out Controls ribbon group — the user had no way to tell the picture was
  inside a `w:sdt`. Object selection now derives the control ancestry from the image
  (its block-level `sdtPath`, plus the wrapping table's for a cell image), so the
  control frame + breadcrumb tab render and the *Content control properties* / *Remove*
  buttons light up. Image-only controls that sit in a table cell — which the
  block-level and run-based frame paths both miss — are framed around the image.

## [0.7.4] — 2026-06-23

### Added
- **Nested content controls (`w:sdt` inside `w:sdt`) now round-trip.** Content
  controls can nest — an outer "section" control wrapping inner field controls,
  inline-in-inline, block-in-block, inline-in-block, and a control wrapping a whole
  table (with its own inner controls per cell). Import reconstructs the full
  ancestry, export re-emits the nested `w:sdt` structure faithfully, and editing
  inside an inner control preserves its outer ancestry. Previously nesting
  collapsed to a single level and a multi-block/section control fragmented into
  several controls on export. Complex Word fields (PAGE/DATE/IF…) nest inside
  controls too — a field result inside nested controls keeps both its control
  ancestry and its field membership across the round-trip. The default showcase
  document now demonstrates this: an outer-wraps-inner inline control, plus a
  block-level "section" control around a paragraph and a table whose value cell
  holds its own inner control. No other browser-native Word editor preserves
  nested content controls — generated C#/OOXML report section→field structure
  survives an editor round-trip intact.
- **Hover highlighting for content controls (including nested).** Pointing at a
  control now frames it without moving the caret; nested controls draw as
  concentric frames (outer→inner, depth-graded) with a single breadcrumb tab
  (e.g. "Section › Appraisal Fee"), so the hierarchy is visible at a glance. The
  caret still frames the control it sits in; hover takes precedence while pointing.
  Block-level controls (incl. ones wrapping a whole table) frame their full span.
- **Responsive compact ribbon + scrollable tab strip.** The ribbon now adapts to a
  narrow editor: a `ResizeObserver` on the editor root toggles a dense, single
  horizontally-scrollable group row with hidden group labels below ~720px wide
  (720 enter / 760 exit hysteresis). It keys off the editor's **own** width — so it
  also compacts when embedded in a narrow pane on a wide page, not just on small
  devices. The tab strip (`Home`/`Insert`/…) is now horizontally scrollable on
  overflow (swipe, trackpad, or mouse-wheel-to-horizontal) while the mode-select /
  Review / collapse-chevron cluster stays pinned at the right.
- **Desktop app — `desktop/` Tauri v2 workspace.** WordCanvas can now ship as a
  native desktop application. The editor runs fully offline (no backend calls);
  all actions live in the ribbon — **Open `.docx`** uses the native OS file picker
  and **Export DOCX/PDF** routes through a native Save dialog (the `onSave` hook),
  so there's no separate native menu. It builds to a single **portable `.exe`**
  with no installer (`bundle.active: false`, statically-linked CRT);
  `.github/workflows/desktop-release.yml` produces it on `windows-latest`. The
  desktop frontend consumes the published `@forevka/wordcanvas` bundle as an
  external dependency (the `examples/embed-live` pattern), so the package itself
  is unchanged. See `desktop/README.md`.

### Changed
- **Content-control membership moved from a scalar `CharStyle.sdtId` to an ordered
  `CharStyle.sdtPath` (plus block-level `Block.sdtPath`).** This is what enables
  nesting: a run's controls are an outer→inner path, and a run's full enclosing
  chain is `block.sdtPath ++ run.style.sdtPath`. **Behavior change, no migration
  shim:** documents loaded from a `.docx` are unaffected (import populates
  `sdtPath` directly). Old **persisted snapshots / op logs** written before this
  change carried the legacy scalar `sdtId`, which is no longer read — their
  content-control *membership* is dropped on load (the text is intact); re-import
  from the source `.docx`, or re-save, to restore controls as `sdtPath`. Code
  reading membership must use `sdtPath` / the `@cw/shared` sdt helpers
  (`innermostSdtId`, `fullSdtChain`, …) instead of `style.sdtId`.
- **Export shows a busy overlay while rendering.** The DOCX/PDF Export buttons now
  display an "Exporting…" overlay during the (potentially multi-second) render —
  matching the existing open-document overlay — so the editor no longer appears
  frozen mid-export.

## [0.7.3] — 2026-06-21

### Added
- **Customizable ribbon — `customizeRibbon` constructor option.** Embedders can now
  tailor the ribbon toolbar per editor instance, for custom macros, config popups,
  and informational popups. `customizeRibbon(api)` runs once at mount with a
  `RibbonApi` that addresses everything by **id**:
  - **Reorder / remove built-ins** — `moveItem` / `removeItem`, `moveGroup` /
    `removeGroup`, `moveTab` / `removeTab`, with `{ before }` / `{ after }` anchors.
    Every built-in tab/group/button has a stable namespaced id (`home`, `home.font`,
    `home.font.bold`, …); discover them at runtime with `api.tabs()` /
    `api.groups(tabId)` / `api.items(groupId)`.
  - **Add your own** — `addTab`, `addGroup`, and `addButton` (into built-in or custom
    groups). A button's `icon` accepts an SVG string, emoji, or text, with optional
    `active(fmt)` / `enabled(fmt)` state predicates synced live.
  - **Macro/popup context** — a custom button's `onClick` receives a
    `RibbonActionContext`: the editor handle (get/set document, export, mode, …) plus
    `getSelection()`, `insertText()`, `emit(name, payload)` (surfaced as a new
    `custom` event — `wc.on("custom", …)`), and `registerCleanup()`. The
    `getSelection()` / `insertText()` helpers are also available directly on the
    `WordCanvas` instance and `EditorHandle`. The `makeFloatingDialog` helper is now
    exported for building draggable, non-blocking config popups.

  Unknown ids are ignored with a console warning (configs survive editor upgrades),
  and omitting `customizeRibbon` leaves the ribbon exactly as before. New exported
  types: `CustomizeRibbon`, `RibbonApi`, `RibbonButtonSpec`, `RibbonActionContext`,
  `FloatingDialogOptions`, `DocSelection`. See `RIBBON.md`.
- **Theming & configuration via the constructor — `theme`, `overrideDefaultStyles`,
  and `behavior` options.** The editor's previously-hardcoded look and feel are now
  configurable per instance (multiple editors with different configs coexist on one
  page):
  - **`theme`** — pass a (partial) `EditorTheme` to recolor the editor chrome: the
    gray canvas/gutter, table gridlines, drawing-grid mesh, hyperlink & accent
    colors, formatting marks, TOC dot-leaders, footnote rule, image placeholder,
    column separators, the caret, find-highlight, review pins, page gap, and the
    rulers (`ruler: { bg, content, line, label, font }`). Omit any field to keep its
    built-in value. A ready-made **`darkCanvasTheme`** is exported to spread + tweak.
    Affects the on-screen editor only — exported PDFs keep the built-in look.
  - **`overrideDefaultStyles`** — override the LIBRARY's built-in default
    run/paragraph styles (body `fontFamily` / `fontSizePx` / `color` / `lineHeight`
    and `headingFontFamily`) for NEW/blank documents and the fallback stylesheet.
    A loaded `.docx` keeps its OWN defaults (`w:docDefaults` / `Normal`) — set
    defaults there, or here, not both.
  - **`behavior`** — tune `zoomStep` (default 1.1), the `zoomMin`/`zoomMax` clamp
    (0.25–5), `indentStepPx` (36), and the default drawing-grid `gridSpacingPx` (24;
    `view.gridSpacingPx` still wins).

  All three are fully back-compatible: omit them and the editor renders exactly as
  before. New exported types: `EditorTheme`, `DefaultStyleOverrides`, `EditorBehavior`.
- **Save to your own pipeline — `onSave` option + `exportDocx()` / `exportPdf()`
  handle methods.** Embedders no longer need the separate headless
  `@forevka/wordcanvas/export` entrypoint to wire up a Save button:
  - A new **`onSave`** constructor option. When set, the toolbar's **Export (PDF /
    DOCX)** buttons hand the produced file to your callback — a `Blob`, the same
    raw `bytes`, the `format`, and any export `warnings` (see `SaveEvent`) —
    instead of triggering a browser download. Return a promise to keep the UI
    responsive while you upload. Omit it to keep the default download behaviour.
  - New **`exportDocx()`** and **`exportPdf()`** methods on the `WordCanvas`
    instance (and its `EditorHandle`), each resolving to a `Blob`. Drive your own
    Save button and `POST` the result anywhere. Track changes are baked to the
    original baseline, exactly like the toolbar's Export. These work even when the
    ribbon is hidden (`view.toolbar: false` / `readonly`).

  Both paths reuse the editor's existing in-worker export, so there is no extra
  bundle cost and no `installMeasureHost()` dance.
- **Hide the built-in Export buttons** — new `view.exportPdf` and `view.exportDocx`
  flags (both default `true`). Set either to `false` to drop the corresponding
  File ▸ Export button — for embedders that ship their own export/save pipeline
  (via `onSave` or the `exportDocx()` / `exportPdf()` methods) and don't want the
  built-in download button. The whole Export group hides when both are off.

### Fixed
- **Resizing an image no longer drops the selection when the drag changes the page
  count.** Dragging an image's resize handle wide/tall enough to reflow content onto
  a new page (or back off one) used to abort the drag mid-stroke: the user had to
  release, re-select the image, and grab the handle again to keep going. The page
  layer rebuilt every page placeholder from scratch on any page-count change, which
  detached the selection frame — and the handle holding pointer capture — from the
  document, implicitly releasing the drag. Placeholders are now reconciled in place
  (surviving pages keep their DOM identity, so the captured handle stays attached),
  and the frame re-acquires pointer capture if a reflow does move the image to a
  different page mid-drag. Reconciling also avoids a full canvas/observer teardown on
  every reflow that adds or removes a page.
- **Published TypeScript types brought back in sync with the runtime API.** The
  hand-written `types/wordcanvas.d.ts` had drifted and was missing options and
  methods that already worked at runtime, so TypeScript embedders had to cast to
  reach them. Now fully mirrored: the `readonly` / `mode` / `allowedModes` /
  `knownUsers` / `view` / `theme` / `overrideDefaultStyles` / `behavior` constructor
  options; the `WordCanvasViewOptions`, `EditorTheme`, `EditorBehavior`,
  `DefaultStyleOverrides`, `EditMode`, `ReviewLayer` (+ `Suggestion` / `CommentThread`
  / `Comment` / `Fragment`) types and the `darkCanvasTheme` export; the review-layer
  methods (`getMode` / `setMode` / `getReview` / `getKnownUsers` / `setKnownUsers` /
  accept-reject suggestion(s) / `addComment` / `replyToComment` / `resolveThread`) on
  both `WordCanvas` and `EditorHandle`; and the `modeChanged` / `reviewChanged` events.

## [0.7.2] — 2026-06-19

### Added
- **Show/hide formatting marks.** A new **View ▸ Show** toggle (also surfaced on
  **Home ▸ Paragraph** as the ¶ button — both buttons share one state) overlays Word's
  non-printing marks on the canvas: a **center dot** for every space, a **→ arrow** in
  each tab gap, a **¶ pilcrow** at every paragraph end, and a **↵ arrow** at each manual
  line break. Settable on open via the `view` constructor option (`{ formattingMarks }`)
  and togglable through the editor handle (`setShowFormattingMarks` /
  `getShowFormattingMarks`). Presentational only — a paint overlay positioned from the
  existing layout geometry (so the marks land exactly where the caret would), with no
  relayout or document-model change.
- **Vertical ruler + drawing grid with snap-to-grid — for precise object placement.**
  A **vertical ruler** now runs down the left of the page (inch ticks + top/bottom
  margin shading), mirroring the horizontal one and tracking the topmost visible
  page as you scroll. Its top/bottom **margin boundaries are draggable handles**
  (Word's vertical-ruler resize): drag to set the page's top/bottom margins, committed
  as one undoable step via the same `applyPageSetup` path as the Page Layout dialog.
  A toggleable **drawing grid** paints a light gridline mesh on every page, and
  **snap-to-grid** snaps dragged anchored (floating) images to the grid so they land
  exactly on the lines — snapping the object's absolute page position, so it's correct
  for any anchor origin. New independent **View ▸ Show** controls — *Horizontal ruler*,
  *Vertical ruler*, *Show grid*, *Snap to grid*, and a **grid-spacing** selector
  (1/8″ / 1/4″ / 1/2″, default 1/4″) — plus a `view` constructor option
  (`{ ruler, verticalRuler, grid, snapToGrid, gridSpacingPx }`) to set the initial
  state. Presentational only — no document-model change (snapping reuses the existing
  anchor offsets).
- **Full initial-view control via the `view` constructor option.** Embedders can now
  set everything the reader sees on open, per mount: the **Outline/navigation**,
  **Bookmarks**, **Review** (track changes + comments), and **Activity** panels; the
  **ribbon toolbar** (hide it for a chromeless-but-editable surface, or start it
  **collapsed**); the **status bar**; the **initial zoom**; and the rulers/grid above.
  `view: { ruler, verticalRuler, grid, snapToGrid, gridSpacingPx, formattingMarks,
  outline, bookmarks, reviewPane, activity, toolbar, ribbonCollapsed, statusBar, zoom }`
  — every field optional, omit to keep its default. (The dev harness also accepts `?view=<json>` to
  preview a configuration.)
- **Flexible page layout — a redesigned Page Layout dialog.** The old preset-only
  Page Setup panel is replaced by a draggable, non-blocking dialog (Layout → **Page
  setup**) with a live, schematic scaled-page preview and an **inches ⇄ cm** toggle.
  Tabs cover everything that shapes a section's page, applied to the caret's section:
  - **Page** — Letter/A4/Legal presets *plus* custom width × height and a
    Portrait/Landscape toggle.
  - **Margins** — Normal/Narrow/Wide presets *plus* per-side numeric entry.
  - **Columns** — custom column count, equal *or* explicit per-column widths, custom
    spacing, and an optional **separator line** between columns (`w:cols/@w:sep`).
  - **Layout** — **header/footer band distances** (previously unsettable and dropped
    on export), page-number restart, and the Different-first-page / odd-&-even toggles.
  - **Background** — a **page color** (`w:background`) and a **page border**
    (`w:pgBorders`) with style, width, color, and measure-from page/text.
- **Page layout round-trips through DOCX and PDF.** Export now emits `w:orient`, real
  `w:header`/`w:footer` distances (fixing a bug that hardcoded both to 720 twips),
  `w:cols` separators and per-column `w:col` widths, `w:pgBorders`, and a document-level
  `w:background` (with `w:displayBackgroundShape` so Word paints it). All of it imports
  back, and the **PDF export renders page color, borders, and column separators
  identically to the on-screen canvas** (shared paint geometry — no drift).
- **Style constructors — a unified Style Manager.** Create, edit, and delete styles
  for every OOXML-styleable entity through one draggable, non-blocking dialog
  (Home → Styles → **Manage styles…**, or right-click → **Styles…**): a left rail
  lists styles grouped by kind, a center pane edits the selected style, and a right
  pane shows a **live preview painted by the real layout engine**. Covers:
  - **Paragraph styles** — full character + paragraph property editor (font, size,
    bold/italic/underline/strike, color, highlight, position; alignment, spacing,
    indents, keep-with-next/lines, page-break-before, outline level), with a
    cycle-safe *based-on* picker. Replaces the old `prompt()`-only "new style".
  - **Character styles** — now first-class: a `type` discriminator distinguishes
    them from paragraph styles, runs carry a character-style reference, and the
    ribbon gallery applies a character style to the selection (marked with `ⓐ`).
  - **List styles** — a per-level editor (format, bullet glyph, number pattern,
    indent, marker hang) with a live multi-level preview.
  - **Table styles** — a brand-new round-trippable style entity with **conditional
    formatting** (header/total row, first/last column, row/column banding, corner
    cells). Apply one from **right-click → Table Style ▸**; the effective per-cell
    fill/borders are baked onto the table and the live preview shows header shading
    and banding.
- **Styles always round-trip.** Import now preserves **every defined** paragraph,
  character, list, and table style (not just the ones in use), so a style you author
  survives save → reopen even before it's applied — matching Word. A new **"Show
  only styles in use"** filter (funnel button in the Home → Styles group) collapses
  the gallery to applied styles for documents that carry large style catalogs.
- **Merge duplicate styles.** A **Merge duplicates** action in the Style Manager
  collapses named styles that are identical except for their name (common after
  importing generated docs, or duplicating a style) into one survivor — content
  references and `basedOn` pointers are remapped, the default style is always kept,
  and it's a single undo. The button shows the count and disables when there are none.
- **Child documents (`WordCanvas.createChild()`).** A lightweight sibling document
  that shares the parent editor's *live* style context — stylesheet, list/numbering
  definitions, page section, and content-control/field maps — and renders or edits
  an arbitrary content slice (blocks, a fragment, runs, OOXML, or a named-style
  sample) with the **real layout engine + canvas painter** instead of an HTML
  approximation. Exposed publicly (`editor.createChild()` / `wc.createChild()`) and
  used internally to replace every in-app HTML-preview: the **Home → Styles gallery**
  swatches now show true `AaBbCc` samples in each style's resolved font/weight/size/
  color; the **content-control inspector** paints the real content (read-only) and
  hosts a **canvas-native editor** for editable controls that commits edited blocks
  straight back through the `replaceSdt*` commands (no `contentEditable` round-trip);
  and the **field constructor** previews the result in the document's real font. Each
  child owns its own layout engine, so its cache can't collide with the parent's.
- **Shared media in child documents.** A child proxies the parent's content-addressed
  media store: it renders the parent's images, and a child editor can **add new
  images** (`childEditor.insertImage(bytes, mime)`) whose bytes register back into the
  shared store — so they persist, export, and survive commit-back into the parent. The
  content-control inspector exposes this as an **Insert Image…** action for block-level
  rich-text controls.
- **Insert Image from your device.** The ribbon's Insert Image button now opens a file
  picker, registers the chosen image in the media store (content-addressed `mediaId`,
  so it persists and exports), and inserts it at its natural size (capped width) —
  replacing the previous fixed placeholder image.
- **Tracked structural edits (suggestion mode).** Paragraph split/merge, block
  add/remove, and table row/column add/remove are now recorded as **structural
  suggestions** instead of passing through untracked. The edit still applies to
  the live document; a `structural` record carries the applied op plus its exact
  inverse, so **reject** restores the original structure (re-merge a split,
  re-insert a removed block, etc.) and **accept** simply clears the record.
  Structural records show a block-level change-bar in the margin and are
  garbage-collected when their block no longer exists. `Accept all` / `Reject
  all` order structural records correctly relative to text changes.
- **Tracked paste & cross-paragraph delete (suggestion mode).** Multi-operation
  edits — a multi-block paste, or a deletion spanning paragraphs — are no longer
  passed through untracked. They are decomposed into their constituent text and
  structural changes, each tracked as a suggestion, and bundled under one group
  so the whole action accepts or rejects as a single unit. Rejecting a pasted
  block removes its text and reverses the paragraph splits; rejecting a
  cross-paragraph delete restores both the text and the paragraph break.

### Fixed
- **Table Borders & Shading now applies on Done.** Previously the dialog only
  applied when you clicked a preset/edge button; adjusting Width/Color/Style (or the
  fill) and clicking **Done** closed it without doing anything. Done now commits any
  spec/fill change you made without having clicked a preset (so "set Width = 5 →
  Done" borders the selection at 5px), while the live preset/edge buttons are
  unchanged.

### Changed
- **Editing dialogs are draggable, non-blocking floating panels.** The Borders &
  Shading, content-control inspector, field constructor, and TOC-options dialogs no
  longer dim the page or trap clicks — the document stays visible and interactive so
  edits are seen live — and each can be dragged by its header out of the way (shared
  `makeFloatingDialog` helper). Borders & Shading also gains clearer apply
  affordances (a hint + "Apply borders to" / "Individual edges" captions).

## [0.7.1] — 2026-06-16

### Added
- **Behind-text & in-front-of-text images (DOCX backgrounds).** Anchored drawings with
  `wrapNone`/`behindDoc` — e.g. a full-page decorative background — now import as
  absolutely-positioned images on a *behind-* or *in-front-of-text* layer instead of being
  forced into the text flow. They sit at their anchor offset (honoring `relativeFrom`
  page/margin/paragraph and negative offsets that bleed to the page edge), take **no flow
  height**, and don't reflow surrounding text. The engine paints layers in a fixed order
  (behind → text → front) that is the single source of truth for **both the canvas and the
  PDF renderer**, so they can't drift; pages with no anchored images are left untouched. New
  `ImageBlock.anchor` model field, and the anchor (incl. `relativeHeight` stacking order)
  round-trips back to `wp:anchor` on `.docx` export.
  - **Manipulation UI**: right-click an image for **Behind Text / In Front of Text** and
    **Bring to Front / Send to Back**; **click-drag** to reposition an anchored image; and
    resize a background up to the full page width. Gap-aware hit-testing makes a background
    selectable where text doesn't cover it (with a move cursor) while keeping the text on top
    clickable, and clicks outside the page deselect rather than snapping onto the background.
- **First-class field objects** — built-in Word fields are now real objects, not
  literal text. PAGE, NUMPAGES, DATE, TIME and IF carry a typed definition (parsed
  switches/arguments) and render as a result region **outlined in the editor like a
  content control** (gray field shading + a labelled tab). Right-click gives **Insert
  Field…**, **Edit Field…**, and **Update Field** (Word's F9): a visual **field
  constructor** picks the type and its format/switches/operands with a live preview.
  - Inline fields are marked per-run (`CharStyle.fieldId`, mirroring `sdtId`); the
    definition lives in `Document.fields` (now `kind: "builtin" | "custom"` + a typed
    `FieldSpec`). PAGE/NUMPAGES keep a `{page}`/`{pages}` token re-resolved per page;
    DATE/TIME/IF materialize their result. A new collab-safe `setField` op + a shared
    `@cw/shared` evaluator (`evaluateField`, `formatFieldDate`, `evaluateIf`).
  - **`.docx` round-trip**: built-in inline fields import as field objects and export
    back as real complex fields (instruction preserved verbatim). This also fixes the
    body/footer asymmetry — a body PAGE field is now a live field, not stale cached
    text. Untagged literal `{page}` text and existing header/footer behavior are
    unchanged.
- **Flagship showcase document** — the editor's initial state (no `docId`) is now a
  feature tour: a generated TOC, all field types (incl. inside table cells), every
  content-control kind, merged-cell and cross-page tables, images (block + square
  wrap), lists, footnotes, bookmarks, hidden text, and headers/footers.
- **Table-of-contents field options dialog.** Right-clicking a TOC now offers
  **Table of Contents options…** beside Update Field — a dialog to review and edit
  the field's switches (`\o` heading-level range, `\u`, `\h`, `\z`, `\p` separator)
  with a live field-instruction preview. Applying persists the instruction and
  regenerates the entries (a narrower `\o` range lists fewer levels), so it round-trips
  to `.docx`. Backed by a new collab-safe `setTocInstruction` op.
- **Programmatic builder now authors the full feature surface.** `@forevka/wordcanvas/builder`
  gained fluent methods for everything the model supports: inline **fields**
  (`pageField`/`numPagesField`/`dateField`/`timeField`/`ifField`/`customField`/`crossReference`),
  **content controls** (`contentControl` + per-kind sugar), **footnotes**, **bookmarks**
  (`bookmark`/`bookmarkRange`), super/subscript + letter-spacing + hidden text, a **table of
  contents** (`tableOfContents`, resolved from the document's headings at `build()`),
  **section breaks** with newspaper columns (`sectionBreak`/`columnBreak`), and richer styling —
  `defaultStyle`, custom `listDefinition`s, and reusable `tableStylePreset`s applied via
  `.table(rows, { style })`. No model changes — the builder mints the same structures the editor
  and exporter already consume, so it all round-trips to `.docx`. See
  [BUILDER.md](./BUILDER.md).
- **Headless PDF render — `POST /render.pdf`.** Stateless backend route: a raw `.docx`
  in, a rendered PDF out, for a producer that has no layout engine (e.g. a C# pipeline
  that emits Word fields it can't compute). It builds the table of contents from the
  document's headings, computes footer "Page X of Y" per page, then renders. Accepts
  multipart (`file` + optional `toc` JSON `TocOptions`) or a raw `.docx` body. Behavior
  is documented in
  [TOC-RENDERING.md](./frontend/src/export/pdf/TOC-RENDERING.md). The Swagger UI now
  exposes an **Authorize** control (integration API key via `X-API-Key`, or Bearer).

### Changed
- **Headless TOC generation now matches the source document.** The TOC builder moved
  into `@cw/shared` (shared by the editor and the headless render), honors the `TOC`
  field's `\o`/`\t` switches (level range, custom styles), and inherits the document's
  own TOC paragraph style — so an emitted `TOC \o "1-5"` reproduces the source's look
  with no per-level config. A TOC field that **already has entries is preserved** (only
  its page numbers are recomputed by layout); only an **empty** TOC field is built from
  the headings. Images and tables are never pulled into entries, even if mis-styled as a
  heading.
- `dev:online` now also launches the admin dashboard (port 5174, pinned via
  `strictPort`) alongside the backend and editor, so you can log in and mint integration
  tokens for the API.

### Removed
- The `POST /recalc.docx` and `POST /generate-toc.docx` backend routes, superseded by
  `POST /render.pdf` (the deliverable is a rendered PDF, not a field-baked `.docx`). The
  `@forevka/wordcanvas/recalc-docx`, `/generate-toc`, and `/recalc` library exports are
  unchanged.

### Fixed
- **A full-page background image no longer pushes the document onto a second page.** A
  `wrapNone`/`behindDoc` drawing (e.g. a decorative 8.5×11" page background) was laid out as
  a flow block, so it consumed the entire first page and shoved every paragraph onto page 2 —
  while Word keeps it on one page, behind the text. Such drawings are now out-of-flow
  background images (see Added), so the document paginates as authored.
- **Body PAGE/NUMPAGES fields now render their number, not the raw `{page}` token.**
  Inline page-number fields in body text (and table cells) are resolved against the
  final page map in a paint-only layout post-pass — the same path that already
  resolves TOC page numbers — so they show the page they land on and stay correct
  in both the on-screen canvas and the headless PDF render.
- **A bookmark in the same paragraph as an inline field no longer drops the field
  on export.** The `.docx` writer's bookmark-splicing path emitted runs one-by-one
  and bypassed the complex-field wrapping, so the field re-imported as plain text;
  it now groups field runs while still splicing bookmark markers at run boundaries.
- **List markers no longer draw on top of a floated image.** A numbered/bulleted
  list item flowing beside a square-wrapped (left/right floated) image had its text
  pushed clear of the image but its marker ("1.", "•") stranded at the margin, over
  the image. The marker now hangs off the first line's float-shifted start, tracking
  the text beside the float.
- **Opening a second document no longer merges it with the previous one.** The layout
  engine is shared across documents and caches laid-out lines by block id; because the
  docx importer re-mints block ids from `i0` on every import, the freshly opened
  document collided with the prior one's cache and rendered the two merged. Replacing
  the document now clears the engine's caches first, so each opened document renders on
  its own.
- **Resizing a table column no longer scrolls the view back to the caret.** When the
  caret sat in a paragraph elsewhere (e.g. on another page), dragging a column grip
  yanked the viewport back to the caret on every drag tick. The editor now only
  scrolls the caret into view when a mutation actually moves it, so selection-preserving
  edits like a column resize leave the scroll position untouched.

## [0.7.0] — 2026-06-16

### Added
- **Copy a rectangular table-cell selection.** Selecting whole cells and copying now
  writes an HTML `<table>` (preserving `colspan`/`rowspan`) alongside tab-separated
  plain text, so it pastes faithfully into Word / Google Docs and into spreadsheets.
- **First-load progress callback.** New optional `onLoadProgress` option (and exported
  `LoadProgress` type) reports cold-load progress so embedders can show a loader while
  the big chunks stream: the editor JS chunk download (`phase: "bundle"`) and the
  bundled ~9 MB font fetch (`phase: "fonts"`, a smooth size-weighted bar), finishing
  with `phase: "ready"`. `percent` is an overall 0..1 monotonic value to drive a
  progress bar. Wired into the bundled examples and the root demo page.

### Fixed
- **Table cell text no longer overflows its column.** Cell paragraphs wrap at the
  cell's inner width minus their own left/right indent (matching body wrapping), and
  cell content is clipped to the inner box in both the canvas and PDF painters — so
  indented text wraps in-cell instead of drawing over the right border or into the
  neighbouring column.
- **Cell selection stays visible over shaded cells.** Cell background fills are now
  painted beneath the selection/search highlights, and the selection uses an adaptive
  blend, so it no longer disappears on a coloured (e.g. blue) table header.
- **Whole-cell copy works for column-spanning cells.** Dragging across a merged cell
  no longer trips a false cross-cell selection that left a partial range, so Ctrl+C
  copies the full cell content.

## [0.6.1] — 2026-06-15

### Changed
- Internal maintainability refactor with no public API or behavior change:
  consolidated the duplicated OOXML value maps and run/paragraph serialization,
  extracted the SDT chooser and comment composer into dedicated controllers, added
  a shared `injectCssOnce` helper, and switched modal Escape handling to
  `AbortController`-based listener cleanup.

### Fixed
- **Layout caches** now evict entries for deleted blocks instead of growing
  unbounded across a long editing session.
- **Export**: non-finite style values can no longer serialize to an invalid
  `w:val="NaN"`; the cell `w:vMerge` restart is emitted in-place rather than via
  fragile string patching.
- **Suggestions / agent input**: the track-changes interceptor no longer anchors a
  suggestion to a missing block, and the WebMCP `select_range` tool validates block
  ids against the live document and clamps offsets.

## [0.6.0] — 2026-06-15

### Added
- **AI agent tools over WebMCP.** New opt-in `agentTools` option exposes the editor
  to AI agents through the standard `navigator.modelContext` API (polyfilled by
  `@mcp-b/global`, lazy-loaded so non-agent embedders pay nothing — the package
  stays zero-runtime-dependency). Tools span three capability buckets: **read &
  inspect** (`get_document`, `get_selection`, `search_document`, `inspect_layout` —
  a page/line/fragment geometry dump for debugging rendering issues —
  `get_document_stats`), **suggest & comment**, and **direct edits**
  (find-anchored replace/insert/format, alignment, `select_range`, undo/redo,
  `set_document`). Capability-gated and namespaceable for multiple editors per page.
  Enabled in all bundled examples; fully documented in
  [WEBMCP.md](./WEBMCP.md).
- **Generic custom OOXML fields** with host-resolved results: a developer-defined
  field's content is produced by the `resolveField` hook and refreshed via the
  right-click "Update Field" action; import preserves and export re-emits them.
- **Richer PDF export**: clickable internal links and a document outline
  (bookmarks pane) in exported PDFs.

### Fixed
- **TOC ribbon update preserves the existing look.** The ribbon "Insert / update
  table of contents" button no longer clobbers an existing (e.g. imported) TOC's
  title and per-level styling with the editor defaults when regenerating — it now
  preserves the current look, matching the "Update Field (TOC)" context action.
- **Import**: drop the orphan blank line left by a page-break-only paragraph.
- **Import**: correctly page-break a heading section that follows a continuous
  section break.

## [0.5.0] — 2026-06-15

### Added
- **Live TOC fields**: imported tables of contents round-trip as live OOXML fields
  on editor export.
- **TOC recalculation & headless generation**: patch-in-place page-number recalc
  and headless TOC generation as live OOXML fields, plus a backend route for
  TOC page-number recalculation.
- **Configurable webhooks**: the admin dashboard can subscribe webhooks to specific
  events, including `comment.mention`.

### Fixed
- Export table cell margins (`w:tcMar`) so they round-trip.
- Restore the `@forevka/wordcanvas/import` and `@forevka/wordcanvas/export`
  package subpath exports.

## [0.4.1] — 2026-06-14

### Added
- **Track changes & comments (review layer)**: a three-way Editing / Suggesting /
  Viewing mode switch. Suggesting mode records non-destructive, attributed
  insert/delete/format changes; comments thread on a range with reply/resolve and a
  docked Review pane; everything syncs in real time and rehydrates on join.
- **@-mentions in comments** from an embedder-supplied roster, with a
  `comment.mention` webhook.
- **View-only mode** via `new WordCanvas({ readonly: true })`.

## [0.3.2] — 2026-06-12

### Changed
- Package keywords/description and README position the editor as an open-source
  Syncfusion / OnlyOffice / DevExpress alternative.
- Deploy script: host/domain are parameterized via env vars (no hard-coded VPS).

### Fixed
- Resolve the `@forevka/wordcanvas/builder` subpath from `dist-lib` in the
  published `exports` map.

## [0.3.0] — 2026-06-11

### Added
- **Programmatic document builder** (`@forevka/wordcanvas/builder`) — a fluent
  API to compose documents in JS/TS, with `DocumentBuilder.fromTemplate(docx)` and
  an interactive playground example.
- **Multiple `WordCanvas` instances per page** (class-scoped chrome, per-instance
  teardown) and an `embed-multi` example served at `/multi`.

### Fixed
- Justify text beside floated images and stop tables from overlapping floats.
- Use a relative base for the library build so the import/export workers load
  correctly when the bundle is mounted under a subpath.
- Pin click-to-caret hit-testing to the clicked table cell.

## [0.2.0] — 2026-06-10

Initial public release of **`@forevka/wordcanvas`** — the canvas-rendered,
embeddable Word-style document editor extracted into a self-contained,
zero-runtime-dependency npm package, with standalone embedding examples served
from the web edge.

Editor capabilities at first release (built prior to packaging — see the
implementation history in [README.md](./README.md)):

- Canvas rendering pipeline with deterministic pretext line breaking and
  line-level pagination (widow/orphan, keep-with-next), page virtualization.
- Rich text & editing: typing via an IME proxy, justification, named styles,
  find & replace, hyperlinks, highlight, sub/superscript, format painter,
  autocorrect, soft breaks.
- Lists (bulleted/numbered, multilevel, inside table cells), tables (editable
  cells, rectangular selection, merge, borders/shading, row-level page breaks),
  images (insert/resize/square text-wrap), headers/footers with field tokens and
  story editing, sections & newspaper columns, fields/TOC, footnotes, bookmarks,
  hidden text.
- `.docx` and page-accurate PDF import/export (isomorphic browser/Node over
  bundled metric-clone fonts).
- Operational-transform collaboration over a WebSocket backend (gzip snapshot +
  parallel media upload on publish), an admin dashboard with document upload →
  docId, integration tokens for third-party `/upload`, and session webhooks.
- Mobile/touch input and a responsive ribbon.

[0.11.0]: https://github.com/Forevka/canvas-word/releases/tag/v0.11.0
[0.10.2]: https://github.com/Forevka/canvas-word/releases/tag/v0.10.2
[0.10.0]: https://github.com/Forevka/canvas-word/releases/tag/v0.10.0
[0.8.0]: https://github.com/Forevka/canvas-word/releases/tag/v0.8.0
[0.7.5]: https://github.com/Forevka/canvas-word/releases/tag/v0.7.5
[0.7.4]: https://github.com/Forevka/canvas-word/releases/tag/v0.7.4
[0.7.3]: https://github.com/Forevka/canvas-word/releases/tag/v0.7.3
[0.7.2]: https://github.com/Forevka/canvas-word/releases/tag/v0.7.2
[0.7.1]: https://github.com/Forevka/canvas-word/releases/tag/v0.7.1
[0.7.0]: https://github.com/Forevka/canvas-word/releases/tag/v0.7.0
[0.6.1]: https://github.com/Forevka/canvas-word/releases/tag/v0.6.1
[0.6.0]: https://github.com/Forevka/canvas-word/releases/tag/v0.6.0
[0.5.0]: https://github.com/Forevka/canvas-word/releases/tag/v0.5.0
[0.4.1]: https://github.com/Forevka/canvas-word/releases/tag/v0.4.1
[0.3.2]: https://github.com/Forevka/canvas-word/releases/tag/v0.3.2
[0.3.0]: https://github.com/Forevka/canvas-word/releases/tag/v0.3.0
[0.2.0]: https://github.com/Forevka/canvas-word/releases/tag/v0.2.0
