# Editing text

Insert > Pages offers Cover page, Blank page and Page Break. Column Break is under Layout > Breaks.
Insert > Comment opens the same anchored comment editor as Review > Add comment.
On Windows, **Ctrl+Alt+M** opens it from the focused document body. Open a
header or footer to use Link to Previous on its contextual tab. Insert > Symbols contains Equation
and Symbol. Insert > Media shows Online Video only when the host names the video sites it may embed
(`onlineVideoHosts`); without them the command is hidden.

Every framework mounts the same web-component editor. Commands, keyboard
shortcuts, search, language metadata and document conversion have one implementation.
Use **Ctrl+]** or **Ctrl+[** to increase or decrease font size by one point. Each selected
text run keeps its own relative size, and an empty selection changes only the next typed text.

On Windows, press **Ctrl+Shift+Space** in the editor to insert a nonbreaking space
and keep the surrounding words together on one line.
Press **Ctrl+Shift+Enter** on Windows or **Command+Shift+Return** on Mac to insert a column break.
Press **Ctrl+Shift+K** on Windows or **Command+Shift+K** on Mac to apply small capitals without
changing the text. If your browser captures the shortcut (for example, Edge on Windows duplicates
the current tab), use the **Small caps** option in the Font dialog.

## Find and replace

Use **Find and replace** or **Ctrl+F** (**Command+F** on macOS) while the editor is
focused. Enter a search phrase and use **Find next** or **Find previous** to move
through matches. **Match case** controls case sensitivity. **More >>** shows the other options: **Find whole words only**,
**Use wildcards**, **Match prefix**, **Match suffix**, **Ignore punctuation
characters** and **Ignore white-space characters**. **Special characters** inserts
Word's codes (such as `^p` for a paragraph mark, `^t` for a tab (which also accepts `^9`), or `^?` for any
character) into the focused field. Escape closes the panel and returns focus to the
document. In a plain search, White Space (`^w`) matches a run of spaces, nonbreaking spaces
and tabs. It is not available with **Use wildcards**.

A match in a comment opens the Comments pane and marks the found text in that comment.

Wildcards follow Word's syntax (`?`, `*`, `@`, `<`, `>`, `[abc]`, `[a-z]`, `[!x]`,
`{n,m}`, `( )` groups and `\` escapes). With wildcards on, the whole-word, prefix,
suffix and ignore options are disabled, as in Word. In **Replace with**, `\1` to `\9`
insert the groups of a wildcard pattern and `^&` inserts the found text.

Search spans adjacent formatted runs. A plain search does not match across
paragraphs, table cells or hard line breaks; `^p` searches across a paragraph mark.
It avoids matches that split a Unicode grapheme, such as part of a combining sequence
or joined emoji. Format > Font, Paragraph and Style criteria are available in Find and
Replace, on their own or with text.

Find searches the body, then the headers and footers (and the text boxes in them),
the footnotes and endnotes (and theirs), the comments and the body's text boxes. A match
in a header, footer or note opens its editor; a match in a comment opens the Comments
pane on its thread. **Find in** limits the search to one of them: Main Document,
Headers and Footers, Comments, Footnotes, Endnotes or Text Boxes, listing only those the
document has. The Navigation pane's search box lists every match in **Results**, with
its story and the words around it; choose one to go to it. Press **Escape** inside the pane to close it
and return keyboard focus to the document.

**Select all matches** selects every match in the text of the main document together, to change
their formatting, copy them (each into a paragraph of its own) or delete them in one step.
Commands that need one place, such as inserting a comment, use the first match. Matches in other
stories are not part of the selection.

**Replace** changes the current match; **Replace all** changes the document's
matches in one undoable operation, across every story. A comment changes only when you
could edit it yourself (your own, unless it holds fields, tracked changes, links or text boxes). Replacement text takes the first matched
character's formatting. Text outside the match retains its formatting. Searching
works in read-only mode; replacement is disabled. Existing DOCX preservation checks
still apply when exporting edits around unsupported source content.

## Editing comments

**Edit** on your own comment opens its text with buttons for bold, italic, underline and strikethrough
(Ctrl+B, Ctrl+I and Ctrl+U work too) and shows the formatted text below the box. Text in a link can be
edited and formatted; the link keeps its target. **Link** gives the selected text an address, and with
the caret in a link it changes or removes that one: web, mail, telephone and FTP addresses are taken. A
new comment or reply is written as plain text first.

## Comments with pictures and tables

The Comments pane shows the pictures, charts, SmartArt, shapes and tables a comment holds, and marks a
Find match in them. **Edit**
on your own comment changes the text around them. A line you delete stays as a blank one, and an edit
that joins two paragraphs is refused with your draft kept. A comment with fields, tracked changes,
content controls or text boxes stays read-only.

## Copy text to another document

Text you copy in one document and paste into another one, on the same page or in another browser tab
or window, brings what belongs to it:

| In the copied text              | In the other document                                                                                                       |
| ------------------------------- | --------------------------------------------------------------------------------------------------------------------------- |
| Footnotes and endnotes          | New notes with the same text, formatting, links, pictures and tables. The notes that were there stay.                       |
| Comments                        | A new comment with its replies, author and date, when all the text it is on was copied. Otherwise the comment stays behind. |
| Bookmarks                       | The bookmark, when all of it was copied and the document has none with that name.                                           |
| Styles                          | The document's own style with that name. A style it does not have is added, with the ones it is based on.                   |
| Lists                           | One new list for all the pasted items, with the same numbering format.                                                      |
| Tracked changes, block controls | The same, with ids of their own.                                                                                            |
| Shapes, text boxes and charts   | The same, and they can still be edited. A chart gets a new workbook with the values it shows.                               |

In the same document a copy of a note is a new note, and text that you cut and paste keeps its note. A
header, a footer, a note and a text box cannot hold notes, so the numbers are left out there, as in
Word. **Keep Text Only** pastes the number of a note as text.

A section break is not copied, only the text around it. A list never joins one of the other
document, a picture bullet becomes a character, and a control loses its link to data stored in the
file it came from. While several people edit one document, a style that it does not have is not added,
and its text is plain. A table whose table style the document does not have keeps the formatting of its own
cells only.

SmartArt, a box with a shadow and a group with a picture or a chart can be pasted in the same document,
in another one and in another tab. A link on such a drawing is not copied. WordArt saved by Word 2003 is
not pasted into another document. While several people edit a document, none of these can be pasted from
another one, and SmartArt cannot be copied. A message says so. If you paste one from another document and
then start to share, only the files that you save have it whole; the others are told which drawings their
file lacks. To copy SmartArt use Copy and Paste, not dragging with Ctrl.

A footnote, an endnote and a text box take pictures, charts and SmartArt, but no shapes, text boxes,
groups or ink, as in Word, which cannot open or save a document that has them there. A message says so.

Between tabs or after reloading the page, **Paste** on the ribbon or context menu keeps notes,
comments, bookmarks and lists when the browser supplies the editor's clipboard format. Some
browsers make a copy from Ctrl+C available in full only to Ctrl+V. If you get a note number
as text, undo the paste and try Ctrl+V (Command+V on a Mac).

The extra data is left out if it exceeds about 32 million characters including pictures.
Pictures other than PNG, JPEG and SVG, and drawings that name a file on your device, do not go to
another tab. An application that embeds the editor can turn this off with
[`copyBetweenWindows`](./api.md).

## Fields in pasted and dragged text

A field that reads a file, names the user or runs a macro (such as INCLUDETEXT, INCLUDEPICTURE, LINK,
USERNAME or MACROBUTTON) and an embedded object's EMBED field become plain text with their last
result when they are pasted, because any web page can put such a field on the clipboard. Other
fields, such as PAGE or REF, stay fields.

The fields you copy, cut or drag in the open document stay fields when you put them back in it. The
editor remembers their exact instructions until the document is closed or loaded again; text from
another document or program never brings one that is not among them. The body, a header, a footer and
a note are separate here: a field moved from one to another leaves its result as text. So does one
whose instruction is longer than 65,536 characters or nests fields more than eight deep, and the
oldest ones after 10,000 fields or a million characters.

## Check accessibility

**Review > Check Accessibility** opens the Accessibility pane. It checks the body,
headers, footers, footnotes, endnotes and text boxes against the rules Microsoft publishes for
Word: objects without alternative text or with a file name for one, tables without a
header row and content controls without a title are errors; tables with merged, split or nested
cells and text that is hard to read on its background (below 4.5:1) are warnings; a document
without heading styles or a table of contents gets a tip. Choose a finding to go to it. A button beside it opens Alt Text
or the control's properties, turns on the table's header row or gives the text a readable color.
The pane checks again as you edit, after a longer pause in a document that takes long to check.
A finding outside the body names its place; choosing it opens the header, footer, note or text box
in Draft view. A text box that cannot be edited in place is selected.

**Alt Text** (Layout, Picture Format, Shape Format and the right-click menu) describes pictures,
shapes, charts, SmartArt and ink. Its **Mark as decorative** tells screen readers to skip the object, and
the checker skips it too; the description is kept in the file. Objects saved in the older VML form
have no place for the mark.

Comments are not checked, nor is the contrast of text over a picture, a gradient or a shape without
its own fill. Table structure has no fix in the pane, nor do tables in headers, footers and notes.
Findings inside a text box have none when the box holds plain text only, shares its text with linked
boxes, holds WordArt, or stands in a header, footer or note. The published rule on restricted access is about rights-managed files, which are
encrypted and cannot be opened here. Hosts can call
`checkDocumentAccessibility(model)` from `ooxml-core/docx` for the same report, and hide the
command with the `check-accessibility` action id.

## Multilingual documents

Paragraph direction and text language are separate properties. Use **Paragraph
direction** for left-to-right or right-to-left layout, and **Run direction** for an
explicit direction override within a paragraph. The language controls store Word's
regular, East Asian and complex-script language tags. Language metadata does not
translate text or install a spellchecker.

### Spelling and grammar marks

Without a proofing service of the host, the browser's own checker marks misspelled words. When the
host connects one and turns on checking as you type, Word marks what that service finds: a red wavy
line for spelling, a blue double line for grammar. The word you are typing is left alone until you
leave it.

- Right-click a marked word, or put the caret in it and press **Shift+F10**, for suggestions,
  **Ignore Once**, **Ignore All** and, where the service keeps a dictionary, **Add to Dictionary**.
  A suggestion is one step to undo, and a tracked change while Track Changes is on.
- **Alt+F7** goes to the next marked error and opens that menu. Screen readers announce the marks as
  spelling or grammar errors.
- **File > Options > Proofing** has **Check spelling as you type**, and hides the marks of this
  document only.

The marks are never saved, printed, copied or shared with co-authors. Runs with **Do not check
spelling or grammar**, tracked deletions, and protected or final documents are not checked.

The editor preserves Unicode text, including Arabic, Hebrew, CJK, combining
characters and emoji. Browser fonts, shaping and bidirectional layout determine
the on-screen appearance. These controls do not establish Word-equivalent complex
script typography, pagination or operating-system IME behavior.

Word counts use the browser's Unicode word segmentation, including dictionary
segmentation for unspaced scripts where supported. Counts can differ between ICU
versions and from Microsoft Word. Older browsers use a less precise fallback.

## Coauthoring integration

The [collaboration guide](/collaboration) describes the versioned editing protocol
and how an application connects the shared editor to its authority. This is an
integration API, not a hosted collaboration service. Access control, networking,
storage and reconnect policy belong to the application.

## Interface language

Set the shared editor's `locale` property (or the binding's `locale` prop) to `en`,
`fr`, `de`, `es`, `zh-CN`, `ja` or `ko`. Regional and script variants resolve to the nearest
supported language (`fr-CA`, `de-DE`, `es-MX`, `zh-Hans`, `zh-SG`); unsupported
locales, including Traditional Chinese (`zh-TW`, `zh-Hant`), fall back to English.
`EDITOR_LOCALES` lists the codes and `normalizeEditorLocale()` maps any tag to one.
Every locale defines every string key (checked at compile time and by tests). The German,
Spanish and Simplified Chinese strings have not been reviewed by native speakers. The Japanese and
Korean strings were read in full and their terms checked against Microsoft's published ones
(2026-12-24), but no native speaker has read them; see
[Japanese and Korean terms](https://github.com/ChristopherVR/ooxml/blob/main/docs/shared/japanese-korean-terms.md).
Changing the interface language preserves
the current document, selection, undo history and document-language metadata.

## Create and modify styles

The Home ribbon's Style picker lists paragraph styles from the loaded DOCX.
The editor resolves supported alignment, direction, spacing and indentation through
document defaults and the selected style's inheritance chain. Direct paragraph
formatting still takes precedence. Choosing a style changes its reference, without
flattening inherited properties into every paragraph.

Expand the **Styles** gallery or open the **Styles pane**, then choose **Create a Style** to
start from the selection's formatting. Choose a paragraph, character, linked or table style.
Use **Modify Style** to rename a style, change its base style or following paragraph style, and edit
basic font and paragraph formatting. Undo and redo cover the style definition and any application
to the selection.

Save writes style definitions to the DOCX. When you edit a loaded document, Save also keeps
unmodeled style children in its original package.

Style authoring is available in local, unprotected documents. A new table style applies to the
selected table when its structure is editable. Table-style paragraph formatting is saved in the
DOCX and may display differently in the editor.
