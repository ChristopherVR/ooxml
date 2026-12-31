# Work across files in OOXML Office

Choose **Open workspace** to start on Home, or **Open file** to go straight to a file on your device. Refreshing a project or file takes you back to it. To skip the start screen on visits to Home too, turn off **Settings > General > Show the start screen**.

![Home with Open file, four blank file types and four featured templates](../releases/latest/assets/office-home.webp)

## Plan a repair workshop

Choose **Templates > Try a sample project** and then **Create project** to make five editable files in one step. You can change the project name and leave out individual files before creating it. The example is also available from **Projects**.

![The sample project with the briefing, notes, budget, update and visitor flow selected](../releases/latest/assets/office-sample-project.webp)

In **Workshop budget**, compare the committed total in C10 with slide 3 of **Project update**. Both start at £270. Change C4 from 135 to 140. The workbook now shows £275 committed and £75 available. Save the workbook.

The presentation has its own chart data. On slide 3, select the chart. In **Properties**, under **Data**, change **Spare parts** to 140 and press Enter. Double-click the headline to change it to £275. Update the remaining balance in the text below to £75, then save the presentation. Download the project ZIP to keep all five files together.

In **Workshop flow**, move **Check in** within its lane. Its arrows stay connected.

To build your own project from individual templates, follow these steps.

1. Choose **Project brief** on Home. Edit the goal and the table of milestones, then save. In Simple view, the controls above the page change the font, size, emphasis and alignment. On a narrow screen open **Aa**. **Show ribbon** exposes the full editor without closing your file.
2. Return to the **Home** tab. Choose **Templates** in the sidebar and open **Meeting notes**. Repeat with **Project update**. The three files describe the same workshop. Each has its own editable content and version history.
3. Select those three files in the list or grid, choose **Add to project**, and create **Repair workshop**. A project groups files without moving or copying them. A file can be in several projects. **Manage project** changes the membership or name. Deleting a project leaves the files in **My files**.
4. Press `/` outside an editor or text field, type `workshop`, and select **Search inside saved files**. Open a result to go to the first match when a location is available. The **Home** tab brings you back to the project. The **Home** link in the sidebar returns to the full library.
5. To skim the files first, choose **Preview saved file** in a file's actions. Use the left and right arrows to move through the visible results. Open a line to jump to its location. **Escape** closes the preview.
6. Select the files to take with you and choose **Download ZIP**. The project supplies the archive name. Check the selected count before downloading. Changing a filter can narrow or clear the selection.

![Search for workshop in the three saved files of the Repair workshop project](../releases/latest/assets/office-search.webp)

## Return to a project

Choose **List view** or **Grid view** and a sort order above your files. Office remembers
these choices for this local profile. Your selection and search clear when you reload.

When the open tabs no longer fit, choose **Switch tabs** at the end of the row. Type part
of a file name and press **Enter** to open the first match. You can also move through the
results with the arrow keys. **Escape** returns to the switcher. Unsaved edits stay open.
Double-click a tab, or press **F2** on it, to rename its file.
On a phone the **Home** tab stays available when you open a document from a project,
filter or search. If the toolbar has no room for **Undo** and **Redo**, open **More**.
The bar above the page shows the name and save state of the open file at every width. Other
messages appear over the document for a few seconds, and errors stay until you dismiss them.

Beside an open document the sidebar shows its icons only, so the page gets the room. Point at
an icon or move the keyboard to it for its name. The button at the foot of the sidebar shows
the names again, and this workspace remembers that choice for documents. Home, Chat and Teams
always show the full sidebar.

**Assistant** in the title bar opens the assistant beside a document. On Home, use the ask box.

Bookmark a project while its file list is open. In this browser and local workspace the
bookmark returns to the current members, even after you rename the group. It leaves out the
search query. Sharing the address gives someone else no access to your files.

Use **Create in project** for a blank file or a template. The dialog shows the destination
and offers **Import a file**. You can also drop several files on the project page. Each is
saved in My files and added to the project. If a second window removes the project before
you finish, the imported files remain in My files.

## Open a project on another device

1. On the first device, select the files on the project page and choose **Download ZIP**. Check which files are selected if a filter is active. Transfer the ZIP to the other device.
2. Choose **Projects** in the sidebar, then **Import project ZIP**. If you have no projects yet, the same command appears in **New project**.
3. Review the name, files and sizes. Clear any files you do not need. If a name is already in use, Office shows the numbered copy it will create. Choose **Import project** to add the copies to **My files** and group them in a new local project. Bookmark that project on the new device.

![Importing four of five Office files into a local project](../releases/latest/assets/office-transfer.webp)

The ZIP holds ordinary document copies. A new project has a new address, independent files and a fresh history. Edits on one device do not update the other. If the files were stored but the group could not be saved, **Finish project** groups those same copies without importing them again.

Use a ZIP with up to 100 native Word, Excel, PowerPoint or Visio files totalling at most 128 MiB. Put files at the top level, without folders or other entries. Office checks the archive, each file's type and size on this device before offering a selection. A damaged, encrypted or oversized file can prevent import. Open such files separately.

## Compare two deliveries

Open **Projects > Import project ZIP** and choose a revised ZIP. Under **Compare with saved project**, pick the first delivery. Office checks the original names in the ZIP before numbering any new copies.

1. Look for **Different** beside a file with the same name. Choose **Compare text** to see the saved version and the incoming text side by side. In the revised workshop budget, C4 changed from 135 to 140, C10 rose to 275 and D10 fell to 75. The two total formulas stayed the same. A presentation offers **Compare text and data**, which also lists changed chart values by row and series.
2. Return with **Back to files** or **Escape**. **Deselect identical** clears exact matches, including a renamed file with one clear match. Files with unsaved edits here or several possible matches keep their current selection. **Select identical** reverses the group choice.
3. Review the checkboxes. Choose **Import project** to create a separate project containing only the checked files. Cancel to leave the library unchanged.

![Comparing the two saved amounts on slide 3 before importing the revised copy](../releases/latest/assets/office-compare-slide.webp)

The comparison uses the selected project's saved files on this device, up to 100 files and 128 MiB in total. It needs HTTPS or localhost. A changed file with a new name can appear as new. File comparison uses the whole file, so metadata or compression changes can cause a difference even when the visible text matches.

**Compare text** shows up to 24 differences by location. It checks body paragraphs and table rows in Word, visible cells and their formulas in Excel, visible slide text, speaker notes and chart values in PowerPoint, and visible shape labels in Visio. Each file must be 32 MiB or smaller. It checks up to 20,000 locations or 500,000 characters per file within the [search limits](#what-search-reads). Long passages are shortened around the first change. Moving or inserting content can shift later locations. A chart is read as its data sheet shows it, so filtered series are left out. For charts with several category levels, X values or bubble sizes, Office says that only part was compared. The workbook inside a presentation is not compared. Check pictures, chart styling and layout in the editors. Search and Chat keep reading text only.

To prepare for offline use, let Office finish installing, then import the first ZIP and search inside the project while connected. This loads the readers for those file types. Open the files you want to edit too. The browser needs to keep the cached tools and the local copies. Download a backup before clearing site data.

## Pick a starting point

| App        | Templates                              | Try editing                                                            |
| ---------- | -------------------------------------- | ---------------------------------------------------------------------- |
| Word       | Project brief, Meeting notes           | Change an owner or due date in a table.                                |
| Excel      | Monthly budget, Invoice                | Change a planned amount or a quantity and check the calculated totals. |
| PowerPoint | Project update, Pitch deck             | Edit the four slides, speaker notes and chart data.                    |
| Visio      | Swimlane flowchart, Organisation chart | Move a shape and follow its connectors.                                |

**Create** opens the full gallery on Home. The four app tiles above the library create blank files. An app in the sidebar filters the library and shows that app's two templates. Word page thumbnails and PowerPoint slide thumbnails are independent settings under **View**.

![Simple view above a Word project brief with a milestone table](../releases/latest/assets/office-simple-view.webp)

## Find a command

Open the app launcher and choose **Find a command**, or press **Alt+Q** (**Option+Q** on a Mac). Type an action or an app name. Use the arrow keys to move, **Enter** to run the selected command and **Escape** to return. If the editor already uses the shortcut, open the command list from the launcher. On a phone, use the navigation drawer.

Try `blank Excel` to create a workbook or `rename` inside an editable file. In a project the creation and import commands keep the current destination. The list checks that the same file is still active before it runs a file command.

![Command search showing the commands for the open project brief](../releases/latest/assets/office-commands.webp)

## What search reads

Names come from the profile's local file list. Content search is optional. The worker reads the last saved copy on this device, including the local copy of a connected file. It reads one file at a time and keeps no search index. A connected folder has a separate file name search. Projects and Favourites stay within the local collection.

| File       | What a search can find                                                           | Where a result can take you                             |
| ---------- | -------------------------------------------------------------------------------- | ------------------------------------------------------- |
| Word       | Document text across styled runs, tables, headers, footers, text boxes and notes | Body or table paragraph. Other matches show an excerpt. |
| Excel      | Sheet names, values and formulas in visible sheets, rows and columns             | Sheet or first matching cell                            |
| PowerPoint | Slide text and speaker notes on visible slides                                   | Slide, when its position is unambiguous                 |
| Visio      | Shape text on visible shapes                                                     | Page and shape                                          |

Use up to 256 characters. Each search considers up to 100 eligible files in order of last modification, 32 MiB per file and 128 MiB in total. Excel reads up to 20,000 filled cells and PowerPoint checks the first 250 slide positions. The time limits are 20 seconds per file and 60 seconds per search. Check the counts for skipped or partially read files. Narrowing the collection can bring more relevant files within these limits.

Open the file name for the first match. When a file has several matching passages, **View matches** lets you choose a different one. The preview lists up to twelve locations per file and highlights the matching text. Repeated words in one paragraph, cell, shape or slide text box share a single entry. Switch between **File overview** and **Search matches** without opening an editor.

A preview shows up to twelve short lines from the saved copy, such as paragraphs, spreadsheet rows, slide titles or shape labels. It takes no action on the original. Opening a result keeps the current selection if the file changed, has unsaved edits or is showing proposed changes. In Word, the overview covers body paragraphs and tables. Search also checks headers, footers, notes and text boxes. Both omit hidden runs, field instructions and tracked deletions. Excel search uses the same numeric text as the overview and also checks formulas. If a file or part of it could not be checked, the search reports this separately from the match count.

## Save to the file on your disk

In Chrome, Edge and other Chromium browsers, and in the desktop app, a document remembers the file you opened it from. This works for **Open file**, for files you drop on Home in a browser and for files found in a connected folder. **Save** then writes that file as well as the copy in the library. The first time, the browser (or the desktop app) asks whether Office may change the file. The text beside **More** in the document bar says where the last saved version is:

| Document bar                       | Meaning                                                                   |
| ---------------------------------- | ------------------------------------------------------------------------- |
| Saved to this device               | The document is in the app library only. **Save as…** gives it one.       |
| Saved to _name_ on disk            | The file on disk and the library have the same version.                   |
| File on disk is behind             | The library has newer changes. Choose **Save** to write them to the file. |
| File on disk needs your permission | You did not allow it. **More > Allow saving to _name_** asks again.       |
| File on disk was changed           | Another app wrote the file. **Save** asks what to do.                     |

Only the **Save** command writes to your disk. Closing a tab, sharing, opening an earlier version and the assistant's edits save the library copy and leave the file as it is; closing a tab tells you when its file is behind.

- **Another app changed the file.** Office compares the file before it writes. If it changed, choose **Keep both…** to save your version as a new file, **Open the version on disk** (your changes stay in the library as a separate "(local edits)" file) or **Replace the file on disk**. Closing the question changes nothing on disk.
- **Save as…** in **More** saves the document in a new file, which **Save** writes from then on. The document takes the new file's name.
- **Stop saving to _name_** leaves the file as it is and keeps later changes in the library only.
- **Rename** changes the library name. The file on disk keeps its own name, and **Save** keeps writing to it. A copy made with **Make a copy** is not connected to the file. **Remove from workspace** leaves the file on disk alone.
- **Opening the same file again** shows the document you already have, with a newer version from disk if there is one. When both changed, Office asks which to continue with.
- **Another file type.** A converted file (`.doc`, `.csv`, PDF and so on) is a new document in the library; the original is never written. When a workbook gains macros and no longer fits `.xlsx`, **Save** offers **Save as…** instead of writing it under the wrong extension.
- **A write that fails** leaves the file as it was. Your changes are in the library, and Office says so.

Firefox and Safari give web pages no access to the file you opened. There, **Save** writes the library and **Download** exports a copy. A document connected to OneDrive saves to OneDrive only. The **Save As** command inside an editor's own **File** menu downloads a copy.

## Pick up where you left off

Office reopens the tabs you had open, in the same order. The document you were working on loads; the others keep their tab and load when you choose them. The Word, Excel, PowerPoint and Visio apps each remember their own tabs.

- A link, or a file you open from the start screen, goes first. The earlier tabs join the row.
- Documents you removed are left out.
- A second window starts without tabs. The tabs of the window you opened first come back next time; once you close it, the other window's tabs count.
- If a document never finished opening, the next start begins on Home with the tabs still there.

Turn this off in **Settings > General > Reopen the documents from last time**. Office then forgets the open tabs. Unsaved edits are not part of this: save before you close the window.

## Keep control of copies and attachments

![The file list with selection boxes, saved file previews, favourites and download actions](../releases/latest/assets/office-library.webp)

- **Rename** changes the name in this workspace. It leaves draft edits unsaved and keeps the source name on a connected service or [on your disk](#save-to-the-file-on-your-disk).
- **Make a copy** includes open edits in a new local file with its own history. The original still has its unsaved changes.
- **Download ZIP** packages only the checked files, including open edits. It accepts up to 100 files and 128 MiB in total. The archive uses portable names and numbers duplicates. If a file cannot be exported, the download stops so you can fix the selection. Project memberships, connections and version history stay in the workspace.
- **Remove from workspace** checks the version you confirmed. If another window saved a newer copy, reopen the removal dialog to review it. **Undo removal** restores the file and its embedded attachments.
- **Ask about files** prepares a new private Chat draft with the selected files. Review the chips above the message and remove any file you do not want to include. Sending reads current editor content and can save pending edits locally. The offline assistant uses simple rules. With a connected model, the selected provider receives the prompt, conversation and allowed context. Links under a local reply reopen the attached files in their current state. They identify attachments and do not verify individual claims.

Copies and ZIP downloads can include edits in a workbook open inside a presentation, even if you have already closed the presentation tab. The original file and its version history stay as they were. If two windows have different versions, Home uses the saved version for an unedited tab. When the versions conflict, download your draft from its own tab before reopening the newer file. For an embedded file, use its tab to save a separate copy.

The library lives in this browser profile. Download important files before clearing site data. See [storage and network use](../../PRIVACY.md#ooxml-office-suite-viewersoffice-suite-the-github-pages-site-and-the-desktop-app) and [assistant configuration](ai-config.md).

## Check a phrase in a reply

Select a short phrase in an answer and choose **Find in attachments** below it. You can also
type a different phrase in the dialog. For example, look for `workshop` and open the result
on slide 3 to check the supplies. **Escape** returns to the reply.

The search runs on this device without sending another message. It checks the saved file
versions attached to that reply, skipping files that have changed or are no longer available.
It uses the same [search limits](#what-search-reads) as Home. A matching phrase shows where
the words occur. Read the surrounding text to check the claim.

## Import an editable copy

Use **Open file** or drop files on Home. Office opens native files directly. When conversion is needed it shows the proposed name and warnings. Choose **Import converted copy** to keep that copy in the local library. Cancelling skips the file and continues the batch. Keep the original for features that may change or disappear.

Before importing, choose **Preview converted text** to inspect up to twelve short lines from the proposed copy. Look for the first heading of a report or check whether a part number still starts with a zero. The preview omits layout and pictures. It runs on this device, creates no file and stops when you hide it or close the dialog.

For a PDF, open **Conversion notes** when shown to see which original pages need checking. Identical notes share a list of page numbers. On a multi-page PDF, enter **First page** and **Last page**, then choose **Update copy**. Office converts that range again and refreshes the file name, notes and preview. Use the same number twice to keep a single page. For example, choosing page 3 of `Minutes.pdf` gives `Minutes (page 3).docx`. A page range can change the working links and repeated headers. Check the result before sharing.

| Input                                   | Destination and limits                                                                                                                                                                        |
| --------------------------------------- | --------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `.doc`, `.rtf`, `.odt`, `.ott`, `.fodt` | Word document. Check layout and objects. A supported legacy VBA project needs a macro-enabled copy.                                                                                           |
| `.pdf`                                  | Word document, up to 250 pages. Use an unprotected PDF. Scanned pages without a text layer can remain pictures.                                                                               |
| `.csv`, `.tsv`                          | Excel workbook. Formula-like text stays literal. Check dates, identifiers and numbers. Up to 4 MiB, 100,000 rows, 16,384 columns and 250,000 fields, with at most 32,767 characters per cell. |
| `.ods`, `.ots`, `.fods`                 | Excel workbook. Check formulas and formatting.                                                                                                                                                |
| `.xls`, `.xlsb`, `.xla`                 | Excel's binary importer chooses a suitable Office package and checks add-in and macro compatibility.                                                                                          |
| `.ppt`, `.odp`                          | PowerPoint presentation. Legacy macros stay in the original. OpenDocument support covers simple text frames.                                                                                  |

The local picker accepts files up to 32 MiB. Cloud storage, connected folders, assistant uploads and the desktop shell have their own entry points. See [suite integration](integration.md) for their boundaries.
