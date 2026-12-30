# OOXML Office workspace review

30 December 2026 · Product and engineering

**Make the project the easiest way to work across Office.** A good test is whether someone can find a cost in a presentation, correct its chart data, check a decision against the meeting notes and hand over an editable set of files. They should always know which files changed and how to recover the originals.

The biggest gap was between the editors. The previous Home offered a table sorted by modification date, a file name filter, stars and a choice of apps. It gave a new visitor little evidence of what they could make. A returning user who remembered a phrase but had forgotten the file name had to open likely documents one by one. Someone preparing a handoff had to rebuild the same group in each tool.

The strongest part of the suite is the work it can carry through an edit. A budget has formulas, a slide chart has an embedded workbook, and a process diagram has attached connectors. A screenshot can demonstrate appearance. Changing a value, reopening the file in a second context and inspecting the package demonstrates what a recipient can use. Make this the standard for each new workflow.

This review draws on inspecting the application, building the suite and exercising the workflows below. The priorities reflect product judgment. Usability studies and adoption data would help test them.

## What changed

| Task                             | Earlier experience                                                                                                   | Current experience                                                                                                                                                                | What to check                                                                                                                                                                     |
| -------------------------------- | -------------------------------------------------------------------------------------------------------------------- | --------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- | --------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| Get to work                      | The start page led to the workspace. Blank files and samples were separate paths.                                    | Open a file from the start page, skip it on return, or create an editable document from one of eight templates.                                                                   | Change the invoice quantity and reopen the workbook. Its total should still be a formula.                                                                                         |
| Return to a project              | Favourites held one mixed list.                                                                                      | Local projects group files by ID. A file can belong to several projects. A bookmark survives a project rename.                                                                    | Import two files into a project, rename it in another window and follow the bookmark.                                                                                             |
| Find a detail                    | The library matched file names.                                                                                      | Search within the current collection. Compare highlighted passages from saved files, then open a specific paragraph, cell, slide or shape.                                        | Search for `workshop` in Project update. Choose slide 3 without visiting slide 1 first.                                                                                           |
| Switch tasks                     | On a phone a long row of tabs could leave a file out of sight. Returning to the library reset the view after reload. | When tabs overflow, **Switch tabs** finds an open file by name and identifies unsaved changes. Each local profile remembers the file layout and sort order.                       | Type a partial name, open a tab with Enter and return to the original draft. Switch profiles and check that search terms have cleared.                                            |
| Edit quickly                     | Simple view exposed emphasis. Changing font and alignment meant opening more controls.                               | Find available file actions with **Alt+Q**. Word and Excel expose the active font, size, emphasis and alignment in Simple view. Narrow screens put the tools under **Aa**.        | Change part of a document, undo, and switch to the full ribbon without losing the selection.                                                                                      |
| Use a file in a different format | Several readers were available only through individual products or package APIs.                                     | The picker reads 13 more extensions. Review the name, warnings and converted text before saving. PDF page ranges have their own preview and conversion notes.                     | Cancel one file in a batch. The next should still be offered and the source files should stay intact.                                                                             |
| Ask about a set                  | Choosing files started in the assistant. Checking a phrase required finding each source again.                       | Select files on Home, check the attachments in a private draft and send deliberately. **Find in attachments** checks literal text against the same saved versions on this device. | Include one of two files with the same phrase. The other must stay out. A changed revision must be labelled and skipped.                                                          |
| Hand off the work                | Downloads were individual. Renaming a file could save outstanding edits.                                             | Make an independent local copy, rename without saving the draft, or export a selection as a ZIP. Review the ZIP on another device and create a project with independent copies.   | Change a workbook inside a presentation, rename the presentation and inspect the ZIP before saving. The download should contain the edit and the original should stay unchanged.  |
| Compare revisions                | With two deliveries, the recipient had to open likely files to see which ones changed.                               | Check the ZIP against one saved project, inspect changed text and deselect identical copies. Office keeps every existing local file.                                              | Change the workshop budget, rename an unchanged brief and leave an unsaved draft open. Review the selected files and confirm a second window cannot change the project unnoticed. |

### First visit

The earlier Home used roughly half a desktop screen for the welcome message, creation choices and prompt. Even an empty library showed column headings and filters.

![Earlier Home showing the welcome area, app grid and an empty table](images/office-home-before.png)

The new Home keeps the blank file actions visible. It uses the empty library to show actual starting points and a drop target. After the first file, the library takes that space. Templates remain in the sidebar and in each app view.

![New Home with direct opening, quick creation, editable templates and a drop target](../releases/latest/assets/office-home.webp)

### A project in use

Choose **Templates > Try a sample project** for the [repair workshop walkthrough](workspace.md#plan-a-repair-workshop). The five files connect an owner and date in the brief to decisions in the meeting notes, a budget, a presentation and a diagram. The project has a £350 budget, with £270 committed. Ask someone to find the source of that figure and revise it.

The [project test](../../viewers/office-suite/src/workshop-project.test.js) checks that the three committed costs match the chart values, changing one spreadsheet input updates the balance and the diagram keeps all six connector ends. Those are independent documents after creation. Publishing a changed figure still takes an edit to the presentation.

![The example project with four file types and a choice of which files to create](../releases/latest/assets/office-sample-project.webp)

![Project results with highlighted passages and controls for choosing another match](../releases/latest/assets/office-search.webp)

The [browser test for this handoff](../../e2e/a11y/office-workspace-integrity.spec.ts) puts `5800` in cell B1 of an embedded workbook and renames the presentation. It checks that the worksheet edits remain unsaved, returns to the presentation, downloads it and reads the new value from the embedded workbook inside the downloaded package. The recipient gets an editable number.

## Product decisions to keep

- **Use the real file from the beginning.** The templates use the same engines as files people bring in. A chart has data, the invoice has calculations and the diagram has connectors. Keep edit, save and reopen tests alongside every new template.
- **Show the boundary of a search.** Names are immediate. Looking inside files is an explicit, bounded scan of saved local copies. Keep partial reads and skipped files visible. Opening a result in a changed editor must preserve the current selection.
- **Let people check an answer.** An attached file identifies what the user supplied. A text match identifies where a phrase occurs. A person still needs to examine the surrounding material. Keep [review of proposed edits](ai-config.md#reviewing-proposed-edits-in-the-document) separate from sending a question.
- **Make the storage model visible.** A local profile organises data on this device. A bookmark contains an ID and grants no access. A ZIP contains file copies. A connected file keeps its own identity, permissions and conflict handling. Explain which copy an operation changes before it runs.
- **Keep the application and developer tools aligned.** Use the same public file readers and editing commands in Office, host integrations and [automation](../shared/mcp.md). Put a reproducible example next to each workflow so a developer can automate what a user can already verify by hand.

## Measured changes

The largest reduction is at the start screen. It now loads the workspace styles when someone chooses a destination. Home and Chat also load less JavaScript, even after adding project navigation, search and the gallery.

| First screen | Earlier bytes | Current bytes | Reduction | Earlier resources | Current resources |
| ------------ | ------------: | ------------: | --------: | ----------------: | ----------------: |
| Start        |        34,781 |        28,316 |     18.6% |                10 |                 8 |
| Home         |       100,492 |        95,707 |      4.8% |                24 |                16 |
| Chat         |       130,747 |       126,504 |      3.2% |                31 |                22 |

The comparison uses production builds of `40f099a5f3` and `1b9a997af3` with the same toolchain. Each screen opened in a fresh Chromium context at 1440 × 900 with an empty library, caching and service workers disabled, and external requests blocked. The totals count successful local resources once per path, measured 1.7 seconds after the network went idle. Text uses gzip level 9. Already compressed images and fonts use their file sizes. This measures payload size and excludes HTTP headers.

The [route measurement](../../scripts/perf/perf-budget-routes.mjs) also isolates JavaScript. Home fell from 76,472 to 63,952 compressed bytes, a 16.4% reduction. Across the entire build the compressed scripts shrank by 178,436 bytes, or 1.46%. Each blank editor loads fewer scripts and fewer bytes. These counts use distinct script paths.

| JavaScript by destination   | Earlier bytes | Current bytes | Difference | Earlier scripts | Current scripts |
| --------------------------- | ------------: | ------------: | ---------: | --------------: | --------------: |
| New Word document           |     1,464,650 |     1,407,911 |    −56,739 |             583 |             381 |
| New Excel workbook          |     1,197,662 |     1,136,702 |    −60,960 |             511 |             286 |
| New PowerPoint presentation |     2,565,800 |     2,516,894 |    −48,906 |             614 |             422 |
| New Visio drawing           |     1,067,804 |     1,025,688 |    −42,116 |             324 |             192 |
| Teams                       |       324,166 |       306,685 |    −17,481 |              67 |              48 |

The build now [groups scripts by when they are needed](../project/performance-budgets.md#the-suite-compiles-the-packages-from-source). A second pass costs about three seconds on this machine. We compared the graph before and after grouping. All 11,721 modules still loaded first through the same entry points, including workers. The resulting 1,602 JavaScript files under `suite-assets` had no circular static imports.

### How soon an edit appeared

We measured first edits in Chromium 161 on one Windows machine. A fresh browser context opened Home, activated a blank file with Enter and waited for Ready. In Word the test typed “Draft” on the first page. In Excel it entered 42 in A1, committed the edit and checked the formula bar after returning to A1. The clock ran from navigation through two animation frames after the edit was verified.

| First edit | Earlier median (range) | Current median (range) |
| ---------- | ---------------------: | ---------------------: |
| Word       |    583 ms (566 to 600) |    484 ms (482 to 501) |
| Excel      |    501 ms (485 to 609) |  433.5 ms (416 to 466) |

The test alternated the build order and the app order, with one warm-up and 20 measured runs per build and app. The viewport was 1440 × 900. Browser caching, service workers and external requests were disabled. The clocks include browser automation overhead.

The Word median fell by 99 ms and the Excel median fell by 67.5 ms. The gain came during editor startup. Reaching Home took slightly longer, rising from 96 to 104.5 ms in the Word runs and from 100 to 106 ms in the Excel runs.

### On a simulated phone connection

A second test opened Home at 390 × 844 with touch input and a device scale factor of 2. Chromium simulated a fourfold CPU slowdown, 50 ms of latency, 10 Mbps down and 2 Mbps up. A local HTTP/2 server sent text with gzip level 9. We kept the same edits, fresh contexts and alternating order, with one warm-up and 10 measured runs for each combination.

| First edit |      Earlier median (range) |      Current median (range) |
| ---------- | --------------------------: | --------------------------: |
| Word       |   3,495 ms (3,314 to 3,613) | 3,235.5 ms (3,161 to 3,456) |
| Excel      | 3,086.5 ms (2,952 to 3,776) |   2,940 ms (2,811 to 3,150) |

We timed a direct tap at the centre of the visible button. In an earlier trial the browser driver waited almost a second for the button to stop moving before it sent a tap. Recording the pointer events separated that wait from the time spent loading the editor. The Home buttons now stay in place while the icons respond to focus and hover.

The median time to reach Home went from 700 to 708 ms for Word and from 704.5 to 753.5 ms for Excel. The median time to the verified edit fell by 259.5 ms and 146.5 ms respectively. Both sets of results describe one machine. Real phones, keyboards and networks can behave differently.

### Which files changed

A separate check exported the sample project, imported it into a fresh workspace, reloaded its bookmark, searched all five saved files, opened each one and exported the project again. Each document matched its input byte for byte. This checks the unedited transfer path.

In a [second run with an edit](../../e2e/a11y/office-project-transfer.spec.ts), changing C4 from 135 to 140 and downloading the project without saving put £275 in C10 and £75 in D10. The downloaded worksheet retained both SUM formulas. The original workbook tab still showed unsaved changes. The other four files matched their inputs, including the £270 slide. The budget and the presentation have separate data.

In the final revision we saved the budget, edited the headline and balance on slide 3, and used **Properties > Data** to change the chart. The downloaded presentation showed £275 committed and £75 remaining. The chart and its embedded workbook both contained 140, 75 and 60. The other three files were unchanged. We imported this revised ZIP in a fresh browser profile and repeated the five-file transfer check. All five files matched the revision byte for byte.

We also opened the first ZIP and checked the revision with [Compare with saved project](workspace.md#compare-two-deliveries). In all three browser engines Office found three identical files. The budget showed changes in C4, D4, C10 and D10. Slide 3 showed £270 changing to £275 and £80 changing to £75. Importing the two selected files left the first five in their original project.

![The two revised amounts highlighted on slide 3](../releases/latest/assets/office-compare-slide.webp)

We opened an extracted copy of the portable preview in fresh Chromium, Firefox and WebKit profiles. We imported the first ZIP, searched for “workshop” and opened each file. After stopping the server, we reloaded the bookmark, searched and opened all five files again. The export matched the five original files byte for byte. The first text comparison of the revised budget and slides also worked offline. We imported only those two files and confirmed the five originals were still listed in their own project. We tested this with font downloads disabled.

We also upgraded a running workspace in Chromium. We saved a Word document as a favourite and left a second sentence unsaved. The earlier editor stayed open when the update arrived. After saving and accepting the reload, the same bookmark opened both sentences. The favourite, a search for the added words and the exported Word file all survived.

The package checks covered all eight templates, all five files downloaded from the sample project, four edited downloads and all four embedded workbooks. For the two Word edits, a browser changed a table cell, saved, reloaded and downloaded the file. Microsoft's [Open XML validator](../../scripts/ooxml-validate/Program.cs) accepted the 18 Word, Excel and PowerPoint packages using its Microsoft 365 rules. The [Visio validator](../../scripts/checks/validate-vsdx.ts) accepted the other three. These checks cover structure.

### What the desktop apps opened

We opened the generated files read-only in Microsoft Office 16 on Windows (build 20625). We also imported the original and revised ZIPs together. In Chromium, Firefox and WebKit, searching within the first project for £270 and within the second for £275 went directly to the correct slide. Each project excluded the other amount. The numbered copies in the second project preserved the file contents.

| Desktop app | What we checked                                                                                                                                                                                    |
| ----------- | -------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| Word        | Each of the six documents printed on one page and retained a repeating table header.                                                                                                               |
| Excel       | The revised workbook recalculated to £275 committed and £75 remaining. Both SUM formulas were present. The embedded worksheet held the same three costs as the chart.                              |
| PowerPoint  | All four decks opened with four slides and one editable chart each. Slide 3 in the revised deck had the correct amounts. Desktop PowerPoint chose £20 tick marks where the browser chart used £32. |
| Visio       | The three drawings exported to PNG and SVG. The workshop drawing retained all 13 shapes, including three connectors with six attached ends.                                                        |

The desktop checks found a case that schema validation could not catch. A generated drawing displayed correctly in Visio but stalled during SVG export because the page could inherit its own theme. New drawings give the page and the shapes separate styles. We repeated the export and compared PNGs of both templates and the workshop diagram with the earlier renderings. All three matched byte for byte. The change applies when creating a drawing and leaves existing files alone.

## Next decisions, in order

| Priority                                  | Problem and proposed change                                                                                                                                                                                                                                     | Acceptance test for the next release                                                                                                                                                                                                                                                                     |
| ----------------------------------------- | --------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- | -------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| 1. Make conversion losses inspectable     | PDF notes now group affected pages and a smaller range can be checked before saving. Extend this to individual shapes, formulas and pictures in OpenDocument files, with locations and a way to inspect the affected content.                                   | A scanned PDF, a mixed text and image deck and a workbook with unsupported formulas each identify what survived, what changed and where to check it. Cancelling leaves no derivative in the library. Reopening an accepted copy reproduces the reported result.                                          |
| 2. Scale search without weakening privacy | A search checks at most 100 eligible files and 128 MiB. Repeated scans are expensive in large libraries. Offer an optional, profile-specific local index, keyed by document revision, with a size estimate, clear control and a foreground fallback.            | Use a mixed library of 1,000 files. Compare results with a complete reference scan, including accented names, CJK text and hidden spreadsheet data. Modify, remove and restore files in another tab. Measure cold and warm response times and storage. With indexing off, keep no persistent text index. |
| 3. Make answers easier to verify          | Phrase lookup cannot establish that a paraphrase or calculation is right. Give a provider opaque references to allowed passages. Resolve them locally against the approved revisions, label unsupported claims and preserve the existing apply or discard step. | Try fabricated references, a changed file and a result built from two workbooks. Valid links reveal the contributing cells. Invalid references cannot open another file or reveal excluded content.                                                                                                      |
| 4. Inspect changes beyond text            | Project comparison finds exact copies and compares text at corresponding locations. A renamed file with changed content has no reliable match. Charts and layout need a visual check.                                                                           | Let a reader pair two files manually. Show chart values, pictures and moved sections for the pair. Test a workbook with changed formulas but equal results and two slide decks with reordered pages. Keep both originals.                                                                                |
| 5. Broaden everyday inputs                | Notes and lightweight text often precede a formal document. Add plain text and Markdown through a shared reader, then evaluate HTML tables against the existing document and workbook import paths. Expand format coverage only with representative files.      | Preserve headings, lists, code blocks and tables through a documented round trip. Keep external resources inactive during import. Make unsupported formatting visible before saving.                                                                                                                     |
| 6. Shorten repeated work                  | **Find a command** makes individual workspace and editor actions discoverable. People who regularly prepare a set of documents still have to repeat the same steps. Let them review and reuse a short sequence of commands.                                     | Select a project, find a passage and prepare an export using the keyboard. A repeated run previews affected files and revisions, asks before changing them and stops safely on a stale input.                                                                                                            |

For engine-specific gaps, use the existing [compatibility checklist](../project/parity-checklist.md). The [workspace guide](workspace.md) lists what the current file picker, search, preview and ZIP commands support.

## How to judge the next iteration

Run the same tasks with a new workspace and a populated one, on a desktop and a phone. Ask participants to create an invoice, locate a slide from a phrase, verify a claim and hand off the project. Record completion without hints, wrong files opened, time to the first useful edit and recovery after a failed save. Inspect the exported files independently. Treat any silent data loss, unexpected upload or change to an unrelated document as a release blocker.

Use the repository's [performance budgets](../project/performance-budgets.md) for script transfer and engine work. Measure time to an editable document separately. Download size alone cannot tell us how quickly someone finished a task.
