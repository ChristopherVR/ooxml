# OOXML Office application

The suite mounts the real Word, Excel, PowerPoint, Visio and OpenTeams components in one application. `viewers/office-suite/src` owns host UI and framework wiring; `src/ui/src/suite` owns browser document persistence. Office parsing, editing and serialization remain in `src/core`.

## Account and workspace UI

The app header contains a native popover account manager, app launcher, search and shared assistant. The account manager edits the local display name, optional contact email and job title, photo, and workspace label. Teams receives the same stable user id and display name. Email and photo remain local. If a replacement photo cannot be read, the dialog keeps the existing preview and lets you pick a photo again. Additional local profiles use separate document databases, favourites, projects and Teams workspace ids. Creating or switching workspaces saves open editors before reloading. Office saves a new profile and its selection together; if this fails, the form keeps the name for retry without adding a duplicate profile. The default profile preserves the previous library and Teams identity. When the host configures OneDrive (or a custom cloud with a file provider), the account manager also lists it under **Connected services**, which links or unlinks it through the same sign-in as File > Open ([OneDrive integration](onedrive-integration.md#integrated-office-suite)).

Local profiles are organizational conveniences, not authentication or authorization boundaries. No Microsoft sign-in, organization membership, verified email or SharePoint permissions are implied. The hosted preview's access control is separate from the app's local profiles. Appearance currently remains a browser-wide preference.

`node scripts/suite/suite-profile-check.mjs` checks editing/persistence, photo controls, Teams identity, saved changes across profile switches, separated libraries, favourites, the launcher, mobile search and responsive account menus.

## Implemented workflows

The [workspace guide](workspace.md) walks through a project across all four editors. The browser starts with **Open workspace** or **Open file**. Turn off **Settings > General > Show the start screen** to go straight to Home.

- Browse a OneDrive (Recent, My files with folders, search) from the **OneDrive** workspace view
  and open native DOCX, XLSX, PPTX and VSDX from it or from sharing links through one
  host-configured connection (optional `signIn`, `signOut` and `account` hooks in
  `ooxmlOneDriveOptions`; see [OneDrive integration](onedrive-integration.md#integrated-office-suite)). Native and suite Save checkpoint local edits before updating the connected cloud
  item. Pending cloud state survives failed saves and reloads. Concurrent independent edits are
  combined automatically using the common baseline and latest cloud file, then the editor adopts
  the saved combined result. Unsupported overlaps retain both versions and offer explicit recovery.
  Connected-file Share uses explicit OneDrive link permissions. Microsoft
  authentication must be provided by the host; there is no bundled registration or simulation.
  See [OneDrive integration and package reference](onedrive-integration.md) and
  [testing and real-account acceptance](onedrive-integration.md#testing).

- Import native DOCX, XLSX, PPTX and VSDX files into one IndexedDB library. One persistent document id maps to one live editor tab. Tabs preserve edits while switching applications. Save and Download serialize the current editor model.
- Create blank documents, workbooks, presentations and drawings or start with one of eight templates. The suite builds each one through the product engines. Its tables, formulas, charts and connectors remain editable.
- Select files in the list or grid. Favourites and Projects hold local IDs in the current profile. A file can belong to several projects. **Download ZIP** exports up to 100 selected copies including unsaved edits, with a 128 MiB total limit. **Make a copy** starts a new local history. **Rename** changes the saved display name and leaves unsaved content in the editor.
- Search file names from the local metadata. **Search inside saved files** and **Preview saved file** read saved bytes on demand in a worker. They do not start editors or fetch remote documents. An excerpt opens at its location when the editor can resolve it and the saved revision still matches a clean session. See [search limits](workspace.md#what-search-reads).
- If a new file cannot be saved to the workspace, stay on the current screen and retry Create.
- If Office cannot read or save a selected file, **Office errors** tells you to choose it again. Office continues with the other files. Supported [local conversions](workspace.md#import-an-editable-copy) require confirmation before storing a new Office copy. Unsupported extensions are reported before saving.
- If opening a saved workspace file is interrupted, Office errors tells you to reopen it from Home without removing the file.
- Connected-folder search keeps the files it could read and reports both a scan limit and skipped items if both affect the results. A complete refresh clears the warnings.
- If Office cannot read or save the favourites list when you select a star, existing favourites stay saved. Office errors tells you to try the star again.
- Version history keeps download errors in the dialog, including an interrupted local storage read. Retry downloads the same earlier version without changing the current document.
- Share a local document reference in Teams, reopen it in its existing editor and return to the captured channel. Local channel links point to the same saved document. Download actions are intercepted by the host so they return file bytes, not the launcher HTML. Pinned file tabs use the same opening contract.
- With a configured Teams server, upload through its authenticated storage endpoint and save edited documents as new channel copies. Existing remote attachments are imported as local copies; they are never silently overwritten.
- Open native Office packages from a parent's `embeddings` directory. Saving updates child and parent atomically, with revision checks. Reopen a child after its parent changes. Binary OLE containers are offered for download only. If preparing an embedded copy or downloading an embedded file fails, the dialog explains the failure and lets you retry. Updating a chart workbook does not regenerate every external chart cache or object preview.
- Open **Chat** from the sidebar or **Assistant** in the title bar beside a document (on Home the ask box starts a chat). Conversation history supports search, pinning, renaming and deletion when the host enables history. **Ask about files** creates a private draft with the selected files. The conversation stays in the current profile, and links below a local reply reopen its attachments. These links identify the files attached to the request. They do not attribute claims to individual passages.
- Attach files or a whole project explicitly (and optionally the current Teams conversation), or ask about the selection in the open file; replies link to the places they cite (see [What a question is about](ai-config.md#what-a-question-is-about)). The assistant reads current saved editor content and replies in Markdown; anything it wants done travels in one fenced `ooxml-actions` block that becomes cards. Edit cards propose bounded edits: Word text, basic formatting and paragraphs added or deleted, workbook cells, rows, columns, sheets and formats, PowerPoint runs and Visio shape text (see [What a reply can change](ai-config.md#what-a-reply-can-change)); applying one updates all targeted documents atomically, and Undo restores the prior snapshots if no intervening edit occurred. Create cards build a new Word document (title, headings, paragraphs, bullet and numbered lists), workbook (sheets of values and formulas) or deck (title slide and bulleted slides with notes) through `ooxml-core` and open it in a tab. AI proposals for embedded documents are read-only; use the editor for parent save-back.
- Work in **Simple view**, the suite's default layout (the button on the document command bar or Settings > View > Layout switches it; the standalone editor packages are not affected and show their full ribbon by default). It holds each app's ribbon back and leaves one short bar over the document: the file name, Save, undo and redo (enabled as each app's history allows), font family, size, bold, italic, underline and alignment for the selection in Word and Excel (in an **Aa** popover on narrower screens), the slide or page in view with previous and next in PowerPoint and Visio, the other file commands in a More menu, and a focus button that hides the workspace around the document. **Show ribbon** returns to each app's own ribbon; there the suite adds no row of its own: the saved state, **Simple view** and a More menu with every file command (Save, Rename, Make a copy, Download, Embedded files, Versions, Share in Teams) sit at the right end of the tab strip. The choice is one suite setting and applies to every open document at once: nothing reloads, so unsaved edits, the selection and the undo history stay (PowerPoint rebuilds only its chrome, through the viewer's `setShowToolbar`). Simple view also puts `data-office-look="cards"` on the page, so all four editors float their panes, canvas and tabs as rounded cards with the same gaps (flat below 768px); the ribbon layout keeps the flat Office chrome. Formatting beyond the bar: PowerPoint keeps its Properties pane beside the slide (close it there; right-click, Format brings it back), Visio shows its own Mini Toolbar over selected text, and every app keeps its context menus and shortcuts. Use **Show ribbon** for styles, insertion and the rest of the ribbon commands. Word page thumbnails and PowerPoint slide thumbnails have separate switches in Settings > View. With the ribbon on, each app keeps Office's own ribbon options: Word, Excel and Visio collapse to the tab row from the chevron at its right end, and PowerPoint has Ribbon Display Options there (Always show Ribbon, Show tabs only, Full-screen mode; Ctrl+F1 or a double click on a tab switches between the first two). In the suite, PowerPoint's Full-screen mode is Simple view, since Simple view is the full-screen layout with a command bar. The suite remembers PowerPoint's choice between the first two for every deck (Settings > View > Layout > PowerPoint ribbon shows the same setting); Word, Excel and Visio keep their collapse state per open document. The bar drives the editors through their public APIs only (`getToolbarProps` in Word and Excel, the viewer instance in PowerPoint, the controller in Visio); it is suite chrome (`viewers/office-suite/src/document-bar.js`, `site/workspace-simple.css`) and the standalone editor packages look the same as before.
- Light, Dark and System appearance plus eight accent themes. Preferences persist; the host updates open editors and Teams. Document page colours remain document content.
- Settings such as language, layout and reduced motion apply immediately. If the browser cannot save them, Settings shows a retry button and warns that reloading may reset them.

## Build and verification

`bun run build:suite` builds core, shared UI and a self-contained `suite-dist` application. `bun run preview:suite` serves that application, including its standalone PWA routes. It does not include the viewer documentation or framework demo sites. Desktop builds consume `suite-dist` through Tauri.

To test the complete site locally, including links such as `/docx/` and all viewer demos, build core and shared UI first, then run:

```sh
node scripts/suite/build-pages.mjs
node scripts/suite/preview-site.mjs 8123 pages-dist /ooxml/
```

Open `http://localhost:8123/ooxml/`. The preview preserves the published asset base and redirects short links such as `/docx/` to `/ooxml/docx/`, so documentation navigation and framework demo assets resolve as they do on GitHub Pages.

The preview also rewrites this site's absolute GitHub Pages URLs in served text assets to local paths. Demo iframes, full-screen links and documentation links stay on the local server, including links generated by compiled JavaScript. External destinations such as GitHub repositories retain their original URLs. Build output is unchanged.

With that preview running, `bun run test:demos` checks all 23 built framework demos across Word, Excel, Visio and PowerPoint, plus the ten built Word and Excel native compositions. It opens each demo route without a framework query, exercises edits or slide navigation, switches themes and checks content preservation and browser errors. Set `DEMO_URL` to test another site base. Run each viewer's building-block and theme Playwright specs as well: those check native compositions, permissions, focus, drafts, disposal and theme inheritance in more detail, including Visio's separate native harness.

`bun run test:suite:simple-view` checks the default layout (the bar, the More menu, slide navigation, the ribbon coming back without a reload, the remembered PowerPoint ribbon mode); the other suite checks start in the ribbon layout through `scripts/suite/suite-check-init.mjs`, because they press its controls. Run `bun run test:suite` against the preview URL (default localhost:8128, override with `SUITE_URL`; the preview above listens on 8123, so set `SUITE_URL` to match it). The browser check uses actual editors and round-trips downloaded files. Only the external AI provider is stubbed; it asserts the supplied Word and Excel context, applies a proposal and undoes it. Unit tests cover package preservation, missing embedded targets, atomic storage conflicts, presentation text edits and Teams host events.

`bun run test:suite:requests` (default `SUITE_URL` http://127.0.0.1:8123, the preview's port) reads the request list of the start page, the home, each product landing page and New in each app: the page links one stylesheet, the landing pages load neither the Teams core nor the package tooling, and New loads neither the automation bundle nor the SmartArt definitions. The build serves the shell styles in `site/` as one content-hashed `shell-<hash>.css` (`scripts/suite/shell-css.mjs`); `themes.css` also stays on its own for the docs hub and the not-found page.

The other browser checks run against the same served build (`SUITE_URL`), each with a `bun run test:suite:<name>` script: `profile` (accounts and workspaces), `regressions`, `files` (connected folders), `search`, `rename`, `download`, `drawer`, `keyboard-close`, `errors-focus`, `save-focus`, `review` (proposal cards and review in the document), `pptx-chart` and `visio-presentation`. `bun run test:suite:onedrive` runs the OneDrive check, and `bun run build:suite:desktop` builds the desktop variant, which leaves out the samples.

## Boundaries

Ordinary imported files are local to the current browser/WebView profile. A host-configured OneDrive
connection can explicitly open and save native Office files to their cloud item; local profiles
still do not imply Microsoft account access. Multi-device chat/calls require a configured Teams
sync/signaling server and appropriate TURN configuration. Office document coauthoring is not wired
to suite cloud identities. The suite preserves conflicting versions and offers recovery choices;
it combines supported independent snapshot edits during Save, and with `live` also while the file is open
(see [Live changes](onedrive-integration.md#live-changes)), but it does not use Microsoft's coauthoring protocol.

The assistant is governed by deployment configuration: `ai-config.json` beside the app (or `globalThis.ooxmlAiConfig` from a host) chooses the providers and models (Anthropic, OpenAI, GitHub Models, Azure OpenAI, Gemini, Mistral, Groq, DeepSeek, xAI, Together, Fireworks, Perplexity, OpenRouter, Ollama, LM Studio, an organisation gateway or any OpenAI-compatible endpoint), whether users may add their own, which features are on, the context and history limits and the instructions every request carries; the UI only offers what it allows. See [configuring the assistant](ai-config.md). Replies stream and can be stopped; regenerating keeps the earlier reply as a version. Users reference open tabs and library files with `@` or Attach. Proposed edits show a before-and-after diff and can be applied one by one; every save and assistant edit keeps the replaced bytes as a version (Versions in the command bar, or the file menu), which can be restored or downloaded. Keys a user enters stay in the tab's session storage only and are cleared when it closes. Until a model is connected, an **offline preview** answers from simple rules on the device; it says so in every reply, describes attached files from their real content, drafts sample files and can title-case an attached document or deck, so the whole flow can be tried without a key. Context is bounded by the policy's context limit (`limits.maxContextChars`), shared across attached files: Word paragraph by paragraph, Excel every filled cell of every sheet, and Teams 50 current-channel messages. The application never executes model-generated code or silently posts AI output to channels; nothing is written until the user presses a card's button.

Unsupported Office features remain governed by each editor's compatibility diagnostics. No Office parity or universally lossless export is claimed. Native file associations, OS save dialogs, signing, notarization and updates remain desktop release work. Windows and macOS use the same application bundle; macOS packaging must run on a Mac.

## Visual references

The interface follows Microsoft's document-oriented navigation, restrained surfaces, compact commands and persistent side panes, with original icons and OOXML branding:

- [Microsoft 365 start-page reference](https://learn.microsoft.com/en-us/microsoft-365/document-collaboration-partner-program/)
- [Editing files within Teams](https://support.microsoft.com/en-gb/teams/files/edit-a-file-in-microsoft-teams)
- [Fluent typography](https://fluent2.microsoft.design/typography/)
- [Fluent layout](https://fluent2.microsoft.design/layout)

OOXML Office is independent of Microsoft.

## Application package and installation

`viewers/office-suite` is the private workspace package `ooxml-office`. This is the application source used by the web and Tauri builds, not a demo wrapper or another Office logic library. It is not published to npm. Standalone app entry points are generated from the same source; each has a distinct manifest id and install scope under `apps/word/`, `apps/excel/`, `apps/powerpoint/`, `apps/visio/` and `apps/teams/`. They use one profile identity, library and theme preference on the same origin. Their app launcher links back to Office or the other standalone apps.

The service worker registers a few seconds after the page loads. It precaches the shell and the workspace's startup code, and saves every other generated resource (an editor, a language, a dialog) the first time a window loads it, so an app opened once also opens offline; the page tells it which files it loaded before it took control. It does not cache arbitrary network traffic, account endpoints, assistant calls or Teams server data. Installation requires a secure origin, and offline availability starts after initial asset caching succeeds. A new version copies the files whose bytes did not change from the previous version's cache instead of downloading them again, and installs only when every file it needs matches the build's recorded hashes (otherwise the working version stays and the next update check tries again), then takes over at once; open windows keep the code they already loaded until they reload, and keep loading the rest of their own version's files from its cache, which is deleted once no window runs it. Offline chat remains local; this does not make network services available offline. The account menu provides installation guidance for browsers, including Safari on iOS. Desktop WebViews retain their bundled assets without depending on PWA installation.

General Teams attachments use a separate profile-scoped binary store. PDF, image, archive and extensionless files can be sent and downloaded, up to the existing 32 MB limit per file. Native Office files still open in the integrated editors. Passive image/audio/video formats have an inline preview; other formats download. Original filenames are preserved separately from unique server storage keys.

PowerPoint's plain DOM and body-mounted dialogs inherit one suite palette. Global shell controls explicitly exclude PowerPoint descendants. The Options theme choice inherits the Office theme; appearance is controlled from the suite header. Presentation creation no longer imports the unrelated combined automation entry first, and editor loading starts alongside document creation or on pointer/focus intent. Live document tabs are retained when switching apps.

`node scripts/suite/suite-regression-check.mjs` verifies attachment bytes/names after reload, composer focus and emoji insertion, phone overflow, stable navigation width, light/dark PowerPoint settings, dialog cleanup, properties field bounds, distinct manifests and offline app reopening.

## Workspace, storage and tab actions

Hosts can replace the suite's cloud connection with `ooxmlCloudOptions`, or customize the
existing `ooxmlOneDriveOptions` client, per-format mergers, sharing choices and conflict UI.
The same `DocumentStorage` and provider-neutral save session work with all four editors and
their framework packages. See [custom storage integrations](storage-integrations.md) for the
provider contract, a REST adapter example, configuration options and acceptance checks.

The account avatar opens profile and appearance controls. The workspace switcher selects a local workspace; the sidebar ellipsis manages storage and connected folders. Phone and standalone layouts expose the same storage controls above the file list. If a connected folder cannot be searched, the results show how to retry or reconnect it and still include matches from other folders. After you select a file, Office looks for its existing workspace copy before creating one. If that lookup or the copy's initial save is interrupted, select the result again to retry.

Search waits briefly after typing and searches connected folders asynchronously. Aborted/stale requests cannot replace newer results. Searches match filenames and relative paths, not file contents. Traversal is capped at 5,000 files, 20,000 entries and 40 levels per connected folder, with truncation/access issues shown in the UI. At most 100 disk matches render at a time. There is no unrestricted disk crawler or OS-wide index.

Browsers supporting the File System Access API retain chosen directory handles per local profile, subject to browser permission renewal. Others offer a selected-folder/file snapshot that lasts for the current page session. The desktop app uses a native folder picker and background Rust scan, and can reveal known sources in Explorer or Finder. Browsers do not expose an absolute disk path or a native reveal action. Imports through the ordinary upload input cannot recover their original source path.

Disk results import an editable workspace copy; saving does not overwrite the source file. File actions expose its location, download, and removal from the workspace. Removal deletes the app copy and cached embedded children transactionally, with immediate Undo. Original files stay on disk. Tabs support middle-click and context actions to close, close others, close to the right and close all documents. Edited tabs save before closing; unchanged tabs check the saved version. If storage interrupts that check, Office explains why the tabs stayed open. Retry the close action when storage is available. The Teams tab can also close while retaining its conversation/draft state.

The open tabs are remembered per profile and app (`src/open-tabs.js`, `src/restore-tabs.js`): each window keeps its own in `sessionStorage`, and the one window that holds the `ooxml-suite-tabs-…` Web Lock also writes the profile's entry in `localStorage`, which the next start reads. Restored tabs are document records without an editor until they are chosen.

`scripts/suite/suite-files-check.mjs` checks the distinct menus, connected-folder enumeration, stored folder identity, stale search results, source preservation, remove/undo and tab edits. It uses generated OPFS handles for the folder picker: native OS permission prompts and persisted real-disk handle renewal require platform testing. The test avoids deserializing OPFS fixture handles due to a reproducible Chromium crash unrelated to application code. Rust tests cover authorized-root checks, path traversal rejection and file scanning.
