# OOXML Office desktop

**The OOXML Office suite as a desktop app: a private Tauri 2 shell around the same bundle and the same five editors the web build ships.**

This package (`ooxml-desktop`) is private and not published. It adds a few narrowly scoped native commands to the [Office suite](../viewers/office-suite/README.md): choosing a folder, reading and searching inside that folder, revealing a chosen file in Explorer or Finder, and saving a document back to the file it was opened from. There are no commands to delete files or to write one the user has not approved.

## Build

1. Install the Tauri prerequisites: Rust, plus WebView2 and the Windows compiler on Windows, or Xcode on macOS.
2. From the repository root: `bun install`.
3. From `desktop/`: `bun install`, then `bun run build`. The before-build step builds the core, the UI and the suite assets.

For development, build the suite once (`bun run build:suite` at the root), then run `bun run dev` here. `bun run check` runs `cargo check` on the Rust side.

Windows produces an NSIS installer; macOS produces an app and a DMG when built on a Mac. The output is under `src-tauri/target/release/bundle/`.

## Security model

- **Folders by consent.** A native folder picker must authorise each root in the running app; arbitrary paths, traversal and resolved links outside it are refused. Authorisation is renewed through the picker after a restart.
- **Files by consent** (`src-tauri/src/disk_file.rs`). The page can read a file only after the user picked it in the system's Open dialog or connected its folder, and can write one only after the user chose it in the Save dialog or answered Yes to a system question that shows its full path. Those dialogs and the list of approved paths belong to the Rust process, so a compromised page cannot approve a path for itself. Approval is per file and ends when the app closes. A path is compared with that list before the disk is touched, since on Windows even looking for a network path signs in to its server. It is then resolved again on each call, so a link swapped in later is refused. Files up to 32 MB are read. Only Office packages are written, under the extension the file already has; a write replaces the whole file through a temporary file beside it that is flushed and put in its place (on Windows the file keeps its own access rules), and only while the file is still the version the page read. Read-only files are left alone.
- **The window shows only the bundled app** (`src-tauri/src/navigation.rs`). A web or `mailto:` link opens in the system browser or mail client; navigating the window anywhere else, `file:` and `ftp:` addresses and new in-app windows (`window.open`) are refused.
- **One Content Security Policy.** The app carries the same policy as the published site (`scripts/checks/csp.mjs`), kept equal to `tauri.conf.json` by `scripts/checks/csp.test.mjs`.

## Privacy and network use

The shell has no updater, telemetry or plugins. It reads the files the user opens and lists the file names inside a connected folder so they can be found; nothing is sent. AI and remote Teams connections still need a network and a provider or server you configure. The operating system's WebView (WebView2, WKWebView) may send its vendor's own diagnostics under the system's settings. See [PRIVACY.md](../PRIVACY.md#ooxml-office-suite-viewersoffice-suite-the-github-pages-site-and-the-desktop-app).

## Status and limits

- These are unsigned development builds: no code signing, notarisation, automatic updates or file associations.
- Files live in the WebView's IndexedDB, separate from your browser profile. **Save** also writes the file a document was opened from, once you allow it. Files dropped on the window become library copies only. The app does not synchronise a cloud drive.
- Folder scans run on a background thread with bounded traversal. Search is by file name and relative path, not document contents or a system-wide index.

See [suite integration](../docs/suite/integration.md) for the supported workflows and remaining limits.

## License

[Apache-2.0](../LICENSE).
