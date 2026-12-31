<div align="center">

# OOXML Office

**An open-source Microsoft Office alternative for the browser and desktop. Edit local files, review AI drafts and collaborate in OpenTeams.**

[**Open the app**](https://christophervr.github.io/ooxml/) &nbsp;&middot;&nbsp;
[**Suite overview**](../../.github/README.md#ooxml-office-the-whole-suite-in-one-app) &nbsp;&middot;&nbsp;
[**Workspace guide**](../../docs/suite/workspace.md) &nbsp;&middot;&nbsp;
[**Integration and limits**](../../docs/suite/integration.md) &nbsp;&middot;&nbsp;
[**Desktop**](../../desktop/README.md)

[![Office Home with four blank file types and four editable templates](../../docs/releases/latest/assets/office-home.webp)](https://christophervr.github.io/ooxml/)

</div>

`ooxml-office` is the deployable application shared by the integrated suite, the standalone PWAs and the [desktop build](../../desktop/README.md). It mounts the real editors directly, with no demo iframes, and owns only the wiring: document sessions, the shared profile and theme, Teams integration and the assistant. Format logic stays in [`ooxml-core`](../../src/core#readme) and reusable controls in [`ooxml-ui`](../../src/ui#readme). It is a private package, not an npm library.

## Work with the document, with or without AI

Open a Word report, an Excel model, a PowerPoint deck or a Visio drawing in its own tab. Each editor uses the file's layout and formatting and saves editable Office files. Check [format support](../../docs/project/parity-checklist.md) for complex documents.

In Chat, attach just the files you want to discuss. Ask for a briefing based on a sheet, then check the draft's text, formulas, rendered slides or process steps before saving. For existing files, review the proposed replacements, select the edits to keep and undo them if needed. [Set up a model](../../docs/suite/ai-config.md) or try the rule-based offline preview. See [what the provider receives](../../PRIVACY.md).

## Three ways to open it

Choose **Open file** on the start screen to go directly to an editor. **Settings > General > Show the start screen** controls future browser visits.

- **Open workspace** brings you to Home. Create a blank document or choose one of eight editable templates. Group related files in projects, look inside their saved copies and jump to a matching paragraph, cell, slide or shape. Select several files to download a ZIP or prepare a private question in Chat. **Assistant** in the title bar opens the assistant beside an editor.
- **Explore the apps** links to the [Word](../docx#readme), [Excel](../xlsx#readme), [PowerPoint](../pptx#readme), [Visio](../visio#readme) and [Teams](../teams#readme) guides and demos. In a package preview these links open the standalone apps instead.
- **Documentation** opens the [manuals and developer guides](https://christophervr.github.io/ooxml/docs/).

The suite and the standalone apps share local profiles and documents when served from the same origin. Install them from the account menu or the browser's install command. The look of every page follows [the pages design system](../../docs/suite/pages-design.md).

The start screen and the sidebar link to the [sample files](../../samples/README.md): the gallery at [`/ooxml/samples/`](https://christophervr.github.io/ooxml/samples/) opens a sample in its editor through `?sample=<id>`. The desktop app ships without the samples.

## Run it

From the repository root:

```sh
bun install
bun run build:suite    # core, UI and suite bundle into suite-dist/
bun run preview:suite  # serves it, by default on port 8123
```

## Status and limits

Profiles separate local libraries in this browser. They provide no sign-in or access control. Download a copy before clearing site data. Downloads include open edits. A [project ZIP comparison](../../docs/suite/workspace.md#compare-two-deliveries) reads saved files on this device. You can check text and chart value changes and choose which copies to import. The comparison and its file digests stay in memory.

Imports that need conversion show a prompt before the converted copy is stored. Keep the original for features the copy might lose. Hosts can configure cloud storage and live updates. See [integration and limitations](../../docs/suite/integration.md) and the [parity checklist](../../docs/project/parity-checklist.md).

When Version history is enabled, a save that cannot keep the previous version leaves the edits open and reports the failure in **Office errors**. Retry the save without closing the editor.

## Privacy and network use

The suite uses the editors, so their privacy notes apply. On top of them: the assistant is offline by default and talks to a provider only when the user or the deployment's [`ai-config.json`](../../docs/suite/ai-config.md) selects one; OneDrive is off unless the host configures it, and following open files (`live`) is off unless the host turns that on too; Settings > Fonts chooses Google Fonts (the default), your own font server, or no downloads; and the installed app checks its own origin for updates. Every request is listed in [PRIVACY.md](../../PRIVACY.md#ooxml-office-suite-viewersoffice-suite-the-github-pages-site-and-the-desktop-app).

Word, Excel and Visio keep AutoRecover copies in the profile's local library when enabled in File > Options > Save. Each copy belongs to one library file and stays on this device.

## License

[Apache-2.0](../../LICENSE).
