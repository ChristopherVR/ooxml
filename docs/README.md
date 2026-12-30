# Documentation

Everything written about the repository lives here, grouped by product. The published guides are
at [christophervr.github.io/ooxml](https://christophervr.github.io/ooxml/docs/).

## Product docs sites

Each is a VitePress site (its folder is the site root), built into the Pages site under
`/ooxml/<product>/` by `viewers/<product>/scripts/build-pages.mjs`. Its `dev/` folder holds engineering
notes kept out of the build (`srcExclude`).

- [`docx/`](docx/): the Word site.
  - [`dev/compare.md`](docx/dev/compare.md): comparing documents with `ooxml-core/docx`.
  - [`dev/content-controls.md`](docx/dev/content-controls.md): content control templates.
  - [`dev/mail-merge.md`](docx/dev/mail-merge.md): the Word mail merge API.
  - [`dev/word-parity-handover.md`](docx/dev/word-parity-handover.md): Word and PDF parity handover.
- [`xlsx/`](xlsx/): the Excel site.
  - [`dev/compare.md`](xlsx/dev/compare.md): comparing workbooks with `ooxml-core/xlsx`.
  - [`dev/parity-status.md`](xlsx/dev/parity-status.md): the Excel parity status tracker.
- [`pptx/`](pptx/): the PowerPoint site.
  - [`dev/building-blocks.md`](pptx/dev/building-blocks.md): PowerPoint building blocks in every binding.
  - [`dev/shared-migration.md`](pptx/dev/shared-migration.md): the PowerPoint shared implementation migration.
  - [`dev/migration-provenance.json`](pptx/dev/migration-provenance.json): provenance data of that migration.
  - [`dev/native-visual-comparison.md`](pptx/dev/native-visual-comparison.md): comparing shared renderings with PowerPoint through COM.
- [`visio/`](visio/): the Visio site.
  - [`dev/connector-rounding.md`](visio/dev/connector-rounding.md): bounded open connector rounding.
  - [`dev/legacy-vsd.md`](visio/dev/legacy-vsd.md): the legacy VSD preview.
  - [`dev/metafile-conversion.md`](visio/dev/metafile-conversion.md): bounded Visio EMF conversion.
- [`teams/`](teams/): the OpenTeams site.
  - [`dev/area.md`](teams/dev/area.md): the `teams` area of `ooxml-core`.
  - [`dev/parity.md`](teams/dev/parity.md): the OpenTeams parity status.

## Office suite

- [`suite/`](suite/): the integrated Office application and its integrations.
  - [Use the Office workspace](suite/workspace.md) to create, search, organise and export files.
  - [Review the Office workspace](suite/workspace-review.md) for the changes to everyday tasks, remaining gaps and next priorities.
  - [`integration.md`](suite/integration.md): what the suite application owns and how it is wired.
  - [`ai-config.md`](suite/ai-config.md): configuring the suite assistant (`ai-config.json`).
  - [`storage-integrations.md`](suite/storage-integrations.md): custom storage integrations.
  - [`onedrive-quickstart.md`](suite/onedrive-quickstart.md): the OneDrive quick start.
  - [`onedrive-integration.md`](suite/onedrive-integration.md): the OneDrive storage and sharing reference.
  - [`onedrive-integration.md#testing`](suite/onedrive-integration.md#testing): testing the OneDrive integration.
  - [`office-addins-plan.md`](suite/office-addins-plan.md): Office add-ins and an Office.js-compatible runtime.
  - [`pages-design.md`](suite/pages-design.md): the GitHub Pages design system.
  - [`images/`](suite/images/): screenshots and diagrams the OneDrive guides use.

## Shared core areas

- [`shared/`](shared/): format-neutral areas and contracts every product uses.
  - [`agnostic-core-plan.md`](shared/agnostic-core-plan.md): the plan for a format-agnostic `ooxml-core`.
  - [`ooxml-ui-plan.md`](shared/ooxml-ui-plan.md): the `ooxml-ui` package.
  - [`collab.md`](shared/collab.md): the `collab` area.
  - [`embedding.md`](shared/embedding.md): embedding the editors in a host application.
  - [`mcp.md`](shared/mcp.md): MCP ownership and release order.
  - [`agent-edit-review.md`](shared/agent-edit-review.md): agent edits as a reviewable diff.
  - [`font-loading.md`](shared/font-loading.md): how the products choose and load fonts.
  - [`japanese-korean-terms.md`](shared/japanese-korean-terms.md): the Japanese and Korean terms, their sources and how to correct one.
  - [`pdf-export.md`](shared/pdf-export.md): PDF export for Word, Excel and PowerPoint.
  - [`email.md`](shared/email.md): e-mail import and PDF export.
  - [`reproducible-saves.md`](shared/reproducible-saves.md): reproducible saves and default theme fonts.
  - [`external-content.md`](shared/external-content.md): linked external content in Office and here.
  - [`vba.md`](shared/vba.md): the VBA project model, the macro run host and the macro Worker.

## Project

- [`project/`](project/): process and cross-product status.
  - [`releasing.md`](project/releasing.md): the automated release flow and native Office acceptance.
  - [`stability.md`](project/stability.md): the stability policy and product labels.
  - [`parity-checklist.md`](project/parity-checklist.md): the one list of open Office parity gaps.
  - [`parity-done.md`](project/parity-done.md): the parity items that are finished, with their evidence.
  - [`public-corpus.md`](project/public-corpus.md): the Word, Excel and PowerPoint public corpora for PDF and round-trip parity.
  - [`roadmap.md`](project/roadmap.md): what comes next.
  - [`performance-budgets.md`](project/performance-budgets.md): byte and work budgets.
  - [`security-lint.md`](project/security-lint.md): lint rules for the code scanning alert kinds, and their baseline.
  - [`browser-performance.md`](project/browser-performance.md): fast browser testing.
  - [`browser-support.md`](project/browser-support.md): supported browsers.
  - [`discord.md`](project/discord.md): the Discord integration.

## Releases

- [`releases/`](releases/): release posts (`<version>.md`) and, per major version, its folder with
  hand-written notes, showcase assets and the migration guide (`<version>/migration.md`).
