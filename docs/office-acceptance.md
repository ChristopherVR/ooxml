# Native Office acceptance

Our writers claim that Word, Excel, PowerPoint and Visio open what we save without repair. Unit tests cannot show that, so a set of PowerShell scripts drives the real desktop apps through COM. Hosted CI runners have no Office, so these run on a self-hosted Windows runner by `.github/workflows/office-acceptance.yml`, weekly and on demand, and never from the main CI.

A Stable label for a feature (see [stability](project/stability.md)) requires a recent passing run of the product's acceptance scripts on this workflow.

## What runs

`scripts/office/office-acceptance.mjs <product>` runs the scripts of one product, records each script's result and writes `summary.json`. A script passes when `pwsh -File` exits 0 (they throw or `exit 1` on failure).

| Product      | Scripts                                                                                                                                                                                                                       | Also needs                                             |
| ------------ | ----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- | ------------------------------------------------------ |
| `word`       | `src/core/scripts/docx-word-acceptance.ps1`, `docx-word-chart-acceptance.ps1`, `docx-word-corpus-reopen.ps1`, `shared-picture-native-acceptance.ps1`                                                                          | Excel (charts, picture workbook)                       |
| `excel`      | `src/core/scripts/xlsx-excel-acceptance.ps1`; `scripts/office/xlsx/xlsx-pivot-acceptance.ps1`, `xlsx-slicer-acceptance.ps1`, `xlsx-sparkline-acceptance.ps1`, `xlsx-print-acceptance.ps1`, `xlsx-print-format-acceptance.ps1` | print checks: `pdfinfo`, Python with pypdf and PyMuPDF |
| `powerpoint` | `src/core/scripts/pptx-classic-chart-acceptance.ps1`                                                                                                                                                                          | Excel (Edit Data workbook)                             |
| `visio`      | `scripts/office/visio/record-visio-new-drawing.ps1`, `record-visio-size-position.ps1` (fixtures from the matching `create-visio-*-fixtures.ts`)                                                                               | Visio                                                  |

Not wired:

- The other `scripts/office/visio/record-visio-*.ps1` and `record-xlsx-*.ps1` scripts record what the real app does, to capture reference values by hand; they have no pass or fail result. The `xlsx-pivot-*-oracle.ps1` scripts likewise only emit oracle data.
- `e2e/pptx/native/*.ps1` (chart title and label checks, animation renders, clipboard) need an artifact folder produced by the PowerPoint browser suite or a manual step, with no generator that fits this runner yet.
- `scripts/office/word/check-word-*-exports.ps1` compare exports against a reference folder that must be supplied.
- `src/core/scripts/docx-word-cell-float-probe.ps1` records where Word draws floating objects in table cells and floating charts (`src/core/docx/__fixtures__/cell-floats/word-positions.json`), like the other Word layout probes; it has no pass or fail result.

A step is skipped, with a notice, when a program it needs (`pdfinfo`, `python`, another Office app) is missing. A whole product is skipped when its COM class is absent (typically Visio). Pass `--require` to make a missing app a failure.

## Before registering the runner

The repository is public, and a runner registered on it is reachable by more than this repository's workflows: a pull request from a fork can add its own workflow that asks for the labels `self-hosted`, `windows` and `office`, and it runs under the `pull_request` event before anyone reviews it. A repository-level runner has no setting that keeps such jobs off it. So do not register the runner until all of these hold:

- **Approval for every external contributor.** Settings, Actions, General, "Approval for running fork pull request workflows from contributors": choose "Require approval for all external contributors". A fork's workflow then waits until a maintainer approves the run, after reading what it runs. Approve only runs whose workflow files are unchanged or reviewed.
- **An ephemeral runner in a disposable VM.** Register with `--ephemeral` (or a just-in-time configuration), so the runner takes one job and unregisters, and revert the VM to a clean checkpoint after every job, so nothing a job leaves behind (a scheduled task, a changed profile, a planted tool on `PATH`) reaches the next one. The checkpoint holds Office installed, licensed and past its first-run prompts. Whatever mints the registration token (a script on the host that calls the `generate-jitconfig` REST endpoint, say) runs outside the VM, and the VM never holds a token that can register runners or write to the repository.
- **A low-privilege account.** The runner and the interactive session run as a standard local user that is not an administrator, signed in to Office with an account used for nothing else, with no saved credentials for GitHub, npm, cloud storage or mail. The VM reaches the internet but not the host's local network or shares.

These are settings and machines only the maintainer can provide; nothing in this repository registers a runner.

## Registering the runner

1. A Windows 10 or 11 VM that meets the conditions above, with the desktop Office apps installed: Word, Excel and PowerPoint (Microsoft 365 Apps or Office 2019 and later) and optionally Visio. Open each app once, accept the licence prompts and sign in so no first-run dialog blocks automation. Office needs a licence for the machine or user; use one your organisation holds, and do not share the account outside the runner.
2. Install Git for Windows (the setup action uses its `bash`), PowerShell 7 (`pwsh`), Node 24 and Bun. For the print checks add Python with `pypdf` and `pymupdf`, and Poppler's `pdfinfo` on `PATH`.
3. Register a runner for the repository (Settings, Actions, Runners, New self-hosted runner) with the labels `self-hosted`, `windows` and `office`.
4. Run it in an **interactive session**, not as a service in session 0. Office COM automation fails or hangs without a desktop: sign in as the low-privilege user, enable automatic logon and start `run.cmd` at logon (a scheduled task "at log on" works). Disable the screen lock and sleep.
5. Keep the machine free of other Office windows while a run is going; the scripts refuse to start when a Word, Excel or PowerPoint process already exists. The workflow runs one job at a time (`max-parallel: 1` and a `concurrency` group).
6. `office-acceptance.yml` runs only on schedule and manual dispatch, never for a pull request. Any other job that reaches the runner comes from a fork's workflow, which the approval setting above holds for review.

## Running locally

```sh
node scripts/office/office-acceptance.mjs excel                 # one product
node scripts/office/office-acceptance.mjs all --out ./results   # every product the machine can run
```

Each script can also be run alone, for example `pwsh -File src/core/scripts/xlsx-excel-acceptance.ps1`; its header lists its options. The scripts run TypeScript through `bun`, so no build is needed. Close open Word, Excel and PowerPoint windows first.

## Results

The workflow uploads one artifact per product, `office-acceptance-<product>`, kept for 90 days, and writes a table to the job summary. It contains:

- `summary.json`: product, date, commit, runner, the installed Office apps with `version` and `build`, an overall `status` (`passed`, `failed` or `skipped`), `totals` (`passed`, `failed`, `skipped`) and one entry per script (`id`, `script`, `status`, `exitCode`, `durationMs`, `passed`, `failed`). Counts come from the script's "All N documents" or "FAILED:" line; a script without one counts as one pass or one failure.
- `run.log`: the combined output of the product's scripts.
- one folder per script with the files it generated (documents, workbooks, manifests) for inspection. The pivot, slicer, sparkline and print scripts write to their own temporary folder instead.

A failed run is a failed job. The scheduled run only reads the repository; it never publishes, tags or pushes.

## Recorded runs

Local runs of `node scripts/office/office-acceptance.mjs <product>` on a Windows workstation with Office 16.0 build 20527 (Word, Excel, PowerPoint and Visio), before the self-hosted runner is registered. The scheduled workflow replaces these once it runs.

| Date       | Product    | Commit      | Status | Passed | Failed | Skipped                                   |
| ---------- | ---------- | ----------- | ------ | ------ | ------ | ----------------------------------------- |
| 2026-10-29 | Word       | `ab769a453` | passed | 22     | 0      | 0                                         |
| 2026-10-29 | Excel      | `09976a614` | passed | 124    | 0      | 1 (`xlsx-print`: `pdfinfo` not installed) |
| 2026-10-29 | PowerPoint | `09976a614` | passed | 1      | 0      | 0                                         |
| 2026-10-29 | Visio      | `ab769a453` | passed | 2      | 0      | 0                                         |

## Native Office visual comparison

The shared renderers also have a manual Windows COM visual comparison workflow against installed
Microsoft PowerPoint. CI uses deterministic synthetic unit and browser fixtures; this tool neither
downloads Office nor depends on a remote rendering service.

### Capture contract

A manifest names a local presentation, one-based slide/shape indices, a shared SVG, and the output
width and height. Each case may override the root presentation. The capture script exports the full
native slide at the required density and records the authored shape frame; the comparison crops that
frame without translating, registering or content-cropping the image so both renderers use the same
viewport.

Native metadata includes source SHA-256, Office version, executable version and shape dimensions.
The shared capture records the Chromium version and SVG SHA-256; comparison refuses stale source
hashes. HTTP(S) loads are blocked (fixture images must be local data URIs) and fonts come from the
local machine. Close PowerPoint before running capture; the tool opens presentations read-only with
alerts suppressed. Successful visual capture is not evidence that Office opened without repair.

Metrics compare RGBA composited over white: normalized RGB mean absolute error, fraction of pixels
with a channel difference over 16, and foreground-mask intersection over union (any channel below
245). Blank images and mismatched dimensions are invalid. Cases with no declared threshold are
**measured**, never passed; difference images amplify error four times for inspection.

### Running visual comparisons

Run commands from the indicated package so Bun resolves declared dependencies. Replace the example
output directories with local absolute paths.

```powershell
# From src/core: generate shared SVGs and a manifest for the committed chart gallery.
bun scripts/native-visual/charts.ts D:/Temp/ooxml-native/charts
# From the repository root: export native slide images and capture metadata.
powershell -NoProfile -File src/core/scripts/native-visual/capture.ps1 -Manifest D:/Temp/ooxml-native/charts/manifest.json
# From e2e/pptx: rasterize shared SVGs in Chromium at 1x.
bun native-visual/rasterize.ts D:/Temp/ooxml-native/charts/manifest.json
# From src/core: compare and write comparison.json plus three-panel PNGs.
bun scripts/native-visual/compare.ts D:/Temp/ooxml-native/charts/manifest.json
```

Additional generators:

- `src/ui/scripts/picture-native-fixture.ts`: ordered effects, tile/offset/crop/rotation and a
  native baked artistic source when supplied.
- `src/core/scripts/chart-region-map-native-fixture.ts`: a local native geography cache paired with
  a shared map SVG (provider geometry is not checked into this repository).
- `src/core/scripts/generate-picture-reflow-native.ts`: picture-layout before/after decks and
  neutral drawings; `src/ui/scripts/native-smartart.ts` paints the drawings using the Word/Excel
  shared SVG renderer.
