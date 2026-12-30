# Contributing to ooxml

Thanks for wanting to help. Please read the [Code of Conduct](CODE_OF_CONDUCT.md) first. Found a security problem? Do **not** open a public issue: see [SECURITY.md](SECURITY.md). Questions and early ideas belong in [Discussions](https://github.com/ChristopherVR/ooxml/discussions) (Q&A and Ideas), or in the Discord server (see [docs/project/discord.md](docs/project/discord.md)); issues are for bugs and agreed feature requests.

## What belongs here

This repository publishes `ooxml-core`, `ooxml-ui`, `ooxml-mcp` and the viewer packages. `ooxml-core` holds all the logic behind the Office products, organised as **areas** under `src/core/<area>/`, each a subpath export (`ooxml-core/xml`). The DOM-only `ooxml-ui` (`src/ui`) holds the shared elements and the product editors (`ooxml-ui/<product>`). The viewers (`viewers/pptx`, `docx`, `xlsx`, `visio`, `teams`) keep only framework bindings, docs sites and standalone MCP packages, with their demos in `demos/` and browser tests in `e2e/`.

- Shared modern OOXML (units, colour, geometry, XML, OPC, DrawingML, charts, diagrams, maths, collaboration) goes in its own area.
- Format-specific code goes in `docx`, `pptx`, `xlsx` or `visio`.
- Legacy binary formats (DOC, XLS, PPT, the compound-file container) belong in [`ole2`](https://github.com/ChristopherVR/ole2), not here. Modern OOXML never goes into `ole2`.
- UI (components, ribbons, dialogs, styling) belongs in `src/ui` (`src/ui/src/<product>/` for a product editor); framework bindings, demos and browser tests belong in `viewers/<product>`, `demos/` and `e2e/`.
- Do not add a second package; add an area. Read [AGENTS.md](AGENTS.md) for the full working agreements.

## Getting set up

You need [Bun](https://bun.sh/) and Node.js 22.3 or newer (Visio's package needs 22.12 or newer).

```bash
git clone https://github.com/ChristopherVR/ooxml.git
cd ooxml
bun install
bun run typecheck   # strict project and the pptx project
bun run test
bun run build
bun run test:package   # packs the build and imports every entry point from a clean install
```

To run the whole app, build it with `bun run build:suite`, start `bun run preview:suite` and open
<http://localhost:8123/>.

The pptx tests read real decks from `src/core/pptx/__tests__/fixtures`, including a committed snapshot of the PowerPoint end-to-end decks (`e2e/pptx/fixtures`) under `fixtures/e2e`; everything needed is in this repository.

Core, UI, and the PowerPoint binding unit tests use up to half the available logical cores locally,
with a maximum of eight workers. Set `OOXML_TEST_WORKERS` to change the limit, or pass
`--maxWorkers` to Vitest for a single run. The default on CI is up to four workers. Local
`bun run verify` shares half the available logical cores across its concurrent Vitest steps.

### Refresh the unit test timing tables

Refresh the tables when you split a slow test file or when shard durations drift. CI's shards run
on Linux, so prefer the timings of a full CI run: each core and UI test shard of a full run uploads
its JSON report as a `test-timings-*` artifact. Download every shard's artifact of one run and pass
all of its reports at once, since an update replaces the whole table:

```bash
gh run download <run-id> --pattern 'test-timings-*' --dir test-timings
node scripts/ci/test-timings.mjs update test-timings/*/core-*.json core
node scripts/ci/test-timings.mjs update test-timings/*/ui-*.json ui
```

To measure locally instead, run the full suite with the JSON reporter from the repository root,
then update its table.

```bash
bun run test --reporter=json --outputFile=core-report.json
node scripts/ci/test-timings.mjs update src/core/core-report.json core
bun run --cwd src/ui test --reporter=json --outputFile=ui-report.json
node scripts/ci/test-timings.mjs update src/ui/ui-report.json ui
```

Commit the updated `vitest.timings.json` files. On a `--shard` run, Vitest assigns each selected
file to the shard with the lowest estimated duration, starting with the longest file. A file with
no timing has an estimated duration of five seconds.

## Code rules

- TypeScript is **strict**, including `exactOptionalPropertyTypes` and `noUncheckedIndexedAccess`. The `src/core/pptx` area is compiled with relaxed flags while it is tightened; new code anywhere else must pass the strict project.
- Keep modules under about 300 lines. Tests live next to the code (`*.test.ts`).
- Add a regression test for every parsing, preservation, round-trip or editing change. Real-file fixtures beat hand-built XML.
- Unsupported features must be reported, never silently dropped, and nothing may claim Office parity or lossless export without evidence.
- When moving code in from another repository or area, add an entry to [PROVENANCE.md](PROVENANCE.md) (source, path, commit, what changed).
- Formatting is `oxfmt` (`bun run fmt`); the project uses tabs and single quotes.

## Commit conventions

Commits **must** follow [Conventional Commits](https://www.conventionalcommits.org). This is load-bearing, not cosmetic: the published package is versioned and released automatically, and **the bump level is derived from your commit type**. A mislabelled commit mis-versions the package, and a non-conforming commit is silently dropped from the changelog. The `Conventional Commits` check on every pull request validates the PR title and every commit subject (`scripts/checks/check-conventional-commits.mjs`).

```
<type>(<scope>): <subject>

<body>

<footer>
```

- **type**: `feat` (minor bump); `fix`, `perf`, `refactor`, `docs`, `test`, `build`, `ci`, `style`, `chore`, `revert` (patch bump). A `!` after the type/scope, or a `BREAKING CHANGE:` footer, bumps major.
- **scope**: the area: `units`, `color`, `geometry`, `xml`, `opc`, `docx`, `pptx`, `xlsx`, `visio`, `drawingml`, `chart`, `math`, `text`, `i18n`, `ribbon`, `teams`, `automation`, `ai`, `collab`, `ui`, `site`, `ci`, `deps`, `docs`.
- **subject**: imperative, lower-case, no trailing period, header at most 72 characters.

Whether a commit releases at all is decided by the **paths it touches**, not its type: only changes to a package's published files release a new version of that package (for `ooxml-core`: `src/core/` outside tests, the bundler and declaration configs, the manifest's shipping fields, the licence files; for `ooxml-ui`: everything under `src/ui/` outside tests). Tests, docs, CI and fixtures never do, whatever their type, and a test-only `feat` does not raise the bump level. See [docs/project/releasing.md](docs/project/releasing.md).

Examples: `feat(xml): add a streaming serializer`, `fix(opc): resolve relative part names`, `feat(docx)!: rename the section model`.

The release workflow writes `chore(release): bump versions and update changelogs [skip ci]` commits to `main`; do not edit the version or `CHANGELOG.md` by hand.

## Pull requests

- Keep pull requests focused; describe what changed and how you checked it. CI runs typecheck, tests, the release-script tests, build and the package smoke test, and must be green (`ci-success`).
- Releases are cut automatically from `main` (hourly, plus manual dispatch); do not bump versions in pull requests.
- Besides CI, a pull request gets feedback it does not have to act on to merge:
  - annotations on the diff from oxlint, CodeQL, and (for workflow changes) actionlint and zizmor;
  - a **bundle size** comment when an entry point of `ooxml-core` or `ooxml-ui` changes size
    (`scripts/perf/bundle-size.mjs`, posted by `.github/workflows/bundle-size-comment.yml`);
  - a **pkg.pr.new** comment with install URLs for preview builds of both packages, so a viewer or
    app can try the change before it is released (`.github/workflows/preview-packages.yml`). A
    pull request from a fork gets one only after a maintainer reviews it and adds the
    `preview-packages` label, and only for the head it had then;
  - a review from **Codex** (its GitHub app; comment `@codex review` to rerun it): suggestions, not a
    required check.
- `ci-success` also requires no em-dash in the lines you add
  (`scripts/checks/check-em-dashes.mjs`), and the packed packages' types must resolve under NodeNext and
  bundlers (`scripts/checks/check-package-types.mjs`, Are the Types Wrong).
- Before pushing, `bun run verify` runs locally what CI would run for your commits (the CI planner's
  lint, format, typecheck, affected-test and viewer checks), without the browser suites unless you
  add `--browser`. Use the Bun version CI uses (`bun-version` in `.github/actions/setup/action.yml`).
- On a fork, a manual run of the CI workflow can be scoped to your change: choose scope `changed`
  and give the upstream commit your branch started from as the base. The default is a full run.
- To tell whether a failure is yours or already upstream, run the same scoped checks on the base:
  dispatch the workflow on a branch or tag at the base commit, choose scope `changed` and give your
  branch's head commit as `head`. The checks your change reaches then run on the base, in the same
  CI environment (CI only ever runs the commit it was dispatched on). A local pass alone does not
  show a failure is unrelated. Report a baseline failure separately rather than
  fixing it inside a focused pull request.

## Labels, alerts and dependencies

- Pull requests are labelled from the files they touch (`.github/labeler.yml`: `area: *`, `viewer: *`, `ci`, `tests`, `documentation`, `dependencies`), and `breaking` is added for a `!` or `BREAKING CHANGE:` commit. A `size: XS` to `size: XL` label counts the changed lines, leaving out lockfiles, snapshots and fixtures. Issues and pull requests without activity are marked `stale` (90 days for issues, 45 for pull requests) and closed 14 days later unless they are pinned, security, awaiting triage, milestoned or assigned, or carry `good first issue` or `help wanted` (issues) or `dependencies` (pull requests) (`.github/workflows/stale.yml`). New issues get `needs-triage` and an `area: *` label from the form's dropdown; a bug report without a sample file also gets `needs-repro`. The labels themselves live in `.github/labels.json` and are synced to GitHub by `.github/workflows/labels.yml`.
- Dependabot (`.github/dependabot.yml`) opens weekly update PRs, grouped: one for production and one for development minor/patch updates, plus lockstep groups (Angular, Playwright, Yjs, Lit, `@types/*`) and one for GitHub Actions. Security updates are grouped separately; version updates wait three days after a release, so a compromised version is usually pulled before it is proposed. TypeScript major bumps are ignored on purpose. Review a grouped PR as one change; if a single dependency in it breaks the build, pin or ignore that one and let the rest through.
- Dependency review comments on and fails a PR that adds a dependency with a known high-severity vulnerability, and CodeQL scans pull requests, `main` and weekly (`.github/workflows/security.yml`). Workflow changes are checked by actionlint and zizmor (`.github/workflows/workflow-lint.yml`, policy in `.github/zizmor.yml`: third-party actions are pinned to a commit SHA), and OpenSSF Scorecard rates the supply-chain setup weekly. A weekly link check keeps one `broken-links` issue up to date. Dependabot alerts, security updates and secret scanning with push protection are enabled in the repository settings.

## License

By contributing you agree that your contributions are licensed under the [Apache License 2.0](LICENSE).

## Documentation health

`links.yml` checks external links. `.github/workflows/docs-health.yml` runs `scripts/checks/check-docs.mjs` weekly (no network) and keeps one `docs-health` issue up to date. Run it yourself with `bun run docs:check` (it writes `docs-health.md`; add `--warn-only` to `node scripts/checks/check-docs.mjs` to never fail). It checks every tracked Markdown file except changelogs:

- **Errors:** relative links and images that do not resolve (VitePress `/guide/foo` links resolve against `docs/<product>`), repository paths in inline code that do not exist (`src/...`, `docs/...`, `viewers/...` and so on; globs and `<placeholders>` are allowed), stale terms, and VitePress sidebar or nav `link:` values with no page.
- **Warnings:** `#anchor` fragments with no heading, English docs pages in no sidebar, and translations older than their English page. English pages missing from a locale are listed as counts only and never open the issue; `translationScope` in the config limits which pages a locale is meant to cover.

Stale-term rules, routes generated at build time (framework demos, per-package release pages) and paths to skip live in `scripts/checks/check-docs.config.json`. Prefer fixing the document; add an `allow` entry only when the old term is there on purpose (rename history, provenance), or end a line with `em-dash: intended`.
