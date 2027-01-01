# Changelog

> **Release notes:** read [what's new across every OOXML package](https://christophervr.github.io/ooxml/releases/latest/),
> with pictures, or [every release post](https://christophervr.github.io/ooxml/releases/).

All notable changes to this package, newest first. Major releases are written by hand; the other
entries are generated from [Conventional Commits](https://www.conventionalcommits.org).

## [2.6.1](https://github.com/ChristopherVR/ooxml/releases/tag/docx-viewer-mcp@2.6.1) - 2027-01-01

## [2.6.0](https://github.com/ChristopherVR/ooxml/releases/tag/docx-viewer-mcp@2.6.0) - 2026-12-31

### Features

- **automation:** Create and review editable Office files over MCP ([8eb6da3](https://github.com/ChristopherVR/ooxml/commit/8eb6da36417fb31730807c8ef0a725e3bf1354a4))

### Documentation

- Refresh the Office overview and all 42 npm package pages ([fd0481b](https://github.com/ChristopherVR/ooxml/commit/fd0481b07cafee8171c2321ef4c375595783412e))

## [2.5.0](https://github.com/ChristopherVR/ooxml/releases/tag/docx-viewer-mcp@2.5.0) - 2026-12-25

### Features

- **docx:** Expose live changes through every binding ([7ebc56e](https://github.com/ChristopherVR/ooxml/commit/7ebc56e799acef09ee6fb3c75dca894b74fc7761))

## [2.4.2](https://github.com/ChristopherVR/ooxml/releases/tag/docx-viewer-mcp@2.4.2) - 2026-12-23

## [2.4.1](https://github.com/ChristopherVR/ooxml/releases/tag/docx-viewer-mcp@2.4.1) - 2026-12-21

### Dependencies

- **deps:** Bump the production-minor-and-patch group with 27 updates ([15b64a7](https://github.com/ChristopherVR/ooxml/commit/15b64a797e8926d8f6631ecc86aa2f3ec5aae743))

## [2.4.0](https://github.com/ChristopherVR/ooxml/releases/tag/docx-viewer-mcp@2.4.0) - 2026-12-19

### Features

- **docx:** Follow the editor state and lifecycle in every binding ([630dc6d](https://github.com/ChristopherVR/ooxml/commit/630dc6d0ecc96e588311bf7352d8a683c612d2c2))
- **docx:** Add sharing, page defaults and assistant hooks for Word ([feda923](https://github.com/ChristopherVR/ooxml/commit/feda923bd8e09acad8c0e6467f691cd4f184ae5d))

### Bug Fixes

- **docx:** Keep private package names out of the svelte package ([a1a2ae5](https://github.com/ChristopherVR/ooxml/commit/a1a2ae5dc3a0c7a2b0ec8c9e25644beed7752d0d))

### Documentation

- Point changelog migration links at the release folders ([177d180](https://github.com/ChristopherVR/ooxml/commit/177d1801c577ea9ebcd7b40551c412f0e8b68933))

## [2.3.0](https://github.com/ChristopherVR/ooxml/releases/tag/docx-viewer-mcp@2.3.0) - 2026-12-13

### Features

- **automation:** List and remove word fields whose result spans blocks ([ae5d377](https://github.com/ChristopherVR/ooxml/commit/ae5d3779097d0116e9698a0a00a88ae7f1383af8))

## [2.2.0](https://github.com/ChristopherVR/ooxml/releases/tag/docx-viewer-mcp@2.2.0) - 2026-12-10

### Features

- **automation:** Add word paragraph insert, delete and run split tools ([6b33d4e](https://github.com/ChristopherVR/ooxml/commit/6b33d4e75d7dd1f1b4a917044883440440f8030d))
- **automation:** Add word content control authoring tools ([ddf28c7](https://github.com/ChristopherVR/ooxml/commit/ddf28c7c1321e961b336b49228637b342d3ada10))
- **automation:** Add word custom xml part tools ([e15ceb3](https://github.com/ChristopherVR/ooxml/commit/e15ceb388f4c6e216555e79a213c6f179653bf8d))
- **automation:** Add a word tool to format runs ([8caf6ad](https://github.com/ChristopherVR/ooxml/commit/8caf6ad3a4f828404a0f7b5b64cbc535d4a994f5))
- **automation:** Add word tools to accept tracked changes and turn tracking off ([4553a47](https://github.com/ChristopherVR/ooxml/commit/4553a47063dd6323528b81d40ec216abfb524378))
- **automation:** Add a word tool to save a document as pdf ([60d4e12](https://github.com/ChristopherVR/ooxml/commit/60d4e122510392fc6254b21e61e525a561d906a0))
- **automation:** Reach headers, footers, notes and text boxes in the word run tools ([f887ce9](https://github.com/ChristopherVR/ooxml/commit/f887ce9c0a3e614a5e83fb6fce7cee2231fe8f47))
- **automation:** Accept a word template as input to the file tools ([02330e3](https://github.com/ChristopherVR/ooxml/commit/02330e3065a047cc5e07228a308c56ba1ee4d22c))
- **automation:** Add word tools to find text and list fields ([a81caa9](https://github.com/ChristopherVR/ooxml/commit/a81caa9387d95890d6e0aa8d340877c454354cef))
- **automation:** Add word tools to insert and remove fields ([c3d6eeb](https://github.com/ChristopherVR/ooxml/commit/c3d6eeb258ee000fc9c50896f991130f445fd9b0))
- **automation:** Add a word tool to delete a run of paragraphs ([62f044d](https://github.com/ChristopherVR/ooxml/commit/62f044d5e9b460d1407499bee3eac9480af36d96))
- **automation:** Wrap a word table row in a content control ([9104dd5](https://github.com/ChristopherVR/ooxml/commit/9104dd51bad4cf49e6117f58260524ff76a74471))
- **automation:** Nest content controls in the word wrap tool ([a047372](https://github.com/ChristopherVR/ooxml/commit/a0473722eb49a4531742832cce06e94ea06eb04d))
- **automation:** Export a word template to pdf ([f781788](https://github.com/ChristopherVR/ooxml/commit/f7817880e8c7e969f051b473c85c53f213ba25a0))

### Bug Fixes

- **automation:** Reuse the control chain helper and drop the nesting claim ([#1002](https://github.com/ChristopherVR/ooxml/issues/1002)) ([c6c656b](https://github.com/ChristopherVR/ooxml/commit/c6c656b6ab0ec361ce45bf7b0db1bfef7fce9d41))
- **automation:** Refuse outside fields in any word spelling ([#1001](https://github.com/ChristopherVR/ooxml/issues/1001)) ([60afa05](https://github.com/ChristopherVR/ooxml/commit/60afa053be5ecf2c4e23d3235a161c22e14ff2a5))

### Styling

- **docs:** Format the word mcp tool table ([#1081](https://github.com/ChristopherVR/ooxml/issues/1081)) ([6273ffc](https://github.com/ChristopherVR/ooxml/commit/6273ffcb65ff05efc5b07eab83ff67ab85ea071d))

## [2.1.0](https://github.com/ChristopherVR/ooxml/releases/tag/docx-viewer-mcp@2.1.0) - 2026-12-05

### Documentation

- Group the root docs by product ([c3f0193](https://github.com/ChristopherVR/ooxml/commit/c3f019334e159dd2f029239fb4d456bfe1fa6c3a))

## [2.0.1](https://github.com/ChristopherVR/ooxml/releases/tag/docx-viewer-mcp@2.0.1) - 2026-11-27

### Documentation

- Rewrite the Word viewer READMEs ([0ac9ef9](https://github.com/ChristopherVR/ooxml/commit/0ac9ef9b6435c38af8129637f5e292cb540eed27))

## [2.0.0](https://github.com/ChristopherVR/ooxml/releases/tag/docx-viewer-mcp@2.0.0) - 2026-11-21

<!-- release-notes: 2.0 -->

For MCP clients and hosts, `docx-viewer-mcp` (the `docx-tools` command, `createServer` and `registerTools`) keeps its six Word tools and their schemas. What changes is how file paths are checked: every path is judged on its text before any filesystem call, which refuses UNC and device paths everywhere and the names Windows would reinterpret. The documents the tools open also go through the core's hardened and faster Word loader and writer. Node.js 22.3 is now required. Upgrade together with the packages under "Released together"; the [migration guide](https://github.com/ChristopherVR/ooxml/blob/main/docs/releases/2.0/migration.md) has the before and after for each change.

**[Introducing OOXML 2.0](https://christophervr.github.io/ooxml/releases/2.0/)** tells the story of this release. Every change to Word is listed in [the release notes](https://christophervr.github.io/ooxml/releases/2.0/#changes-word) ([Markdown on GitHub](https://github.com/ChristopherVR/ooxml/blob/main/docs/releases/2.0.md#changes-word)).

### Released together

- [`ooxml-core` 2.0.0](https://github.com/ChristopherVR/ooxml/blob/main/src/core/CHANGELOG.md): `docxTools` and `registerAutomationTools`, which this package registers, and the Word loading and saving behind them.
- [`ooxml-mcp` 2.0.0](https://github.com/ChristopherVR/ooxml/blob/main/mcp/CHANGELOG.md): the combined Office server, which registers these tools with the other products' tools.
- [`docx-core` 2.0.0](https://github.com/ChristopherVR/ooxml/blob/main/viewers/docx/packages/core/CHANGELOG.md): the Word model, for code that edits the same documents directly.
- [Word viewers 2.0.0](https://github.com/ChristopherVR/ooxml/blob/main/viewers/docx/CHANGELOG.md): the Word editors for React, Vue, Angular, Svelte, Solid and plain JavaScript, which open the documents these tools write.

## [1.1.0](https://github.com/ChristopherVR/ooxml/releases/tag/docx-viewer-mcp@1.1.0) - 2026-11-04

### Features

- **embedding:** Connect office products to shared onedrive storage ([b8620c1](https://github.com/ChristopherVR/ooxml/commit/b8620c13a4903aa27fed365d113153cad76ed29f))

## [1.0.1](https://github.com/ChristopherVR/ooxml/releases/tag/docx-viewer-mcp@1.0.1) - 2026-11-03

### Dependencies

- **deps:** Bump the production-minor-and-patch group with 22 updates ([8e60b14](https://github.com/ChristopherVR/ooxml/commit/8e60b14e1d8ee3a1cb507670caa15a611632ef26))
- **deps:** Merge production dependency updates ([#236](https://github.com/ChristopherVR/ooxml/issues/236)) ([7eb137b](https://github.com/ChristopherVR/ooxml/commit/7eb137b03906ded043ce0e4adf83e01fcdaa44a9))

## [1.0.0](https://github.com/ChristopherVR/ooxml/releases/tag/docx-viewer-mcp@1.0.0) - 2026-10-29

### Features

- **docx:** Commit docx-core and docx-viewer-mcp to a stable 1.0 api ([7aef089](https://github.com/ChristopherVR/ooxml/commit/7aef089212f2c496360a0ec1cca4b1831d8d0771))

## [0.3.0](https://github.com/ChristopherVR/ooxml/releases/tag/docx-viewer-mcp@0.3.0) - 2026-10-22

### Features

- **docx:** Add navigation, status and full toolbar blocks to bindings ([d3ff60f](https://github.com/ChristopherVR/ooxml/commit/d3ff60f9c90291d11d7ff59b8ffcea96dc9bc464))

### Refactor

- **mcp:** Register every format's tools through core automation ([9a28bfa](https://github.com/ChristopherVR/ooxml/commit/9a28bfa684167472fff27f04a371c37d494a5fd5))

## [0.2.0](https://github.com/ChristopherVR/ooxml/releases/tag/docx-viewer-mcp@0.2.0) - 2026-10-21

### Features

- **docx:** Add native framework building blocks ([77db7c6](https://github.com/ChristopherVR/ooxml/commit/77db7c6a9965a6851fd0ee42488228a7931a632e))

## [0.1.11](https://github.com/ChristopherVR/ooxml/releases/tag/docx-viewer-mcp@0.1.11) - 2026-10-20

### Dependencies

- **deps:** Bump the production-minor-and-patch group with 22 updates ([02d7713](https://github.com/ChristopherVR/ooxml/commit/02d7713ceb301921fd6c7706138d64f4c10a9d38))
- **deps:** Merge dependency update ([#94](https://github.com/ChristopherVR/ooxml/issues/94)) ([e381aba](https://github.com/ChristopherVR/ooxml/commit/e381abaa11794233cdea85a9dc6d098d4cb338c4))

## [0.1.10](https://github.com/ChristopherVR/ooxml/releases/tag/docx-viewer-mcp@0.1.10) - 2026-10-15

### Bug Fixes

- **automation:** Add --root and untrusted-content notes to MCP servers ([0da2c7d](https://github.com/ChristopherVR/ooxml/commit/0da2c7d1ec6655f649a608ded1f36dea41f34962))

## [0.1.9](https://github.com/ChristopherVR/ooxml/releases/tag/docx-viewer-mcp@0.1.9) - 2026-10-10

### Styling

- Apply oxfmt to files drifted from the formatter ([daeabf2](https://github.com/ChristopherVR/ooxml/commit/daeabf26125af866f90359ac8a5716234d5b8b36))

## [0.1.8](https://github.com/ChristopherVR/ooxml/releases/tag/docx-viewer-mcp@0.1.8) - 2026-10-09

### Dependencies

- **deps:** Bump the production-minor-and-patch group with 5 updates ([#42](https://github.com/ChristopherVR/ooxml/issues/42)) ([fda493e](https://github.com/ChristopherVR/ooxml/commit/fda493e2697908c477ce845019d9c2fe8b591ab2))

## [0.1.7](https://github.com/ChristopherVR/ooxml/releases/tag/docx-viewer-mcp@0.1.7) - 2026-10-08

### Documentation

- Refresh the readmes with webp images and the office suite ([6a800d0](https://github.com/ChristopherVR/ooxml/commit/6a800d062bc911d6c4ea682bdbffa7fc437d1556))

## [0.1.6](https://github.com/ChristopherVR/ooxml/releases/tag/docx-viewer-mcp@0.1.6) - 2026-10-08

### Bug Fixes

- **ci:** Recover unpublished releases and validate manifests ([ae190df](https://github.com/ChristopherVR/ooxml/commit/ae190df2352283303858719fe1db5e58b86903fb))

## [0.1.5](https://github.com/ChristopherVR/ooxml/releases/tag/docx-viewer-mcp@0.1.5) - 2026-10-07

### Refactor

- Move the library into src/core, next to src/ui ([3933a88](https://github.com/ChristopherVR/ooxml/commit/3933a88e36784ce5f4bfab0af1ca12eb65d3cd0c))

### Chores

- Merge the release commit into the restructure ([efdb30a](https://github.com/ChristopherVR/ooxml/commit/efdb30a34873f71211e11a39f315b5dc3c3cd82c))

## [0.1.4](https://github.com/ChristopherVR/ooxml/releases/tag/docx-viewer-mcp@0.1.4) - 2026-10-05

### Bug Fixes

- **viewers:** Point every package's homepage, bugs and README links at ooxml (by @ChristopherVR) ([e40592e](https://github.com/ChristopherVR/ooxml/commit/e40592e1cc1331c8223e8fcc366041a933435dee))

## [0.1.3](https://github.com/ChristopherVR/docx-viewer/releases/tag/docx-viewer-mcp@0.1.3) - 2026-10-05

### Build & CI

- **deps:** Update all dependencies to latest (by @ChristopherVR) ([b0fd02d](https://github.com/ChristopherVR/docx-viewer/commit/b0fd02decdbcdca871d4ac8b21967c6a24d4cbbf))

## [0.1.2](https://github.com/ChristopherVR/docx-viewer/releases/tag/docx-viewer-mcp@0.1.2) - 2026-10-03

### Documentation

- **packages:** Align npm readmes with powerpoint structure (by @ChristopherVR) ([e6c664c](https://github.com/ChristopherVR/docx-viewer/commit/e6c664ccc06d5e207e4fd7c5a455433ab8868976))

## [0.1.1](https://github.com/ChristopherVR/docx-viewer/releases/tag/docx-viewer-mcp@0.1.1) - 2026-10-03

### Features

- **layout:** Add pagination engine and Print Layout view (by @ChristopherVR) ([c30c6e1](https://github.com/ChristopherVR/docx-viewer/commit/c30c6e1d456e2357239468e1946d4577e544fb9c))
- **release:** Add core backed Word MCP tools (by @ChristopherVR) ([ebae8c7](https://github.com/ChristopherVR/docx-viewer/commit/ebae8c7a59641b3b3a59dc41c193d77e303d0bb4))

### Bug Fixes

- **packaging:** Viewer Svelte component imports bindings helpers; typed svelte.d.ts (by @claude) ([ac57529](https://github.com/ChristopherVR/docx-viewer/commit/ac575296c0d13efb5ac4625c34ffd136b1e6c603))
- **release:** Stage planned package versions and changelogs (by @ChristopherVR) ([652c149](https://github.com/ChristopherVR/docx-viewer/commit/652c1498f4fd939c81cee0c10b7b9ad5e0525944))

### Other

- Interrupted parity workstream (see docs/outstanding-work.md) (by @ChristopherVR) ([b4d3e44](https://github.com/ChristopherVR/docx-viewer/commit/b4d3e44463195e949316d3ac6df7bf9137485b4a))

### Refactor

- **packages:** Publish one self-contained package per framework (by @ChristopherVR) ([f009c62](https://github.com/ChristopherVR/docx-viewer/commit/f009c6266315805753bcc55ce0688272396a8d9b))
- Adopt ooxml-core layout, load and collab areas (by @ChristopherVR) ([aa42730](https://github.com/ChristopherVR/docx-viewer/commit/aa427301f8af62707e50db6c915afa0b91b579a6))

### Build & CI

- Publish under unscoped docx-* package names (by @ChristopherVR) ([44b369f](https://github.com/ChristopherVR/docx-viewer/commit/44b369ff2df6e34f210f7752ebd510df9464b405))

### Chores

- **types:** Enable noUncheckedIndexedAccess; keep test-support out of release builds (by @claude) ([203b289](https://github.com/ChristopherVR/docx-viewer/commit/203b289f0e8ca5d877cc6ff990ebc35755a853a3))
- Renamed ooxml packages [ci-skip] (by @ChristopherVR) ([3e75728](https://github.com/ChristopherVR/docx-viewer/commit/3e757282589b0327b90657d0d4c4e9350ce5025a))

