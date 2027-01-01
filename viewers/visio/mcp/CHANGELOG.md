# Changelog

> **Release notes:** read [what's new across every OOXML package](https://christophervr.github.io/ooxml/releases/latest/),
> with pictures, or [every release post](https://christophervr.github.io/ooxml/releases/).

All notable changes to this package, newest first. Major releases are written by hand; the other
entries are generated from [Conventional Commits](https://www.conventionalcommits.org).

## [2.3.1](https://github.com/ChristopherVR/ooxml/releases/tag/visio-viewer-mcp@2.3.1) - 2027-01-01

## [2.3.0](https://github.com/ChristopherVR/ooxml/releases/tag/visio-viewer-mcp@2.3.0) - 2026-12-31

### Features

- **automation:** Create and review editable Office files over MCP ([8eb6da3](https://github.com/ChristopherVR/ooxml/commit/8eb6da36417fb31730807c8ef0a725e3bf1354a4))

### Documentation

- Refresh the Office overview and all 42 npm package pages ([fd0481b](https://github.com/ChristopherVR/ooxml/commit/fd0481b07cafee8171c2321ef4c375595783412e))

## [2.2.2](https://github.com/ChristopherVR/ooxml/releases/tag/visio-viewer-mcp@2.2.2) - 2026-12-23

## [2.2.1](https://github.com/ChristopherVR/ooxml/releases/tag/visio-viewer-mcp@2.2.1) - 2026-12-21

### Dependencies

- **deps:** Bump the production-minor-and-patch group with 27 updates ([15b64a7](https://github.com/ChristopherVR/ooxml/commit/15b64a797e8926d8f6631ecc86aa2f3ec5aae743))

## [2.2.0](https://github.com/ChristopherVR/ooxml/releases/tag/visio-viewer-mcp@2.2.0) - 2026-12-19

### Features

- **visio:** Run the bindings on the shared contract state and slots ([229dee8](https://github.com/ChristopherVR/ooxml/commit/229dee87a119888f2cafbbb6a38d6f001d088f7f))
- **visio:** Add sharing, page-wide defaults and assistant hooks ([85163fc](https://github.com/ChristopherVR/ooxml/commit/85163fcf5ee459e15f59a0e76a7a665f84394f42))

### Bug Fixes

- **visio:** Restore the Angular decorator API and add a signals twin ([0ae2afa](https://github.com/ChristopherVR/ooxml/commit/0ae2afafaa3455d620c75c5c68e8fabe3584f71c))
- **visio:** Ship the type declarations the packages refer to ([af10d0d](https://github.com/ChristopherVR/ooxml/commit/af10d0d2167ecd92d51f7584f358d7c8c33b37d1))

### Documentation

- Point changelog migration links at the release folders ([177d180](https://github.com/ChristopherVR/ooxml/commit/177d1801c577ea9ebcd7b40551c412f0e8b68933))

## [2.1.0](https://github.com/ChristopherVR/ooxml/releases/tag/visio-viewer-mcp@2.1.0) - 2026-12-05

### Documentation

- Group the root docs by product ([c3f0193](https://github.com/ChristopherVR/ooxml/commit/c3f019334e159dd2f029239fb4d456bfe1fa6c3a))

## [2.0.2](https://github.com/ChristopherVR/ooxml/releases/tag/visio-viewer-mcp@2.0.2) - 2026-12-02

### Chores

- **scripts:** Group flat scripts into subdirectories and remove redundant mobile check ([75d7aea](https://github.com/ChristopherVR/ooxml/commit/75d7aea4c42b344e30b825e1678c7c37ec97e02a))

## [2.0.1](https://github.com/ChristopherVR/ooxml/releases/tag/visio-viewer-mcp@2.0.1) - 2026-11-27

### Documentation

- Rewrite the Visio viewer and area READMEs ([afd56e5](https://github.com/ChristopherVR/ooxml/commit/afd56e5bb4fb374bc97561f8a605d365c770350d))

## [2.0.0](https://github.com/ChristopherVR/ooxml/releases/tag/visio-viewer-mcp@2.0.0) - 2026-11-21

<!-- release-notes: 2.0 -->

`visio-viewer-mcp` gives an agent `visio_inspect` and `visio_edit` over the `.vsdx` files under one root, and this release tightens both the root and the memory those tools may use. Paths are checked on their text before any filesystem call, so a UNC path no longer reaches a remote host and Windows names that the system would reinterpret are refused, and every read or edit runs inside a memory budget sized from the server's heap. The breaking changes are the Windows path rules and Node.js 22.3 as the minimum. Upgrade together with the packages under "Released together"; the [migration guide](https://github.com/ChristopherVR/ooxml/blob/main/docs/releases/2.0/migration.md) gives the before and after.

**[Introducing OOXML 2.0](https://christophervr.github.io/ooxml/releases/2.0/)** tells the story of this release. Every change to Visio is listed in [the release notes](https://christophervr.github.io/ooxml/releases/2.0/#changes-visio) ([Markdown on GitHub](https://github.com/ChristopherVR/ooxml/blob/main/docs/releases/2.0.md#changes-visio)).

### Released together

- [`ooxml-core` 2.0.0](https://github.com/ChristopherVR/ooxml/blob/main/src/core/CHANGELOG.md): `visioTools` and the file confinement in `ooxml-core/automation`, which this package registers.
- [`ooxml-mcp` 2.0.0](https://github.com/ChristopherVR/ooxml/blob/main/mcp/CHANGELOG.md): the combined Word, Excel, PowerPoint and Visio server, which registers these same tools.
- [`visio-core` 2.0.0](https://github.com/ChristopherVR/ooxml/blob/main/viewers/visio/packages/core/CHANGELOG.md): the Visio document API for your own Node code.
- [Visio viewers 2.0.0](https://github.com/ChristopherVR/ooxml/blob/main/viewers/visio/CHANGELOG.md): the browser viewers for React, Vue, Angular, Svelte, Solid and plain pages.

## [1.1.0](https://github.com/ChristopherVR/ooxml/releases/tag/visio-viewer-mcp@1.1.0) - 2026-11-04

### Features

- **embedding:** Connect office products to shared onedrive storage ([b8620c1](https://github.com/ChristopherVR/ooxml/commit/b8620c13a4903aa27fed365d113153cad76ed29f))

## [1.0.1](https://github.com/ChristopherVR/ooxml/releases/tag/visio-viewer-mcp@1.0.1) - 2026-11-03

### Dependencies

- **deps:** Bump the production-minor-and-patch group with 22 updates ([8e60b14](https://github.com/ChristopherVR/ooxml/commit/8e60b14e1d8ee3a1cb507670caa15a611632ef26))
- **deps:** Merge production dependency updates ([#236](https://github.com/ChristopherVR/ooxml/issues/236)) ([7eb137b](https://github.com/ChristopherVR/ooxml/commit/7eb137b03906ded043ce0e4adf83e01fcdaa44a9))

## [1.0.0](https://github.com/ChristopherVR/ooxml/releases/tag/visio-viewer-mcp@1.0.0) - 2026-10-22

### Features

- **visio:** Complete the building blocks in every framework ([0a69177](https://github.com/ChristopherVR/ooxml/commit/0a6917719b5040587c0a37dfe3b37a875b7d2a05))

### Bug Fixes

- **visio:** Ship the toolbar controls with the svelte package ([709fafa](https://github.com/ChristopherVR/ooxml/commit/709fafa524945526e613472143abf41054131332))

### Refactor

- **mcp:** Register every format's tools through core automation ([9a28bfa](https://github.com/ChristopherVR/ooxml/commit/9a28bfa684167472fff27f04a371c37d494a5fd5))

## [0.4.0](https://github.com/ChristopherVR/ooxml/releases/tag/visio-viewer-mcp@0.4.0) - 2026-10-21

### Features

- **visio:** Add native framework building block integrations ([689e934](https://github.com/ChristopherVR/ooxml/commit/689e9340824a41e32a5024938e16b483e34c4452))

## [0.3.5](https://github.com/ChristopherVR/ooxml/releases/tag/visio-viewer-mcp@0.3.5) - 2026-10-20

### Dependencies

- **deps:** Bump the production-minor-and-patch group with 22 updates ([02d7713](https://github.com/ChristopherVR/ooxml/commit/02d7713ceb301921fd6c7706138d64f4c10a9d38))
- **deps:** Merge dependency update ([#94](https://github.com/ChristopherVR/ooxml/issues/94)) ([e381aba](https://github.com/ChristopherVR/ooxml/commit/e381abaa11794233cdea85a9dc6d098d4cb338c4))

## [0.3.4](https://github.com/ChristopherVR/ooxml/releases/tag/visio-viewer-mcp@0.3.4) - 2026-10-15

### Bug Fixes

- **automation:** Add --root and untrusted-content notes to MCP servers ([0da2c7d](https://github.com/ChristopherVR/ooxml/commit/0da2c7d1ec6655f649a608ded1f36dea41f34962))

## [0.3.3](https://github.com/ChristopherVR/ooxml/releases/tag/visio-viewer-mcp@0.3.3) - 2026-10-10

### Styling

- Apply oxfmt to files drifted from the formatter ([daeabf2](https://github.com/ChristopherVR/ooxml/commit/daeabf26125af866f90359ac8a5716234d5b8b36))

## [0.3.2](https://github.com/ChristopherVR/ooxml/releases/tag/visio-viewer-mcp@0.3.2) - 2026-10-09

### Dependencies

- **deps:** Bump the production-minor-and-patch group with 5 updates ([#42](https://github.com/ChristopherVR/ooxml/issues/42)) ([fda493e](https://github.com/ChristopherVR/ooxml/commit/fda493e2697908c477ce845019d9c2fe8b591ab2))

## [0.3.1](https://github.com/ChristopherVR/ooxml/releases/tag/visio-viewer-mcp@0.3.1) - 2026-10-08

### Documentation

- Refresh the readmes with webp images and the office suite ([6a800d0](https://github.com/ChristopherVR/ooxml/commit/6a800d062bc911d6c4ea682bdbffa7fc437d1556))

## [0.3.0](https://github.com/ChristopherVR/ooxml/releases/tag/visio-viewer-mcp@0.3.0) - 2026-10-08

### Features

- **visio:** Enable new drawings and pointer selection gestures ([75ac409](https://github.com/ChristopherVR/ooxml/commit/75ac409e5e67c23203c765d3aa472b6817853090))

## [0.2.4](https://github.com/ChristopherVR/ooxml/releases/tag/visio-viewer-mcp@0.2.4) - 2026-10-08

### Bug Fixes

- **ci:** Recover unpublished releases and validate manifests ([ae190df](https://github.com/ChristopherVR/ooxml/commit/ae190df2352283303858719fe1db5e58b86903fb))

## [0.2.3](https://github.com/ChristopherVR/ooxml/releases/tag/visio-viewer-mcp@0.2.3) - 2026-10-07

## [0.2.2](https://github.com/ChristopherVR/ooxml/releases/tag/visio-viewer-mcp@0.2.2) - 2026-10-07

### Refactor

- Move the library into src/core, next to src/ui ([3933a88](https://github.com/ChristopherVR/ooxml/commit/3933a88e36784ce5f4bfab0af1ca12eb65d3cd0c))
- **visio:** Use extensionless relative source imports ([2495aa9](https://github.com/ChristopherVR/ooxml/commit/2495aa92d52a0135106695a2a39a72c9f98cf177))

### Chores

- Merge the release commit into the restructure ([efdb30a](https://github.com/ChristopherVR/ooxml/commit/efdb30a34873f71211e11a39f315b5dc3c3cd82c))

## [0.2.1](https://github.com/ChristopherVR/ooxml/releases/tag/visio-viewer-mcp@0.2.1) - 2026-10-05

### Bug Fixes

- **viewers:** Point every package's homepage, bugs and README links at ooxml (by @ChristopherVR) ([e40592e](https://github.com/ChristopherVR/ooxml/commit/e40592e1cc1331c8223e8fcc366041a933435dee))

## 0.2.0

### Changes

- feat(bindings): expose native reactive viewer state in every binding (ccd9ba8)
- feat(viewer): add visio ribbon toolbar on shared office-ui controls (afc7047)

## 0.1.2

### Changes

- docs(packages): align npm readmes with powerpoint structure (5c6f120)

## 0.1.1

### Changes

- Initial release.
