# Native Office visual comparison

The shared renderers have a manual Windows COM visual comparison workflow against installed
Microsoft PowerPoint. CI uses deterministic synthetic unit and browser fixtures; this tool neither
downloads Office nor depends on a remote rendering service.

## Capture contract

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

## Running visual comparisons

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
