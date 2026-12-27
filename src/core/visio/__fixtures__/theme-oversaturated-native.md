# Transforms that leave the gamut

The fill format applies `satMod` 170% and then `lumMod` 102%, a pair the built-in themes use. Visio clamps
the channels between the two. Clamping only at the end gave duller colours.

![Visio 16, the renderer before the fix and after it](theme-oversaturated-native.png)

`theme-oversaturated-native.vsdx` is generated and contains no third-party content. `theme-oversaturated-native.json` holds the
`FillForegnd` values Visio 16.0 (build 20625) reported over COM after opening it read-only.
Only output was measured; no Visio binary was inspected.
