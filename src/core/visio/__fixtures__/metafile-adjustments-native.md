# Picture adjustments of metafiles

Format Picture stores `Transparency`, `Brightness` and `Contrast` for every picture. Visio applies them to bitmaps only: a
metafile (EMF, EMF+ or WMF) keeps its colours and stays opaque, even with a transparency of 100%. The renderer adjusted both,
so a stencil picture with such a cell disappeared.

The rows are `EMF`, `WMF` and `bitmap`, the columns: unchanged, 50% transparent, 100% transparent, brightness 80%, contrast
90%. A green bar lies behind each picture. Before, metafiles with text and WMF were not drawn at all.

![Visio 16, the renderer before the fix and after it](metafile-adjustments-native.png)

`metafile-adjustments-native.vsdx` is generated and contains no third-party content. `metafile-adjustments-native.json` says how
opaque Visio 16.0 (build 20625) painted each picture in its PNG export, and whether brightness and contrast changed it.
Only output was measured; no Visio binary was inspected.
