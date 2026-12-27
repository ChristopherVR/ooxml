# Metafile pictures

Network and server stencils hold their pictures as Windows metafiles. Only the simplest were drawn, as shapes of the
scene. Metafiles with text, bitmaps or EMF+ records were left out. They are now replayed by `emf-converter` and kept
as an SVG picture.

- `EMF`: classic records with text.
- `EMF+`: GDI+ records with a half transparent ellipse.
- `WMF`: an older Windows metafile. Visio stores it with the extension `.emf` as well.

Each metafile has an empty margin. Its header holds the frame, which is the whole picture, and the bounds, which enclose
only what is drawn. Visio stretches the frame over the shape: the pictures in its SVG export have the size of the frame, and
the first rectangle starts at (60, 60) and (40, 60) in it.

Gradients that SVG cannot describe are painted as pixels, so a small metafile is replayed up to four times larger.

![Visio 16, the renderer before the fix and after it](metafile-pictures-native.png)

`metafile-pictures-native.vsdx` is generated and contains no third-party content. `metafile-pictures-native.json` holds
sizes, positions and colours from the SVG that Visio 16.0 (build 20625) exported.
Only output was measured; no Visio binary was inspected.
