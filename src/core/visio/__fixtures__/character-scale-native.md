# Character scale

`Char.FontScale` (Format Text, Character, Scale) makes letters narrower or wider at the same height. The renderer
ignored it, so condensed text was too wide and wrapped too early.

- The advance of every letter and space is multiplied by the scale: 0.5 to 2 in Arial, Calibri and Times New Roman at 8,
  12 and 20 pt, also for bold, small caps and raised letters.
- Lines break by the scaled widths (64 random combinations of font, size, scale, spacing and alignment).
- `Letterspace` between the letters and the positions of tab stops are not scaled.
- A bullet has the scale of the first letter of its paragraph.

![Visio 16, the renderer before the fix and after it](character-scale-native.png)

`character-scale-native.vsdx` is generated and contains no third-party content. `character-scale-native.json` holds the scale and the
lines of the shapes with one scale, read from the picture that Visio 16.0 (build 20625) exported. The picture is used
because the SVG that Visio exports has only the names of the scales (`font-stretch`), not their values.
Only output was measured; no Visio binary was inspected.
