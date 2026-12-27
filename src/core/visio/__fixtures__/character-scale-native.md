# Character scale

`Char.FontScale` (Format Text, Character, Scale) makes letters narrower or wider at the same height. The renderer
ignored it, so condensed text was too wide and wrapped too early.

- The advance of every letter and space is multiplied by the scale: 0.5 to 2 in Arial, Calibri and Times New Roman at 8,
  12 and 20 pt, also for bold, small caps and raised letters.
- Lines break by the scaled widths (64 random combinations of font, size, scale, spacing and alignment).
- `Letterspace` between the letters and the positions of tab stops are not scaled.
- A bullet has the scale of the first letter of its paragraph.
- A file can hold a scale from 0 to 6.5535. With 0 the letters have no width; a negative or larger scale counts as 1.
- An underline below raised letters and those beside them is one straight line, whatever their scales.
- A line that mixes directions is ordered from the direction of its paragraph, not from its first letter, and digits
  go with the words that run from the left. Without right-to-left letters the order never changes. Compared in 7 texts at
  60%, 100% and 160% in both directions; Visio leaves out some spaces between the directions, the renderer keeps them.

![Visio 16, the renderer before the fix and after it](character-scale-native.png)

`character-scale-native.vsdx` is generated and contains no third-party content. `character-scale-native.json` holds the scale and the
lines of the shapes with one scale, read from the picture that Visio 16.0 (build 20625) exported. The picture is used
because the SVG that Visio exports has only the names of the scales (`font-stretch`), not their values.
Only output was measured; no Visio binary was inspected.
