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
- A line that mixes directions does not follow the Unicode algorithm. Only right-to-left letters, the right-to-left mark,
  `؛` and `؟` run from the right; spaces, punctuation, brackets, `،` and all digits, Arabic ones included, run from the left.
  The blocks follow the direction of the paragraph, and the space after a word is part of a block that runs from the left.
  Compared in 23 texts at 60% and 160% in both directions. One difference is kept: Visio takes Hebrew vowel points for
  characters that run from the left and draws them on dotted circles, the renderer leaves them on their letter.
- A justified line without a space is not stretched, nor is the background behind it. In a right-to-left paragraph the
  space at the end of a line keeps its width and its place in that order (`mixed-direction-native.md` has the rules).

![Visio 16, the renderer before the fix and after it](character-scale-native.png)

`character-scale-native.vsdx` is generated and contains no third-party content. `character-scale-native.json` holds the scale and the
lines of the shapes with one scale, read from the picture that Visio 16.0 (build 20625) exported. The picture is used
because the SVG that Visio exports has only the names of the scales (`font-stretch`), not their values.
Only output was measured; no Visio binary was inspected.
