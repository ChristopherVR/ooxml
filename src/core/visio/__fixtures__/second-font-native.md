# The font Visio takes for one that is missing

Visio 16.0 (build 20625) looks for the font of a text (`Char.Font`), then for its `AsianFont`, then for its
`ComplexScriptFont`, and takes Calibri when none of them is installed. This does not depend on the letters: Latin and
Cyrillic text is drawn in the "Asian" font too. A value of 0 is no font.

![Visio 16 and the renderer after the fix](second-font-native.png)

Before, the renderer took Calibri at once.

Not the same as Visio:

- The complex script font has a bold and an italic of its own (bits 16 and 32 of `Char.Style`). Visio uses these when it
  draws in that font (`Bold and italic`). A style sheet cannot tell which font of its list is there, so the text keeps the
  bold and italic of the first font.
- When the Asian font is missing too, the renderer goes to Calibri and does not look for the complex script font.

`second-font-native.vsdx` was made with Visio 16.0 (build 20625), then the font cells and texts were written into it, because
Visio does not keep the name of a missing font. It contains no third-party content. Only output was
measured; no Visio binary was inspected.
