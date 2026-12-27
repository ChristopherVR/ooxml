# Raised letters and mixed lines in a font that is not installed

Visio draws a font it does not find in Calibri (`missing-font-native.md`). It takes more than the letters from it: how
large superscript and subscript are, how far they are raised and lowered, and how high a line is that mixes the font with
another. The renderer used the numbers of Arial for raised letters, which put them too high, and none for the lines.

The boxes hold a font nobody has, Calibri and Arial; the lower ones mix it with Segoe UI. The first two have
their letters in the same places in Visio.

![Visio 16, the renderer before the fix and after it](missing-font-position-native.png)

The picture shows the upper boxes. The line in each row is at the foot of the raised letter in Visio.

This holds for fonts that are not in the table of `font-measures.ts`. Some of those are installed and have numbers of
their own, which the renderer cannot know. Of 31 such fonts, 18 raise letters by 0.18 to 0.30 of the size, close to the 0.30
of Calibri, 3 by about 0.40 and 10 by 0.43 to 0.48, as Arial does. Chinese, Japanese and Korean text in a missing font is not
drawn in Calibri and is left as it was.

`missing-font-position-native.vsdx` is generated and contains no third-party content.
`missing-font-position-native.json` holds what the PNG export of Visio 16.0 (build 20625) shows, as shares of the font size
and to one pixel (0.014): the rise of a raised letter and the distance between two mixed lines. Only output was measured;
no Visio binary was inspected.
