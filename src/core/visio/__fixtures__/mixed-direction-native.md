# Lines of two directions, their tabs, and stretched lines

One text per page, each for one rule of `placeVisioLine` (`src/core/visio/ui/line-parts.ts`):

- Visio does not order a line by the Unicode bidirectional algorithm. The letters of right-to-left scripts
  run from the right, word by word; spaces, punctuation, brackets, all digits and other letters run from the
  left; these blocks follow the direction of the paragraph, whatever the text begins with. So two Hebrew words in
  a left-to-right paragraph stand in the order of their storage from the left, and brackets are not mirrored.
- A right-to-left paragraph is the mirror image of a left-to-right one for its tabs too: stops are measured
  from the right, and an aligned line moves as a whole. A space at the end of such a line counts.
- A justified line widens the spaces (U+0020 and U+00A0, not wider or ideographic ones) after its last tab. A
  distributed line, its last one included, moves all characters after its last tab apart, except letters of
  right-to-left scripts, the last character, and one that touches a letter of the other direction. Without
  anything to move the line is centred.
- In a right-to-left paragraph the tab or the line break before text with right-to-left letters gets as much
  room as a space does, and so does the end of a line after such a letter.

![Visio 16 and the renderer](mixed-direction-native.png)

`mixed-direction-native.vsdx` is generated and contains no third-party content. `mixed-direction-native.json`
holds, for each page, the words of its lines with their left edges in points from the left of the shape (single
letters where the line is distributed), and the advances of Arial, in 2048ths of its size. They were read
from the PDF Visio 16.0 exports (`scripts/office/visio/record-visio-text-lines.ps1`); its PNG export shows
the same order. Only output was measured; no Visio binary was inspected.

Also recorded, and not followed: where a space at the end of a right-to-left line fits only in part, Visio
makes the others narrower by up to 0.6 pt to keep it. An Arabic vowel sign can be drawn on a dotted circle.
