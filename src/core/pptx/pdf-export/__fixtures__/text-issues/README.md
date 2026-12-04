# PowerPoint PDF text fixtures

The original decks and their native PDF exports come from
[#658](https://github.com/ChristopherVR/ooxml/issues/658),
[#667](https://github.com/ChristopherVR/ooxml/issues/667),
[#668](https://github.com/ChristopherVR/ooxml/issues/668),
[#670](https://github.com/ChristopherVR/ooxml/issues/670),
[#671](https://github.com/ChristopherVR/ooxml/issues/671), and
[#674](https://github.com/ChristopherVR/ooxml/issues/674). The regression
checks use the decks here and positions read from the reference PDFs.
They use standard PDF fonts for the text and synthetic symbol-encoded fonts
for the Wingdings glyph selection checks.

`inherited-spacing.pptx` comes from
[#693](https://github.com/ChristopherVR/ooxml/issues/693): a title placeholder
that takes `spc="-300"` from the master's `p:titleStyle`, next to run,
no-spacing and `a:lstStyle` controls. The widths come from its PowerPoint 16
PDF export.

`inherited-caps.pptx` is a deck built for the capitalisation checks: a title
placeholder that takes `cap="all"` from the master's `p:titleStyle`, a body
placeholder whose layout levels set `cap="all"` and `cap="small"`, and a run
that sets `cap="none"`. PowerPoint 16 writes the title as
`TITLE IN MIXED CASE`, 334.21 pt wide at 32 pt.

`flipped-text.pptx` is a deck built for the flip checks: text boxes with a
36 pt left inset, not flipped, flipped horizontally, vertically, both ways,
turned and flipped, and inside a group flipped horizontally. PowerPoint 16
keeps the glyphs unmirrored and the inset on the left after a horizontal flip,
and turns the text by half a turn after a vertical one. The positions come
from its PowerPoint 16 PDF export.

`empty-bullets.pptx` is a deck built for the bullet checks: bulleted
paragraphs with text, without text and with a single space, next to numbered
paragraphs with an empty one. PowerPoint 16 draws no bullet and no number on a
paragraph without text, and draws the bullet of the paragraph holding a space.
