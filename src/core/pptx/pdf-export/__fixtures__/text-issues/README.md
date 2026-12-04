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
