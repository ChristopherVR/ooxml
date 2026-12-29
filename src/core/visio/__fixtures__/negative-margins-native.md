# Negative text margins

What Visio 16.0 (build 20625) does with a `LeftMargin` or `RightMargin` below zero, alone and with indents. Connectors use
them to give a text more room than its box.

- The room of a text is as wide as its box less both margins with their signs, so a negative margin on either side makes it
  wider. It starts at the left margin, and with a negative one at the edge of the box: it always grows to the right.
- Alignment and line breaks go by that room. Indents count from its ends.
- A negative indent reaches as far as the edge of the box where the margin is positive, as before, and in general to
  the negative of the margin: with a left margin of -0.3 in an `IndLeft` of -0.2 in puts the text 0.3 in inside the box.

![Visio 16, the renderer before the fix and after it](negative-margins-native.png)

`negative-margins-native.vsdx` was made with Visio 16.0 (build 20625) and contains no third-party content. The name of each
text gives its margins, its indents (left, right, first), whether it runs from right to left, and its side.
`negative-margins-native.json` has the left and the right end of each line in inches from the edge of the box, measured in
the PNG export at 300 dpi. Only output was measured.

Additional checks use the PDF line positions and ShapeSheet results from
`scripts/office/visio/record-visio-text-lines.ps1`, with Courier New at 6 pt and a 1 inch box unless specified.

- In a right-to-left paragraph (`Para.Flags=1`), the indents change sides. The limit for `IndLeft` and a
  hanging `IndFirst` still uses `LeftMargin`. The limit for `IndRight` still uses `RightMargin`.
- With a left margin of -0.3 inches, a zero right margin and half-inch tab stops, the three parts of
  `m<TAB>mm<TAB>mmm` start at 0, 0.5 and 1 inch. The same stops run from the opposite edge in right-to-left text.
  `TEXTWIDTH` includes both signed margins and returns the absolute length if their sum takes it below zero.
- Visio compares `IndLeft + LeftMargin + RightMargin` with `TxtWidth - LeftMargin - RightMargin`. A positive
  indent beyond that space resets to the box width less twice the left margin, down to zero. Changing the
  order of the additions changes the result at the limit. For example, with margins of 0 and 0.4 inches,
  an indent of 0.2 inches puts the text at 1 inch. Positive right and first-line indents take the remaining
  room in that order. The line starts and widths in `negative-margins-native.test.ts` cover both directions.
