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
the PNG export at 300 dpi. A hanging indent in a text from right to left with a negative margin differs and is left out.
Only output was measured; no Visio binary was inspected.
