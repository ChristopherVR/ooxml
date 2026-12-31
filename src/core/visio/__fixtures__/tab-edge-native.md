# Tab stops at the right edge of a text

Where Visio 16.0 (build 20625) puts text after a tab when the stop is close to the right edge of the text or past it.

![Visio 16 and the renderer after the fix](tab-edge-native.png)

- At a centre, right or decimal stop, text that would go past the edge moves back until it ends there. It does not go to the
  next line as long as it fits behind the text before the tab. This holds for several words too.
- A stop past the edge is left out, whatever its alignment. The next stop inside is taken, else the default spacing.
- At a left stop, text that does not fit goes to the next line, as before.

The boxes are 2.5 inches wide without margins, the text is in Arial, 10 pt.

Before, text after such a stop went to the next line.

`tab-edge-native.vsdx` was made with Visio 16.0 (build 20625) and contains no third-party content. The numbers in
`tab-edge-native.test.ts` are from its SVG export. Only output was measured; no Visio binary was inspected.
