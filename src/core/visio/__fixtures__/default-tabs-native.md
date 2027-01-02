# Tabs at the default spacing that lead past the edge

Where Visio 16.0 (build 20625) puts text after tabs in paragraphs without tab stops of their own, when it does not fit on the
line.

![Visio 16, before and after the fix](default-tabs-native.png)

- The text goes to the next line and takes its last tab along, so it starts at the first default position there.
- This is also so when the next default position is past the edge of the text or in its right indent. Only a tab at a left stop
  that is set there stays on its line (`tab-edge-native.md`).
- The tabs before the last one stay on the first line.

The boxes are 2.3 inches wide, the one with the long word 2, without margins. The text is in Arial, 10 pt, with default tabs of
0.5 inches.

`default-tabs-native.vsdx` was made with Visio 16.0 (build 20625) and contains no third-party content. The numbers in
`default-tabs-native.test.ts` are from its picture export. Only output was measured; no Visio binary was inspected.
