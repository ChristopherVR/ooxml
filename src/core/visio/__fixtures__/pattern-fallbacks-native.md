# Custom patterns chosen by a fallback

![Visio 16 PNG export of all twelve lines](pattern-fallbacks-native.png)

`scripts/office/visio/record-visio-pattern-pages.ps1 -Fallbacks -OutputDirectory dist/native-fallback`
draws these shapes in Visio 16.0. The VSDX and the 144 dpi PNG contain no third-party content.

The left line turns twice and carries eleven red peaks. The right line follows two arcs and
carries six red scallops. The first row names each master directly. Visio draws the other five
rows the same way.

1. `GUARD(THEMEVAL("LinePattern",...))` takes the pattern of a line on the second page.
2. `IFERROR` takes that pattern when a cell on the second page has a saved `#DIV/0!` error.
3. `IFERROR` takes that pattern when the first argument is `1/0`.
4. `USE(IFERROR(...,"Missing"))` takes the saved name from the second page.
5. `USE(IFERROR(...))` takes the name from the second argument after the saved error.

Before the fix the viewer drew solid blue and black strokes in the last five rows. `pattern-pages-native.test.ts`
checks their paths and ink against the first row and follows a reference back from the second
page. Only output was measured.
