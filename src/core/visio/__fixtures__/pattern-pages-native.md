# Patterns taken from another page

![Visio 16 PNG export of the ten lines](pattern-pages-native.png)

`scripts/office/visio/record-visio-pattern-pages.ps1` draws two pattern masters, a red zigzag and
a red semicircle repeated above the stroke. The VSDX and the 144 dpi PNG of the first page are
outputs of Visio 16.0. They contain no third-party content.

The first row uses the pattern names directly. The next three take the pattern of a shape on the
second page, directly, inside `GUARD` and inside `SETATREF`. That shape refers to a second shape
on its own page. The last row takes each name from a user cell in the second page's PageSheet.
Visio draws all five rows alike, with eleven peaks on each straight line and six marks on each arc.
The second page also has a line of each kind that takes its pattern from the last row of the first.

`pattern-pages-native.test.ts` compares the paths and colours with those of the first row.
Only output was measured.
