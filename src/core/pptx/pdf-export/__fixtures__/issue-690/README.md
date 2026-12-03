# PowerPoint value-axis label side fixtures

The stacked bar and column decks attached to
[issue #690](https://github.com/ChristopherVR/ooxml/issues/690). Each combines a
category axis orientation (`minMax` or `maxMin`) with a value axis `c:tickLblPos`
(`nextTo`, `low` or `high`). The expected label positions in
`chart-value-label-side.test.ts` were read from the PowerPoint 16 PDF exports
linked from the issue.
