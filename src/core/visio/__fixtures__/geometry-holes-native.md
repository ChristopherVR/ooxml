# Holes between geometry sections

Visio fills all filled geometry sections of a shape as one area, so where they overlap they cut holes.
`hole` has two nested squares, `island` three, and the inner square of `unfilled` stores NoFill and cuts
nothing. Every section used to be filled on its own, which painted the holes over.

![Visio 16, the renderer before the fix and after it](geometry-holes-native.png)

`geometry-holes-native.vsdx` is generated and contains no third-party content. `geometry-holes-native.json` says where the PNG
that Visio 16.0 (build 20625) exported shows the fill: 0.62 inches left of the centre (`edge`), 0.32
(`between`) and at the centre. Only output was measured; no Visio binary was inspected.
