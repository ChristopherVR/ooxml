# Text margins that are not saved

Files that Visio saves always have the text margins, at least in their base style. In a file that has none, Visio takes 0
for all four. The renderer took 0.04 inch, so the text stood too far from the edge.

![Visio 16, the renderer before the fix and after it](missing-margin-native.png)

`missing-margin-native.vsdx` is generated and contains no third-party content. `missing-margin-native.json` holds the
margins in inches that the cells `LeftMargin`, `RightMargin`, `TopMargin` and `BottomMargin` have in Visio 16.0 (build
20625). In its PNG export at 200 pixels an inch the text starts 7, 7, 15 and 19 pixels after the edge of the boxes. Only
output was measured; no Visio binary was inspected.
