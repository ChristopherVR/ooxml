# Shapes with equal gradients share one

Symbols of old network and rack diagrams consist of many small shapes with gradients. A page with 20 computers and 12 servers has
260 of them, in 8 pairs of colors. The renderer samples a gradient of two colors in 256 steps, because Visio does not blend them
evenly, and it wrote these steps again for almost every shape. The scene limit of 100,000 stops counted them for every shape too, and
for each of the two or four regions of a rectangular gradient, so such drawings were refused.

Visio's own SVG export writes every different gradient once: 18 for the 640 squares of this drawing, with 2 lists of colors.

Now equal gradients are written once, also those placed in the coordinates of the shape. The sampled steps of a pair of colors form a
list of their own that the gradients refer to (`href`), and the limit counts such a list once. The picture is the same as before.

![Visio 16, the renderer before the fix and after it](shared-gradients-native.png)

`shared-gradients-native.vsdx` is generated and contains no third-party content.
`shared-gradients-native.json` holds the number of gradients and the lists of colors in the SVG that Visio 16.0 (build 20625)
exported. Only output was measured; no Visio binary was inspected.
