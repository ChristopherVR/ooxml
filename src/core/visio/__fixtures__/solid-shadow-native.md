# Shadows behind pictures and shapes turned in 3-D

Run `scripts/office/visio/record-visio-solid-shadow.ps1` with `-OutputDirectory` pointing to
an empty directory. It creates a four-quadrant bitmap, lays out 40 shapes in a new drawing,
and saves the VSDX and this 144 dpi PNG with Visio 16.0.

![Visio export with violet shadows behind tilted rectangles and pictures](solid-shadow-native.png)

The first six rows compare a flat rectangle, a lit one, a bevel, a bevel with depth and a
beveled picture. The turn changes by row, ending with a turn on three axes and one with
65 degrees of perspective. Every shadow has the same page offsets of 0.2 and -0.19 inches.
The offset turns with the shape. Adding 9 points of bevel height and then 14 points of
depth moves the shadow farther behind it.

The last two rows show five pictures turned by 140 and 40 degrees. The first picture has
no depth. The next two have depth without and with a red fill. The last pair adds a bevel.
The back shows the picture reversed and shifted by the total depth. Without a fill, the
wall across from the viewer is also visible.

`e2e/visio/solid-shadow-native.spec.ts` compares the SVG export at 144 dpi with this PNG.
It checks both directions of the shadow mask within three pixels and samples all four
quadrants and the right wall in the last two rows. `ui/effect-boxes.test.ts` checks the
effect bounds in a turned and scaled frame. `relief/solid-parts.test.ts` covers pictures
with clear areas, a crop, a filter and a page without room for more walls.
