# Where Visio turns a group

![Fifteen groups of coloured panels in Visio 16](scene-centre-native.png)

`scripts/office/visio/record-visio-scene-centre.ps1` draws the panels from scratch with
`Visio.InvisibleApp` and saves the VSDX and a 144 dpi PNG. Only the rendered output of
Visio 16 was measured. The drawing contains no third-party content.

Every group starts with three panels. After grouping the script changes the last panel.
The group keeps its original size. From left to right in each row the examples show

1. All three panels, the blue panel with `Geometry1.NoShow`, then an empty panel with
   hidden text. The red and green panels move to the left in the last two groups.
2. A nested pair turned by its 2-D angle under the outer camera, a parallel view with
   `NoFill` and `NoLine` on the last panel, and a moved blue panel in an angled group.
3. A layer with visibility and printing off, a fully transparent fill, and a shortened
   path. Only shortening the path moves the other panels.
4. A label in the last panel, a label on the group itself, and a turn around the
   horizontal axis with hidden geometry above the coloured panels.
5. A thick outline under a half turn, a group's own label in perspective, and a
   flipped group at 305 degrees with one member's geometry hidden.

`src/ui/src/visio/scene-centre-native.test.ts` measures the four edges of each red and
green panel against the PNG. Using the saved group size put 24 of the 30 panels more
than 3 pixels away, up to 65.4 pixels. Measuring the drawing puts all 30 within 2.4 pixels.
The test also checks the centre of the group's own label and toggles the hidden layer.
