# Which member covers a beveled picture

![Two rows of blue pictures and orange panels in Visio 16](scene-order-native.png)

`scripts/office/visio/record-visio-scene-order.ps1` draws a blue bitmap and twelve groups
from scratch. It saves the VSDX and a 144 dpi PNG through `Visio.InvisibleApp`. Only the
rendered output was measured. The drawing contains no third-party content.

Each group turns by 0.2 radians around X. The member drawn first has `DistanceFromGround`
of 0.3 inches. In the top row that is the beveled picture, in the bottom row the panel.
In the first five columns the panel is flat.

| Column | Picture frame or panel | What covers the centre |
| --- | --- | --- |
| 1 | Picture without a fill or line | Last drawn |
| 2 | Picture with `Geometry1.NoShow` | Last drawn |
| 3 | Filled frame | Raised member |
| 4 | Frame with a line | Raised member |
| 5 | Fill and line disabled by `Geometry1.NoFill` and `Geometry1.NoLine` | Last drawn |
| 6 | Picture without a fill or line, panel with a bevel | Raised member |

`scene-3d.test.ts` compares the last painted member with the centre pixel of each tile.
Counting an unpainted path as a solid reversed both rows of columns 1 and 5.
All twelve now agree with Visio.
