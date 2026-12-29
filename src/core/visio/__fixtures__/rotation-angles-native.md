# 3-D angles of more than half a turn

`RotationXAngle`, `RotationYAngle` and `RotationZAngle` can hold up to a whole turn either way: Visio 16 saves 200, 300 and
340 degrees as they are typed, and only takes whole turns off (360 becomes 0, and 400 becomes 40). They go around the
circle, so 200 degrees is the same as -160. The renderer stopped at 180 degrees, and showed the back of a shape that was
turned almost all the way around.

![Visio 16, the renderer before the fix and after it](rotation-angles-native.png)

`rotation-angles-native.vsdx` was made with Visio 16.0 (build 20625) and contains no third-party content. It has eight plates
turned by such angles and below each the same plate with the angle within half a turn (`within`). In the PNG export at 192 dpi
both rows are the same to the pixel. `rotation-angles-native.json` lists places of each plate on the page, in inches, with the
colour of the export there; places at an edge are left out. Only output was measured; no Visio binary was inspected.
