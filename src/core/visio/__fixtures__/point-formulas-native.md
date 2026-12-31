# Polylines and curves whose points are formulas

What Visio 16.0 (build 20625) writes when the points of a `PolylineTo` or `NURBSTo` row are not plain numbers.

![Visio 16, the renderer before the fix and after it](point-formulas-native.png)

- `F` has the formula, with references (`Width*0.62`, `Controls.Row_2.Y`). `V` has the same function with the points as
  Visio last worked them out: `POLYLINE(1, 1, 0.992,1.116, ...)`.
- `resized` is a copy of the first star with another size. Its formula is the same, its `V` has the points for its own size.

Before, the formula was read first, and the outline was left out when it held anything but numbers. Now `V` is read, and the
formula only when there is no function in `V`.

`point-formulas-native.vsdx` was made with Visio 16.0 (build 20625) and contains no third-party content. Only output was
measured; no Visio binary was inspected.
