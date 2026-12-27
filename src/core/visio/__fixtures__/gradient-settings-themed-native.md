# Gradient settings left to the theme

A shape can have gradient colours of its own and leave the other settings to the theme (`Themed`), or not save them at all.
The reader dropped a gradient without a saved direction, and one that does not turn with its shape, and painted the
foreground colour.

Upper row, the settings are `Themed`. Visio takes them from the format the theme selects:

| Theme fill | Direction | Angle | Turns with the shape |
|---|---|---|---|
| 1, solid colour | 0 | 90° | no; yes in the built-in themes 1 to 60 |
| 2 and 3, `a:lin` | 0 | `ang` | `rotWithShape` |
| 4, `path="circle"` | 1, 2, 3, 6 or 7, by `a:fillToRect` | 90° | `rotWithShape` |
| 5, `path="rect"` | 8 to 12, by `a:fillToRect` | 90° | `rotWithShape` |
| 6, `path="shape"` | 13 | 90° | `rotWithShape` |

A path with its focus anywhere else has the direction 0. `FillGradientEnabled` is 0 for a solid fill and 1 for the others.
Settings that are not saved at all are the direction 0 and a gradient that turns.

Lower row, `RotateGradientWithShape` is 0: the gradient keeps its direction on the page and spans the upright box around
the turned shape. Turning and mirroring do not change it. Directions 8 to 12 on a turned shape are still painted flat.

![Visio 16, the renderer before the fix and after it](gradient-settings-themed-native.png)

`gradient-settings-themed-native.vsdx` is generated and contains no third-party content.
`gradient-settings-themed-native.json` holds the cell results Visio 16.0 (build 20625) reported for the upper row.
Only output was measured; no Visio binary was inspected.
