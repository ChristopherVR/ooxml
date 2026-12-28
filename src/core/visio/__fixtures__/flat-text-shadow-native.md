# The shadow of text that stays flat

`KeepTextFlat` leaves the text of a shape as it is when a 3-D rotation turns the shape. Visio 16 does not leave the
shadow of that text alone. Each text lies above its box, so that the two shadows can be told apart.

![Visio 16](flat-text-shadow-native.png)

From below, in the order of `flat-text-shadow-native.json`:

- The shape's own shadow: with a line and no fill, the shadow of the text is turned like the box. With neither, the text
  has none. With a fill, no text has one.
- The shadow of a group that is not turned leaves the text flat, whatever the group draws.
- The shadow of a turned group turns the text, also without a line, once the group draws anything else: a line, a fill or
  a text that is turned. Flat text alone has none.

`flat-text-shadow-native.vsdx` is generated and contains no third-party content. `flat-text-shadow-native.json` holds how
wide the shadow of the text is in the PNG export of Visio 16.0 (build 20625), against the text itself. Only output was
measured; no Visio binary was inspected.
