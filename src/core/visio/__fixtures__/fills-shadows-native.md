# Fills with a gradient, and shadows

What Visio 16.0 painted for generated shapes, sampled from its PNG export.

![Visio 16, the renderer before the fix and after it](fills-shadows-native.png)

Page `gradient`, `FillPattern` or `LinePattern` 0, 1 and 5 with the gradient switch off and on:

- A fill gradient that is on is painted over every fill pattern, 0 included. Off, pattern 0 paints nothing.
- Line pattern 0 paints nothing, with or without a gradient.
- On without saved stops, a drawing without a theme paints white (the one stop of its root style). With a single stop and
  the others deleted it paints nothing.

Page `show`, `ShapeShdwShow` 0, 1 and 2 on a shape, a group and its member (shape shadows are red, those of members green):

- A shape that is not in a group shows its shadow with every value.
- A member shows its own shadow with 0 and 2, none with 1, whatever the group says.
- A group with 0 casts the shadow of its own geometry only. With 1 or 2 it casts that of all it draws, the shadows of its
  members included, beneath all of them. In another group, 1 casts none.

Page `opacity`:

- A fill casts its shadow in proportion to its own opacity, a fully clear one casts none, and a gradient fades its shadow.
- A line casts its shadow by its own opacity. A fully clear line still casts a full shadow, but only when the shadow is not
  blurred and the fill is absent or opaque.
- `ShapeShdwType` 0 takes the offset of the page and ignores the blur.
- Text casts a shadow only when the fill pattern is 0. This is recorded and not drawn yet.

`fills-shadows-native.vsdx` and `fills-shadows-native.json` are written by
`scripts/office/visio/record-visio-fills-shadows.ps1` and contain no third-party content.
Only output was measured; no Visio binary was inspected.
