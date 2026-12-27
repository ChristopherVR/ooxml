# Glow, reflection and soft edges of a group

`group-effects-native.vsdx` and `group-effects-theme-native.vsdx` are drawn by
`scripts/office/visio/record-visio-group-effects.ps1` in an invisible Visio 16.0 and contain no third-party content.
The theme of the second is the one of `theme-paint-native.vsdx`. `group-effects-native-<page>.png` are Visio's exports
at 96 pixels per inch, reduced to 128 colors; `group-effects-native.json` says where each case lies, in inches.

`group-effects-edges-native.vsdx`, its picture and its cases (page `edges`) come from the same script with `-Only edges`.
`group-effects-three-glows-native.png` is the case `three glows` from an export of that page at 192 pixels per inch.

![Visio 16, the renderer before the fix and after it](group-effects-native.png)

**Glow**

- A glow set on a group is painted once, beneath the group, around all it draws together. It is not passed on to the
  members. Whatever is painted counts in full: fills that can be seen through, text, the opaque part of a picture, arrowheads,
  and the shadows, glows and reflections of members. The size rule is that of one shape (`glow-soft-edges-native.md`).
- Text of the group itself gets no glow, as the text of a single shape gets none, also when the group is turned in 3-D.
- Around a dashed line it follows the dashes.
- Around a soft shadow of a member it starts about three quarters of the blur outside it, around a glow where that is last
  seen: from one 9 pt glow to the next around it is 7.9 pt. Measured at 192 and 300 pixels per inch; at 96, Visio rounds each
  of them to whole pixels, so that ours lie a little further from the pictures here than from larger ones.
- Around the reflection of a member it goes round the corners where the reflection has faded out.
- The glow of a group turned in 3-D lies in the plane of the group: turned by 60 degrees it is half as wide across the
  axis. Before that its half strength is 0.35 of the size away from the edge and not 0.43, with the same blur, also when the group is only
  turned about z. Turned by 0 degrees it is that of a flat group. We widen it by 0.37 of its size instead of 0.45.
- A member keeps its own glow on top. Groups inside each other glow from the inside out.
- The shadow of a shape or group with a glow includes the glow, in the color of the shadow, and lies beneath it.
- A group with `ShapeShdwShow` 0 casts the shadow of its own geometry only. With a glow or a reflection it casts that of all
  it draws, as with `ShapeShdwShow` 1 or 2; soft edges do not change it. A group without geometry of its own casts none
  either way.
- The shadow of a group includes the reflections of its members, as faded and as blurred as they are.
- The shadow of a shape with soft edges is as soft as the shape, and blurred on top when the shadow is soft.

**Reflection, of one shape as well as of a group**

- It mirrors everything painted: text, arrowheads, pictures, bevels as they are lit, shadow, glow and the reflections of
  members.
- It falls towards the bottom of the page whichever way the shape, or the group it is in, is turned or flipped.
- The mirror line is half of ReflectionDist below the lowest outline, half the width of the line and the length of an
  arrowhead included. A line that is not painted counts, `NoShow` geometry does not. Nor do text, shadows and glows. A
  shape without any outline has no reflection.
- It starts at `1 - ReflectionTrans` on the mirror line and has faded out ReflectionSize of the way to the mirrored top.
- The blur has a deviation of a third of ReflectionBlur.
- It lies beneath the shadow, which lies beneath the glow.

**Soft edges** set on a group change its own geometry only. Members stay sharp.

An effect from the theme, a style or a master is painted like one set on the group itself.

What Visio does and we do not:

- A member that its layer hides is painted again when the group has a glow, a reflection or a shadow of all it draws.
  That shows what somebody hid, so we do not follow it in any output.
- A group with `DisplayMode` 0 and such an effect is not painted at all, members included, on the page and in a PNG. A
  glow set to be fully clear is enough; soft edges, the shadow of its own geometry and effects of members are not. A
  glow of a group around it paints it again, with its own geometry. Visio's PDF export shows the members of all these
  without the effect, as we do.
- The text of a group flipped vertically stays upright.
- A bevel has a bright line along its top edge.
- A picture casts a shadow, around what is opaque in it.

Only output was measured; no Visio binary was inspected.
