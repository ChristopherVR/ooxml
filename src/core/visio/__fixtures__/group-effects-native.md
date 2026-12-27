# Glow, reflection and soft edges of a group

`group-effects-native.vsdx` and `group-effects-theme-native.vsdx` are drawn by
`scripts/office/visio/record-visio-group-effects.ps1` in an invisible Visio 16.0 and contain no third-party content.
The theme of the second is the one of `theme-paint-native.vsdx`. `group-effects-native-<page>.png` are Visio's exports
at 96 pixels per inch, reduced to 128 colors; `group-effects-native.json` says where each case lies, in inches.

![Visio 16, the renderer before the fix and after it](group-effects-native.png)

**Glow**

- A glow set on a group is painted once, beneath the group, around all it draws together. It is not passed on to the
  members. Whatever is painted counts in full: fills that can be seen through, text, the opaque part of a picture, arrowheads,
  and the shadows, glows and reflections of members. The size rule is that of one shape (`glow-soft-edges-native.md`).
- Text of the group itself gets no glow, as the text of a single shape gets none, also when the group is turned in 3-D.
- Around a dashed line it follows the dashes.
- Around a soft shadow of a member it starts about three quarters of the blur outside it, around a glow a third of its size.
- A member keeps its own glow on top. Groups inside each other glow from the inside out.
- The shadow of a shape or group with a glow includes the glow, in the color of the shadow, and lies beneath it.
- A group with `ShapeShdwShow` 0 casts the shadow of its own geometry only. With a glow or a reflection it casts that of all
  it draws, as with `ShapeShdwShow` 1 or 2; soft edges do not change it. A group without geometry of its own casts none
  either way.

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
- A group with `DisplayMode` 0 and such an effect is not painted at all, members included.
- The shadow of a group includes the reflections of its members.
- The shadow of a shape with soft edges is soft too.
- A picture casts a shadow, around what is opaque in it.
- The glow of a group turned in 3-D is narrower than its size says.

Only output was measured; no Visio binary was inspected.
