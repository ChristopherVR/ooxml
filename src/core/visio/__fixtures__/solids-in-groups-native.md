# Solids inside solids in a 3-D group

What Visio 16.0 (build 20625) paints in its PNG export for groups turned by 3-D Rotation whose members lie in each other,
and for the shadow and the glow of solids.

- Visio works with real depth. Of a solid that lies in the face of another one, only what is higher than that face is
  seen, whatever is drawn first. The face of a bevel such as Relaxed Inset lies lower than its rim. Of two solids with an
  Angle bevel in one plane only the flat top of the inner one is left.
- The same goes for a solid on a flat card: its sides are behind the card.
- The shadow of a solid, alone or in a group, is that of the outline of its back, which lies the height of the bevel and the
  depth behind its plane. The glow of a group is around that outline too.
- A translucent panel tints only what lies behind its face. For an adjacent opaque, filled bevel without a line,
  the viewer paints the body behind the panel and the exposed part in front. More complex intersections, pictures
  and translucent inserts still use whole shapes.

![Visio 16, the renderer before the fix and after it](solids-in-groups-native.png)

`solids-in-groups-native.vsdx` was made with Visio 16.0 (build 20625) and contains no third-party content.
`solids-in-groups-native.json` lists places of each group on the page, in inches, with the colour of the export there; places
at an edge or in a steep highlight are left out. Only output was measured; no Visio binary was inspected.

For the transparency cases in `solids-in-groups-native.test.ts`, copies of this drawing changed only the orange
panels. Each copy set either `FillForegndTrans` to 0.5 or `BevelMaterialType` to 10 or 11. The expected colours
come from Visio 16 PDF exports sampled at 288 pixels per inch, measured from the bottom left of the page.
