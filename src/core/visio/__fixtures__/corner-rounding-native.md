# Rounded corners at any angle

`Rounding` is the radius of the arc at a corner between two straight lines. The renderer rounded rectangles and open lines
with right angles only, and left the whole outline sharp as soon as one corner had another angle.

![Visio 16, the renderer before the fix and after it](corner-rounding-native.png)

- An arc takes `radius * tan(turn / 2)` of both lines at its corner.
- Where that is too much, the arc gets smaller. The first line and every line after a corner give up to half their length.
  A line before a corner gives all that the corner before it has left. So the same line drawn backwards can get other radii.
- The corner that closes an outline comes last and takes what its neighbors have left, on both sides.
- A section with several parts is a set of open lines: where such a part ends at its start, the corner stays sharp. A
  move-to after the outline is such a part. Only the first line of the section gives up to half its length, not that of
  a later part (`rounded-parts.test.ts`).
- A line straight on or straight back has no arc. The corners after it are rounded.
- A corner on a repeated point stays sharp, the others are rounded. Visio's SVG export rounds that one as well; its page and
  its PNG do not, and the renderer follows the page.

Not measured to the end, and left sharp as before: outlines with curves. Visio rounds the corner between a line and an arc
too.

`corner-rounding-native.vsdx` was made with Visio 16.0 (build 20625) and contains no third-party content.
`corner-rounding-native.json` holds the radii in inches in the order of the outline, from Visio's SVG export, except for the
repeated point. Only output was measured; no Visio binary was inspected.
