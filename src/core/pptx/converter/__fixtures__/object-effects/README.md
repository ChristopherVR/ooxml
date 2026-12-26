# Shadows and reflections as PowerPoint places them

Three decks built for these checks. `shapes-groups-tables.pptx` holds scaled and skewed shadows with
each of the nine fixed points, turned and flipped shapes, reflections with their own scale, skew and
fade, and the effects of groups, tables and charts. `angles-lines-text.pptx` holds skews in both
directions with and without `rotWithShape`, and outlined shapes, lines and text. `defaults.pptx`
leaves attributes out.

`powerpoint.json` holds the box in points around 48 objects with their sharp shadow or reflection,
read off PowerPoint's own slide pictures at 3840 pixels (a quarter of a point per pixel). Objects that
touch another one, blurred effects and charts are not in it: a box says nothing about them.
PowerPoint 16.0.20625, exported through its documented COM object model.

## Measured

- A shadow or a reflection is the object under the matrix `x' = sx x + tan(kx) y`,
  `y' = tan(ky) x + sy y` about the point `algn` names, then moved by `dist` along `dir`. Of the three
  possible orders of scale and skew only this one matches in 37 cases.
- `algn` names a point of the box around what the object paints, its outline and arrow heads
  included, not of its frame. With `rotWithShape="0"` it is the box on the slide, after the turn;
  otherwise the box on the object's own axes. The text of a shape with a fill does not count.
- Without `sy` a reflection is not mirrored: the format's default is 100 %. Without `algn` the point
  is the middle of the lower edge. Without `dir` it moves to the right, not down. A `rot` attribute,
  which the format does not define, changes nothing.
- The reflection of a run of text is mirrored about its baseline, whatever letters it holds. Its
  distance grows with the font size (`dist` times the size in pixels times 0.0492; 12 to 72 pt), and it
  fades over about 0.94 em. These are measured from separate decks, not from these fixtures.
- The blur is the same in every direction, whatever the matrix.
- A reflection fades over its own box, from corner to corner along `fadeDir`. It mirrors the object
  with its shadow, glow and text, and lies below them all.
- A group casts one shadow. It has no inner shadow. A chart or a SmartArt drawing in a group gets none
  of the group's effects, and the fixed point is that of the box around the shapes alone.
- The fills and borders of a table have its effects, its text does not, and is not mirrored. The box
  counts the whole width of the outer borders.
- A chart casts the shadow of its frame, cut out where the frame is, even without a fill. Without
  `c:roundedCorners`, or with it on, the frame's corners are round. Soft edges fade only its fill.
- A shape without a fill or a line gives a plain shadow to its text; a scaled one is not drawn.

## Fitted

- The blur's standard deviation is 0.327 times `blurRad`, from the profiles of four edges. The exporter
  keeps the profile the editor paints, which is softer.
- The round corners of a chart have a radius of 10 pt.

## Known differences

46 boxes agree within 0.4 pt; the others are a tip of a sharply skewed triangle (0.75 pt; the picture
fades before its end) and a skewed table (1.3 pt).
