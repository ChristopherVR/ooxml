# Thin lines of a metafile picture

How wide Visio 16.0 draws the lines of an EMF or WMF picture that is shown smaller or larger than it was drawn, measured in
its PNG exports as the black across a line, in pixels.

- **A line is never thinner than one pixel of the output.** The least width is not a size on the page nor a share of the
  picture: at 96, 192 and 300 pixels per inch it is one pixel each time. So lines that lie close together run into a dark
  area as the picture shrinks.
  A grille of lines one unit wide and six apart is 0.22 dark where a unit is 0.768 pixels, 0.43 at 0.384, 0.78 at 0.192 and
  0.96 at 0.096, where the true widths would give 0.17 each time.
- The type of pen does not matter: `CreatePen` of width 0 and more, `ExtCreatePen` cosmetic and geometric, and EMF+ pens
  with and without smoothing. A WMF behaves the same; Visio turns it into an EMF when it is inserted.
- Such a line is antialiased: between two pixels it colors both by a half. Its total stays one pixel.
- The line falls back to one pixel while its true width is under 1.5 pixels, and is as wide as it was drawn from there on.
- A pen of width 0 is one pixel at every size. A pen of width 1 grows with an enlarged picture.
- In a picture stretched unevenly an upright line is widened by the scale across the page and a level one by the scale
  down it. While the narrower of the two is under 1.5 pixels the whole line is one pixel wide, whichever way it runs.
- **Filled shapes get no least width.** A bar a tenth of a pixel wide has a tenth of the color.
- The lines of ordinary Visio shapes follow the same rule, the 1.5 pixels included.
- **Dashes are counted from the saved width of the line**, also when that is under a pixel: at 96 pixels per inch a dash and
  gap of pattern 2 take 3.8 pixels at 0.24 pt, 8 at 0.5 pt and 16 at 1 pt. A line of 0 pt has its dashes counted from one
  pixel of the output, so they take 12 pixels at 96 and at 192 per inch. A dashed line that has a width is not widened to a
  pixel but gets paler. Under about 0.13 pt Visio draws the dashes nearly without gaps.
- **PDF export keeps the true width**, with a least width of 0.14 pt. For a metafile that is applied at the picture's own size
  and then shrinks with it, so there it only matters for a pen of width 0. SVG export puts the metafile itself into the file.

What we do:

- On screen a solid line under one and a half pixels is one pixel of the screen wide, at any zoom without drawing the page
  again (`--vv-hairline`), also in presentation mode and in the pictures of masters. PNG export, and a PDF page that has to
  become a picture, use the pixels of that picture.
- Very fine dashed lines are widened too; see [thin lines of shapes](thin-lines-native.md).
- Where nobody sets `--vv-hairline`, as in a page that a host draws with `renderPage`, lines keep their saved width.
- An SVG, a vector PDF page and a print keep the true width. An SVG has it in the plain `stroke-width` attribute.
- In a classic EMF drawn as shapes, a pen of width 0 stays one pixel wide when enlarged. At 96 and 192 pixels per inch
  the neighbouring pen of width 1 grows to about 1.5 and 3 pixels in the enlarged crop. The screen and raster tests use
  the two recorded pens at each resolution.
- A thick pen in a picture stretched unevenly still keeps its two widths where Visio falls back to one pixel.
  A metafile kept as an SVG image has no access to the zoom of its placement.

![Visio 16, the renderer before the fix and after it](metafile-lines-native.png)

`metafile-lines-native.vsdx` is drawn by `scripts/office/visio/record-visio-metafile-lines.ps1` in an invisible Visio and
contains no third-party content. `metafile-lines-native.json` has the widths at 96 and 192 pixels per inch; `pens` and `bars`
are in the units of the metafile, a tenth of a millimeter. Its second page has the dashed lines: their numbers are the mean black
along the line, its width by the share of it that is drawn. The other pens, the WMF, 300 pixels per inch and the PDF were measured
once with files like it. Only output was measured; no Visio binary was inspected.
