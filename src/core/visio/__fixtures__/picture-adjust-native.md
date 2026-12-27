# Image Properties cells of a picture, as Visio 16 paints them

`scripts/office/visio/record-visio-picture-adjust.ps1` draws a test picture, imports it 45 times into
an owned `Visio.InvisibleApp`, sets the cells through COM and exports the page. The `.vsdx` is what
Visio saved, the `.png` its export at one pixel per picture pixel, and the `.json` holds values read
from the export at four times that size, at the middle of a picture pixel:

- `ramp`: a grey ramp, source values 64, 80 ... 240
- `patches`: sixteen colours; `edge`: 24 pixels across an edge from 64 to 192
- `see`: half transparent red and grey, and black at 25, 50 and 75 percent, over white

The export resamples, so a value next to an edge is a blend of its neighbours or up to a tenth of the
step beyond them, and a ramp value may be one or two levels off.

## Order

Denoise, Blur, Sharpen, Brightness with Contrast, Gamma, Transparency. The cells of a master are
inherited like any other. PNG and JPEG behave the same. Colours are never multiplied by the opacity
first.

A value outside 0 to 1 is neutral, except Gamma, which is held to 1/32 or more. Visio drops such a
value when it is set, so `outside 0 to 1` in the drawing has none of them; this was measured on a copy
of the drawing with the values written into its XML, where Visio showed 50% or 0% for each.

## Colours

`x` runs from 0 to 255, `b` and `c` are the cells, 0.5 is neutral.

- slope `s = 2c` up to 0.5 and `0.5 / (1 - c)` above; at 1 every channel is split at 127.5
- `out = s x + 127.5 (1 - s) + 127.5 (2b - 1) (1 + s)`, held to 0 to 255, its fraction dropped
- a brightness of 0.6 or 0.7 gives whole numbers, which Visio takes for one less
- then `out = 255 (out / 255) ^ (1 / gamma)`, its fraction dropped; below 1 darkens
- Transparency `t` is a plain opacity of `1 - t`

| Cell            | 64  | 96  | 128 | 160 | 192 | 224 |
| --------------- | --- | --- | --- | --- | --- | --- |
| Brightness 0.25 | 0   | 0   | 0   | 32  | 64  | 96  |
| Brightness 0.4  | 14  | 46  | 78  | 110 | 142 | 174 |
| Brightness 0.6  | 115 | 148 | 180 | 212 | 244 | 255 |
| Brightness 0.75 | 192 | 224 | 255 | 255 | 255 | 255 |
| Contrast 0.25   | 95  | 111 | 127 | 143 | 159 | 175 |
| Contrast 0.4    | 77  | 102 | 128 | 154 | 179 | 205 |
| Contrast 0.6    | 49  | 89  | 129 | 169 | 209 | 249 |
| Contrast 0.75   | 2   | 66  | 130 | 194 | 255 | 255 |
| Contrast 0.9    | 0   | 0   | 129 | 255 | 255 | 255 |
| Gamma 0.5       | 16  | 36  | 65  | 101 | 145 | 198 |
| Gamma 2         | 128 | 157 | 181 | 202 | 222 | 239 |
| Gamma 4         | 180 | 199 | 214 | 226 | 237 | 246 |

Before this was measured the viewer shifted by `b - 0.5`, half as far, used the slope `2c` above 0.5
too, and read no gamma: Brightness 0.75 painted 64 as 128 instead of 192.

`picture-cells.test.ts` holds the viewer to these: the flat colours exactly, apart from that one level.

## Filters

`picture-filters-native.*` come from `record-visio-picture-filters.ps1`: noise, edges and single pixels
of 40 by 30, a see-through picture of the same size, four small ones and the first one as a JPEG, 34
settings of the cells in all. `picture-filters.test.ts` holds the kernels to the 27 of a PNG, and
`e2e/visio/picture-filters.spec.ts` the pictures of a browser to all of them: our own JPEG decoder
smooths colours another way than Visio, so that even a neutral JPEG is 7.9 levels off with it. Each picture was exported alone with 100
export pixels for one of its own (200 for a small one, as Visio rounds the size of a small export, 900
to 896), and the middle one of them kept: an export of the whole page places a picture up to two pixels
off. Even so the export smooths a little. At the middle of a pixel it takes
0.8644 of it, 0.0938 of the next ones and -0.026 of the second next ones, in both directions, on
colours multiplied by the opacity. The test does the same to our pixels. The weights were fitted to about
300 earlier exports.

The filters work on the stored pixels, whatever size the picture is drawn at, after a picture of more
than about 5 million pixels was reduced to that. Beyond a border lies the mirror image, which does not
repeat the pixels of the border: one to the left of the first pixel is the second. A picture smaller than
the kernel in either direction is not filtered: Blur 1 does nothing at 9 by 9 pixels and works at 10
by 10, Sharpen 1 does nothing at 6 by 6 and works at 7 by 7.

- **Denoise**, any value above 0: the median of 3 by 3 pixels per channel, written back at once, so a
  pixel sees the ones done before it. First come the top and bottom rows from the left, then the left
  and right columns from the bottom, which does the corners a second time, then the pixels inside, row by
  row from the bottom and from left to right. The opacity stays.
  This holds for pictures with a colour of its own in each pixel. **Not settled**: in an opaque PNG or
  GIF with a palette Visio changes only a few pixels, 81 of 1200 in noise of 8 colours and 28 of 1200 in
  noise of 32, most of them along the borders and in some rows, partly to colours that are not in the
  palette. The median is 25 levels off there and no Denoise at all 3.3 and 1.7, so the viewer
  leaves such a picture as it is. The same pixels
  without a palette match (0.5), and so do Blur (0.4) and Sharpen (1.2) with one.
- **Blur**: the whole weights `round((26 - 25b) exp(-i^2 / (128 b^2)))`, `i = 0, 1, ...` while above 0,
  horizontally towards the left neighbours and then vertically towards the lower ones, starting half
  the length (rounded down) on the other side. At 1 it is the mean of 10 pixels. Under about 0.045 it
  does nothing. The opacity is blurred too.
- **Sharpen**: the pixel times 21 less its neighbours on both sides times these weights, over the sum,
  horizontally and then vertically, held to 0 to 255 after each:

| Sharpen from | 1st | 2nd | 3rd |
| ------------ | --- | --- | --- |
| 0            | 2   | 1   |     |
| 0.125        | 3   | 1   |     |
| 0.375        | 4   | 1   |     |
| 0.5          | 4   | 2   | 1   |
| 0.625        | 5   | 2   | 1   |
| 0.875        | 6   | 2   | 1   |
