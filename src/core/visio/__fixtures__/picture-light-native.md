# Light and contrast on Visio pictures

`scripts/office/visio/record-visio-picture-light.ps1` creates the bitmaps and drawing from scratch.
Run it with `-OutputDirectory` pointing to an empty directory. The VSDX and three PNG exports come
from Visio 16.0. Only the rendered output was measured.

![Visio export of the picture grid](picture-light-native.png)

Page one has five lighting settings across and seven rows down. The first four rows compare
pictures with and without a turn, brightness, contrast, gamma and transparency. The next two
compare the flat and turned bevels of opaque PNG, JPEG, GIF, partly clear PNG and cropped PNG
pictures. Visio saved the imported GIF with PNG bytes. A separate test in
`relief/solid-parts.test.ts` checks actual GIF bytes. A line is visible through the clear
part of the fourth picture in row five. The last
row has wire frames, including a picture with only the material set. The first picture in each
of the last two rows has its geometry hidden, but the picture still shows and can be selected.
`e2e/visio/picture-light-native.spec.ts` compares the live page and static SVG with this 144 dpi
export, then selects those pictures.

![A tile and a picture under each of the fifteen lights](picture-light-native-faces.png)

Page two puts a mid-grey tile beside a picture of the same grey (128). Each pair faces the
viewer, then turns 140 degrees to show the back. The RGB levels on a tile and on a picture
match for all 30 pairs. They give the diffuse multiplier in 128ths. Separate grey ramps through
all 256 levels confirmed this to within one level. The lamps still determine the highlights.
`relief/solid-parts.test.ts` checks the 60 samples against this 96 dpi export.

![Eight brightness values at maximum contrast](picture-light-native-levels.png)

Page three shows all 256 channel levels at eight brightness settings with maximum contrast and
gamma 4. At brightness 3%, level 248 turns black and 249 turns white. `picture-cells.test.ts`
compares all 2,048 levels with Visio's 96 dpi export.
