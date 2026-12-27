# Where PowerPoint 16 puts the tiles of a picture

`native-picture-tile-placement.pptx` exported by PowerPoint 16 through automation (`Slide.Export` as a PNG of 1920 x 1080
and `Presentation.SaveCopyAs` as a PDF) in December 2026. Lengths are in slide pixels (96 to the inch).

| Shape                | Scale and mirroring | The pattern repeats every | Red bands start at         |
| -------------------- | ------------------- | ------------------------- | -------------------------- |
| Native tiled target  | 75% x 120%, `xy`    | 72 x 86.4                 | 108.7, 180.7, 252.7, 324.7 |
| Native tiled control | 125% x 120%, `xy`   | 120 x 86.4                | 582, 702, 822              |

- The slide picture mirrors every other tile. PowerPoint's own PDF has the tiles at the same places but mirrors none. Our
  PDF shows what the slide shows.
- A tile is as large as the picture at its own resolution: the same picture saved with 192 pixels to the inch (`pHYs`)
  repeats at half the size. This library takes 96 for every tiled picture, on the slide, in SVG and in the PDF.

Only output was measured; no PowerPoint binary was inspected.
