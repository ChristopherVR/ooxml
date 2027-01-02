# Bold text in fonts without a bold, and a font named by its style

![Visio 16 and the renderer before and after the fix](fonts-without-bold-native.png)

- MS PGothic, MS Gothic, SimSun and Lucida Console have no bold. Chrome on Windows makes one and moves the letters 0.02 em
  apart. Visio 16.0 (build 20625) moves them by one unit of the font at most, so its lines are as long as regular ones.
- Gill Sans Ultra Bold is the name of a style, which a browser finds only as the full name of a face. Before, it was drawn in
  another font.
- Arial has a real bold and stays as it was.

Chrome takes the bitmaps inside MS PGothic, MS Gothic and SimSun where the text is about 11 to 22 pixels high, and they are
wider. Lines in these fonts are still too long at such a zoom. The picture was drawn larger.

`fonts-without-bold-native.vsdx` was made with Visio 16.0 (build 20625) and contains no third-party content. Only output was
measured; no Visio binary was inspected.
