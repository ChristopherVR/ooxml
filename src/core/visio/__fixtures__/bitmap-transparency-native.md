# Bitmap transparency

Visio stores pictures as uncompressed bitmaps and exports them as PNG:

- `alpha`: the fourth byte of a 32-bit pixel is straight alpha. A browser ignores it in a BMP, so transparent
  icons had a black box.
- `masks`: a bitmap with colour masks is opaque. Visio saves it with a pixel offset of 54, which leaves out the
  12 bytes of masks. The reader took that for damage and left the picture out.
- `zero alpha`: the alpha is used even when all of it is zero, so Visio shows nothing.

![Visio 16, the renderer before the fix and after it](bitmap-transparency-native.png)

`bitmap-transparency-native.vsdx` is generated and contains no third-party content. `bitmap-transparency-native.json` holds
pixels of the PNG pictures in the SVG that Visio 16.0 (build 20625) exported.
Only output was measured; no Visio binary was inspected.
