# Thin lines of embedded pictures

![Visio 16 and the renderer before and after the fix](thin-picture-lines-native.png)

Old metafiles, such as the firewalls and servers of network stencils, have lines of a hundredth of a millimeter. Windows paints
no line thinner than a pixel, so they are always visible in Visio. Drawn at their own width they vanish.

The same picture stands on the page in three sizes. A line is at least 0.25 pt wide now in each of them.

`thin-picture-lines-native.vsdx` was made with Visio 16.0 (build 20625) from a metafile drawn for it, and contains no third-party
content. Only output was measured; no Visio binary was inspected.
