---
title: Metafile pictures are drawn
product: visio
date: 2026-12-28
---

Network, server and rack stencils hold their pictures as Windows metafiles. Only the simplest of them
were drawn, and the others left an empty place on the page. Metafiles with text, bitmaps, EMF+ or many
records, and older WMF pictures, now show up on the page and in SVG and PDF files, at the size and place
they have in Visio. Bitmaps with an opacity are shown with it too.

![Three pictures that used to be missing, and the same page now](../assets/visio-metafile-pictures.webp)

_An EMF with text, an EMF+ with a see-through circle and a WMF: before above, now below._

A picture that would take too long to draw is left out, and the notice on the drawing says why. The file
keeps every picture as it was.
