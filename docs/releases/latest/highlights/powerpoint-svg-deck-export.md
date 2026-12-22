---
title: SVG export that looks like the deck
product: powerpoint
date: 2026-12-22
---

`pptx export-svg` and the MCP SVG tools now draw slides with the deck around them. Tables keep their
style and their rows grow for the text, charts have axes, legends and labels, equations are drawn
instead of printed as "[Equation]", Chinese and Japanese text wraps at its box, and Arabic text
reads right to left with its bullets at the right.

Shadows, glow, soft edges and reflections come along too, and so do text columns and picture
bullets. The viewers print slides through the same drawing.

The export also tells you what it left out, such as a 3-D bevel, slide by slide. The files
load nothing from the web.

![A slide exported before and after the change](../assets/powerpoint-svg-deck-export.webp)

_One slide exported before (left) and after (right): the chart gains its axes and legend, the table its style._

Learn more: [SVG export](../../../pptx/core/svg-export.md)
