---
title: Large drawings open and can be edited
product: visio
date: 2026-12-28
---

In Chrome, Edge and other Chromium browsers on a computer, a page of 28,000 shapes now opens, where
one of 10,000 ordinary shapes could already be refused for its size. A page of 10,000 labelled
rectangles was on screen in about seven seconds on our test computer, one of 28,000 in under twenty.
Browsers that do not tell a page how much memory it has, such as Firefox and Safari, still stop at
about 10,000 ordinary shapes.

Much larger drawings can be edited too: a flowchart of 12,000 shapes with glued connectors, where
about 4,800 was the most before, or a page of 20,000 plain text shapes, where it was about 8,300.
Moving a shape, typing or changing a colour on such a page took two to four seconds on our test
computer, and the browser tab up to about 3.5 GB of memory. Larger drawings open to read only, and
say why; a change that would make a drawing too large to edit is refused, and text typed for it is
kept.
In the largest that can be edited, changing the order of shapes or grouping them can still be
refused for its size; the drawing then stays as it was.

WebKit, the engine of Safari, no longer spends most of its time on each redraw of a large page: a
flowchart of 12,000 simple shapes that took 14 seconds to open in it now takes under four.

A page shows up to about 30,000 plain shapes, and only as many labels as the layout limit allows:
some are already missing from a page of 8,000 labelled shapes. The status bar now says so for as
long as that page is on screen.
