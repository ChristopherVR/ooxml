---
title: Paste between presentations with everything it needs
product: powerpoint
date: 2026-12-24
---

Copy a chart, picture, diagram, table, video or embedded object in one presentation, open another
one in the same viewer and paste: the element arrives with its own data, such as the workbook behind
a chart or the custom style of a table. When something cannot come along, a link to a slide of the
first file for example, the element is pasted without it and a notice says what was left out.

It works between browser windows and tabs too, in Chrome and Edge: copy a chart in one and paste it in
the other, with its workbook. A host that does not want elements to leave the page adds
`copyBetweenWindows` to `disabledFeatures`; other windows then get the text or the picture.

Paste also takes what you copied last. Copy a shape, then a sentence in another application, and
Ctrl+V or the Paste button pastes the sentence. For the button the browser can ask whether the page
may read the clipboard; if you refuse, it pastes what you copied in the viewer.

Do you host shared sessions? Give everyone the new version first: a person who still has 3.0.0
cannot save while a picture, chart or other object pasted from another file is on a slide. See
[Mixed versions in one room](../../../pptx/guide/host-owned-collaboration.md#mixed-versions).
