---
title: Field shading and host decorations in Print Layout
product: word
date: 2026-12-10
---

`<docx-editor>` has Word's Field shading option, `fieldShading`: `'always'` shades every field of the
body in Print Layout, `'selected'` only the fields the selection touches, `'never'` (the default)
none. A host that turns documents into templates can also mark its own targets with `decorations`:
each `{ target, className }` names a field, a content control or a paragraph as `reveal()` does, and
its text is covered by one box per line, or with `box: 'block'` by one box over all its lines for
a margin rule, which the page styles with `docx-editor::part(className)`. Both are display
only: nothing is printed, exported or saved. `reveal()` also takes a paragraph, `{ paragraphId }`.

Learn more: [the element API](../../../docx/api.md)
