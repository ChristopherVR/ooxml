---
title: A save no longer renames a new slide
product: powerpoint
date: 2026-12-22
---

A save or an autosave while you typed on a slide you had just added could drop that text, because
the save gave the slide another id. The id now stays for as long as the deck is open.

For developers: `PptxSlide.id` of an added slide is no longer a part path after `save()`. Do not
read a path from it.

Learn more: [Saving and round-tripping](../../../pptx/core/saving.md)
