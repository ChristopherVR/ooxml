---
title: Fields as single units, and which field the user picked
product: word
date: 2026-12-09
---

A host that shows a document whose fields stand for data it fills in, such as merge fields with a
sample value, can now keep those values from being edited by hand. With the new `atomicFields`
option, each field in the body is one unit: a click in it selects the whole field, typing never
changes its result, and Backspace or Delete removes it whole, the first press beside it selecting
it as Word does. The new `field-select` event (`onFieldSelect` in the bindings) tells the host which
field the user clicked or selected: its instruction, its paragraph and the index of its first run.

Learn more: [the element API](../../../docx/api.md)
