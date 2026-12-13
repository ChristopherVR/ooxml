---
title: Format the text of content-locked controls
product: word
date: 2026-12-12
---

A content control locked against edits (`contentLocked` or `sdtContentLocked`) refuses every change
to what it holds, formatting included. A host whose controls hold values filled from data can now
let the reader format those values without retyping them: with the new `contentLockAllowsFormatting`
option, character formatting may be added or removed inside such a control, on its text and on the
fields, note references and pictures it holds: bold, italic, underline, colour, highlight, font, size
and the other Font dialog effects, except hidden text, so a locked value cannot be made to disappear.
Typing, deleting, splitting a paragraph and paragraph properties stay refused. The option is off by
default, and departs from the lock's strict meaning only when the host turns it on.

Learn more: [the element API](../../../docx/api.md)
