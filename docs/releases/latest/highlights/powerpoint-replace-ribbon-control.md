---
title: Replace one ribbon button, or check what a dialog applies
product: powerpoint
date: 2026-12-22
---

Apps that embed the PowerPoint editor can now put their own control in the place of a single ribbon
control, by id, and still run the built-in command from it (`customization.ribbon.controls`).

`customization.dialogHooks` lets an app preset, check and change what the hyperlink and Print
dialogs apply, without drawing a dialog of its own. Both work the same in React, Vue, Angular,
Svelte and plain JavaScript.
