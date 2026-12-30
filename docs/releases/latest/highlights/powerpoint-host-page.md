---
title: Fit the PowerPoint viewer into your own page
product: powerpoint
date: 2026-12-31
---

The viewer's stylesheet no longer sets colours on the page around it. A site built with Tailwind or
shadcn/ui uses the same names the viewer does, such as `bg-muted`, and whichever stylesheet loaded last
used to win for both. Now each keeps its own colours, in React, Vue and Angular.

A page can also bring its own controls. The viewer handle has `setActiveTool`, `setDrawingColor` and
`setDrawingWidth` for your own drawing toolbar, with an event when the tool changes, and `getAiBridge()`
for your own assistant. Hide the `titleBar` and `primaryToolbar` panels and your page's header takes
their place, while the ribbon tabs stay. All five bindings have these.

Learn more: [Customization](../../../pptx/guide/customization.md),
[AI assistant](../../../pptx/guide/ai-assistant.md)
