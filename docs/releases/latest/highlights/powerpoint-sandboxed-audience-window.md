---
title: The audience window from a sandboxed PowerPoint viewer
product: powerpoint
date: 2026-12-10
---

A host that shows untrusted presentations can keep the PowerPoint viewer in a fully sandboxed frame
(`sandbox="allow-scripts allow-popups"`, without `allow-same-origin`) and still let the presenter
open the audience window from Presenter View. Such a frame has no browser storage and no channel to
other tabs, so the new `presenterSession` option, in every binding (React, Vue, Angular, Svelte and
vanilla), lets the host pass the deck and the slide-by-slide updates to the audience window itself,
for example with `postMessage`. Without the option nothing changes. When the hand-off fails, the
viewer now says so through its error callback instead of closing the audience window without a word.

Learn more: [Sandboxed frames and the audience window](../../../pptx/guide/runtime-environments.md#sandboxed-audience-window)
