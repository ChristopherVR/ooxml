---
title: Presenter ink reaches the audience in every binding
product: powerpoint
date: 2026-12-18
---

In Presenter View the pen, highlighter, eraser and laser now draw on the current slide in the Vue,
Angular and Svelte viewers too, and the audience window shows those strokes and the laser dot in all
five bindings. Before, only the React and vanilla viewers mirrored ink. The audience draws them over
the slide itself, so when its window has a different shape and the slide is letterboxed, the dot and
the strokes stay on what the presenter marked instead of drifting toward the edges.

The phone presenter console draws too: the laser, pen, highlighter and eraser sit above the current
slide, and what the presenter draws on a phone reaches the audience window. Before, the phone console
had no drawing tools at all. The Svelte and vanilla viewers now have that phone console as well;
they used to show the split-screen console on a phone, whose notes rail left the current slide about
150 pixels wide.

The phone console also fits the current slide to the screen. Vue drew it 640 pixels wide on any
phone, so the slide was cut off at both edges, and on a phone turned sideways the slide stood taller
than the screen. Now the slide keeps the deck's shape and fills the width when the phone is upright,
and sits beside the notes, within the screen's height, when it is turned. The split-screen console
fits its slide to its pane in the same way.

Viewers of a broadcast slideshow now follow the presenter by the same rule in every binding: they
move each time the presenter changes slide and can look back at an earlier slide in between, without
being pulled back by a collaborator's edit.

Learn more: [What the audience window shows](../../../pptx/guide/runtime-environments.md#audience-window-chrome)
