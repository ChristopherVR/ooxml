---
title: Smaller SVG files from Visio drawings
product: visio
date: 2027-01-02
---

An SVG exported from a Visio drawing is often much smaller now, with the same picture. What the shapes
of a page have in common is written once around them, and coordinates no longer have digits that
nobody can see. Scripts that read the color or font of a shape in such a file should use
`getComputedStyle` instead of the attributes of the shape.

Learn more: [Static SVG export](../../../visio/api.md#static-svg-export)
