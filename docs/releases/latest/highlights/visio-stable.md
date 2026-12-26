---
title: Visio graduates from Beta to Stable
product: visio
date: 2026-12-26
---

Visio (`ooxml-core/visio`, `visio-core` and the six framework viewers) now meets the repository's
Stable bar alongside Word and Excel: a frozen public API surface snapshot under semver, a written
preservation guarantee covering untouched package parts and atomic edit refusals, and fresh native
Microsoft Visio 16.0 save-and-reopen acceptance covering plain-text editing, shape clipboard
(`OOXML-VISIO-SHAPES/1` across repeated, cross-document and scaled-page pastes) and preserved parts.

Stable is a guarantee about API stability and data preservation, not a claim of full Microsoft Visio
parity: unsupported edits continue to be refused cleanly with diagnostics rather than dropped.

Learn more: [Preservation guarantee](../../../visio/preservation.md) and
[Stability policy](../../../project/stability.md)
