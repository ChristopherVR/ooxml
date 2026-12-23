---
title: One rule for picture addresses in PowerPoint
product: powerpoint
date: 2026-12-24
---

Backgrounds, picture fills, table cells and picture bullets are now drawn from the same addresses everywhere: a picture embedded in the presentation, one the page made itself (`blob:`), or, where linked content is allowed, a full `http(s)` address. Values in a shared room are checked by the same rule.

If your app fills in the presentation model itself, check the addresses it passes. A relative address or one of an app's own scheme, such as `backgroundImage: '/images/logo.png'`, is no longer drawn. Pass `new URL(address, document.baseURI).href`, or a `data:` or `blob:` address, instead. See [Linked pictures and media](../../../shared/external-content.md) for the details.
