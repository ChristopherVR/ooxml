---
title: Linked pictures in Word, when you allow them
product: word
date: 2026-12-23
---

Some documents do not contain a picture, only a link to it on the web. The Word editor now keeps its place on the page and says that the picture was not downloaded, with the address in the tooltip. Nothing is requested: loading such a picture tells its server that the document was opened.

If your app trusts its documents, set `customization.allowExternalContent: true`, as in the Excel editor. The browser then loads the pictures from their `http` or `https` address, without a referrer. PDF export never requests them, and the link is kept when the document is saved. See [Linked pictures and media](../../../shared/external-content.md) for the details.
