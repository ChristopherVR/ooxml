---
title: Pictures in a shared PowerPoint deck can stay in the host's file storage
product: powerpoint
date: 2026-12-18
---

A host that keeps files in its own storage can now keep the pictures and media collaborators add
out of the collaboration room. With `storeMedia` and `loadMedia` in `configureCollaborationMedia`,
a new picture is handed to the host once, the room keeps only the reference it returns, and every
collaborator reads the file back through the host, which can check that each person may see it.
A picture inserted from a `data:` URL is shared the same way instead of as base64 text on the
slide, so inserting large pictures no longer fills the room. Hosts whose content security policy
blocks `blob:` URLs can set `preferDataUrls` so pictures read from the room can still be saved.

Learn more: [host-owned collaboration](../../../pptx/guide/host-owned-collaboration.md#host-stored-media)
