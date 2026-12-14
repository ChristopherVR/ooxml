---
title: Sync edits without resending the original document
product: suite
date: 2026-12-14
---

Hosts that already deliver the same immutable Yjs document to every editor can use
`openBaseOverlay` to sync a fingerprint and subsequent edits instead of copying the entire
base into a shared room. Keep the original base for reopening and rotate the room at a
coordinated checkpoint before the edit history fills.

Learn more: [Collaboration](../../../shared/collab.md)
