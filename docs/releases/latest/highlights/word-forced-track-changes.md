---
title: Keep Track Changes on without locking reviews
product: word
date: 2026-12-08
---

Hosts can now keep Track Changes on for a reviewer with `customization.forceTrackChanges`, without
Word's tracked-changes protection, which also forbids everyone to accept or reject changes. The
document opens with Track Changes and formatting tracking on, the Track Changes button stays pressed
and disabled, and nothing turns recording off, not even Undo. Accept and Reject keep working, so a
reviewer can take back their own suggestions. Design and style authoring, whose changes would not be
tracked, are unavailable while it is on. In a collaboration
room the editor keeps recording its own edits even when another peer turns the room's Track Changes
off. With
`forceTrackChanges: { restoreOnSave: true }` the saved file keeps the Track Changes settings it was
opened with, so Word opens it as it was set, with the recorded changes in it.
