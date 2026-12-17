---
title: Saving new media into decks with mixed-case media folders
product: powerpoint
date: 2026-12-17
---

Some presentations store their media under `ppt/Media/` rather than `ppt/media/`. Adding new
media to such a deck, such as a picture, a background picture or a sound, used to save a new
part whose name differed from an existing one only by letter case. Package part names ignore case, so the two
parts collided and the saved file could fail to open. New media now gets a name that no
existing part uses, whatever its case, so these decks save and reopen as expected.
