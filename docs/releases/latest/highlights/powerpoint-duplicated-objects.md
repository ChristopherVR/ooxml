---
title: A duplicated object and its original are both saved in their own place
product: powerpoint
date: 2026-12-24
---

Duplicate a shape, picture, clip, table, chart or group, move the copy and save: the file has both objects, each where you put it. The connectors and animations of the original stay with the original, and the connectors inside a copied group join the members of the copy.

Duplicate copies everything you selected, in one undo step. Select two shapes and the connector between them, and the copied connector joins the two copies.

Before this version, the Vue, Angular and plain JavaScript editors could save the original in the place of its copy, so that one lay exactly on top of the other. The same happened in an app that calls `duplicateElement` and then saves. No object is missing from such a file: select the one on top, move it, and the other is underneath.
