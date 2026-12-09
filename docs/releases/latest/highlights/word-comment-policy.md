---
title: Choose who resolves and deletes Word comments
product: word
date: 2026-12-07
---

Hosts can now decide who may resolve or reopen a comment thread and who may delete a comment, with
`customization.comments`. Each action takes `any` (the default), `own` (only the comment's author,
matched against `reviewAuthor`) or `none`. A reviewer can then comment and reply while only the
drafting author closes threads, and nobody deletes someone else's comment. The comments pane leaves
out the refused buttons, the ribbon's Delete Comment is disabled on a comment the policy protects,
and the shortcuts refuse refused actions too.
