---
title: Reviewers can take back their own suggestions in Word
product: word
date: 2026-12-07
---

Hosts can now decide who may accept and who may reject tracked changes, with
`customization.revisions`. Each action takes `any` (the default), `own` (only the change's author,
matched against `reviewAuthor`) or `none`. A reviewer can then accept or reject the suggestions
they made themselves while the decision on everyone else's stays with the drafting author: Accept
and Reject are disabled on someone else's change, and Accept All and Reject All leave the other
reviewers' changes in place. A tracked row that holds another reviewer's change stays pending, since
resolving the row would decide that change too.
