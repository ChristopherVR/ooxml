---
title: Protected Word documents open exactly the text they say
product: word
date: 2026-12-22
---

In a document protected with Restrict Editing, the exceptions now end where the file ends them, also
between table rows and cells, inside content controls and for single table columns. Before, such an
exception could leave everything after it open for editing. An exception that cannot be read for
certain opens nothing.

Exceptions also stay with their text when paragraphs are moved, deleted or split, and when table
columns are added or deleted.

The Restrict Editing pane lists the people and groups a file makes exceptions for, adds new ones and
changes exceptions that run over several paragraphs. An exception for a person or a group opens when
the page showing the editor says who is editing (`customization.protectionUser`). Exceptions in
headers, footers and notes can be edited, and Settings chooses which styles a document allows.
