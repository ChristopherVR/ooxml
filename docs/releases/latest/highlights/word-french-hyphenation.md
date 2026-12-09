---
title: Word hyphenates French text
product: word
date: 2026-12-06
---

Documents with automatic hyphenation turned on now hyphenate their French paragraphs in Print
Layout and in PDF export, as Word does, instead of leaving them unbroken. The French patterns
come from hyph-utf8 (MIT); a word after an elision such as « l'organisation » breaks in the word
that follows, and words in other languages without patterns stay whole.
