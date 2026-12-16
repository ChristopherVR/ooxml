---
title: Word date and time fields in the document's language
product: word
date: 2026-12-17
---

DATE, TIME and the other date fields now show their morning and afternoon designators the way
Word does for the language of the field: none in German or French, 午前 and 午後 in Japanese,
a. m. in Mexican Spanish. A field without a picture uses Word's default format for its language,
and a field in a right-to-left run uses its complex-script language. Hosts can pass the
computer's own date and time formats as `clockDefaults`, and the language for the words of
`PAGEREF \p` cross-references as `pageReferenceLanguage`, when they export a PDF.

Learn more: [Save as PDF](../../../docx/api.md)
