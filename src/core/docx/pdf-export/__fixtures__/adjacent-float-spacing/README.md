# Trailing spacing between two floating tables

These synthetic, macro-free DOCX files were rendered read-only by Word 16.
They use explicit Arial, an exact-height prefix, two full-width text-anchored
tables, and shaded marks so empty paragraphs are visible in exported PDFs.

In Word 2010 compatibility, with +46 then -44 twip table offsets and 120 twips of
trailing mark spacing, the follower moves to page 2 even though both tables stay
on page 1. The visible mark also moves below the second table. At the higher
prefix height the mark after the second table moves to page 2 with the follower.
The Word 2013+ control keeps the follower on page 1, and reversing the offset
signs in the legacy control leaves the existing page 2 behavior unchanged.
