# Two adjacent floating tables

These are small synthetic, macro-free Word documents. Microsoft Word 16 PDF export verified
the page placement with explicit Arial. The independent test uses the metric-compatible
Liberation Sans fixture without bundling Arial.

All have 40 exact-height prefix lines, two full-width text-anchored tables (offsets +46 and
-44 twips), ordinary empty centered shaded paragraph marks with 120 twips of trailing
spacing, and a following text paragraph. The yellow and cyan shading make the empty marks
observable. In Word 2010 compatibility, at 11,600 and 11,700 twips of prefix height, the
second table belongs to page 2. At 11,500 twips both tables stay on page 1. Word 2013+
compatibility keeps both tables on page 1 at 11,600 twips. A separate nonempty paragraph
between the tables at 11,600 twips places the later table on page 2 in both engines
without relying on the wrapped-empty-mark rule.
