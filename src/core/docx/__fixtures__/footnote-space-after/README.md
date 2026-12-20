# Space after the last footnote paragraph

`probe.ps1` builds each case in an owned, invisible Microsoft Word 16.0.20625 through its documented COM object model and saves it as PDF; `analyze.py` (PyMuPDF) reads the PDFs into `word-probe.json`. No user documents are opened and no `.docx` is kept.

Each case is a 400 x 300 pt page with 50 pt margins (200 pt of body), compatibility mode 15, Normal and Footnote Text at exactly 10 pt lines with no space before or after, widow control on or off in both styles, and 40 one-line body paragraphs. Paragraph `lead` carries one footnote of `noteLines` lines (line breaks in one paragraph) whose paragraph has `afterPt` of space after. A case records the body lines on page 1 and, for every note line, its page and glyph-box bottom in points from the page top (a line ending at the 250 pt bottom margin reads about 250.6).

Observed:

- With widow control off a single note line can stay with its reference. When the second line goes to the next page, the body ends at the reference even if another body line would fit. The note stays against the bottom margin.
- The space after the note's last paragraph stays in the note area above the bottom margin: the note's last line sits `afterPt` above the margin and the body loses the lines it takes.
- The note's last line fits only with that space. When it does not, Word moves the line (with widow control, the note's two lines, or the reference line with its whole note) to the next page; it never drops or shortens the space, and never runs into the margin.
