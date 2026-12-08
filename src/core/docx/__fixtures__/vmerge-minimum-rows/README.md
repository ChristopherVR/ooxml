# Top-aligned vertical merge in minimum-height rows

`top-aligned-bare-continuation.docx` is a generated, ordinary WordprocessingML
package; it does not contain any user document or macros. The native reference
is the text and page order exported by Word 16 in compatibility mode 15.

To reconstruct it, create an A4 section (11906 × 16838 twips) with 1440-twip
margins. Add a single exact-spaced 12418-twip filler paragraph before a
fixed two-column table with 3000-twip columns and seven rows. Use single
half-point table borders and zero cell margins. Each row is at least 380
twips high. Its left cell contains one 260-twip exact-spaced paragraph
(`Anchor 01` through `Anchor 07`). Merge the right column vertically,
top-align it, and put one 300-twip exact-spaced paragraph with five soft
line breaks in the first cell (`Merged line 01` through `Merged line 06`).
Each continuing cell contains a bare `<w:p/>`. Visible paragraphs use
Times New Roman 12 pt, zero paragraph spacing and enabled widow control.
The same native split holds when widow control is disabled.

In Word, page one ends after anchor 03 and merged line 03. Page two starts
with anchor 04 and merged line 04. Before the fix the exporter put merged
line 04 on page one, although the anchor rows stayed on the same pages:
inherited default spacing on an unformatted continuation mark made the
covered rows taller than the authored minimum. The separate regression
for explicitly formatted blank continuation marks remains unchanged.
