# Tables at the end of a page

`word-tables.json` holds hand-written two-column tables that start low on a page, and the texts and horizontal lines of the PDF that Microsoft Word 16.0.20625 exports for them, in points from the page's top-left corner. `src/core/scripts/docx-word-table-cases.py` records it with a hidden Word of its own. Courier New 11 pt (a line is 12.46 pt), Letter page, 1 in margins; a first line of an exact height sets where the table starts. No user documents are opened.

`layout/table-page-end.test.ts` lays out the same documents. Another 2306 documents of the same kinds were measured while the rules were found.

Names end in the height of the first line (pt) and the compatibility mode. In most of them the first column is one merge over the rows (`m1`, `m2`, ...) and the second has the rows' own lines (`r1_1`, ...).

Observed, the same in modes 12, 14 and 15:

- A line stays on the page when its row's own bottom border fits below it too, whole rows, rows that split and rows that cannot. That holds for the cells of the row that have no such border. A border that only the row below has (its top border, `nextTop`) does not count: Word draws it above that row on the next page.
- The text of a merge is cut at the bottom of its last row on the page, less the largest bottom margin of that row's cells and the bottom border. It goes on below the top margin of the row it continues in.
- A last row that only grew for the merge ends on the page below the last line of the merge there, not at the bottom margin.
- A row inside the merge splits like any other; the merge's text runs on through the rows after it.
- Rows are sized by their own cells first. Then every merge grows its last row, those that end first before those that go on past them, also when they start in different rows (`merges-*`).
- After a cut each merge is measured again on its page: the height that a row had grown to before the cut no longer holds, and the rest of a split row has its own minimum height again.
- The last row of a merge grows until the text, the space after its last paragraph, that row's own bottom margin and its border fit. The rest of a long merge can take several pages.

Not laid out as in Word (`DIFFERENT` in the test):

- `onlybot-568.0-m15`: a table with outer borders and no inside ones. Word closes it at the cut with its bottom border and opens it again with its top border.
- `ownBot-568.5-m15`, `ownBotNextNil-568.5-m15`: a bottom border that only the row above the cut has. Word does not draw it above the first row of the next page.
- `cslong-560-m14`: before mode 15 Word lets a row that cannot split run past the bottom of the page. `oversizedCantSplitRow: 'clip'` is the option for that; by default its text goes on.
- `merges-cs-keep-m15`: a merge whose paragraphs keep with the next. Word moves it to the next page; here its first row stays where it was.
