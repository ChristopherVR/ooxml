# Lines beside objects with narrow sides

`word-lines.json` holds hand-written documents with a wrapped rectangle (or, in the `ftab*` cases, a floating table) that leaves a side of a given width for text, and the texts of the PDF that Microsoft Word 16.0.20625 exports for them, in points from the page's top-left corner. `src/core/scripts/docx-word-table-cases.py` records it with a hidden Word of its own. Courier New 11 pt (each character 6.6 pt), Letter page, 1 in margins; the names end in the compatibility mode. No user documents are opened.

`layout/narrow-wrap-sides.test.ts` lays out the same documents and compares the texts. Another 353 documents of the same kinds were measured while the rules were found.

Names: `L24-w4` has a side of 24 pt at the left and words of four letters, `R` one at the right; `mid` leaves both sides; `cell` is in a table cell; `dist9` has a wrap distance of 9 pt in its side; `ind` and `rind` are indents in points; `sb200` has 200 twips of space before in the paragraph that anchors the shape, `low200` in the next one.

Observed:

- Text goes into a side from 18 pt wide, whatever its size, and the wrap distance does not count as room. Indents do not count: a side of 40 pt with an indent of 30 pt is used.
- From mode 15, a line whose first word has no room beside the object starts below it, also when the word is wider than the whole column, which then breaks it. Tabs before the word go down with it. Of several objects it passes the nearest and is tried again.
- Before mode 15 the word breaks in the side instead. Beside a tight or through contour, and where pictures leave more than one strip, it goes down there too, one line height at a time.
- Below an object, the first line of a paragraph keeps the space before the paragraph above it. Along a contour the step is then the line and that space, counted from the top of the paragraph.

Not laid out as in Word (`DIFFERENT` in the test): in mode 14, text on the right of a shape with `wrapText="left"` that has no room at its left (`leftR24-m14`), a tight side of 17 pt (`Tight17-m14`), a floating table without a distance, whose sides are about 5 pt narrower in Word (`ftab19-w4-m14`, `ftabsb30-m14`), and one step less along a contour that starts in an earlier paragraph (`low200-24tight-y20-m14`); in both modes, the space before in the steps along a contour as wide as the column in its own paragraph (`sb200-17tight-h30-*`).
