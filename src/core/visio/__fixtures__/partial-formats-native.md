# Formats of a part of a text

How Visio 16.0 (build 20625) saves and reads the rows of the Character, Paragraph and Tabs sections.
Recorded with `scripts/office/visio/record-visio-partial-formats.ps1`.

What Visio saves:

- One row for each run, in the order of the text. The markers count up from 0, and the text starts with
  `<cp IX='0'/><pp IX='0'/><tp IX='0'/>`.
- Row 0 holds only what differs from the master or the style. A later row holds every cell, unless the
  master has a row of that number; then it holds what differs from that row.
- `Del='1'` for each row of the master past the last run, also after all of the text was typed anew.

What Visio reads:

- A later row takes nothing from row 0. Without the cells, its letters are black, Calibri and 12 pt, and
  a paragraph is left-aligned. Without `FontScale` the letters lie on top of each other, without `SpLine`
  the lines do. A Tabs row may be sparse.
- A marker gives its row a length, and the last marker of a row counts. Visio then lays the rows out by
  their number. A file with `<cp IX='1'/>Te<cp IX='0'/>xt Tab` gets its row 1 at the last letter.
  Markers in rising order stay where they are, also with numbers left out.
- A text without markers in an instance keeps the row lengths of the master.
- A `pp` in the middle of a paragraph has no effect. A field counts as one character.
- `CharPropsRow` of the Characters object counts the runs and not the rows of the file, so the picture
  of `other.vsdx` was read, not the object model.
- `Shape.ReplaceShape` keeps the local cells only. Under a master without rows of those numbers, the
  letters lie on top of each other. We save the rows in full there.

The reader here follows Visio, but draws letters and lines that Visio piles up next to each other and
reports `incomplete-text-format`.

- `partial-formats-original.vsdx`: shapes and stencil instances before the edits.
- `partial-formats-native.vsdx` and `.png`: after the edits in `partial-formats-native.json`, made in Visio. The JSON
  holds the runs that Visio reads after opening the file again: length, style bits, points, colour, alignment.
- `partial-formats-other.vsdx` and `.png`: rows and markers that Visio does not save.

The same edits made here open in Visio with the same formats and export to a picture with the same pixels
(`-CoreOutputPath`). The drawings are generated and hold no third-party content. Only output was measured; no Visio
binary was inspected.
