# Cells saved with their value as text

How Visio 16.0 (build 20625) saves and reads a cell value with line breaks or tabs.

- It saves such a value as the text in the cell and leaves out the attribute:
  `<Cell N='Value' U='STR' F='Inh'>Server 1⏎10.0.0.5</Cell>`. Other values are saved in `V`.
- A value of nothing but a line break or tabs is saved the same way, and counts.
- When a cell has both, it takes `V`, unless that is empty: then it takes the text.
- It also reads a line break in the attribute (`V='Server 1&#10;10.0.0.5'`).

![Visio 16, the renderer before the fix and after it](cell-text-native.png)

`cell-text-native.vsdx` was made with Visio 16.0 (build 20625) and contains no third-party content. It has five stencil
shapes with a text calculated from their Shape Data, and one instance of each with other data. Two of them have a value and
a prompt with line breaks. Files edited with `set-shape-data` were opened in Visio 16 again: a kept text has its line
breaks, and an emptied one stays empty. Only output was measured; no Visio binary was inspected.
