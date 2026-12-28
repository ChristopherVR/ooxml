# The master a custom pattern names

A cell with a custom pattern holds 254; which master it means is only in its formula. Each shape names a
pattern in another way: by name, by ID, through other cells, or not at all.

Visio 16 finds the master of all but five:

- `USE("Master.13")` is the master with the ID 13, whatever its name; a master without a name has no other.
  Zeros in front do not matter, and a fill pattern named like this is drawn along a line too. Another word
  before the ID, or the number alone, finds nothing. (Visio renames a master called "Master.n" when it
  opens the file.)
- A cell can take the pattern of another cell: `SETATREF(Sheet.2!LinePattern)`, `Sheet.2!LinePattern`,
  also in `GUARD` and over several cells. Cells that refer to each other in a circle show a solid line.
- `USE` can take the name from a cell or join it from parts, and `IF` chooses between two.
- In a master, `Sheet.5` is a shape of the master. In an instance it means the shape in its place, with the
  cells the instance sets.

- `custom-pattern-formulas-native.json` holds the line colour of the first shape with other formulas, set through
  automation. The pattern survives `GUARD`, `THEMEGUARD`, `SETATREFEXPR`, `IFERROR` and brackets. With arithmetic, or in a
  function such as `MAX`, the line is solid. `TheDoc!User.Pick` is `"blue"` there, `TheDoc!User.Use` is `USE("blue")`.
- Where the local name of one master is the universal name of another, the local name counts.

The renderer read `USE("name")` only and drew a solid line or a flat fill for the others.

![Visio 16, the renderer before the fix and after it](custom-pattern-names-native.png)

`custom-pattern-names-native.vsdx` is generated and contains no third-party content.
`custom-pattern-names-native.json` holds the colours Visio 16.0 (build 20625) painted for each shape. Only
output was measured; no Visio binary was inspected.
