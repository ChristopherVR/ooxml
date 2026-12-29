# Outdated values in styles

A cell with `F="Inh"` takes its value from what the sheet is based on, and the file saves a copy of that value beside it. In a
style that copy can be old. Visio 16 itself writes such styles when it saves some .vsd drawings as .vsdx for the first time:
for its network shapes "Tower Outline" inherits a blue line from "Visio 70" and has black (0) beside it. Saving the drawing
once more corrects it.

What counts was asked with a wrong value beside every inherited cell of a kind:

- **In a style** Visio 16 ignores the copy and takes the value of the style it is based on, over several levels, also in the
  rows of `Character` and `Paragraph`.
- **In a shape or an instance** it takes the copy, as the renderer did already. There the value can be another one than that
  of the master, since a formula such as `Width*0.5` is worked out for each instance.

![Visio 16, the renderer before the fix and after it](inherited-style-values-native.png)

The style "Child" is based on "Base" and changes nothing, "Grandchild" is based on "Child" and has a line weight of its own.
The third shape and the fourth, an instance, have wrong copies in cells of their own as well.

`inherited-style-values-native.vsdx` was made with Visio 16.0 (build 20625) and contains no third-party content; the wrong
values were then written into the file. `inherited-style-values-native.json` holds what the ShapeSheet shows for each shape
after opening it. Only output was measured; no Visio binary was inspected.
