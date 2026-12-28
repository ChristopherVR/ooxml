# The shadow of a text that is turned in 3-D

The shadow of a text lay where the text would be without its 3-D rotation: wider than the text and beside it.

![Visio 16, the renderer before the fix and after it](turned-text-shadow-native.png)

In Visio 16 the shadow is turned with the text. The upper row has a perspective, the lower one has none. From the left: a
text without a fill, the same text in a group, and in a group with a fill, then all three with `KeepTextFlat`.

- A text that stays flat (`KeepTextFlat` 1) on a shape turned in 3-D has no shadow of its own here, where the shape has
  no line. `flat-text-shadow-native.md` has the whole rule.
- The shadow of a turned group turns the text even then.

Pictures are treated like the text; their shadow was not measured.

Visio's shadow narrows the other way with a perspective; ours has no perspective for text, as the text itself. In a group,
Visio keeps the text flat with `KeepTextFlat`, which the renderer does not do yet.

`turned-text-shadow-native.vsdx` was made with Visio 16.0 (build 20625) and contains no third-party content.
`turned-text-shadow-native.json` holds how wide the shadow is in Visio's PNG export, against the text without a rotation.
Only output was measured; no Visio binary was inspected.
