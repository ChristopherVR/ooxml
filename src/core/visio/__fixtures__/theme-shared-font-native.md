# Two theme parts with one font scheme ID

Two related theme parts carry font scheme ID 204. The first names Courier New as its body font, the second
Georgia. Visio sets themed text in the font of the second part, as it does for colours
([theme-shared-id-native](theme-shared-id-native.md)). The lookup used to give up on the ambiguity, so the
text fell back to Arial. `own font` stores Arial itself and is not affected.

![Visio 16, the renderer before the fix and after it](theme-shared-font-native.png)

`theme-shared-font-native.vsdx` is generated and contains no third-party content. `theme-shared-font-native.json` holds
the fonts Visio 16.0 (build 20625) reported over COM after opening it read-only.
Only output was measured; no Visio binary was inspected.
