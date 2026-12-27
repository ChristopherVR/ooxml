# A group's own text

Two labelled groups, each covered by a filled member. `behind` stores DisplayMode 1. `default` stores
none and takes 2 from the root style, so Visio draws its text in front. It used to be painted first
and hidden by the member.

![Visio 16, the renderer before the fix and after it](group-text-order-native.png)

`group-text-order-native.vsdx` is generated and contains no third-party content. `group-text-order-native.json` holds the
`DisplayMode` values Visio 16.0 (build 20625) reported over COM after opening it read-only.
Only output was measured; no Visio binary was inspected.
