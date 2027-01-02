# An instance of a master inside another instance of it

![Visio 16 and the renderer before and after the fix](nested-instances-native.png)

A group made from a master can hold another shape made from the same master, for example a frame with a title inside such a
frame. Each of them inherits from the master.

Before, the renderer took the inner one for a master that contains itself: it had no outlines and lost its place, its
fill and its font. A master that really contains itself is still stopped.

`nested-instances-native.vsdx` was made with Visio 16.0 (build 20625): one master, dropped three times, each time into the
one before. It contains no third-party content. Only output was measured; no Visio binary was inspected.
