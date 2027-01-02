# Gradient stops that go back

How Visio 16.0 (build 20625) paints a gradient whose stops are not in order.

![Visio 16 and the renderer after the fix](gradient-stop-order-native.png)

- Visio uses the stops up to the first one whose position is lower than that of the stop before it. That stop and all
  after it are left out, and the last color goes on to the end: 0, 0.6, 0.3, 1 is painted as 0, 0.6.
- When the second stop goes back, one stop is left and nothing is painted (0.8, 0.2, the last row).
- Lines follow the same rule.

The shapes are named by the positions of their stops, which are red, green, blue and yellow.

Before, the shape was painted with its foreground color.

`gradient-stop-order-native.vsdx` was made with Visio 16.0 (build 20625) and contains no third-party content. The colors in
`gradient-stop-order-native.json` are from its PNG export, at points in inches from the origin of each shape. Only output
was measured; no Visio binary was inspected.
