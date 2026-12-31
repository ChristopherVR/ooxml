# Theme with colors made by the user

![Visio 16 and the renderer before and after the fix](custom-theme-native.png)

A color scheme that is not one of Visio's own has the ID 65535. `ColorSchemeIndex` of the page names it by the unique ID of a
hidden master, `USE({...})*0+65535`, and the theme part has the same ID in `schemeGUID`.

The shapes have only a quick style (`QuickStyleFillColor` 100 to 106 in the first row, 1 to 7 in the second). Their color comes
from the theme.

Before, 65535 was taken for no scheme, and the shapes were white.

`custom-theme-native.vsdx` was made with Visio 16.0 (build 20625). The dialog for own colors cannot be automated, so the colors,
the ID and the hidden master were written into the file; Visio then opened, drew and saved it again. It contains no third-party
content. Only output was measured; no Visio binary was inspected.
