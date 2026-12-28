# Fonts that are not installed

Visio draws a font it does not find in Calibri. The renderer named only a generic family after such a font,
so the browser chose, usually something wider. The boxes hold a font nobody has, Calibri and Arial.

![Visio 16, the renderer before the fix and after it](missing-font-native.png)

`missing-font-native.vsdx` is generated and contains no third-party content. `missing-font-native.json` holds the font
family in the SVG that Visio 16.0 (build 20625) exported. The same came out of 21 further drawings: with
Calibri, Arial or Georgia as the drawing's own default, with and without a saved description of the font
(sans-serif, serif, monospaced), and for names such as Helvetica or "Arial Something".
A drawing with 40 more names gave Calibri for every one that was not installed, Times, Courier, MS Sans Serif, Palatino,
Helvetica Neue, Trebuchet, Bebas Neue, Oswald, Aptos and SimHei among them.
A third with 38 names gave the same for MS Serif, Aptos Serif, Aptos Mono, Arial CE, System and Fixedsys.
Only output was measured; no Visio binary was inspected.
