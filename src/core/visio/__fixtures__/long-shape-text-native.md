# Long texts in shape data

Shape data can hold long texts, such as a web page with a picture in it: 33,254 characters in a real drawing. The reader and
the viewer refused the whole drawing above 8,192, although the text is not even drawn.

Visio has no limit of its own. Version 16.0 (build 20625) saved a value, a label and a ScreenTip of 4,000,000 characters each
and had all of them after opening the file again. A single text may now have a million characters; the budget of five million
for the document stays.

`long-shape-text-native.vsdx` is generated and contains no third-party content.
`long-shape-text-native.json` has the lengths Visio reports for it. Only output was measured; no Visio binary was inspected.
