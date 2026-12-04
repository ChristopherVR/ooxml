# PowerPoint metafile picture fixture

`metafile-pictures.pptx` is a one-slide deck built for the PDF export checks:
a placeable WMF (a blue rectangle, an orange ellipse and the white word
"Sample") next to an EMF (a green rectangle and a white ellipse), each in a
`p:pic` stretched over its box. PowerPoint 16 exports both as vector paths and
"Sample" as selectable text starting at x 72.06 pt; the test checks the colours
and the text position against that export.
