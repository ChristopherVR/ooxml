# OOXML 2.10 draft release notes

OOXML 2.10 focuses on PDF export. Word keeps more tables and paragraphs on the same pages as the native export. Excel prints more workbook detail using the LibreOffice Calc comparison cases. PowerPoint preserves more of the chart formatting, fonts, and shape text placement in the original deck.

## Word

### Keep tables and their surrounding text together

Word keeps linked table rows together and continues the following paragraphs in the space left on the page. A long keep-with-next chain can continue after a split table in legacy compatibility modes. A vertical merge that begins on a new page lets its text span the merged cells without stretching the first row to the full height of the merge. [Pagination fixes and regression fixtures](https://github.com/ChristopherVR/ooxml/commit/595dc0e066)

The corpus work also improves floating-table placement, table borders, section and column breaks, page gutters, and mixed-script line widths. PDF import retains more of the source page flow.

## Excel

The Calc comparison cases cover print margins and scaling, wrapped rows, rich text, PivotTables, charts, form controls, and SmartArt. Printed sheets preserve more conditional icons, data bars, sparklines, and rotated pictures. Repeated workbook saves can reuse unchanged sheet data and compressed ZIP parts.

## PowerPoint

### Preserve what the chart and shape say

Horizontal bar chart labels fit inside the chart frame. PDF export applies authored axis strokes and respects invisible stroke settings. Category labels can span adjacent empty bands. Conditional number formats can hide small values, and line markers use their authored point size. When the export has the requested font, it uses that font before the fallbacks.

Slide text can wrap after a hyphen, and rounded rectangles apply their geometry insets before adding the authored text margins. The corpus work also improves slide backgrounds, vector shapes, table edges, and SmartArt. [Chart and shape fixes](https://github.com/ChristopherVR/ooxml/commit/d28cc0ba2c)

## Visio and shared infrastructure

Visio recalculates supported ShapeSheet dependencies across pages and the document sheet, and rejects edits that would leave unsupported dependencies stale. Consecutive edits reuse a worker, and pages that did not change retain their SVGs.

The package readers reject ambiguous ZIP part names. The PDF reader sets tighter limits on image, font, and drawing work. Builds share more geometry and SmartArt code, and collaboration providers bound incoming presence updates.

## Source for this draft

These notes cover commits after core 2.9.1 through the Word and PowerPoint issue fixes. The corpus work is ongoing. The comparison and parity checklist record the scope of this draft. [Commit comparison](https://github.com/ChristopherVR/ooxml/compare/ooxml-core%402.9.1...d28cc0ba2c8154dd1a4bb510d52857e6f8aed6a3) · [Open parity gaps](../../project/parity-checklist.md)
