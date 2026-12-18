import { TABLE_GRIDLINES_ATTRIBUTE } from '../ribbon-galleries/table-view-options';

/**
 * Table Layout > View Gridlines: dashed lines on the cell edges of the tables in the editing canvas
 * (`[data-pptx-viewport]`), switched on by the attribute the viewer puts on its root (or the container inside it). It is an outline, so it
 * never changes a cell's border or layout, and it lives in this chrome stylesheet only: an export,
 * a print or the slide show render their own tree without it.
 */
export const EDITOR_TABLE_GRIDLINES_CSS = `
  [${TABLE_GRIDLINES_ATTRIBUTE}="on"] [data-pptx-viewport] [data-pptx-element="true"] table td {
    outline: 1px dashed color-mix(in srgb, currentColor 45%, transparent);
    outline-offset: -1px;
  }
`;
