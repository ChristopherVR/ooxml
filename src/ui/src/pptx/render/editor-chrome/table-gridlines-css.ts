import { TABLE_GRIDLINES_ATTRIBUTE } from '../ribbon-galleries/table-view-options';

/**
 * Table Layout > View Gridlines: dashed lines on the cell edges of the tables in the editing canvas
 * (`[data-pptx-viewport]`), switched on by the attribute the viewer puts on its root (or the
 * container inside it). It is an outline, so it never changes a cell's border or layout. An export
 * and a print render their own tree without this stylesheet; some viewers present inside the
 * editing viewport, so the slide show is excluded by its `data-pptx-presenting` mark.
 */
export const EDITOR_TABLE_GRIDLINES_CSS = `
  [${TABLE_GRIDLINES_ATTRIBUTE}="on"] [data-pptx-viewport] [data-pptx-element="true"] table td:not([data-pptx-presenting] *) {
    outline: 1px dashed color-mix(in srgb, currentColor 45%, transparent);
    outline-offset: -1px;
  }
  /* The View Gridlines button while it is on. */
  [data-office-gallery] .trigger.command[aria-pressed="true"] {
    border-color: var(--office-border); background: var(--office-selected);
  }
  @media (forced-colors: active) {
    [data-office-gallery] .trigger.command[aria-pressed="true"] {
      outline: var(--office-focus-width) solid Highlight; border-color: Highlight;
    }
  }
`;
