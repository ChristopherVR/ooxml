/**
 * The shapes of a drawing, shared by the parser, the viewer and the search so that a drawing one of
 * them reads is not refused by the next. Rack and network diagrams reach 20,000 to 42,000.
 */
export const VISIO_MAX_SHAPES = 50_000;
/** The geometry sections of a drawing, four for each shape: network symbols have five or six. */
export const VISIO_MAX_GEOMETRY = 4 * VISIO_MAX_SHAPES;
/**
 * The longest single text of a shape: a shape data value, a label, a ScreenTip. Visio has no limit of its
 * own, it saves and opens four million characters. The budget for the whole document applies as well.
 */
export const VISIO_MAX_SHAPE_TEXT = 1_000_000;
