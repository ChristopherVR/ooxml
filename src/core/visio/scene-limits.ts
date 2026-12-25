/**
 * The shapes of a drawing, shared by the parser, the viewer and the search so that a drawing one of
 * them reads is not refused by the next. Rack and network diagrams reach 20,000 to 42,000.
 */
export const VISIO_MAX_SHAPES = 50_000;
