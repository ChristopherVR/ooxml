/**
 * COM-measured extrusion depth directions. The table moved to `ooxml-core/drawingml`
 * (`panel-depth-skew`) so worksheet shapes and PDF export use it too; this keeps the old import path.
 *
 * @module render/visual-3d-panel-depth-skew-map
 */
export { getMeasuredPanelDepthSkew, PANEL_DEPTH_SKEW_MAP } from 'ooxml-core/drawingml';
export type { PanelDepthSkew, PanelDepthSkewEntry } from 'ooxml-core/drawingml';
