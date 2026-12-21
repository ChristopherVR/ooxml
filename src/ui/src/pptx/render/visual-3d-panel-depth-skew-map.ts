/**
 * COM-measured extrusion depth directions. The table lives in the core (`drawingml/panel-depth-skew`,
 * exported by `ooxml-core/diagram`) so worksheet shapes use it too; this keeps the old import path.
 *
 * @module render/visual-3d-panel-depth-skew-map
 */
export { getMeasuredPanelDepthSkew, PANEL_DEPTH_SKEW_MAP } from 'ooxml-core/diagram';
export type { PanelDepthSkew, PanelDepthSkewEntry } from 'ooxml-core/diagram';
