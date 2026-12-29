// Code that only some drawings or commands need, loaded together with the first of them. One module
// for all: each separate `import()` would cut the code they share with the rest into more pieces,
// which costs every first load more than it saves.
export { editVsdxDocumentMaster } from './edit-document-master';
export { editVsdxMasterDrops } from './edit-master-drop';
export { editVsdxMasterInstance } from './edit-master-instance';
export { visioOutlineEnd } from './connector-outline';
export { spaceVisioRoute, visioConnectorSpacing } from './connector-spacing';
export { visioWalkPath, visioWalkRoute } from './connector-route-walk';
export { spacedEnds } from './edit-stencil-connector-layout';
export {
	visioPassShapes,
	visioStraightWay,
	visioWalkWays,
	visioWayAround,
} from './connector-route-ways';
export { writeStencilConnector } from './edit-stencil-connector-write';
export { layoutRoutedStencilLine } from './edit-stencil-routed-line';
export { outlineReaders } from './edit-connector-outline-read';
export { shapeOutlines } from './ui/connector-outlines';
export { visioFormulaWriter } from './edit-formula-writer';
export {
	applySettingWrites,
	settleSettingWrites,
	visioSettingWrites,
} from './edit-setting-formula';
export { applySheetCellEdit } from './edit-sheet-cell-write';
export { setVisioPageCell } from './edit-page-cell';
export { deleteVisioPage } from './edit-page-delete';
export { setVisioPageDecoration } from './edit-page-decoration';
export { applyShapeName, applyShapeProtection, applyShapeSpecial } from './edit-shape-design-write';
export { assertDeletedUnreferenced } from './edit-delete-references';
export { replaceInstanceMaster } from './edit-instance-replace';
export { editVsdxLayers } from './edit-layers';
export { editInRuns } from './edit-delete-runs';
export { editVsdxPageTheme } from './edit-page-theme';
export { editVsdxData } from './edit-data';
export { editVsdxDataGraphics } from './edit-data-graphic';
export { readDataGraphicItems, refreshDataGraphics } from './edit-data-graphic-refresh';
export { editVsdxObject } from './edit-chart-object';
export { editVsdxSubprocess } from './edit-subprocess';
export { applySwimlaneEdit, swimlaneDeleteTargets } from './edit-swimlane-ops';
export { drawCustomPatterns } from './custom-patterns';
export { namePatterns } from './custom-pattern-name';
export { readVisioShapeSheet } from './shape-sheet';
export * as stencilEditor from './stencil-editor';
export { convergingCells, solidBudget, solidNotices, solidParts } from './relief';
export { sceneOrder } from './scene-order';
export { dashedLine, glowLines } from './ui/glow-ends';
export { glowPlane } from './ui/turned-glow';
export { singleEdges } from './ui/single-edges';
export { layPattern } from './pattern-in-3d';
