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
export { keptBends, settleBends } from './edit-connector-bend';
export { copyBends, registerBends } from './edit-connector-bend-hold';
export { writeStencilConnector } from './edit-stencil-connector-write';
export { outlineReaders } from './edit-connector-outline-read';
export { shapeOutlines } from './ui/connector-outlines';
export { recalculateFollowers } from './edit-follow';
export { lookedUp } from './edit-follow-members';
export { noteFollowed } from './edit-follow-note';
export { visioFormulaWriter } from './edit-formula-writer';
export {
	applySettingWrites,
	settleSettingWrites,
	visioSettingWrites,
} from './edit-setting-formula';
export { changeStencilShapeToBuiltIn } from './edit-change-shape-builtin';
export { insertVisioTextField } from './edit-text-field';
export { noteFields, refreshFieldWords } from './edit-field-words';
export { rememberTree } from './edit-page-restore';
export { splitFormattingRange } from './edit-formatting-range';
export { saveTextRows, textRowsTarget } from './edit-text-rows';
export { commitOwnSheetCells } from './edit-sheet-commit';
export { applySheetCellEdit } from './edit-sheet-cell-write';
export { editVisioStoredRow, setVisioDocumentCell, setVisioPageCell } from './edit-page-cell';
export { applySheetRowEdit } from './edit-sheet-row';
export { deleteVisioPage } from './edit-page-delete';
export { duplicateVisioPage } from './edit-page-duplicate';
export { renameVisioPage } from './edit-page-rename';
export { setVisioPageDecoration } from './edit-page-decoration';
export {
	applyShapeBehavior,
	applyShapeName,
	applyShapeProtection,
	applyShapeSpecial,
} from './edit-shape-design-write';
export { assertDeletedUnreferenced } from './edit-delete-references';
export { replaceInstanceMaster } from './edit-instance-replace';
export { editVsdxLayers } from './edit-layers';
export { editVsdxLayerProperties } from './edit-layer-properties';
export { editVsdxComments } from './edit-comments';
export { applyMetadataEdit } from './edit-metadata';
export { editInRuns } from './edit-delete-runs';
export { editVsdxPageTheme } from './edit-page-theme';
export { editVsdxData } from './edit-data';
export { editVsdxDataGraphics } from './edit-data-graphic';
export { detachDataGraphics, stripDataGraphics } from './edit-data-graphic-guard';
export { refreshDataGraphics } from './edit-data-graphic-refresh';
export { editVsdxObject } from './edit-chart-object';
export { editVsdxSubprocess } from './edit-subprocess';
export { editVsdxOperation } from './edit-operation';
export { applySwimlaneEdit, swimlaneDeleteTargets } from './edit-swimlane-ops';
export { drawCustomPatterns } from './custom-patterns';
export { namePatterns } from './custom-pattern-name';
export { readVisioShapeSheet } from './shape-sheet';
export { listVisioStoredSheets } from './shape-sheet-list';
export { traceVisioShapeSheet } from './shape-sheet-trace';
export * as stencilEditor from './stencil-editor';
export { convergingCells, solidBudget, solidNotices, solidParts } from './relief';
export { loadSolidPictureDecoder, solidPictureDecoder } from './relief/solid-picture';
export { sceneMembers, sceneOrder } from './scene-order';
export { sceneCentre } from './scene-centre';
export { dashedLine, glowLines } from './ui/glow-ends';
export { glowPlane } from './ui/turned-glow';
export { singleEdges } from './ui/single-edges';
export { layPattern } from './pattern-in-3d';
