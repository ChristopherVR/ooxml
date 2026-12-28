// Code that only some drawings or commands need, loaded together with the first of them. One module
// for all: each separate `import()` would cut the code they share with the rest into more pieces,
// which costs every first load more than it saves.
export { editVsdxDocumentMaster } from './edit-document-master';
export { editVsdxMasterDrops } from './edit-master-drop';
export { editVsdxMasterInstance } from './edit-master-instance';
export { visioOutlineEnd } from './connector-outline';
export { outlineReaders } from './edit-connector-outline-read';
export { shapeOutlines } from './ui/connector-outlines';
export { visioFormulaWriter } from './edit-formula-writer';
export {
	applySettingWrites,
	settleSettingWrites,
	visioSettingWrites,
} from './edit-setting-formula';
export { changeStencilShapeToBuiltIn } from './edit-change-shape-builtin';
export { insertVisioTextField } from './edit-text-field';
export { splitFormattingRange } from './edit-formatting-range';
export { saveTextRows, textRowsTarget } from './edit-text-rows';
export { applySheetCellEdit } from './edit-sheet-cell-write';
export { editVisioStoredRow, setVisioDocumentCell, setVisioPageCell } from './edit-page-cell';
export { applySheetRowEdit } from './edit-sheet-row';
export { deleteVisioPage } from './edit-page-delete';
export { setVisioPageDecoration } from './edit-page-decoration';
export {
	applyShapeBehavior,
	applyShapeName,
	applyShapeProtection,
	applyShapeSpecial,
} from './edit-shape-design-write';
export { assertDeletedUnreferenced } from './edit-delete-references';
export { replaceInstanceMaster } from './edit-instance-replace';
export { editVsdxLayerProperties } from './edit-layer-properties';
export { editVsdxComments } from './edit-comments';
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
export { readVisioShapeSheet } from './shape-sheet';
export { listVisioStoredSheets } from './shape-sheet-list';
export { traceVisioShapeSheet } from './shape-sheet-trace';
export * as stencilEditor from './stencil-editor';
