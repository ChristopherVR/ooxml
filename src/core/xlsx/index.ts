// SpreadsheetML (.xlsx/.xlsm): the workbook model, package reader and writer, formula engine,
// number formats, editing commands and the DOM-free grid layout the Excel viewer paints.
// Legacy .xls and CSV loading live in the `xlsx/load` subpath so this entry never pulls in ole2.
// Of the modules below only the names meant for others are exported: what the readers, writers and
// rooms share between them stays inside.
export type * from './model';
export {
	cellError,
	ERROR_CODES,
	IGNORED_ERROR_FLAGS,
	isCellError,
	isErrorCode,
	TIME_PERIODS,
} from './model';
export type {
	CellPicture,
	EmbeddedCellPicture,
	LinkedDataCard,
	LinkedDataTypeProvider,
	RichValueRecord,
	RichValueStore,
} from './rich-values';
export { MAX_SHARED_CELL_PICTURE_BYTES } from './media-part';
export { drawingSchemeColors } from './drawing-theme';
export { shapeWordArtStyle } from './office-word-art';
export { shapeEquationTargets } from './shape-equations';
export {
	boundingStart,
	type CellAddress,
	cellKey,
	type CellRange,
	columnIndex,
	columnLabel,
	formatAddress,
	formatRange,
	keyToAddress,
	MAX_COL,
	MAX_ROW,
	normalizeRange,
	parseAddress,
	parseRange,
	quoteSheetName,
	rangeContains,
	rangesIntersect,
	rangeSize,
} from './address';
export { formatR1C1Address, parseR1C1Range } from './address-r1c1';
export {
	deleteCell,
	forEachCell,
	forEachCellInRange,
	getCell,
	getCellAt,
	getValue,
	isEmptyCell,
	isSpilledCell,
	mergeAt,
	putCell,
	spillAnchorOf,
	type SpilledCell,
	usedRange,
} from './cells';
export {
	createWorkbook,
	type CreateWorkbookOptions,
	createWorksheet,
	DEFAULT_COL_WIDTH,
	DEFAULT_ROW_HEIGHT,
	DEFAULT_THEME,
	defaultCellStyle,
	nearestVisible,
	nextSheetId,
	nextSheetName,
	sheetByName,
	validateSheetName,
} from './workbook';
export {
	addedWorksheetModules,
	bindWorksheetModules,
	hasDetachedSheetModule,
	hasDetachedVbaEdits,
	recoverableWorksheetModules,
	requiresMacroCopy,
	workbookDocumentModules,
	workbookModulePlan,
	worksheetBindingKey,
	worksheetModulePlan,
} from './document-modules';
export * from './theme-presets';
export * from './styles';
export * from './cell-styles';
export * from './time-period';
export * from './filter-menu';
export { tableAutoFilter, tableFilterBounds } from './slicer/table-filter';
export { compileAutoFilter, rowMatchesFilter } from './filter-criteria';
export type { FilterEvalOptions } from './filter-criteria';
export * from './numfmt/index';
export * from './formula/index';
export * from './read/index';
export * from './write/index';
export * from './edit/index';
export * from './layout/index';
export * from './pivot/index';
export * from './slicer/index';
export * from './compare/index';
export * from './audit/index';
export * from './proofing/index';
export {
	loadXlsxChartEngine,
	loadedXlsxChartKit,
	onXlsxChartEngine,
	prepareXlsxChartEngine,
	workbookHasCharts,
	xlsxChartEngineReady,
	xlsxChartKit,
	type XlsxChartKit,
} from './chart-engine';
export {
	currentXlsxGeometryKit,
	drawingNeedsGeometry,
	loadXlsxGeometryEngine,
	loadedXlsxGeometryKit,
	onXlsxGeometryEngine,
	prepareXlsxGeometryEngine,
	type XlsxGeometryKit,
} from './geometry-engine';
export {
	currentXlsxShapePaintKit,
	loadXlsxShapePaintEngine,
	onXlsxShapePaintEngine,
} from './layout/shape-paint-engine';
export {
	loadXlsxSmartArtEngine,
	prepareXlsxSmartArtEngine,
	type XlsxSmartArtKit,
} from './smart-art-engine';
export * from './embedded-chart-space';
export * from './embedded-chart-ex-space';

export { finishCalculation } from './pending-calculation';
export { xlsxChartExDataSheet } from './edit/chart-ex';
