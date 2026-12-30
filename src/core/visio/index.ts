/** VSDX parsing/editing and conservative legacy VSD preview scenes. */
import { loadOnDemand } from './load-on-demand';
export const loadVisioStencilEditor = async () => (await loadOnDemand()).stencilEditor;
export type { VisioStencilEdit, VisioStencilEditOptions, VisioStencilSave } from './stencil-editor';
export type { VisioMasterFormat } from './master-format';
export type { VisioDocumentMasterEdit } from './edit-document-master-commands';

export type * from './model';
export { readVisioPageCells, visioResultEdit, type VisioSheetCell } from './sheet-lookup';
export { visioSmallCapsRuns, type SmallCapsRun } from '../text/small-caps';
export type { VisioShapeData, VisioHyperlink, VisioMetadataOptions } from './shape-metadata';
export {
	VISIO_DATA_LIMITS,
	type VisioDataRecordset,
	type VisioDataColumn,
	type VisioDataColumnType,
	type VisioDataRow,
	type VisioDataLink,
} from './data-recordsets';
export {
	VISIO_SHAPE_DATA_TYPES,
	visioShapeDataRowName,
	canonicalShapeDataValue,
} from './edit-shape-data-commands';
export { visioLinkedRowNames } from './edit-data-parts';
export {
	visioDataConnectionFor,
	type VisioDataConnection,
	type VisioDataSource,
} from './data-connections';
export {
	matchRefreshedRows,
	visioRefreshReport,
	type VisioRefreshReport,
	type VisioRowMatch,
} from './data-refresh';
export { parseVsdx, getVisioPageLayers, type ParseVsdxOptions } from './parser';
export { visioBackgroundFieldShapes, type VisioForegroundPage } from './background-fields';
export type { VisioDocumentCache } from './document-level';
export { readVisioStencil, type VisioStencilFile } from './stencil-file';
export type { VisioStencilSource } from './stencil-source';
export {
	visioPrintTileCount,
	VISIO_PRINT_COUNT_LIMITS,
	type VisioPrintTileCountResult,
} from './print-count';
export { loadVisio } from './load';
export { mergeVisioPages, parseVsdxPages } from './parse-incremental';
export { parseLegacyVsd, type ParseLegacyVsdOptions } from './legacy';
export { assertVisioPackageFits, VisioPackageError, type VisioPackageLimits } from './package';
export {
	resolveVisioPageVisibility,
	VISIO_VISIBILITY_LIMITS,
	type VisioVisibilityOptions,
	type VisioResolvedShapeVisibility,
} from './visibility';
export {
	inspectVisioRasterImage,
	inspectVisioPicture,
	VisioImageError,
	VISIO_RASTER_IMAGE_LIMITS,
	type VisioImageOptions,
	type VisioImageErrorCode,
	type VisioRasterImageInfo,
	type VisioPictureInfo,
} from './media';
export {
	inspectVisioEmfAdmission,
	VISIO_EMF_ADMISSION_LIMITS,
	type VisioEmfAdmissionOptions,
	type VisioEmfAdmissionResult,
	type VisioEmfAdmissionStatus,
	type VisioEmfAdmissionDiagnostic,
	type VisioEmfAdmissionMetrics,
} from './emf-admission';
export {
	sanitizeVisioForeignVectorTree,
	validateVisioForeignVector,
	VisioForeignVectorError,
	VISIO_FOREIGN_VECTOR_LIMITS,
	type VisioForeignVector,
	type VisioForeignVectorLimits,
	type VisioForeignVectorCommand,
	type VisioForeignVectorClip,
	type VisioForeignVectorClipPath,
	type VisioForeignVectorNode,
	type VisioForeignVectorPath,
	type VisioForeignVectorPaint,
	type VisioForeignVectorMatrix,
} from './foreign-vector';
export {
	convertVisioMetafile,
	type VisioMetafileTreeConverter,
	type VisioMetafileConversionResult,
} from './convert-metafile';

export {
	editVsdx,
	type VisioEdit,
	type VisioGeometryEdit,
	type VisioTextEdit,
	type VisioTextRange,
	type VisioTextRangesEdit,
	type VisioTextFieldInsertEdit,
	type VisioTextFieldUpdateEdit,
	type VisioPageInsert,
	type VisioPageReorder,
	type VisioPageRename,
	type VisioPageDelete,
	type VisioPageSizeEdit,
	type VisioPageSetupEdit,
	type VisioPagePropertiesEdit,
	type VisioPageAltTextEdit,
	type VisioPageDecorationEdit,
	type VisioPageSetupEdits,
	type VisioScaleUnit,
	type VisioPageEdit,
	type VisioFormatEdit,
	type VisioTextFormatEdit,
	type VisioShapeFormatEdit,
	type VisioShapeOrderEdit,
	type VisioDuplicateShapesEdit,
	type VisioPasteShapesEdit,
	type VisioMetadataEdit,
	type VisioPictureInsertEdit,
	type VisioPictureCompressEdit,
	type VisioPictureBalanceEdit,
	type VisioAssignLayersEdit,
	type VisioLayerPropertiesEdit,
	type VisioMasterInstanceEdit,
	type VisioStencilMasterDropEdit,
	type VisioGuideEdit,
	type VisioShapeHyperlinkEdit,
	type VisioShapeScreenTipEdit,
	type VisioShapeAltTextEdit,
	type VisioHyperlinkFields,
	type VisioGroupEdit,
	type VisioDiagramPartEdit,
	type VisioInsertContainerEdit,
	type VisioInsertCalloutEdit,
	type VisioGroupShapesEdit,
	type VisioUngroupShapeEdit,
	type VisioResizeAnchor,
	type VisioChangeShapeEdit,
	type VisioChangeShapeTarget,
	type VisioConnectorGlue,
	type VisioPageThemeEdit,
	type VisioShapeDataEdit,
	type VisioShapeDataFields,
	type VisioShapeDataType,
	type VisioDataEdit,
	type VisioDataImportEdit,
	type VisioDataRefreshEdit,
	type VisioDataDeleteEdit,
	type VisioDataLinkEdit,
	type VisioDataUnlinkEdit,
	type EditVsdxOptions,
	type EditVsdxResult,
} from './edit';
export {
	captureVisioClipboard,
	serializeVisioClipboard,
	deserializeVisioClipboard,
	VISIO_CLIPBOARD_MAGIC,
	VISIO_CLIPBOARD_MAX_CHARS,
	type VisioClipboardSnapshot,
} from './clipboard';
export { createVsdx, type CreateVsdxOptions } from './create-document';
export { convertVsdxToTemplate, type ConvertVsdxToTemplateOptions } from './save-template';
export { readVisioVbaProject } from './vba';
export { VISIO_PATH_SEGMENT_LIMIT, type VisioPathCreateEdit } from './edit-path-commands';
export {
	VISIO_CONNECTOR_ROUTES,
	type VisioConnectorRoute,
	type VisioConnectorEdit,
	type VisioAddConnectionPointEdit,
	type VisioDeleteConnectionPointEdit,
	type VisioGlueConnectorEdit,
	type VisioConnectorRouteEdit,
} from './edit-connector-commands';
export {
	visioOrthogonalRoute,
	visioCurvedRoute,
	type VisioRouteBox,
	type VisioRouteEnd,
	type VisioRoutePoint,
} from './connector-route';
export {
	visioSimplifyPath,
	visioFitFreeform,
	visioFitPencil,
	visioQuarterArc,
	visioPathSamples,
	visioPathBounds,
	visioCircleThrough,
	type VisioPathPoint,
	type VisioPathSegment,
} from './path-fit';
export {
	VISIO_QUICK_STYLE_COLORS,
	VISIO_QUICK_STYLE_VARIANT_COLORS,
	VISIO_SHADOW_PRESETS,
	isVisioQuickStyleColor,
	isVisioShadowPreset,
	visioFallbackQuickStyle,
	visioShadowPresetGeometry,
	type VisioQuickStyle,
	type VisioQuickStyleColor,
	type VisioShadowPreset,
} from './edit-formatting-effects';
export {
	VISIO_BEVEL_PRESETS,
	VISIO_BEVEL_TYPES_INSET,
	VISIO_BEVEL_TYPES_SHARP,
	VISIO_ROTATION_PRESETS,
	visioRotation3dMatrix,
	type VisioBevel,
	type VisioContour,
	type VisioExtrusion,
	type VisioRotation3d,
} from './bevel-3d';
export {
	BEVEL_BLUR_WIDTHS,
	BEVEL_LIGHTING_TYPES,
	bevelHeightAt,
	bevelHeightTable,
	bevelLight,
	bevelMaterial,
	bevelProfile,
	isUndrawnBevelMaterial,
	normalBevelLighting,
	type BevelHeightTable,
	type BevelLight,
	type BevelMaterial,
	type BevelPoint,
} from './bevel-shading';
export {
	createProjection,
	extrudePaths,
	extrusionPathData,
	flattenPath,
	projectPathData,
	projectionMatrix,
	shadeColor,
	type Extrusion,
	type ExtrusionFace,
	type Point2,
	type Projection,
} from './solid-3d';
export {
	MAX_PATH_CHARS,
	MAX_PATH_SEGMENTS,
	parsePath,
	type PathSegment,
} from '../geometry/absolute-svg-path';
export {
	VISIO_GLOW_SIZES,
	VISIO_GLOW_TRANSPARENCY,
	VISIO_SOFT_EDGE_SIZES,
	VISIO_REFLECTION_PRESETS,
	type VisioGlowEffect,
	type VisioReflectionEffect,
} from './edit-formatting-glow';
export {
	VISIO_BUILT_IN_THEMES,
	VISIO_BUILT_IN_THEME_IDS,
	isVisioBuiltInThemeId,
	visioBuiltInTheme,
	visioThemeVariantColors,
	type VisioBuiltInTheme,
	type VisioBuiltInThemeId,
} from './theme-builtins';
export { visioThemeXml } from './theme-write';
export {
	VISIO_THEME_COLOR_SLOTS,
	VISIO_UNTHEMED_COLORS,
	isVisioThemeColorRef,
	parseVisioThemeColorFormula,
	resolveVisioThemeColor,
	visioPageThemeColors,
	visioThemeColorFormula,
	type VisioThemeColorRef,
	type VisioThemeColorSlot,
	type VisioThemeColorValues,
} from './theme-color-ref';
export {
	VISIO_BASIC_SHAPES,
	isVisioBasicShape,
	visioBasicShapeOutline,
	type VisioBasicShape,
	type VisioBasicOutline,
	type VisioOutlinePoint,
} from './basic-shapes';
export { isVisioChangeShapeTarget } from './edit-change-shape-commands';
export { VISIO_SCALE_UNITS } from './edit-page-setup-commands';
export type { VisioPageLayoutEdit } from './edit-page-layout';
export type { VisioEmbellishment } from './edit-page-theme-commands';
export type { VisioDocumentProtectionEdit } from './edit-document-protection';
export { VISIO_PROTECTION_PARTS, type VisioDocumentProtection } from './document-protection';
export type { VisioSnapGlueEdit } from './edit-snap-glue';
export {
	VISIO_GLUE,
	VISIO_SNAP,
	VISIO_SNAP_GLUE_DEFAULTS,
	visioSnapGlue,
	type VisioSnapGlue,
} from './snap-glue';
export { VISIO_LINE_JUMP_LIMITS, VISIO_LINE_JUMP_WIDTH, visioLineJumpPaths } from './line-jumps';
export {
	VISIO_GRID_DENSITIES,
	VISIO_PAGE_LAYOUT_DEFAULTS,
	VISIO_RULER_DENSITIES,
	visioPageLayout,
	type VisioPageLayout,
} from './page-layout';
export {
	VISIO_BACKGROUND_STYLES,
	VISIO_BORDER_STYLES,
	VISIO_MANAGED_BACKGROUND,
	visioBackgroundShapes,
	visioBorderShapes,
	visioDecorationName,
	visioShade,
	type VisioBackgroundStyle,
	type VisioBorderStyle,
	type VisioDecorationShape,
} from './page-decoration';
export {
	VISIO_FLOWCHART_SHAPES,
	VISIO_ARROW_SHAPES,
	isVisioStencilShape,
	isVisioOutlineShape,
	visioOutlineShape,
	visioStencilShapeOutline,
	type VisioFlowchartShape,
	type VisioArrowShape,
	type VisioStencilShape,
	type VisioOutlineShape,
} from './stencil-shapes';
export {
	VISIO_STENCIL_FILES,
	visioBuiltInStencil,
	type VisioBuiltInStencilId,
} from './stencil-windows';
export {
	VISIO_BASIC_STENCIL,
	VISIO_BUILT_IN_STENCILS,
	visioBuiltInMaster,
	type VisioBuiltInMaster,
} from './stencil-masters';
export {
	VISIO_STENCILS,
	visioStencilMaster,
	type VisioStencil,
	type VisioStencilMaster,
} from './stencils';
export {
	VISIO_CONTAINER_STYLES,
	VISIO_CALLOUT_STYLES,
	VISIO_CONTAINER_MARGIN,
	VISIO_CONTAINER_HEADING,
	isVisioDiagramPartEdit,
	type VisioContainerStyle,
	type VisioCalloutStyle,
	type VisioSetContainerMembersEdit,
	type VisioReconcileContainersEdit,
	type VisioPartBox,
} from './edit-diagram-parts-commands';
export { visioShapeStructure, type VisioShapeStructure } from './shape-structure';
export type { VisioContainerOptions } from './model';
export type {
	VisioSwimlaneEdit,
	VisioCreateSwimlanesEdit,
	VisioInsertSwimlaneEdit,
	VisioDeleteSwimlaneEdit,
	VisioResizeSwimlaneEdit,
	VisioInsertSeparatorEdit,
	VisioSwimlaneOptionsEdit,
	VisioSwimlaneDirection,
} from './edit-swimlane-commands';
export {
	VISIO_SWIMLANE_HEADER,
	VISIO_SWIMLANE_MIN,
	VISIO_SWIMLANE_STYLES,
	VISIO_SWIMLANE_TITLE,
} from './edit-swimlane-commands';
export type { VisioSwimlaneFrameOptions, VisioSwimlaneRole } from './model';
export {
	VISIO_TEXT_CASES,
	VISIO_TEXT_POSITIONS,
	type VisioTextBlockTransform,
	type VisioTextCase,
	type VisioTextFormatExtras,
	type VisioTextMargins,
	type VisioTextPosition,
} from './edit-formatting-text-commands';
export {
	VISIO_FIELD_FORMATS,
	VISIO_FIELD_FUNCTIONS,
	evaluateVisioTextField,
	formatVisioFieldValue,
	type VisioFieldContext,
	type VisioFieldProperties,
	type VisioFieldValue,
} from './text-fields';
export { formatVisioValue } from './value-format';
export {
	parseVisioFormula,
	analyzeVisioFormula,
	evaluateVisioFormula,
	visioFormulaCachedValue,
	VisioFormulaError,
	type VisioFormulaAst,
	type VisioFormulaLimits,
	type VisioFormulaValue,
	type VisioFormulaReference,
	type VisioFormulaUnit,
} from './formula';
export { visioOpenArrowExtent, visioOpenArrowPath } from './open-arrow';
export {
	visioFilledArrow,
	visioHasSetbackArrow,
	trimVisioArrowLine,
	layoutVisioFilledArrowLine,
	type VisioFilledArrow,
	type VisioArrowLineLayout,
} from './filled-arrow';
export {
	layoutVisioArrowPath,
	visioArrowApart,
	visioArrowPlacement,
	visioDrawsArrowheads,
} from './arrow-path';
export {
	readVisioValidation,
	visioValidationFromXml,
	writeVisioValidation,
	VISIO_VALIDATION_CONTENT_TYPE,
	VISIO_VALIDATION_LIMITS,
	VISIO_VALIDATION_RELATIONSHIP,
	type VisioValidation,
	type VisioValidationIssue,
	type VisioValidationOther,
	type VisioValidationRule,
	type VisioValidationRuleSet,
} from './validation';
export {
	checkVisioValidationRules,
	type VisioRuleCheckOptions,
	type VisioRuleResult,
	type VisioRuleSkipReason,
	type VisioRuleTarget,
} from './validation-rules';
export type {
	VisioEnableRuleSetEdit,
	VisioIgnoreValidationEdit,
	VisioImportRuleSetsEdit,
	VisioRecordValidationEdit,
	VisioValidationEdit,
} from './edit-validation-commands';
export { VISIO_PICTURE_MAX_BYTES, VISIO_METADATA_TEXT_LIMIT } from './edit-metadata-commands';
export {
	VISIO_CHART_OBJECT_MAX_BYTES,
	type VisioChartObjectEdit,
	type VisioChartObjectInsertEdit,
	type VisioChartObjectReplaceEdit,
	type VisioDocumentObjectInsertEdit,
	type VisioObjectEdit,
} from './edit-chart-object-commands';
export { encodeBitmapEmf, EmfBitmapError } from './emf-bitmap';
export {
	VISIO_COMMENT_LIMIT,
	VISIO_COMMENT_TEXT_LIMIT,
	VISIO_COMMENT_AUTHOR_LIMIT,
} from './comments';
export type {
	VisioCommentEdit,
	VisioCommentAddEdit,
	VisioCommentUpdateEdit,
	VisioCommentDeleteEdit,
	VisioSubprocessEdit,
	VisioSubprocessSelection,
	VisioOperation,
	VisioOperationEdit,
} from './edit';
export { isVisioLayerName, VISIO_LAYER_NAME_LIMIT } from './edit-layer-commands';
export {
	designTextMeasurer,
	setVisioTextMeasurer,
	visioTextExtents,
	type VisioTextExtents,
	type VisioTextMeasureStyle,
	type VisioTextMeasurer,
} from './text-extent';
export { visioCasedPieces, visioDisplayText, type VisioCasedPiece } from './text-case';
export {
	layoutVisioText,
	type VisioPlacedLine,
	type VisioTextBlock,
	type VisioTextBlockHooks,
} from './text-block';
export { visioFontAssumed } from './style';
export { collectVisioWebfontRuns, type VisioWebfontRunOptions } from './webfont-runs';
export { checkVisioAlternativeText, type VisioAccessibilityIssue } from './accessibility';
export type {
	VisioAction,
	VisioActionRun,
	VisioControl,
	VisioScratchRow,
	VisioTabStop,
	VisioUserCell,
} from './shape-sections-types';
export type { VisioControlEdit } from './edit-control';
export type { VisioPageCellEdit, VisioSheetCellEdit } from './edit-sheet-cell';
export type {
	VisioDeleteSheetRowEdit,
	VisioDocumentCellEdit,
	VisioInsertSheetRowEdit,
	VisioSheetRowSection,
} from './edit-sheet-row-commands';
export { VISIO_SHEET_ROW_SECTIONS } from './edit-sheet-row-commands';
export {
	VISIO_SHAPE_NAME_LIMIT,
	type VisioShapeDesignEdit,
	type VisioShapeNameEdit,
	type VisioShapeBehaviorEdit,
	type VisioShapeProtectionEdit,
	type VisioShapeSpecialEdit,
} from './edit-shape-design';
export type { VisioShapeLock } from './shape-locks';
export { VISIO_BEHAVIOR_CELLS, VISIO_GROUP_BEHAVIORS, type VisioBehavior } from './shape-behavior';
export type {
	VisioShapeSheet,
	VisioShapeSheetCell,
	VisioShapeSheetRow,
	VisioShapeSheetSection,
	VisioShapeSheetTarget,
} from './shape-sheet';
/** Every section of one ShapeSheet, inherited cells included. The reader loads when first used. */
export const readVisioShapeSheet: typeof import('./shape-sheet').readVisioShapeSheet = async (
	...args
) => (await loadOnDemand()).readVisioShapeSheet(...args);
export type { VisioMasterSheets, VisioStoredSheet, VisioStoredSheets } from './shape-sheet-list';
export type { VisioShapeSheetTrace } from './shape-sheet-trace';
/** The style sheets and masters whose ShapeSheets `readVisioShapeSheet` can show. */
export const listVisioStoredSheets: typeof import('./shape-sheet-list').listVisioStoredSheets =
	async (...args) => (await loadOnDemand()).listVisioStoredSheets(...args);
/** What one cell reads and what reads it, within the sheet shown. */
export const traceVisioShapeSheet = async (
	...args: Parameters<typeof import('./shape-sheet-trace').traceVisioShapeSheet>
): Promise<import('./shape-sheet-trace').VisioShapeSheetTrace> =>
	(await loadOnDemand()).traceVisioShapeSheet(...args);
export type { VisioActionEdit } from './edit-action';
export { rewriteControlFormula } from './control-formula';
export { visioTabStarts, VISIO_DEFAULT_TAB_SPACING, type VisioTabSegment } from './tab-stops';
export {
	classifyVisioOleEmbedding,
	isOpenableVisioOleObject,
	readVisioEmbeddedObject,
	VISIO_EMBEDDED_OPEN_MAX_BYTES,
} from './ole-object';
export type { VisioFormatRange } from './edit-formatting-commands';
