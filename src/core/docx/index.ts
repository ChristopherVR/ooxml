// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
export { mergeDocxSnapshots } from './merge-snapshots-loader';
// The mail-merge engine is the `ooxml-core/docx/mail-merge` subpath; only its settings live here.
export type {
	MailMergeFieldMapping,
	MailMergeSettings,
	MailMergeSourceReference,
} from './mail-merge/settings';
export * from './model';
export type { PageFill } from './page-fill';
export type { PagePattern } from './page-pattern';
export { MAX_STYLISTIC_SET, type TextEffectColor } from './text-effects';
export { editRubyText, RUBY_MAX_POINTS, type RubyGuide } from './ruby';
export {
	createRubyGuide,
	restyleRubyGuide,
	rubyBaseRuns,
	rubyDefaults,
	RUBY_MAX_TEXT,
	type RubyOptions,
} from './ruby-edit';
export * from './highlight';
export { listNumberDecoration, type ListNumberDecoration } from './numbering-marker-run';
export { LIGATURE_VALUES, isLigatures, type Ligatures } from './ligatures';
export * from './language';
export {
	parseParagraphStyleCatalog,
	resolveParagraphFormatting,
	resolveStyleNumbering,
} from './paragraph-styles';
export {
	contextualSpacingTwips,
	contextualStyleId,
	suppressesContextualSpacing,
	type ContextualSpacingParagraph,
	type SpacedParagraph,
} from './contextual-spacing';
export {
	groupedBorderSides,
	paragraphBorderJoins,
	type GroupedBorderSides,
	type ParagraphBorderJoin,
} from './paragraph-border-groups';
export * from './underline';
export { parseRunStyleCatalog } from './character-styles';
export { parseTableStyleCatalog } from './table-styles';
export { resolveTableCellMargins } from './table-margins';
export { resolveTableStyleFormatting } from './resolve-table';
export { overridesTableStyleFontSizeAndJustification } from './compatibility';
export { resolveRunFormatting, type RunFormattingContext } from './run-formatting';
export { parseTheme, parseColorSchemeMapping } from './theme';
export { themeRunFont } from './default-theme';
export {
	resolveThemeColorToken,
	resolveThemeColorReference,
	applyThemeTint,
	applyThemeShade,
	isThemeColorToken,
} from './theme-color';
export { loadDocx } from './parse';
export { DEFAULT_DOCX_LOAD_LIMITS, type DocxLoadLimits } from './package-limits';
export { cellSourceBlocks } from './cell-blocks';
export { forEachBlock, renameBlocks } from './block-names';
export { deepEqual } from './deep-equal';
export {
	DIAGRAM_GRAPHIC_URI,
	type DocxDiagram,
	type DocxDiagramNode,
	type DocxDiagramPart,
	type DocxDiagramRendering,
} from './diagram';
export { diagramsIn } from './diagram-document';
export {
	changeDocxDiagramLayout,
	formatDocxDiagram,
	createDocxDiagram,
	editDocxDiagram,
	insertedDiagramPartNames,
	withDiagramNodes,
	type DocxDiagramCreation,
	type DocxDiagramEdit,
	type DocxDiagramEditResult,
} from './diagram-edit';
export { treeOrderDiagramNodes } from './diagram-nodes';
export {
	CHART_GRAPHIC_URI,
	CHART_NOTICE,
	chartsIn,
	documentDrawingBlocks,
	hasDocxCharts,
	themeCatalogColorScheme,
	type DocxChart,
} from './chart-model';
export {
	docxChartPainterReady,
	loadDocxChartPainter,
	onDocxChartPainter,
	paintDocxChart,
	// The painter itself loads on demand; `docxChartPaint` paints once it has (`loadDocx` of a
	// document with a chart, or `loadDocxChartPainter`) and gives the chart's frame before that.
	paintDocxChart as docxChartPaint,
	prepareDocxChartPainter,
} from './chart-engine';
export type { DocxChartPaint } from './chart-paint';
export {
	loadDocxDiagramPreview,
	onDocxDiagramPreview,
	prepareDocxDiagramPreview,
} from './diagram-paint';
export {
	applyDocxChartDataSheetEdits,
	docxChartDataSheet,
	editDocxChart,
	isDocxChartEditable,
	isNewDocxChart,
	newChartImage,
	newDocxChart,
	NEW_CHART_SIZE_PX,
} from './chart-edit';
export { diagramColorTheme, pictureSchemeColors, resolveDiagramColor } from './diagram-theme';
export { carryMergeRecords } from './merge-records';
export { saveDocx } from './save';
export { embeddedFontFiles, type EmbeddedFontFile } from './embedded-fonts';
export {
	assertValidDocumentModel,
	DocxModelValidationError,
	validateDocumentModel,
	type ValidationIssue,
} from './validate-model';
export * from './numbering-model';
export { parseNumberingCatalog, resolveNumberingLevel } from './numbering-parse';
export { pictureBulletSizePt } from './numbering-picture';
export { formatPicture, type PictureFormatEdit } from './picture-format';
export {
	DRAWING_WRAPS,
	drawingWrapOf,
	placementForWrap,
	setDrawingWrap,
	type DrawingWrap,
	type FloatOrigin,
} from './drawing-wrap';
export {
	alignDrawingBox,
	alignDrawingToPage,
	distributeDrawingBoxes,
	drawingBounds,
	drawingMovement,
	drawingPosition,
	drawingStackOrder,
	groupDrawingShapes,
	placeDrawingBox,
	rotateDrawing,
	ungroupDrawingShapes,
	type DrawingAlignment,
	type DrawingAlignTarget,
	type DrawingBox,
	type DrawingPosition,
	type DrawingTextDirection,
	type DrawingTransform,
} from './drawing-arrange';
export {
	deleteGroupMember,
	editGroupMember,
	groupMemberAt,
	groupMemberBox,
	groupMemberTransform,
	hasEditableMembers,
	isEditableMember,
	type GroupMemberBox,
	type GroupMemberChange,
	type GroupSize,
} from './group-member-edit';
export {
	cropPictureToAspect,
	isValidPictureCrop,
	pictureCropOf,
	setPictureCrop,
	setPictureShape,
	uncroppedPictureSize,
} from './picture-crop-edit';
export {
	canReplacePictureImage,
	pictureSourceMark,
	replacePictureImage,
	withoutLayer as withoutPictureImageLayer,
	type ReplacementPicture,
} from './picture-change';
export {
	computeListLabels,
	displayListLabel,
	formatListNumber,
	loadListNumberFormats,
	prepareListNumberFormats,
	resolveParagraphNumbering,
} from './numbering-format';
export { headingListLevels, isHeadingListKind, type HeadingListKind } from './heading-list-kinds';
export { setListStartOverride } from './numbering-start-edit';
export {
	ensureListDefinition,
	createListDefinition,
	createPictureBulletList,
	linkStylesToList,
	type ListKind,
} from './numbering-editing';
export { withInstalledLists } from './numbering-install';
export { formatNoteNumber, numberNotesInOrder } from './notes';
export {
	PICTURE_WATERMARK_SCALES,
	WASHOUT_CSS_FILTER,
	pictureWatermarkSizePt,
} from './picture-watermark';
export {
	convertNoteRun,
	convertNotes,
	planNoteConversion,
	retargetNoteReference,
	type NoteConversion,
	type NoteConversionPlan,
	type NoteSelection,
} from './note-convert';
export * from './review-formatting-display';
export type { InlineRevisionKind, InlineRevisionStyle } from './review-colors';
export * from './review-document-formatting';
export * from './format-change-description';
export { watermarkSizePt } from './watermark';
export {
	autoCorrectTextInput,
	type AutoCorrectAction,
	type AutoCorrectOptions,
} from './autocorrect';
export {
	acceptAllRevisions,
	acceptRevision,
	findRevision,
	listRevisions,
	rejectAllRevisions,
	rejectRevision,
	type RevisionEntry,
	type RevisionFilter,
} from './revision-commands';
export {
	CELL_PROPERTY_KEYS,
	resolveTablePropertyRevisions,
	ROW_PROPERTY_KEYS,
	TABLE_PROPERTY_KEYS,
	tablePropertyRevisions,
} from './property-revisions';
export {
	combineDocuments,
	compareDocuments,
	UNCOMPARED_DOCUMENT_PARTS,
	revisionSpans,
	type CombineDocumentsOptions,
	type CombineDocumentsResult,
	type CompareDocumentsOptions,
	type CompareDocumentsResult,
	type CompareGranularity,
	type CompareSummary,
	type RevisionSpan,
	type UncomparedDocumentPart,
} from './compare/index';
export { checkDocumentAccessibility } from './accessibility';
export type {
	AccessibilityCheckOptions,
	AccessibilityIssue,
	AccessibilityLocation,
	AccessibilityPlace,
	AccessibilityReport,
	AccessibilityRule,
	AccessibilitySeverity,
} from './accessibility-check';
export { DEFAULT_TABLE_BORDERS } from './table-defaults';
export {
	setTableAlignment,
	setTableBorders,
	setTableGridWidths,
	setTableIndent,
	setTableLook,
	setTableStyle,
	setTableWidth,
	updateTableProperties,
	type TableBordersPatch,
	type TableLookPatch,
	type TablePropertiesPatch,
	type TableWidthSpec,
} from './table-properties-edit';
export { fieldName } from './field-runs';
export { isFieldLocked } from './field-lock';
export {
	dateFieldResult,
	datePicture,
	formatWordDate,
	type ClockFieldDefaults,
} from './field-date';
export {
	parseStyleReference,
	styleRefSource,
	type StyleRefSource,
	type StyleReference,
} from './style-ref';
export { fieldResultRun, withFieldCodeFormatting } from './field-result-spans';
export { bodyStyleRefResult, refreshStyleRefFields } from './style-ref-fields';
export {
	COMPUTED_FIELD_NAMES,
	computedFields,
	type ComputedFieldResult,
	type ComputedFields,
	type FieldPageLookup,
} from './computed-fields';
export { refreshComputedFields } from './field-updates';
export { PAGE_FIELD_NAMES, pageFieldResult } from './page-field-result';
export type { FormulaReferences } from './formula-table';
export type { IncludeField, IncludeLoss } from './include-fields';

/** Loads the reader of INCLUDETEXT and INCLUDEPICTURE, for an update with a host's files. */
export const loadIncludeFields = () => import('./include-fields');

/** Loads the table references of `=` formulas (ABOVE, LEFT, A1...), which Update Field reads. */
export async function loadFormulaTableReferences(): Promise<
	typeof import('./formula-table').formulaTableReferences
> {
	return (await import('./formula-table')).formulaTableReferences;
}
export { fieldHyperlink } from './hyperlink';
export { docPropertyResult, fieldProperties } from './doc-property-field';
export {
	listFormFields,
	type FormFieldChoice,
	type FormFieldInfo,
	type FormFieldStory,
	type FormFieldType,
} from './form-fill-fields';
export { fillFormFields, type FormFillOptions, type FormFillResult } from './form-fill-write';
export type { FormFieldValue } from './form-fill-values';
// The headless MERGEFIELD merge loads on first use; the rest of mail merge is its own subpath.
export { listMergeFields, mergeFields } from './merge-fields-loader';
export type { MergeFieldInfo } from './mail-merge/list-fields';
export type {
	HeaderFooterSlot,
	HtmlMergeIssue,
	MergeFieldResult,
	MergeFieldsData,
	MergeRegionData,
	MergeRegionRecord,
	MergeValues,
	MergeFieldsOptions,
	MergeFieldsResult,
	MergePicture,
	MergeRegionInfo,
	MergeRegionResult,
	MergeStory,
} from './mail-merge/headless';
// Content control templating loads on first use too; it is also the docx/content-controls subpath.
export {
	fillContentControls,
	flattenContentControls,
	readContentControls,
} from './content-controls-loader';
export type {
	ContentControlFillData,
	ContentControlFillOptions,
	ContentControlFillResult,
	ContentControlFillStatus,
	FillContentControlsResult,
	FlattenContentControlsOptions,
	ReadContentControlsOptions,
} from './content-controls/types';
export * from './table-of-contents';
export { resolveCellVisuals, type CellPlacement } from './table-visuals';
export { DEFAULT_STYLES_XML, defaultStyleCatalogs } from './default-styles';
export * from './generated/wml-simple-types';
export * from './units';
export * from './simple-types';
export { alignFromJustification, parseJustification } from './paragraph-alignment';
export type { ParagraphAlign, ParsedJustification } from './paragraph-alignment';
export { withParseWarnings, enumValue, reportParseWarning } from './parse-diagnostics';
export { PROPERTY_FIELDS, type DocumentProperties } from './core-properties';
export {
	captionParagraphs,
	isCaptionOf,
	tableOfFiguresInstruction,
	tocCaptionLabel,
} from './table-of-figures';
export * from './document-stats';
export {
	INSPECTION_CATEGORIES,
	inspectDocument,
	type CategoryInspection,
	type InspectionCategory,
	type InspectionFinding,
	type InspectionFindingKind,
} from './inspect-document';
export { allowPersonalInformation, removeDocumentInformation } from './remove-document-information';
export type { PackageInformation } from './package-information';
export * from './column-settings';
export {
	createProtectionPassword,
	enforceProtection,
	verifyProtectionPassword,
} from './protection';
export * from './line-spacing';
export * from './section-layout';
export * from './attr-units';
export * from './case-transform';
export * from './page-setup-model';
export * from './page-size';
export * from './section-edit';
export * from './content-control-edit';
export {
	formCheckboxChecked,
	formDropDownIndex,
	formFieldDisplayText,
	formFieldOfRun,
	selectFormDropDownEntry,
	setFormCheckbox,
} from './form-fields';
export { parseContentControl, repeatingSectionProperties } from './content-control';
export * from './shape-model';
export * from '../drawingml/shape-palette';
export {
	drawingShapeSvg,
	shapeSvg,
	shapeAppearance,
	shapeColorCss,
	shapeTextColor,
} from './shape-svg';
export { DOCX_PART_HREF, docxPartOfHref } from './group-picture-svg';
export { pictureFrameSvg, PICTURE_FRAME_ID } from './picture-frame-svg';
export { simpleTextBoxDrawing } from './text-box-drawing';

export * from './chart-ex-edit';
export * from './chart-design';
export * from './clipboard/index';
export {
	applyParagraphFormatPatch,
	applyRunFormatPatch,
	hasFormatCriteria,
	hasReplaceFormat,
	matchesFormatCriteria,
	matchesParagraphFormat,
	normalizeFormatColor,
	type FindFormatContext,
	type FindFormatCriteria,
	type ReplaceFormatPatch,
} from './find-format-criteria';
export {
	findDocumentFormattedMatches,
	findFormattedMatches,
	flattenBlocksForFind,
	modelFormatContext,
	type FindFormatOptions,
	type FormattedFindMatch,
} from './find-format';
export {
	replaceFormattedMatches,
	type ReplaceFormatOptions,
	type ReplaceFormatResult,
} from './find-format-replace';
export {
	replaceDocumentFormattedMatches,
	type DocumentReplaceFormatResult,
} from './find-format-document';

export type { LatentStyleException, LatentStyles } from './latent-styles';
export {
	compareStylePriority,
	isGalleryStyle,
	isListedStyle,
	listedStyles,
	styleDisplayName,
} from './style-list';
export type { StyleMetadata } from './style-metadata';
export { latentStyleChoices, stylesForApply, type LatentStyleChoice } from './builtin-styles';
export {
	allowedCharacterStyles,
	allowedParagraphStyles,
	styleLockChoices,
	styleLocks,
	type StyleLockChoice,
	type StyleLocks,
	type StyleLockSource,
	withStyleLocks,
} from './style-locks';

export {
	canBaseStyleOn,
	editStyleCatalogs,
	paragraphStyleId,
	styleCatalogsOf,
	stylesOf,
	type StyleCatalogs,
	type StyleEdit,
	type StyleKind,
} from './edit-styles';
export * from './document-design';
export {
	parseDesignSpacing,
	parseWordDesignDefaults,
	withWordDesignDefaults,
	wordDesignDefaults,
	type WordDesignDefaults,
} from './design-defaults';
export * from './design-schemes';
export { wordThemeXml } from './theme-save';
export { isWritableSectionField } from './write-sections';
export {
	SIGNATURE_LINE_SIZE_PT,
	documentSignatureLines,
	parseSignatureLineShape,
	signatureLineImage,
	signatureLinesOf,
	signatureLinePlaceholderPng,
	type SignatureLineSpec,
} from './signature-line';
export type { LinkedPicture } from './linked-picture';
export {
	WEB_VIDEO_SIZE_PX,
	resolveWebVideo,
	webVideoImage,
	webVideoPosterPng,
	type WebVideoResult,
	type WebVideoSpec,
} from './web-video';
export {
	CORE_PROPERTIES_STORE,
	DOCUMENT_PROPERTY_CHOICES,
	EXTENDED_PROPERTIES_STORE,
	documentPropertyChoice,
	documentPropertyControl,
	documentPropertyValue,
	propertyBinding,
	type DocumentPropertyChoice,
	type DocumentPropertyId,
} from './quick-parts';
export {
	GLOSSARY_PART,
	glossaryBlocksWritable,
	glossaryEntryKey,
	glossaryPreview,
	type GlossaryEntry,
	type GlossaryGallery,
} from './glossary-document';
export {
	copyGlossaryBlocks,
	glossaryBlocksCopy,
	modelBookmarkNames,
	type GlossaryCopyOptions,
} from './glossary-copy';
export { withoutBookmarks, withoutFrameBookmarks } from './bookmark-removal';
export { readGlossaryEntryContent } from './glossary-entry-loader';
export type {
	GlossaryEntryContent,
	GlossaryPlacement,
	PlacedGlossaryEntry,
} from './glossary-entry-content';
export {
	MAX_SHARED_BUILDING_BLOCKS,
	parseSharedBuildingBlocks,
	sharedBuildingBlocksValue,
	type SharedBuildingBlocksValue,
} from './glossary-shared';
export {
	HEADER_FOOTER_DESIGNS,
	headerFooterDesignBlocks,
	isHeaderFooterDesign,
	type HeaderFooterDesign,
	type HeaderFooterDesignContext,
} from './header-footer-designs';
export { docInfoFieldResult } from './doc-property-field';
export { inksIn, WORD_INK_GRAPHIC_URI, type DocxInk } from './ink';
export { type LegacyVmlInk } from './vml-ink';
export { loadWordHyphenation } from './word-hyphenation';
export {
	CELL_REVISION_TEXT,
	isCellRevisionKind,
	resolveCellMark,
	resolveCellRevision,
	type CellRevisionKind,
} from './table-cell-revisions';
