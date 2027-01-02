/**
 * Root entry-point for the `pptx-viewer-core` package.
 *
 * Re-exports the two main sub-systems:
 *
 * 1. **Core PPTX engine** — parsing, saving, types, geometry helpers,
 *    builder APIs, colour utilities, and runtime services. Everything
 *    needed to open, manipulate, and serialise `.pptx` files in memory.
 *
 * 2. **PPTX-to-Markdown converter** — transforms parsed PPTX data into
 *    Markdown text, optionally extracting media assets to the file system.
 *
 * @packageDocumentation
 * @module pptx-viewer-core
 */

// ── Core PPTX engine (parse, save, types, geometry, services) ──
export * from './core';
export { mergePptxSnapshots } from './merge-snapshots';
export { CARRIED_PART_LEFT_OUT, type ElementCopySource } from './core/carried/copy-source';
export type { AdoptedElements } from './core/carried/adopt';
export type { HostTableStyles } from './core/carried/table-styles';
export type { LeftOutReason } from './core/carried/detach';
export * from './core/utils/picture-edits';
export * from './core/utils/table-cell-opacity';
export * from './core/utils/picture-raster-header';
export * from '../drawingml/picture-natural-size';
export * from '../drawingml/picture-density';
export * from '../drawingml/textures';
export * from '../drawingml/plain-raster-header';
export { canEditRasterDimensions } from '../drawingml/jpeg-header';
export { decodeTiffToPngBlob } from './core/core/runtime/tiff-to-png';
// Exported here, where the save already has it: `ooxml-core/math` would load it for every formula.
export { drawingFormatOf, withDrawingFormat } from '../math/drawing-format';
export { plainEquation } from '../math/plain-equation';
export * from './core/utils/powerpoint-baseline';
export { effectPaintGraphOf } from './core/utils/effect-dag-paint';
export { reviewSlideLayout } from './core/utils/slide-review';
export { textBodyTurnDegrees } from './core/utils/text-body-rotation';
export { resolveParagraphSpacingProperties } from './core/utils/paragraph-spacing';
export {
	createPresentationFromOutline,
	inspectPresentationText,
	planPresentation,
	setPresentationRunText,
	type PresentationOutlineSlide,
} from './core/utils/suite-text';
// Small caps as PowerPoint draws them, shared by the screen renderer and the SVG exporter.
export {
	powerPointSmallCapsRuns,
	powerPointSmallCapsScale,
	POWERPOINT_SMALL_CAPS_SCALE,
	type SmallCapsRun,
} from '../text/small-caps';

// ── PPTX-to-Markdown converter ──
export {
	PptxMarkdownConverter,
	SlideProcessor,
	DocumentConverter,
	MediaContext,
	normalizePath,
	getDirectory,
	deriveOutputPath,
	dataUrlToMediaBytes,
	generateMediaFilename,
} from './converter';
export type {
	PptxConverterOptions,
	SlideProcessorOptions,
	FileSystemAdapter,
	ConversionOptions,
	ConversionResult,
} from './converter';

// ── Headless SVG exporter ──
export { SvgExporter, exportDeckSvg } from './converter';
export type {
	DeckSvgOptions,
	DeckSvgResult,
	DeckSvgWarning,
	SvgExportOptions,
	SvgMarkupLimits,
	SvgWarningKind,
} from './converter';

// ── Portable deck-as-JSON converter (pptx-viewer-json) ──
export {
	PptxJsonConverter,
	applyImportedPptxData,
	buildPptxJsonDocument,
	serializePptxToJson,
	parsePptxJson,
	parsePptxJsonDocument,
	pptxDataFromJsonDocument,
	deserializePptxFromJson,
	isPptxJsonText,
	decodePptxJsonText,
	PptxJsonFormatError,
	PPTX_JSON_FORMAT,
	PPTX_JSON_VERSION,
	PPTX_JSON_FILE_EXTENSION,
	PPTX_JSON_MIME_TYPE,
	PRESENTATION_FIELD_KEYS,
	PRESENTATION_FIELD_NAMES,
} from './converter';
export type {
	PptxJsonDocument,
	PptxJsonAssetStats,
	PptxJsonConverterOptions,
	PptxJsonSerializeOptions,
} from './converter';
export { ELEMENT_PARAGRAPH_GEOMETRY_KEYS } from './core/core/runtime/element-paragraph-geometry';
