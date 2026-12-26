/**
 * Public tools that a host calls by name and the engine itself never does: the package validator and
 * the editors of embedded OLE payloads with their preview painters.
 *
 * They are not in the `utils` barrel, because the loader and the save writer import that one. A
 * split build puts everything a barrel names into the first download of each entry that reaches it,
 * used or not, so the CLI carried the legacy Word and Excel codecs of the OLE editors.
 *
 * @module host-tools
 */
export {
	readOleSheetGrid,
	writeOleSheetCellEdit,
	type OleSheetGrid,
	type OleSheetRow,
	type OleSheetCell,
} from './ole-sheet-xlsx-editor';
export { readOleXlsGrid, writeOleXlsNumericCellEdit } from './ole-sheet-xls-biff8';
export { writeOleXlsStringCellEdit } from './ole-sheet-xls-biff8-writer';
export {
	readOleDocumentParagraphs,
	writeOleDocumentParagraphEdit,
} from './ole-document-docx-editor';
export { readOleDocParagraphs, writeOleDocParagraphEdit } from './ole-document-doc-editor';
export {
	readOleNestedDeckDetail,
	readOleNestedDeckFirstSlideTextLines,
	writeOleNestedDeckElementText,
	type OleNestedDeckSlideDetail,
	type OleNestedDeckTextElement,
} from './ole-nested-deck-editor';
export { encodePng, decodePngDimensions } from './png-encoder';
export { encodeCompressedPng } from './png-encoder-compressed';
export { zlibDeflate } from './deflate-encode';
export { RasterCanvas, rgb, type RasterColor } from './raster-canvas';
export { renderOleIconPng, oleObjectTypeToGlyph, type OleIconGlyph } from './ole-icon-raster';
export {
	renderOleSheetPreviewPng,
	renderOleDocumentPreviewPng,
	renderOleDeckPreviewPng,
} from './ole-content-preview-raster';
export {
	resolveOleEditorKindFromPayload,
	getOleSheetGrid,
	getOleDocumentParagraphs,
	getOleNestedDeckBytes,
	getOleNestedDeckDetail,
	applyOleSheetCellEdit,
	applyOleDocumentParagraphEdit,
	applyOleNestedDeckBytes,
	applyOleNestedDeckElementTextEdit,
	replaceOleFile,
	setOleObjectName,
} from './ole-edit-api';

export {
	validatePptx,
	repairPptx,
	type ValidationIssue,
	type ValidationResult,
	type RepairResult,
} from './pptx-validator';
