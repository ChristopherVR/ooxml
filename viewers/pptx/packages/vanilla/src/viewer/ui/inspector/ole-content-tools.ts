/**
 * What reads and rewrites the content of an embedded object: the Word and Excel codecs, also of
 * the binary formats. Only `ole-editor-dialog.ts` uses it, which loads it while the dialog says
 * that the content is loading, so that opening a presentation does not download it.
 */
export {
	applyOleDocumentParagraphEdit,
	applyOleNestedDeckElementTextEdit,
	applyOleSheetCellEdit,
	getOleDocumentParagraphs,
	getOleNestedDeckDetail,
	getOleSheetGrid,
	replaceOleFile,
} from 'pptx-viewer-core';
