/**
 * What reads and rewrites the content of an embedded object: the Word and Excel codecs, also of
 * the binary formats. Only `controller/ole-content-controller.ts` uses it, which loads it while
 * the "Edit content" dialog says that the content is loading, so that opening a presentation does
 * not download it. Never import it statically, and never export it from the package.
 *
 * @module render/ole-content-tools
 */
export {
	applyOleDocumentParagraphEdit,
	applyOleNestedDeckElementTextEdit,
	applyOleSheetCellEdit,
	getOleDocumentParagraphs,
	getOleNestedDeckDetail,
	getOleSheetGrid,
	replaceOleFile,
} from 'ooxml-core/pptx';
