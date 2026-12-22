// `ooxml-core/docx/pdf-export`: Word's "Save as PDF" without the editor. DOM-free, so it runs in
// Node: `exportDocxPdf` lays the document out and writes real text and vector graphics, measuring
// with the supplied font files (`createFontFileMeasurer`) unless a measurer is given.
// `ooxml-ui/docx`'s `exportDocxPdf` wraps it with the canvas measurer Print Layout uses.
import type { DocumentModel } from '../model';
import type { DocxPdfOptions, DocxPdfResult } from './export-pdf';

/** Load the writer on first use. Fonts and page marks can be used on their own. */
export async function exportDocxPdf(
	model: DocumentModel,
	options?: DocxPdfOptions,
): Promise<DocxPdfResult> {
	const { exportDocxPdf: write } = await import('./export-pdf');
	return write(model, options);
}

export type {
	DecodedPicture,
	DocxPdfBookmarks,
	DocxPdfConformance,
	DocxPdfFontMeasurement,
	DocxPdfMarkupBalloons,
	DocxPdfMedia,
	DocxPdfOmittedKind,
	DocxPdfOptions,
	DocxPdfPictureDecoder,
	DocxPdfReport,
	DocxPdfResult,
	DocxPdfUaConformance,
} from './export-pdf';
export { DocxPageLimitError } from '../layout/index';
export { createEstimatedMeasurer } from './estimated-measurer';
export {
	createFontFileMeasurer,
	type FontFileMeasurer,
	type FontFileMeasurerOptions,
} from './font-measurer';
export { DocxPdfFontFiles, type DocxPdfFontMatch, type DocxPdfFontSource } from './font-files';
export type { PdfFontFile } from '../../pdf/write/pdf-embedded-font';
export type { PdfAProfile } from '../../pdf/write/pdf-archive';
export type { PdfAttachment } from '../../pdf/write/pdf-attachments';
export * from './page-marks';
