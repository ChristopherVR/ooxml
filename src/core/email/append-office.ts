// Prints an attached Word, Excel or PowerPoint file (or one of the formats their readers open) with
// that area's own PDF export. Each area is its own package entry, loaded when a file needs it.

import type { AppendContext, AppendedPdf } from './append-files';
import { onDemand } from './on-demand';

const WORD = /^(?:docx|docm|dotx|dotm|doc|dot|rtf|odt|ott|fodt)$/;
const EXCEL = /^(?:xlsx|xlsm|xltx|xltm|xlsb|xls|xlt|ods|csv)$/;
const POWERPOINT = /^(?:pptx|pptm|potx|potm|ppsx|ppsm|ppt|pps|odp)$/;

/** Most inflated bytes and package parts of one file, and most cells one sheet may print. */
const MAX_UNPACKED = 200 * 1024 * 1024;
const MAX_PARTS = 5_000;
const MAX_CELLS = 2_000_000;

type Export = (bytes: Uint8Array, context: AppendContext) => Promise<AppendedPdf>;

const word: Export = async (bytes, { options }) => {
	const [{ loadDocument }, { exportDocxPdf }] = await onDemand(
		Promise.all([import('../docx/load/index'), import('../docx/pdf-export/index')]),
		'The Word printer',
	);
	const { model } = await loadDocument(bytes, {
		limits: {
			maxTotalBytes: MAX_UNPACKED,
			maxParts: MAX_PARTS,
			// The layout has no page limit of its own, so the text it starts from is kept small.
			maxDocumentPartBytes: 8 * 1024 * 1024,
		},
	});
	const { bytes: pdf, report } = await exportDocxPdf(model, {
		...(options.fonts && { fonts: options.fonts }),
		...(options.pdfA && { pdfA: true }),
		taggedPdf: false,
		bookmarks: 'none',
	});
	return { bytes: pdf, report };
};

const excel: Export = async (bytes, { options, pagesLeft, name }) => {
	const [{ loadWorkbook }, { exportXlsxPdf }] = await onDemand(
		Promise.all([import('../xlsx/load/index'), import('../xlsx/pdf-export/index')]),
		'The Excel printer',
	);
	const workbook = await loadWorkbook(bytes, {
		fileName: name,
		limits: { maxTotalBytes: MAX_UNPACKED, maxParts: MAX_PARTS },
	});
	return exportXlsxPdf(workbook, {
		...(options.fonts && { fonts: options.fonts }),
		...(options.pdfA && { pdfA: true }),
		fileName: name,
		maxPages: Math.max(pagesLeft, 1),
		maxCells: MAX_CELLS,
	});
};

const powerPoint: Export = async (bytes, { options, pagesLeft }) => {
	const { exportPptxFilePdf } = await onDemand(
		import('ooxml-core/pptx/pdf-export'),
		'The PowerPoint printer',
	);
	return exportPptxFilePdf(bytes, {
		...(options.fonts && { fonts: options.fonts }),
		...(options.pdfA && { pdfA: true }),
		load: {
			limits: {
				maxUncompressedBytes: MAX_UNPACKED,
				maxEntries: MAX_PARTS,
				maxSlides: Math.max(pagesLeft, 1),
			},
		},
	});
};

/** The export for a file extension, or `undefined` when no area here opens it. */
export const officeExport = (extension: string): Export | undefined =>
	WORD.test(extension)
		? word
		: EXCEL.test(extension)
			? excel
			: POWERPOINT.test(extension)
				? powerPoint
				: undefined;
