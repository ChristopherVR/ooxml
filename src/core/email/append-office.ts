// Prints an attached Word, Excel or PowerPoint file (or one of the formats their readers open) with
// that area's own PDF export. Each area is its own package entry, loaded when a file needs it.

import type { AppendContext, AppendedPdf } from './append-files';
import { checkOfficeSize, OfficeTimeError, type OfficeSizeLimits } from './office-size';
import { DeckWeight, StoryWeight } from './office-weight';
import { onDemand } from './on-demand';

const WORD = /^(?:docx|docm|dotx|dotm|doc|dot|rtf|odt|ott|fodt)$/;
const EXCEL = /^(?:xlsx|xlsm|xltx|xltm|xlsb|xls|xlt|ods|csv)$/;
const POWERPOINT = /^(?:pptx|pptm|potx|potm|ppsx|ppsm|ppt|pps|odp)$/;

/** Most inflated bytes and parts of one package. */
const MAX_UNPACKED = 200 * 1024 * 1024;
const MAX_PARTS = 5_000;
/** Most cells one workbook may hold, and print. */
const MAX_CELLS = 500_000;
const MAX_ELEMENTS = 1_500_000;

const zip = { maxTotalBytes: MAX_UNPACKED, maxEntryBytes: MAX_UNPACKED, maxEntries: MAX_PARTS };
const PARAGRAPHS = ['p', 'h', 'tc', 'table-cell', 'covered-table-cell'];
/** What each kind of file may hold, counted before its reader starts. */
const WORD_SIZE: OfficeSizeLimits = {
	zip,
	elements: 500_000,
	items: 60_000,
	names: new Set(PARAGRAPHS),
	characters: 5_000_000,
};
/** Any other text document is first converted to a .docx, which costs much more. */
const MAX_CONVERTED = 20_000;
const POWERPOINT_SIZE: OfficeSizeLimits = {
	...WORD_SIZE,
	names: new Set([...PARAGRAPHS, 'sp', 'pic', 'cxnSp', 'grpSp', 'graphicFrame', 'frame']),
};
const EXCEL_SIZE: OfficeSizeLimits = {
	zip,
	elements: MAX_ELEMENTS,
	items: MAX_CELLS,
	characters: 50_000_000,
	names: new Set(['c', 'row', 'table-cell', 'covered-table-cell', 'table-row', 'Cell', 'Row']),
	// A record of 520 bytes holds 256 cells.
	binary: 10 * 1024 * 1024,
	text: true,
};

/** What a deck may draw, the shapes and text of its masters counted on each slide. */
const MAX_DRAWN = { items: 60_000, characters: 2_000_000 };
/** One slide is drawn as a whole, without a look at the clock. */
const MAX_SLIDE = { items: 60_000, characters: 500_000 };

/** The longest one Word or PowerPoint file may be printed for, in milliseconds. */
const MAX_OFFICE_TIME = 30_000;
/** Checked before each page or slide, as nothing else can run meanwhile. */
function clock({ deadline }: AppendContext): () => void {
	const end = Math.min(deadline, Date.now() + MAX_OFFICE_TIME);
	return () => {
		if (Date.now() >= end) throw new OfficeTimeError('Printing the file took too long.');
	};
}

type Export = (bytes: Uint8Array, context: AppendContext) => Promise<AppendedPdf>;

const word: Export = async (bytes, context) => {
	const { options, pagesLeft } = context;
	const [{ detectDocumentFormat, loadDocument }, { exportDocxPdf }] = await onDemand(
		Promise.all([import('../docx/load/index'), import('../docx/pdf-export/index')]),
		'The Word printer',
	);
	const docx = detectDocumentFormat(bytes) === 'docx';
	await checkOfficeSize(bytes, docx ? WORD_SIZE : { ...WORD_SIZE, items: MAX_CONVERTED });
	const { model } = await loadDocument(bytes, {
		limits: {
			maxTotalBytes: MAX_UNPACKED,
			maxParts: MAX_PARTS,
			maxDocumentPartBytes: 25 * 1024 * 1024,
			maxDocParagraphs: MAX_CONVERTED,
		},
	});
	const checkTime = clock(context);
	// What the reader made of the file, which can be more than its markup.
	const weight = new StoryWeight(model, WORD_SIZE);
	const { bytes: pdf, report } = await exportDocxPdf(model, {
		...(options.fonts && { fonts: options.fonts }),
		...(options.pdfA && { pdfA: true }),
		maxPages: Math.max(pagesLeft, 1),
		onPage(pages) {
			checkTime();
			weight.check(pages);
		},
		taggedPdf: false,
		bookmarks: 'none',
	});
	return { bytes: pdf, report };
};

const excel: Export = async (bytes, { options, pagesLeft, name }) => {
	await checkOfficeSize(bytes, EXCEL_SIZE);
	const [{ loadWorkbook }, { exportXlsxPdf }] = await onDemand(
		Promise.all([import('../xlsx/load/index'), import('../xlsx/pdf-export/index')]),
		'The Excel printer',
	);
	const workbook = await loadWorkbook(bytes, {
		fileName: name,
		limits: {
			maxTotalBytes: MAX_UNPACKED,
			maxParts: MAX_PARTS,
			maxXmlElements: MAX_ELEMENTS,
		},
	});
	return exportXlsxPdf(workbook, {
		...(options.fonts && { fonts: options.fonts }),
		...(options.pdfA && { pdfA: true }),
		fileName: name,
		maxPages: Math.max(pagesLeft, 1),
		maxCells: MAX_CELLS,
	});
};

const powerPoint: Export = async (bytes, context) => {
	const { options, pagesLeft } = context;
	await checkOfficeSize(bytes, POWERPOINT_SIZE);
	const { exportPptxFilePdf } = await onDemand(
		import('ooxml-core/pptx/pdf-export'),
		'The PowerPoint printer',
	);
	const checkTime = clock(context);
	const weight = new DeckWeight(MAX_DRAWN, MAX_SLIDE);
	return exportPptxFilePdf(bytes, {
		...(options.fonts && { fonts: options.fonts }),
		...(options.pdfA && { pdfA: true }),
		onSlide({ elements }) {
			checkTime();
			weight.drawn(elements);
		},
		load: {
			limits: {
				maxUncompressedBytes: MAX_UNPACKED,
				maxEntries: MAX_PARTS,
				maxSlides: Math.max(pagesLeft, 1),
			},
			onSlideLoaded({ slide }) {
				checkTime();
				weight.loaded(slide.elements);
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
