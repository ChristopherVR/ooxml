import { openPdf } from '../../../pdf/index';
import {
	distinctCMapRanges,
	distinctWidthRanges,
	paddedFormPdf,
	sharedContentPdf,
	sharedFontPagesPdf,
	sharedFontsPdf,
} from '../../../pdf/test-support/shared-load-pdf';
import type { SecurityCase } from '../case';

// Each per-page and per-font budget used to start again for every page and every font that
// pointed at the same data, so a few kilobytes naming one expensive stream many times cost
// minutes or gigabytes. The document now owns the budgets and parses shared data once.
export const cases: readonly SecurityCase[] = [
	{
		name: 'many fonts sharing one /W array and one ToUnicode stream parse them once',
		limits: { ms: 3_000, heapMb: 512 },
		async run() {
			const bytes = sharedFontsPdf(12, distinctWidthRanges(31), distinctCMapRanges(60));
			const page = await (await openPdf(bytes)).page(0);
			return { text: page.spans.length };
		},
		expected: { text: 12 },
	},
	{
		name: 'many pages sharing one font with a huge /W and ToUnicode pay for it once',
		limits: { ms: 4_000, heapMb: 512 },
		async run() {
			const pdf = await openPdf(
				sharedFontPagesPdf(20, distinctWidthRanges(31), distinctCMapRanges(60)),
			);
			let spans = 0;
			for (let page = 0; page < 20; page++) spans += (await pdf.page(page)).spans.length;
			return { spans };
		},
		expected: { spans: 20 },
	},
	{
		name: 'pages sharing one long content stream are read within a document-wide token budget',
		limits: { ms: 10_000, heapMb: 256 },
		async run() {
			const pdf = await openPdf(sharedContentPdf(40, 'q Q ', 500_000));
			let stopped = 0;
			for (let page = 0; page < 40; page++)
				if (
					(await pdf.page(page)).notes?.some((note) => note.startsWith('The document is too large'))
				)
					stopped++;
			return { stopped: stopped > 0 };
		},
		expected: { stopped: true },
	},
	{
		name: 'a form padded with whitespace is cut off by the page byte budget',
		// Lexes the whole 128 MiB page scan budget by design: about 2 s locally, 9 s on CI runners.
		limits: { ms: 16_000, heapMb: 512 },
		async run() {
			const page = await (await openPdf(paddedFormPdf(100, 20 * 1024 * 1024))).page(0);
			return {
				stopped: page.notes?.includes('The page content is too long; the rest was not read.'),
				read: page.rules.length > 0,
			};
		},
		expected: { stopped: true, read: true },
	},
];
