import { exportEmailPdf } from '../../../email/index';
import { drawSvgSubtree, parseSvgMarkup, PdfVectorPage } from '../../../pdf/write/index';
import { bidiLevels } from '../../../text/bidi-levels';
import { tokenizeHtml } from '../../../text/html-tokens';
import type { SecurityCase } from '../case';

const drawing = async (body: string) =>
	(await parseSvgMarkup(`<svg xmlns="http://www.w3.org/2000/svg">${body}</svg>`))!;

const print = async (html: string) => {
	const { report } = await exportEmailPdf({
		format: 'eml',
		subject: '',
		to: [],
		cc: [],
		bcc: [],
		headers: [],
		body: { html },
		attachments: [],
		warnings: [],
	});
	return { omitted: report.omitted.map(({ kind }) => kind) };
};

/** `shapes` shapes cut by `levels` clip paths, each cut by the next, all or the last one long. */
const clipChain = (levels: number, shapes: number, both: boolean) => {
	const long = `M0 0${'L1 1'.repeat(1000)}Z`;
	const clips = Array.from({ length: levels }, (_, index) => {
		const last = index === levels - 1;
		const next = last ? '' : ` clip-path="url(#c${index + 1})"`;
		const d = both && !last ? 'M0 0L1 0L1 1Z' : long;
		return `<clipPath id="c${index}"${next}><path${both ? next : ''} d="${d}"/></clipPath>`;
	});
	return `<svg width="9" height="9"><defs>${clips.join('')}</defs>${'<path clip-path="url(#c0)" d="M0 0L1 0L1 1Z"/>'.repeat(shapes)}</svg>`;
};

// A drawing is attacker markup that refers to itself. The PDF writer once followed a marker drawn
// on its own shape until the stack ran out, and searched a drawing without ids again for every
// reference. A mail body's drawings and direction controls nest and repeat the same way, so what
// is drawn, referred to and nested there is bounded. The tiles and masks made for a drawing once had
// ids a message could name itself, past the limits on them; what a copy has to be read from was not
// counted; and every gradient within a masked group read the group again from its start.
export const cases: readonly SecurityCase[] = [
	{
		name: 'an svg marker drawn on its own shape ends',
		limits: { ms: 2_000, heapMb: 128 },
		async run() {
			const path = '<path d="M0 0L1 1" stroke="#000" marker-end="url(#m)"/>';
			const root = await drawing(`<defs><marker id="m">${path}</marker></defs>${path}`);
			return { notes: drawSvgSubtree(new PdfVectorPage(10, 10), root, new Map()).length };
		},
		expected: { notes: 0 },
	},
	{
		name: 'references in an svg without ids are resolved in linear time',
		limits: { ms: 4_000, heapMb: 512 },
		async run() {
			const root = await drawing('<path d="M0 0L1 1" fill="url(#a)"/>'.repeat(20_000));
			return { notes: drawSvgSubtree(new PdfVectorPage(10, 10), root, new Map()).length };
		},
		expected: { notes: 0 },
	},
	{
		name: 'a mail drawing of many shapes on one long gradient is cut at its limits',
		limits: { ms: 6_000, heapMb: 512 },
		run: () =>
			print(
				`<svg width="9" height="9"><linearGradient id="g">${'<stop offset="0"/>'.repeat(2000)}</linearGradient>${'<rect width="1" height="1" fill="url(#g)"/>'.repeat(2000)}</svg>`,
			),
		expected: { omitted: ['drawing'] },
	},
	{
		name: 'clip paths cut by one another twice over are written within a budget',
		limits: { ms: 3_000, heapMb: 384 },
		run: () => print(clipChain(17, 1, true)),
		expected: { omitted: ['drawing'] },
	},
	{
		name: 'a long chain of clip paths that many shapes share is written within a budget',
		limits: { ms: 3_000, heapMb: 384 },
		run: () => print(clipChain(30, 1000, false)),
		expected: { omitted: ['drawing'] },
	},
	{
		name: 'the drawings of a mail share the budget of their clip paths',
		limits: { ms: 6_000, heapMb: 512 },
		run: () => print(`<div>${clipChain(8, 40, false)}</div>`.repeat(40)),
		expected: { omitted: ['drawing'] },
	},
	{
		name: 'a mail cannot name the tiles that are made for its patterns',
		limits: { ms: 3_000, heapMb: 384 },
		run: () =>
			print(
				`<svg width="9" height="9"><pattern id="p" width="9" height="9">${'<path d="M0 0h1v1z"/>'.repeat(400)}</pattern><rect width="9" height="9" fill="url(#p)"/>${'<path d="M0 0h1v1z" fill="url(#data-server-0)"/>'.repeat(4500)}</svg>`,
			),
		expected: { omitted: [] },
	},
	{
		name: 'the copies of a tile with a long transform are made within a budget',
		limits: { ms: 4_000, heapMb: 384 },
		run: () =>
			print(
				`<svg width="9" height="9"><pattern id="p" width="9" height="9"><path d="M0 0h1v1z" transform="${'scale(1)'.repeat(20_000)}"/></pattern>${'<path d="M0 0h1v1z" fill="url(#p)"/>'.repeat(2000)}</svg>`,
			),
		expected: { omitted: ['drawing'] },
	},
	{
		name: 'gradients within a masked group are placed in linear time',
		limits: { ms: 3_000, heapMb: 384 },
		run() {
			const page = new PdfVectorPage(9, 9);
			const tile = new PdfVectorPage(9, 9);
			const mask = page.drawnMask(true, () => undefined);
			page.maskedGroup([0, 0, 9, 9], mask, () => {
				for (let index = 0; index < 400_000; index++) page.op('0 0 m');
				for (let index = 0; index < 8000; index++) page.fillPattern(tile);
			});
			return { patterns: page.patterns.size };
		},
		expected: { patterns: 8000 },
	},
	{
		name: 'a flood of unclosed svg elements is read in one scan',
		limits: { ms: 2_000, heapMb: 256 },
		run: () => ({
			tokens: tokenizeHtml('<svg><svg></svg>'.repeat(50_000), 200_000, { svg: true }).length,
		}),
		expected: { tokens: 50_000 },
	},
	{
		name: 'direction controls that never match are ordered in linear time',
		limits: { ms: 2_000, heapMb: 256 },
		run: () => ({
			levels: bidiLevels('\u202b'.repeat(100_000) + '\u2069'.repeat(100_000), 'ltr').length,
		}),
		expected: { levels: 200_000 },
	},
];
