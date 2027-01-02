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
// counted; and every gradient within a masked group read the group again from its start. Whatever
// shapes inherit or refer to is read again for each of them, so none of it may be long, and what a
// marker holds is drawn again at each end of a line. A style rule that is skipped is looked at for what
// it could do to a mask, once for all of its selectors.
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
		name: 'a long transform of a pattern is read once for all shapes that it fills',
		limits: { ms: 2_000, heapMb: 384 },
		run: () =>
			print(
				`<svg width="9" height="9"><pattern id="p" width="9" height="9" patternTransform="${'scale(1)'.repeat(40_000)}"><path d="M0 0h1v1z"/></pattern>${'<path d="M0 0h1v1z" fill="url(#p)"/>'.repeat(300)}</svg>`,
			),
		expected: { omitted: [] },
	},
	{
		name: 'a long transform of a gradient is read once for all shapes that it fills',
		limits: { ms: 2_000, heapMb: 384 },
		run: () =>
			print(
				`<svg width="9" height="9"><linearGradient id="g" gradientTransform="${'scale(1)'.repeat(20_000)}"><stop/></linearGradient>${'<path d="M0 0h1v1z" fill="url(#g)"/>'.repeat(800)}</svg>`,
			),
		expected: { omitted: [] },
	},
	{
		name: 'a long list of dashes is not written for every line that inherits it',
		limits: { ms: 2_000, heapMb: 384 },
		run: () =>
			print(
				`<svg width="9" height="9"><g stroke="#000" stroke-dasharray="${'1 2 '.repeat(40_000)}">${'<path d="M0 0h9"/>'.repeat(1000)}</g></svg>`,
			),
		expected: { omitted: ['drawing'] },
	},
	{
		name: 'the repeating gradients of all drawings of a mail share a budget',
		limits: { ms: 1_400, heapMb: 384 },
		run: () =>
			print(
				`<svg width="9" height="9"><linearGradient id="g" spreadMethod="repeat" gradientUnits="userSpaceOnUse" x2=".03"><stop/><stop offset="1" stop-color="#fff"/></linearGradient>${'<path d="M0 0h100v1z" fill="url(#g)"/>'.repeat(26)}</svg>`.repeat(
					60,
				),
			),
		expected: { omitted: ['drawing'] },
	},
	{
		name: 'an element with a flood of attributes is not searched for every shape in it',
		limits: { ms: 2_000, heapMb: 256 },
		run: () =>
			print(
				`<svg width="9" height="9"><g ${Array.from({ length: 50_000 }, (_, index) => `a${index}=1`).join(' ')}>${'<path d="M0 0h1v1z"/>'.repeat(4500)}</g></svg>`,
			),
		expected: { omitted: ['drawing'] },
	},
	{
		name: 'markers of many lines are drawn within a budget, also in masks',
		limits: { ms: 3_000, heapMb: 384 },
		run() {
			const line = '<path d="M0 0h1" stroke="#fff" marker-start="url(#k)" marker-end="url(#k)"/>';
			return print(
				`<svg width="9" height="9"><marker id="k">${`<path d="M0 0${'h1'.repeat(2000)}"/>`.repeat(31)}</marker><mask id="m">${line.repeat(20)}</mask>${'<path d="M0 0h1v1z" mask="url(#m)"/>'.repeat(20)}${line.repeat(50)}</svg>`,
			);
		},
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
		name: 'the selectors of a skipped style rule are not each held against its properties',
		limits: { ms: 2_000, heapMb: 256 },
		run() {
			const properties = Array.from({ length: 50_000 }, (_, index) => `x${index}:y;`).join('');
			const rule = `${'a,'.repeat(50_000)}b{${properties}}`;
			const mask = '<mask id="m"><rect width="9" height="9" fill="#fff"/></mask>';
			return print(
				`<style>@media print{${rule}}</style><svg width="9" height="9">${mask}<rect width="9" height="9" mask="url(#m)"/></svg>`,
			);
		},
		expected: { omitted: [] },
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
