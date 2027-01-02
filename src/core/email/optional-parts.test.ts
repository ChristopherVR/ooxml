import { afterEach, describe, expect, it, vi } from 'vitest';
import { emailHtmlBlocks } from './html-flow';

const PARTS = ['./grid-layout', './svg-exact', './svg-servers', './svg-markers'];
const failing = () => {
	throw new Error('network');
};

/** Prints `html` with the parts that only some bodies need out of reach. */
async function printWithout(html: string, parts = PARTS) {
	vi.resetModules();
	for (const part of parts) vi.doMock(part, failing);
	const { printHtml } = await import('./test-support/pdf-print');
	const { page, result } = await printHtml(html, { header: false });
	return {
		page,
		text: page.spans.map((span) => span.text).join(' '),
		omitted: result.report.omitted.map(({ kind }) => kind),
		notes: result.report.notes.join(' '),
	};
}

afterEach(() => {
	for (const part of PARTS) vi.doUnmock(part);
	vi.resetModules();
});

const GRID = '<div style="display:grid;grid-template-columns:1fr 1fr"><p>One</p><p>Two</p></div>';
const svg = (content: string) => `<svg width="200" height="100">${content}</svg>`;

describe('parts of the e-mail printer that only some bodies need', () => {
	it('are not loaded for a body without grids, patterns, masks and markers', async () => {
		const printed = await printWithout(
			`<style>@media print{p{color:red}}</style><div style="display:flex"><p>One</p><p>Two</p></div>${svg('<rect width="9" height="9" fill="#123456"/><text y="20">Three</text>')}`,
		);
		expect(printed).toMatchObject({ omitted: [], notes: '' });
		expect(printed.text).toContain('Three');
	});

	it('leave a grid as one block under another, and say so, when they cannot be loaded', async () => {
		const { page, omitted, notes } = await printWithout(GRID);
		const [one, two] = ['One', 'Two'].map((word) =>
			page.spans.find((span) => span.text.includes(word)),
		);
		expect(two!.x).toBeCloseTo(one!.x);
		expect(two!.y).not.toBeCloseTo(one!.y);
		expect(omitted).toEqual(['layout']);
		expect(notes).toContain('The layout of grids could not be loaded');
	});

	it('leave patterns as one colour and masked text whole', async () => {
		const drawing = svg(
			'<pattern id="p" width=".1" height=".1"><rect width="5" height="5" fill="#aa0000"/></pattern>' +
				'<mask id="m"><rect width="200" height="100" fill="#000"/></mask>' +
				'<rect width="50" height="50" fill="url(#p)"/>' +
				'<text y="60" mask="url(#m)">Shown</text><text y="80" fill="url(#p)">Painted</text>',
		);
		for (const parts of [PARTS, ['./svg-servers']]) {
			const { page, text, omitted, notes } = await printWithout(drawing, parts);
			expect(text).toMatch(/Shown.*Painted/);
			expect(page.rules.some((rule) => rule.filled && rule.color === '#aa0000')).toBe(true);
			expect(omitted).toEqual(['drawing']);
			expect(notes).toContain('The painter of patterns and masks could not be loaded');
		}
	});

	it('leave out every mask when what a mask may hold cannot be looked up', async () => {
		const { text, omitted, notes } = await printWithout(
			svg(
				'<mask id="m"><rect width="200" height="100" fill="#000"/></mask><text y="60" mask="url(#m)">Shown</text>',
			),
			['./svg-exact'],
		);
		expect(text).toContain('Shown');
		expect(omitted).toEqual(['drawing']);
		expect(notes).toContain('The reader of masks could not be loaded');
	});

	it('leave the markers off the lines', async () => {
		const { text, omitted } = await printWithout(
			svg(
				'<marker id="k"><path d="M0 0h9v9z" fill="#00aa00"/></marker><path d="M0 0h50" stroke="#000" marker-end="url(#k)"/><text y="60">Kept</text>',
			),
		);
		expect(text).toContain('Kept');
		expect(omitted).toEqual(['drawing']);
	});
});

describe('emailHtmlBlocks', () => {
	it('gives the items of a grid as one block under another, and says so', () => {
		const { blocks, simplified } = emailHtmlBlocks(GRID);
		expect(blocks.map((block) => block.kind)).toEqual(['paragraph', 'paragraph']);
		expect(simplified).toEqual(['Grid layouts are printed as one block under another.']);
	});
});
