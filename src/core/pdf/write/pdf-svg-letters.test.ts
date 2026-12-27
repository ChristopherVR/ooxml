import { describe, expect, it } from 'vitest';
import { drawSvgLayers } from './pdf-svg';
import { parseSvgMarkup } from './pdf-svg-dom';
import { loadSvgLetters } from './pdf-svg-on-demand';
import { PdfVectorPage } from './pdf-vector';

const DEFS =
	'<defs><linearGradient id="g" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#ff0000"/><stop offset="1" stop-color="#0000ff"/></linearGradient>' +
	'<path id="arc" d="M 10 100 A 90 90 0 0 1 190 100"/></defs>';

async function draw(text: string) {
	const page = new PdfVectorPage(400, 400);
	const markup = `<svg xmlns="http://www.w3.org/2000/svg">${DEFS}${text}</svg>`;
	const svg = (await parseSvgMarkup(markup))!;
	const letters = await loadSvgLetters(svg);
	const { notes } = drawSvgLayers(
		page,
		svg,
		new Map(),
		undefined,
		1,
		undefined,
		undefined,
		letters,
	);
	return { notes, content: page.content };
}

describe('the letters of WordArt in a PDF', () => {
	it('fills them with a gradient through their own clip', async () => {
		const { content } = await draw(
			'<text x="10" y="50" font-size="30" data-letters="" fill="url(#g)">Sales</text>',
		);
		expect(content).toMatch(/ 7 Tr \(Sales\) Tj ET[^\n]*\n(?:[^\n]+\n)*?\/Sh\d+ sh/u);
		expect(content).not.toContain(' 1 Tr');
	});

	it('draws the outline over them, and lets it be read once', async () => {
		const { content } = await draw(
			'<text x="10" y="50" font-size="30" data-letters="" fill="#00ff00" stroke="#ff0000" stroke-width="2">Sales</text>',
		);
		const outline = content.indexOf(' 1 Tr');
		expect(content.indexOf('(Sales)')).toBeLessThan(outline);
		expect(content).toContain('1 0 0 RG');
		expect(content.lastIndexOf('/ActualText')).toBeLessThan(outline);
		expect(content.match(/\/ActualText/gu)).toHaveLength(1);
	});

	it('leaves hollow letters hollow', async () => {
		const { content } = await draw(
			'<text x="10" y="50" font-size="30" data-letters="" fill="#ffffff" fill-opacity="0" stroke="#ff0000">Sales</text>',
		);
		expect(content.match(/\(Sales\)/gu)).toHaveLength(1);
		expect(content).toContain(' 1 Tr');
	});

	it('paints other text as before, without its outline', async () => {
		const { content } = await draw(
			'<text x="10" y="50" font-size="30" fill="#00ff00" stroke="#ff0000">Sales</text>',
		);
		expect(content).not.toContain(' Tr');
	});

	it('sets text along a path letter by letter', async () => {
		const { content } = await draw(
			'<text font-size="30" fill="#00ff00" text-anchor="middle"><textPath href="#arc" startOffset="50%">Hat</textPath></text>',
		);
		expect(content.match(/ Tj/gu)).toHaveLength(3);
		const turns = [...content.matchAll(/^(\S+) (\S+) (\S+) (\S+) (\S+) (\S+) cm$/gmu)].map((m) =>
			m.slice(1).map(Number),
		);
		// Up on the left, level at the top, down on the right.
		expect(turns).toHaveLength(3);
		expect(turns[0]![1]).toBeLessThan(0);
		expect(turns[2]![1]).toBeGreaterThan(0);
	});

	it('casts the shadow of text on a path from where its letters are', async () => {
		const { content } = await draw(
			'<filter id="s"><feDropShadow dx="2" dy="2" stdDeviation="1" flood-color="#000000" flood-opacity="0.5"/></filter>' +
				'<g filter="url(#s)"><text font-size="30" fill="#00ff00"><textPath href="#arc" startOffset="50%">Hat</textPath></text></g>',
		);
		// The path starts at y 100; without it the text would lie at the origin.
		expect(content.match(/ Tj/gu)!.length).toBeGreaterThan(3);
		const heights = [...content.matchAll(/^\S+ \S+ \S+ \S+ \S+ (\S+) cm$/gmu)].map((m) =>
			Number(m[1]),
		);
		expect(Math.min(...heights)).toBeGreaterThan(5);
	});
});
