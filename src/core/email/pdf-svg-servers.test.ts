import { describe, expect, it } from 'vitest';
import * as writer from '../pdf/write/index';
import { emailHtmlBlocks } from './html-flow';
import { readEmailStyleSheet } from './html-style';
import { readEmailDrawings } from './svg-drawing';
import { fills, printHtml, span } from './test-support/pdf-print';

/** The drawing of a body as the PDF writer gets it. */
async function prepare(content: string) {
	const html = `<svg width="200" height="100">${content}</svg>`;
	const { blocks } = emailHtmlBlocks(html);
	const { found, simplified } = await readEmailDrawings(blocks, {
		writer,
		sheet: readEmailStyleSheet(html),
		pictures: { resolve: () => undefined },
	});
	const all = [...writer.descendantElements([...found.values()][0]!.root)];
	const named = (name: string) => all.filter((element) => element.localName === name);
	const area = (element: Element) =>
		['x', 'y', 'width', 'height'].map((side) => Number(element.getAttribute(side)));
	const server = (element: Element, attribute: string) => {
		const id = /^url\(#(.+)\)$/.exec(element.getAttribute(attribute) ?? '')?.[1];
		return all.find((candidate) => id && candidate.getAttribute('id') === id);
	};
	return { simplified, named, area, server };
}

const print = async (content: string) => {
	const { page, result } = await printHtml(`<svg width="200" height="100">${content}</svg>`, {
		header: false,
	});
	const source = new TextDecoder('latin1').decode(result.bytes);
	return { page, source, omitted: result.report.omitted.map(({ kind }) => kind) };
};

const DOTS = '<rect width="5" height="5" fill="#aa0000"/>';
const USER = 'patternUnits="userSpaceOnUse"';

describe('patterns of svg drawings in mail bodies', () => {
	it('prints a pattern as a tile that repeats', async () => {
		const { source, omitted } = await print(
			`<pattern id="p" width="20" height="10" ${USER}>${DOTS}</pattern>
<rect width="200" height="100" fill="url(#p)"/><circle cx="50" cy="50" r="20" fill="none" stroke="url(#p)" stroke-width="9"/>`,
		);
		expect(source.match(/\/PatternType 1 /g)).toHaveLength(2);
		expect(source).toContain('/BBox [0 0 20 10] /XStep 20 /YStep 10');
		expect(omitted).toEqual([]);
	});

	it('reads the units of the tile and of what it holds', async () => {
		const { named, area, server, simplified } = await prepare(
			`<pattern id="a" x=".25" width="50%" height=".5">${DOTS}</pattern>
<pattern id="b" width="10%" height="10" ${USER} patternContentUnits="objectBoundingBox">${DOTS}</pattern>
<rect x="20" y="10" width="100" height="40" fill="url(#a)"/>
<g><rect x="20" y="10" width="100" height="40" fill="url(#b)"/></g>`,
		);
		const shapes = named('rect').filter((rect) => rect.getAttribute('width') === '100');
		const [first, second] = shapes.map((shape) => server(shape, 'fill')!);
		expect(area(first!)).toEqual([45, 10, 50, 20]);
		expect(area(second!)).toEqual([0, 0, 20, 10]);
		const content = second!.firstChild!.firstChild as Element;
		expect(content.getAttribute('transform')).toBe('matrix(100 0 0 40 0 0)');
		expect(simplified).toBe(false);
	});

	it('takes what a pattern does not say from the one it refers to', async () => {
		const { named, area, server, simplified } = await prepare(
			`<pattern id="a" width="10" height="10" viewBox="0 0 5 5" ${USER}>${DOTS}</pattern>
<pattern id="b" xlink:href="#a" width="20" patternTransform="rotate(45)"/>
<rect width="100" height="40" fill="url(#b)"/>`,
		);
		const shape = named('rect').find((rect) => rect.getAttribute('width') === '100')!;
		const tile = server(shape, 'fill')!;
		expect(area(tile)).toEqual([0, 0, 20, 10]);
		expect(tile.getAttribute('patternTransform')).toBe('rotate(45)');
		// Five units across fit the height of ten, in the middle of the twenty.
		const content = tile.firstChild!.firstChild as Element;
		expect(content.getAttribute('transform')).toBe('matrix(2 0 0 2 5 0)');
		expect(simplified).toBe(false);
	});

	it('paints nothing with patterns that refer to each other or are empty', async () => {
		const { named } = await prepare(
			`<pattern id="a" href="#b" width="9" height="9"/><pattern id="b" href="#a"/>
<rect width="100" height="40" fill="url(#a)"/>`,
		);
		expect(named('rect')[0]!.getAttribute('fill')).toBe('none');
	});

	it('does not draw a pattern or mask that nothing refers to', async () => {
		const { page, omitted } = await print(
			`<pattern width="9" height="9">${DOTS}</pattern><mask>${DOTS}</mask><text y="20">Alone</text>`,
		);
		expect(fills(page, '#aa0000')).toEqual([]);
		expect(span(page, 'Alone')).toBeDefined();
		expect(omitted).toEqual([]);
	});

	it('uses one colour where a tile cannot be drawn, so that text stays', async () => {
		const tiny = '<pattern id="t" width=".001" height=".001" ';
		const { page, omitted } = await print(
			`<pattern id="p" width="9" height="9" ${USER}>${DOTS}</pattern><pattern id="e"/>
${tiny}${USER}><rect width="1" height="1" fill="#2b6cb0"/></pattern>
<rect y="50" width="100" height="40" fill="url(#t)"/>
<text y="20" fill="url(#p)">Patterned</text><text y="40" fill="url(#e)">Empty</text>`,
		);
		expect(fills(page, '#2b6cb0')).toHaveLength(1);
		expect(span(page, 'Patterned')).toBeDefined();
		expect(span(page, 'Empty')).toBeDefined();
		expect(omitted).toEqual(['drawing']);
	});
});

describe('masks of svg drawings in mail bodies', () => {
	it('prints a mask by its brightness or its opacity', async () => {
		const mask = (type: string) =>
			`<mask id="m"${type}><rect width="99" height="99" fill="#fff"/></mask><rect width="99" height="99" mask="url(#m)"/>`;
		const light = await print(mask(''));
		expect(light.source).toContain('/SMask << /S /Luminosity /G ');
		expect(light.omitted).toEqual([]);
		for (const type of [' mask-type="alpha"', ' style="mask-type:alpha"']) {
			const alpha = await print(mask(type));
			expect(alpha.source).toContain('/SMask << /S /Alpha /G ');
			expect(alpha.omitted).toEqual([]);
		}
	});

	it('reads the area of a mask and the units of what it holds', async () => {
		const { named, area, server } = await prepare(
			`<mask id="a" maskContentUnits="objectBoundingBox">${DOTS}</mask>
<mask id="b" maskUnits="userSpaceOnUse" x="25%" y="5" width="50%" height="20">${DOTS}</mask>
<circle cx="50" cy="50" r="20" mask="url(#a)"/><g mask="url(#b)"><ellipse rx="9" ry="9"/></g>`,
		);
		const first = server(named('circle')[0]!, 'mask')!;
		expect(area(first).map(Math.round)).toEqual([26, 26, 48, 48]);
		const content = first.firstChild as Element;
		expect(content.getAttribute('transform')).toBe('matrix(40 0 0 40 30 30)');
		const group = named('ellipse')[0]!.parentNode as Element;
		expect(area(server(group, 'mask')!)).toEqual([50, 5, 100, 20]);
	});

	it('draws what a mask cannot be drawn for without it', async () => {
		for (const mask of [
			'<mask id="m"><image href="https://example.test/a.png" width="9" height="9"/></mask>',
			'<mask id="m" maskContentUnits="objectBoundingBox"><rect width="1" height="1"/></mask>',
			'<filter id="m"/>',
			'',
		]) {
			const { page, omitted } = await print(`${mask}<text y="20" mask="url(#m)">Shown</text>`);
			expect(span(page, 'Shown')).toBeDefined();
			expect(omitted).toContain('drawing');
		}
	});

	it('stops masks that nest in themselves or fan out', async () => {
		const own = await prepare(
			`<mask id="m"><rect width="9" height="9" mask="url(#m)"/></mask><circle r="9" mask="url(#m)"/>`,
		);
		expect(own.named('mask')).toHaveLength(1);
		expect(own.simplified).toBe(true);
		let masks = '';
		for (let level = 0; level < 8; level++)
			masks += `<mask id="m${level}">${`<rect width="9" height="9" mask="url(#m${level + 1})"/>`.repeat(30)}</mask>`;
		const fan = await prepare(`${masks}${'<circle r="9" mask="url(#m0)"/>'.repeat(100)}`);
		expect(fan.named('rect').length).toBeLessThanOrEqual(2000);
		expect(fan.named('circle')).toHaveLength(100);
		expect(fan.simplified).toBe(true);
	});
});
