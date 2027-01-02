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
		expect(tile.getAttribute('patternTransform')).toMatch(
			/^matrix\(0\.7071\d+ 0\.7071\d+ -0\.7071\d+ 0\.7071\d+ 0 0\)$/,
		);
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
		// Not in a colour of the pattern, which may be that of the paper.
		expect(span(page, 'Patterned').color).toBe('#000000');
		expect(span(page, 'Empty')).toBeDefined();
		expect(omitted).toEqual(['drawing']);
	});

	it('gives its tiles ids that the message does not name', async () => {
		const { named, server } = await prepare(
			`<pattern id="p" width="20" height="10" ${USER}>${DOTS}</pattern>
<rect width="100" height="40" fill="url(#p)"/><circle r="9" fill="url(#data-server-0)"/>
<ellipse rx="9" ry="9" fill="url( '#data-server-1' )"/><path id="data-server-2" d="M0 0h9v9z"/>`,
		);
		const shape = named('rect').find((rect) => rect.getAttribute('width') === '100')!;
		expect(shape.getAttribute('fill')).toBe('url(#data-server-3)');
		expect(server(shape, 'fill')!.localName).toBe('pattern');
		expect(server(named('circle')[0]!, 'fill')).toBeUndefined();
	});

	it('counts the tiles a skew or a wide outline makes', async () => {
		const pattern = (size: number, transform = '') =>
			`<pattern id="p" width="${size}" height="${size}" ${USER}${transform}>${DOTS}</pattern>`;
		const tiled = async (content: string) => (await prepare(content)).named('pattern').length === 1;
		const fill = '<path d="M0 0H100V100H0z" fill="url(#p)"/>';
		const line = (width: number) =>
			`<path d="M50 50h1v1" fill="none" stroke="url(#p)" stroke-width="${width}"/>`;
		expect(await tiled(pattern(2) + fill)).toBe(true);
		expect(await tiled(pattern(2, ' patternTransform="rotate(45)"') + fill)).toBe(true);
		expect(await tiled(pattern(2, ' patternTransform="skewX(89)"') + fill)).toBe(false);
		expect(await tiled(pattern(0.1) + line(1))).toBe(true);
		expect(await tiled(pattern(0.1) + line(40))).toBe(false);
	});

	it('counts all that a copy has to be read from, not only its path', async () => {
		const path = `M0 0${'h1v1'.repeat(40_000)}`;
		const shapes = '<path d="M0 0h1v1z" fill="url(#p)"/><path d="M0 0h1v1z" mask="url(#m)"/>';
		const { named, simplified } = await prepare(
			`<pattern id="p" width="9" height="9" ${USER}><path fill="#a00" d="${path}"/></pattern>
<mask id="m"><text y="9" fill="#fff">${'word '.repeat(30_000)}</text></mask>${shapes.repeat(50)}`,
		);
		// 160,000 and 150,000 characters each, of the 2,000,000 that are copied in a message.
		expect(named('pattern').length + named('mask').length).toBeLessThanOrEqual(13);
		expect(named('path').filter((shape) => shape.getAttribute('d') !== path)).toHaveLength(100);
		expect(simplified).toBe(true);
		const used = await prepare(
			`<defs><path id="r" d="${path}"/></defs>${'<use href="#r"/>'.repeat(100)}`,
		);
		expect(used.named('path').length).toBeLessThanOrEqual(13);
	});

	it('reads what is long once, however many shapes refer to it or inherit it', async () => {
		const long = 'scale(1)'.repeat(20_000);
		const shapes = '<path d="M0 0h1v1z" fill="url(#p)"/>'.repeat(50);
		const pattern = (attributes: string) =>
			prepare(
				`<pattern id="p" width="9" height="9" ${USER} ${attributes}>${DOTS}</pattern>${shapes}`,
			);
		const moved = await pattern(`patternTransform="translate(3)${long}"`);
		expect(moved.named('pattern')).toHaveLength(50);
		for (const tile of moved.named('pattern'))
			expect(tile.getAttribute('patternTransform')).toBe('matrix(1 0 0 1 3 0)');
		expect(moved.simplified).toBe(false);
		// Spaces do not make a view box, or a list of dashes, any different, but each is read again.
		const viewed = await pattern(`viewBox="0 0 9 9${' '.repeat(5000)}"`);
		expect(viewed.simplified).toBe(true);
		const inherited = await prepare(
			`<g stroke="#000" stroke-dasharray="${'1 2 '.repeat(5000)}" transform="${long}"><path d="M0 0h9"/></g>
<linearGradient id="g" gradientTransform="${long}"><stop/></linearGradient>`,
		);
		expect(inherited.named('path')[0]!.hasAttribute('stroke-dasharray')).toBe(false);
		expect(inherited.named('g')[0]!.getAttribute('transform')).toBe('matrix(1 0 0 1 0 0)');
		expect(inherited.named('linearGradient')[0]!.getAttribute('gradientTransform')).toBe(
			'matrix(1 0 0 1 0 0)',
		);
		expect(inherited.simplified).toBe(true);
	});

	it('draws markers within the budget of the copies', async () => {
		const marker = `<marker id="k">${`<path d="M0 0${'h1'.repeat(2000)}"/>`.repeat(31)}</marker>`;
		const line = '<line x2="9" stroke="#000" marker-start="url(#k)" marker-end="url(#k)"/>';
		const { named, simplified } = await prepare(marker + line.repeat(300));
		const marked = named('line').filter((shape) => shape.hasAttribute('marker-start'));
		// 126,000 characters each time, of the 2,000,000 that are copied in a message.
		expect(marked.length).toBeGreaterThan(5);
		expect(marked.length).toBeLessThan(9);
		expect(simplified).toBe(true);
		const few = await prepare(`<marker id="k"><path d="M0 0h1"/></marker>${line.repeat(300)}`);
		expect(few.named('line').every((shape) => shape.hasAttribute('marker-end'))).toBe(true);
		expect(few.simplified).toBe(false);
	});

	it('does not draw what a picture holds', async () => {
		const { named } = await prepare(
			`<image width="9" height="9" href="https://example.test/a.png"><marker id="k"/></image>
<line x2="9" stroke="#000" marker-start="url(#k)"/>`,
		);
		expect(named('marker')).toEqual([]);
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

	it('leaves a mask out whose colours or parts cannot be read', async () => {
		const white = '<rect width="200" height="100" fill="#fff"/>';
		for (const mask of [
			'<mask id="m"><rect width="200" height="100" fill="hsl(0 0% 100%)"/></mask>',
			'<mask id="m" style="fill:var(--c, white)"><rect width="200" height="100"/></mask>',
			'<g fill="rgb(var(--c))"><mask id="m"><rect width="200" height="100"/></mask></g>',
			'<mask id="m" color="color(srgb 1 1 1)"><rect width="200" height="100" fill="currentColor"/></mask>',
			// A gradient, and a clip path, that lie outside the mask.
			`<linearGradient id="g"><stop stop-color="color(display-p3 1 1 1)"/></linearGradient>
<linearGradient id="h" href="#g"/><mask id="m"><rect width="200" height="100" fill="url(#h)"/></mask>`,
			`<clipPath id="c"><image href="#x"/></clipPath><mask id="m"><g clip-path="url(#c)">${white}</g></mask>`,
			// Black that an inner mask no longer holds back, and a pattern that is no longer one.
			`<mask id="i"><image href="#x"/></mask><mask id="m">${white}<rect width="200" height="100" mask="url(#i)"/></mask>`,
			`<pattern id="p" width=".01" height=".01" ${USER}>${DOTS}</pattern><mask id="m"><rect width="200" height="100" fill="url(#p)"/></mask>`,
		]) {
			const { named, simplified } = await prepare(
				`${mask}<text y="20" mask="url(#m)">Shown</text>`,
			);
			expect(named('text')[0]!.hasAttribute('mask'), mask).toBe(false);
			expect(simplified, mask).toBe(true);
		}
	});

	it('keeps a mask with any colour name of CSS, beside a colour that it does not use', async () => {
		const { named, simplified } = await prepare(
			'<mask id="m"><rect width="200" height="100" fill="WhiteSmoke"/></mask><text y="20" mask="url(#m)">Shown</text>',
		);
		expect(simplified).toBe(false);
		expect(named('rect')[0]!.getAttribute('fill')).toBe('#F5F5F5');
		const beside = await prepare(
			`<mask id="m" color="hsl(1 1% 1%)">${DOTS}</mask><text y="20" mask="url(#m)">Shown</text>`,
		);
		expect(beside.named('text')[0]!.hasAttribute('mask')).toBe(true);
	});

	it('hides what a mask of no size covers, and ignores one of a size below zero', async () => {
		const drawn = (width: string) =>
			prepare(
				`<mask id="m" maskUnits="userSpaceOnUse" width="${width}" height="9">${DOTS}</mask><circle r="9" mask="url(#m)"/>`,
			);
		expect((await drawn('0')).named('circle')).toHaveLength(0);
		const below = await drawn('-1');
		expect(below.named('circle')[0]!.hasAttribute('mask')).toBe(false);
		expect(below.simplified).toBe(true);
	});

	it('measures a mask where it is used: in a drawing within a drawing too', async () => {
		const white = '<mask id="m"><rect width="2000" height="1000" fill="#fff"/></mask>';
		const text = '<text x="600" y="500" font-size="200">Within</text>';
		const { named, area, server, simplified } = await prepare(
			`${white}<mask id="n" maskUnits="userSpaceOnUse" x="25%" y="0" width="50%" height="1000"><circle r="9"/></mask>
<svg viewBox="0 0 2000 1000"><g mask="url(#m)">${text}</g><path d="M0 0h9v9z" mask="url(#n)"/></svg>
<svg x="50%" width="1in" height="50%" mask="url(#m)">${text}</svg>`,
		);
		const [inner, outer] = named('svg');
		expect(['width', 'height'].map((side) => inner!.getAttribute(side))).toEqual(['200', '100']);
		expect(area(outer!)).toEqual([100, 0, 96, 50]);
		const reaches = (element: Element) => {
			const [x, y, width, height] = area(server(element, 'mask')!) as [
				number,
				number,
				number,
				number,
			];
			return x <= 0 && y <= 0 && x + width >= 2000 && y + height >= 1000;
		};
		expect(reaches(named('text')[0]!.parentNode as Element)).toBe(true);
		expect(area(server(outer!, 'mask')!)[0]).toBeLessThan(0);
		const path = named('path').find((shape) => shape.hasAttribute('mask'))!;
		expect(area(server(path, 'mask')!)).toEqual([500, 0, 1000, 1000]);
		expect(simplified).toBe(false);
	});

	it('uses a mask only when all of it is drawn as written', async () => {
		const white = '<rect width="200" height="100" fill="#fff"/>';
		const gradient = (attributes: string) =>
			`<linearGradient id="g" ${attributes}><stop stop-color="#fff"/></linearGradient><mask id="m"><rect width="200" height="100" fill="url(#g)"/></mask>`;
		for (const mask of [
			// Areas that a PDF does not hold, and shares of another view than that of the text.
			`<mask id="m" maskUnits="userSpaceOnUse" x="-1e40" y="-1e40" width="2e40" height="2e40">${white}</mask>`,
			`<mask id="m" maskUnits="userSpaceOnUse" x="0" y="0" width="200" height=".001">${white}</mask>`,
			`<svg viewBox="0 0 9 9"><mask id="m"><rect width="100%" height="100%" fill="#fff"/></mask></svg>`,
			// Sides, styles, types and references that are not read.
			'<mask id="m"><rect width="calc(100%)" height="100" fill="#fff"/></mask>',
			'<mask id="m"><rect style="width:200px;height:100px" fill="#fff"/></mask>',
			`<mask id="m"><g style="transform-origin:center" transform="rotate(180)">${white}</g></mask>`,
			`<mask id="m" mask-type="other">${white}</mask>`,
			'<mask id="m"><rect width="200" height="100" fill="url(#none) #fff"/></mask>',
			'<mask id="m"><polygon points="0 0 200 0 200 100px" fill="#fff"/></mask>',
			`<marker id="k">${white}</marker><mask id="m"><path d="M0 0h1" stroke="#fff" marker-end="url(#k)"/></mask>`,
			`<style>mask > rect { fill: #fff }</style><mask id="m"><rect width="200" height="100"/></mask>`,
			`<style>svg .w { display: none }</style><mask id="m">${white}<rect class="w" width="200" height="100"/></mask>`,
			`<style>svg .w { color: #fff }</style><mask id="m"><rect class="w" width="200" height="100" fill="currentColor"/></mask>`,
			// Rules in blocks that are not applied, though paper may be what they are for.
			`<style>@media print { .w { fill: #000 } }</style><mask id="m">${white}<rect class="w" width="200" height="100"/></mask>`,
			`<style>@media (min-width: 9px) { @supports (fill: red) { rect { display: none } } }</style><mask id="m">${white}<rect class="w" width="200" height="100"/></mask>`,
			`<style>@media screen, print { rect.w { opacity: 0 } }</style><mask id="m">${white}<rect class="w" width="200" height="100"/></mask>`,
			`<style>mask { x: 0; .w { fill: #000 } }</style><mask id="m">${white}<rect class="w" width="200" height="100"/></mask>`,
			`<mask id="m"><a>${white}</a></mask>`,
			gradient('gradientUnits="userSpaceOnUse" x1="0%" x2="100%"'),
			`<linearGradient id="g"/>${gradient('')}`,
			// More attributes than are read: the colour may be among the others.
			`<mask id="m"><rect ${Array.from({ length: 101 }, (_, index) => `aria-a${index}="1"`).join(' ')} width="200" height="100" fill="#fff"/></mask>`,
		]) {
			const { named, simplified } = await prepare(
				`${mask}<text y="20" mask="url(#m)">Shown</text>`,
			);
			expect(named('text')[0]!.hasAttribute('mask'), mask).toBe(false);
			expect(simplified, mask).toBe(true);
		}
		const laid = await prepare(
			`<mask id="m">${white}</mask><text y="20" style="mask:url(#m);mask-mode:alpha">Shown</text>`,
		);
		expect(laid.named('text')[0]!.hasAttribute('mask')).toBe(false);
		expect(laid.simplified).toBe(true);
	});

	it('keeps a mask beside style rules that cannot match a part of it', async () => {
		const { source, omitted } = await print(
			'<style>.foot a:hover { color: red } td.x p { display: none }</style><mask id="m"><rect width="200" height="100" fill="#fff"/></mask><text y="20" mask="url(#m)">Shown</text>',
		);
		expect(source).toContain('/SMask');
		// The rules themselves are reported.
		expect(omitted).toEqual(['layout']);
	});

	it.each([
		'@media only screen and (max-width: 600px) { .w { display: none } }',
		'@media screen, not print { rect { fill: #000 } }',
		'@media (max-width: 600px) { .foot { width: 100% } td { display: block } }',
		'@keyframes k { from { fill: #000 } to { opacity: 0 } }',
		'@font-face { font-family: A; src: url(a.woff) }',
	])('keeps a mask beside blocks that do not change it on paper: %s', async (rule) => {
		const { named, simplified } = await prepare(
			`<style>${rule}</style><mask id="m"><rect class="w" width="200" height="100" fill="#fff"/></mask><text y="20" mask="url(#m)">Shown</text>`,
		);
		expect(named('text')[0]!.hasAttribute('mask')).toBe(true);
		expect(simplified).toBe(false);
	});

	it('leaves a mask out that the writer draws in a simpler way', async () => {
		const stops = '<stop stop-color="#fff"/><stop offset="1" stop-color="#fff"/>';
		for (const gradient of [
			`<radialGradient id="g" spreadMethod="repeat" r=".05">${stops}</radialGradient>`,
			`<linearGradient id="g" spreadMethod="repeat" x2=".00001">${stops}</linearGradient>`,
			`<linearGradient id="g" x2="0">${stops}</linearGradient>`,
		]) {
			const { source, omitted } = await print(
				`${gradient}<mask id="m"><rect width="200" height="100" fill="url(#g)"/></mask><text y="20" mask="url(#m)">Shown</text>`,
			);
			expect(source, gradient).not.toContain('/SMask');
			expect(omitted, gradient).toEqual(['drawing']);
		}
	});

	it('reads the type of a mask in any case', async () => {
		const { source, omitted } = await print(
			'<mask id="m" mask-type="ALPHA"><rect width="99" height="99"/></mask><text y="20" mask="url(#m)">Shown</text>',
		);
		expect(source).toContain('/SMask << /S /Alpha /G ');
		expect(omitted).toEqual([]);
	});

	it('takes the box of a curve, not of the points it is drawn towards', async () => {
		const { named, area, server } = await prepare(
			`<mask id="m" x="0" y="0" width="1" height="1">${DOTS}</mask><path d="M20 20C20 90 180 90 180 20z" mask="url(#m)"/>`,
		);
		expect(area(server(named('path')[0]!, 'mask')!).map(Math.round)).toEqual([20, 20, 160, 53]);
	});

	it('stops masks that nest in themselves or fan out', async () => {
		const own = await prepare(
			`<mask id="m"><rect width="9" height="9" mask="url(#m)"/></mask><circle r="9" mask="url(#m)"/>`,
		);
		expect(own.named('circle')[0]!.hasAttribute('mask')).toBe(false);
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
