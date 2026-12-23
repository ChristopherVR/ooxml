import { describe, expect, it } from 'vitest';
import { emailHtmlBlocks } from './html-flow';
import { svgXml } from './svg-markup';
import { fills, printHtml, span } from './test-support/pdf-print';

const print = (html: string) => printHtml(html, { header: false });

describe('svg drawings in mail bodies', () => {
	it('prints shapes and text in their place between the paragraphs', async () => {
		const { page, result } = await print(`<p>Before.</p>
<svg width="200" height="60" xmlns="http://www.w3.org/2000/svg">
  <rect x="0" y="0" width="200" height="60" fill="#2b6cb0"/>
  <text x="10" y="38" font-size="20" fill="#ffffff">SVG text</text>
</svg>
<p>After.</p>`);
		const [box] = fills(page, '#2b6cb0');
		expect(box!.x1 - box!.x0).toBeCloseTo(150, 0);
		expect(box!.y1 - box!.y0).toBeCloseTo(45, 0);
		const text = span(page, 'SVG text');
		expect(text.x).toBeCloseTo(54 + 7.5, 0);
		expect(box!.y0).toBeGreaterThan(span(page, 'Before.').y);
		expect(text.y).toBeGreaterThan(box!.y0);
		expect(span(page, 'After.').y).toBeGreaterThan(box!.y1);
		expect(result.report.omitted).toEqual([]);
	});

	it('reads the style an author wrote: rules, inline style, inheritance, currentColor', async () => {
		const { page } = await print(`<style>.a{fill:#112233}</style>
<div style="color:#445566"><svg width=100 height=100 viewbox="0 0 50 50">
<rect class="a" width="10" height="10"/>
<g fill="#778899"><rect x="10" width="10" height="10"/><rect x="20" width="10" height="10" style="fill:#aabbcc"/></g>
<a href="javascript:alert(1)"><rect x="30" width="20%" height="10" fill="currentColor"/></a>
<rect x="40" width="10" height="10" fill="#ff0000" display="none"/></svg></div>`);
		for (const color of ['#112233', '#778899', '#aabbcc', '#445566']) {
			const [box] = fills(page, color);
			expect(box!.x1 - box!.x0).toBeCloseTo(15, 0);
		}
		expect(fills(page, '#ff0000')).toEqual([]);
		expect(page.links ?? []).toEqual([]);
	});

	it('fills the line at the ratio of its view box when it has no size', async () => {
		const { page } = await print(
			'<svg viewBox="0 0 400 100"><rect width="100%" height="100%" fill="#2b6cb0"/></svg>',
		);
		const [box] = fills(page, '#2b6cb0');
		expect(box!.x1 - box!.x0).toBeCloseTo(595.28 - 108, 0);
		expect((box!.x1 - box!.x0) / (box!.y1 - box!.y0)).toBeCloseTo(4, 1);
	});

	it('draws the rest and reports what it cannot draw', async () => {
		const { page, result } = await print(`<svg width="100" height="100">
<use href="https://example.test/a.svg#s"/>
<foreignObject><p>foreign</p></foreignObject><script>bad()</script>
<rect width="50" height="50" fill="#2b6cb0"/><image href="https://example.test/a.png" width="9" height="9"/></svg>`);
		expect(fills(page, '#2b6cb0')).toHaveLength(1);
		expect(page.spans).toEqual([]);
		expect(result.report.omitted.map(({ kind }) => kind).sort()).toEqual([
			'drawing',
			'remote-picture',
		]);
	});

	it('draws a <use> of an element of the same drawing where it is placed', async () => {
		const { page, result } = await print(`<svg width="200" height="100">
<defs><symbol id="s"><rect width="10" height="10" fill="#2b6cb0"/></symbol><rect id="r" width="20" height="10" fill="#aa0000"/></defs>
<use href="#s" x="50" y="5"/><use xlink:href="#s" x="100"/><use href="#r" x="10" y="40" fill="#00aa00"/></svg>`);
		const boxes = fills(page, '#2b6cb0').sort((a, b) => a.x0 - b.x0);
		expect(boxes).toHaveLength(2);
		// 100 user units are 75 points wide in a 200 unit drawing, so 50 units are 37.5 points.
		expect(boxes[1]!.x0 - boxes[0]!.x0).toBeCloseTo(37.5, 0);
		expect(fills(page, '#aa0000')).toHaveLength(1);
		expect(result.report.omitted).toEqual([]);
	});

	it('scales a symbol to the size of its <use> by its view box', async () => {
		const { page, result } =
			await print(`<style>svg{fill:#00aa00}</style><svg width="200" height="100">
<symbol id="i" viewBox="0 0 24 24" fill="#2b6cb0" style="display:none"><rect width="100%" height="24"/></symbol>
<symbol id="v" viewBox="-5 -5 10 10" width="20" height="20"><rect x="-5" y="-5" width="10" height="10" fill="#aa0000"/></symbol>
<symbol id="w" viewBox="0 0 10 10" preserveAspectRatio="none"><rect width="10" height="10" fill="#770077"/></symbol>
<use href="#i" x="10%" width="48" height="24px"/><use href="#v" x="100"/><use href="#w" height="10%"/>
</svg>`);
		const place = (color: string) => {
			const boxes = fills(page, color);
			expect(boxes).toHaveLength(1);
			const { x0, x1, y0, y1 } = boxes[0]!;
			// A page margin of 54 points, and 0.75 points for a pixel.
			return [(x0 - 54) / 0.75, (x1 - x0) / 0.75, (y1 - y0) / 0.75].map(Math.round);
		};
		// The ratio is kept and the 24 units stand in the middle of the 48 the use asks for.
		expect(place('#2b6cb0')).toEqual([32, 24, 24]);
		expect(place('#aa0000')).toEqual([100, 20, 20]);
		expect(place('#770077')).toEqual([0, 200, 10]);
		expect(result.report.omitted).toEqual([]);
	});

	it('reports a size of a <use> that it cannot read', async () => {
		const { page, result } = await print(`<svg width="100" height="100">
<symbol id="i" viewBox="0 0 10 10"><rect width="10" height="10" fill="#2b6cb0"/></symbol>
<use href="#i" width="calc(1px + 2px)"/></svg>`);
		expect(fills(page, '#2b6cb0')).toHaveLength(1);
		expect(result.report.omitted.map(({ kind }) => kind)).toEqual(['drawing']);
	});

	it('leaves out a <use> that refers to itself, to nothing or to another file', async () => {
		const { page, result } = await print(`<svg width="100" height="100">
<g id="a"><rect width="10" height="10" fill="#2b6cb0"/><use href="#a"/></g>
<g id="b"><use href="#c"/></g><g id="c"><use href="#b"/><rect width="5" height="5" fill="#aa0000"/></g>
<use href="#missing"/></svg>`);
		expect(fills(page, '#2b6cb0')).toHaveLength(1);
		expect(fills(page, '#aa0000').length).toBeLessThanOrEqual(4);
		expect(result.report.omitted.map(({ kind }) => kind)).toEqual(['drawing']);
	});

	it('stops a chain of <use> that doubles at every level', async () => {
		let defs = '<rect id="l0" width="1" height="1" fill="#2b6cb0"/>';
		for (let level = 1; level <= 40; level++)
			defs += `<g id="l${level}"><use href="#l${level - 1}"/><use href="#l${level - 1}"/></g>`;
		const started = Date.now();
		const { page, result } = await print(
			`<svg width="100" height="100"><defs>${defs}</defs><use href="#l40"/></svg>`,
		);
		expect(Date.now() - started).toBeLessThan(10_000);
		expect(fills(page, '#2b6cb0').length).toBeLessThanOrEqual(2000);
		expect(result.report.omitted.map(({ kind }) => kind)).toEqual(['drawing']);
	});

	it('shows the description of a drawing it cannot read', async () => {
		const depth = '<g>'.repeat(60);
		const { page, result } = await print(`<svg aria-label="Logo">${depth}</svg>`);
		expect(span(page, '[Logo]')).toBeDefined();
		expect(result.report.omitted.map(({ kind }) => kind)).toEqual(['drawing']);
	});
});

describe('svgXml', () => {
	it('writes the markup HTML allows as well-formed XML', () => {
		expect(
			svgXml('<SVG viewbox=0,0,1,1 onload=x()><LinearGradient id="a"><text>a & b &copy;</svg>'),
		).toBe(
			'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0,0,1,1"><linearGradient id="a"><text>a &amp; b \u00a9</text></linearGradient></svg>',
		);
		expect(
			svgXml('<svg><!DOCTYPE x [<!ENTITY a "b">]><rect data-shadow="1" x="1" x="2"/></svg>'),
		).toContain('<rect x="1"/>');
		expect(svgXml('<p>no</p>')).toBeUndefined();
	});
});

describe('noscript in mail bodies', () => {
	it('prints its content, since scripts never run', async () => {
		const { page } = await print(
			'<p>Before.</p><script>document.write("never run")</script><noscript><p>Shown when scripts do not run.</p></noscript><p>After.</p>',
		);
		expect(page.spans.map(({ text }) => text)).toEqual([
			'Before.',
			'Shown when scripts do not run.',
			'After.',
		]);
	});

	it('keeps nested drawings whole and a later body readable after an unclosed one', () => {
		const nested = emailHtmlBlocks('<svg><svg></svg><rect/></svg><p>x</p>').blocks;
		expect(nested).toHaveLength(2);
		expect(nested[0]).toMatchObject({ inlines: [{ markup: '<svg><svg></svg><rect/></svg>' }] });
		expect(emailHtmlBlocks('<svg><svg></svg><p>x</p>').blocks).toHaveLength(2);
	});
});
