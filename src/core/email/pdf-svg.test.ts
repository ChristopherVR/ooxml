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
<symbol id="s"><rect width="9" height="9"/></symbol><use href="#s"/>
<foreignObject><p>foreign</p></foreignObject><script>bad()</script>
<rect width="50" height="50" fill="#2b6cb0"/><image href="https://example.test/a.png" width="9" height="9"/></svg>`);
		expect(fills(page, '#2b6cb0')).toHaveLength(1);
		expect(page.spans).toEqual([]);
		expect(result.report.omitted.map(({ kind }) => kind).sort()).toEqual([
			'drawing',
			'remote-picture',
		]);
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
