import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { encodePng } from '../drawingml/raster-encode';
import { loadDocx } from './parse';
import { pageGradientSvg, parsePageFill } from './page-fill';
import { parseXml } from './xml';
import type { Relationship } from './package-parts';

// Design > Page Color > Fill Effects: `w:background/v:background/v:fill` gradients, textures and
// pictures and patterns are read for painting; unfilled backgrounds are not.
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const V = 'urn:schemas-microsoft-com:vml';
const O = 'urn:schemas-microsoft-com:office:office';
const NS = `xmlns:w="${W}" xmlns:r="${R}" xmlns:v="${V}" xmlns:o="${O}"`;

const background = (fill: string, extra = '') =>
	`<w:background w:color="FFCC00"><v:background id="_x0000_s1025" o:bwmode="white" fillcolor="#fc0" o:targetscreensize="1024,768"${extra}>${fill}</v:background></w:background>`;
const documentXml = (back: string) =>
	`<?xml version="1.0"?><w:document ${NS}>${back}<w:body><w:p><w:r><w:t>Page</w:t></w:r></w:p><w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>`;

const rels = new Map<string, Relationship>([
	['rId9', { id: 'rId9', type: `${R}/image`, target: 'media/image1.png', mode: 'Internal' }],
	[
		'rIdX',
		{ id: 'rIdX', type: `${R}/image`, target: 'https://example.com/a.png', mode: 'External' },
	],
]);
const context = {
	rels,
	contentTypes: { defaults: new Map([['png', 'image/png']]), overrides: new Map() },
	mediaParts: new Set(['word/media/image1.png']),
};
const parse = (fill: string, extra = '') =>
	parsePageFill(parseXml(documentXml(background(fill, extra))).documentElement, context);

const PNG = encodePng(2, 2, new Uint8Array(12).fill(200));

async function packageWith(fill: string): Promise<Uint8Array> {
	const zip = new JSZip();
	zip.file('word/document.xml', documentXml(background(fill)));
	zip.file(
		'[Content_Types].xml',
		'<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/></Types>',
	);
	zip.file(
		'word/_rels/document.xml.rels',
		`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId9" Type="${R}/image" Target="media/image1.png"/></Relationships>`,
	);
	zip.file('word/media/image1.png', PNG);
	return zip.generateAsync({ type: 'uint8array' });
}

describe('page fill', () => {
	it('reads a two-colour gradient from the background fill colour and color2', () => {
		const fill = parse('<v:fill color2="#06f" focus="100%" type="gradient"/>');
		expect(fill).toMatchObject({ kind: 'gradient', gradient: { type: 'linear' } });
		const stops = fill?.kind === 'gradient' ? fill.gradient.stops : [];
		expect(stops.map((stop) => stop.color.toUpperCase())).toEqual(['#0066FF', '#FFCC00']);
	});

	it('reads a radial gradient and o:opacity2', () => {
		const fill = parse(
			'<v:fill color2="black" o:opacity2=".5" focusposition=".5,.5" focussize="" type="gradientRadial"/>',
		);
		expect(fill).toMatchObject({ kind: 'gradient', gradient: { type: 'radial', path: 'rect' } });
		expect(fill?.kind === 'gradient' && fill.gradient.stops.at(-1)?.opacity).toBe(0.5);
	});

	it('reads a texture as a tiled picture and a picture as a stretched one', () => {
		expect(parse('<v:fill r:id="rId9" o:title="Canvas" recolor="t" type="tile"/>')).toEqual({
			kind: 'picture',
			partName: 'word/media/image1.png',
			contentType: 'image/png',
			tile: true,
		});
		expect(parse('<v:fill r:id="rId9" o:title="Photo" recolor="t" type="frame"/>')).toMatchObject({
			kind: 'picture',
			tile: false,
		});
	});

	it('reads a pattern in the background fill colour and color2 from its bitmap', () => {
		const pattern = encodePng(2, 1, new Uint8Array([0, 0, 0, 255, 255, 255]));
		const fill = parsePageFill(
			parseXml(documentXml(background('<v:fill r:id="rId9" type="pattern" color2="black"/>')))
				.documentElement,
			{ ...context, patternBytes: pattern },
		);
		expect(fill).toEqual({
			kind: 'pattern',
			foreground: '#FFCC00',
			background: '#000000',
			width: 2,
			height: 1,
			mask: '10',
		});
	});

	it('paints nothing for an unread pattern, an unfilled background, a missing or linked picture', () => {
		expect(parse('<v:fill r:id="rId9" type="pattern" color2="black"/>')).toBeUndefined();
		expect(parse('<v:fill color2="#06f" type="gradient"/>', ' filled="f"')).toBeUndefined();
		expect(parse('<v:fill r:id="rIdMissing" type="frame"/>')).toBeUndefined();
		expect(parse('<v:fill r:id="rIdX" type="frame"/>')).toBeUndefined();
		expect(parse('')).toBeUndefined();
	});

	it('draws a gradient page as one rectangle stretched over the box', () => {
		const fill = parse('<v:fill color2="#06f" type="gradient"/>');
		const svg = fill?.kind === 'gradient' ? pageGradientSvg(fill.gradient, 816, 1056) : '';
		expect(svg).toContain('<linearGradient id="dve-page-fill"');
		expect(svg).toContain('<rect width="816" height="1056" fill="url(#dve-page-fill)"/>');
		const radial = parse('<v:fill color2="black" focusposition=".5,.5" type="gradientRadial"/>');
		if (radial?.kind !== 'gradient') throw new Error('expected a gradient');
		// The rectangular profile is a banded picture; painters without one draw it as a circle.
		expect(pageGradientSvg(radial.gradient, 1, 1)).toContain('<pattern id="dve-page-fill"');
		expect(pageGradientSvg(radial.gradient, 1, 1, true)).toContain('<radialGradient');
	});

	it.each([
		['fractional page size', 816.5, 1056.25, '816.5', '1056.25'],
		['collapsed page width and unmeasured height', 0, Number.NaN, '0', '0'],
	])('writes valid SVG dimensions for %s', (_name, width, height, svgWidth, svgHeight) => {
		const fill = parse('<v:fill color2="#06f" type="gradient"/>');
		if (fill?.kind !== 'gradient') throw new Error('expected a gradient');
		const svg = parseXml(pageGradientSvg(fill.gradient, width, height)).documentElement;
		const rect = svg?.getElementsByTagName('rect').item(0);

		expect(svg?.getAttribute('width')).toBe(svgWidth);
		expect(svg?.getAttribute('height')).toBe(svgHeight);
		expect(svg?.getAttribute('viewBox')).toBe('0 0 ' + svgWidth + ' ' + svgHeight);
		expect(rect?.getAttribute('width')).toBe(svgWidth);
		expect(rect?.getAttribute('height')).toBe(svgHeight);
	});

	it('loads the fill and its picture, and saves the package unchanged', async () => {
		const bytes = await packageWith('<v:fill r:id="rId9" type="tile"/>');
		const loaded = await loadDocx(bytes);
		expect(loaded.model.pageColor).toBe('FFCC00');
		expect(loaded.model.pageFill).toMatchObject({ kind: 'picture', tile: true });
		expect(loaded.media?.get('word/media/image1.png')).toEqual(PNG);
		expect(await loaded.save()).toEqual(bytes);
	});

	it('loads a pattern from the picture its fill names', async () => {
		const loaded = await loadDocx(await packageWith('<v:fill r:id="rId9" type="pattern"/>'));
		expect(loaded.model.pageFill).toMatchObject({ kind: 'pattern', width: 2, height: 2 });
	});

	it('drops the fill from the saved file when the page colour changes', async () => {
		const loaded = await loadDocx(await packageWith('<v:fill color2="#06f" type="gradient"/>'));
		loaded.model.pageColor = '00FF00';
		delete loaded.model.pageFill;
		const zip = await JSZip.loadAsync(await loaded.save());
		const xml = (await zip.file('word/document.xml')?.async('string')) ?? '';
		expect(xml).toMatch(/<w:background w:color="00FF00"\/>/);
		expect(xml).not.toContain('v:fill');
	});
});
