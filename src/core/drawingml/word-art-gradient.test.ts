import { describe, expect, it } from 'vitest';
import { NS, buildXml, elements, parseXml } from '../xml/index';
import {
	MAX_WORD_ART_GRADIENT_STOPS,
	normalizeWordArtGradient,
	readWordArtFill,
	wordArtGradientFrom,
	wordArtSrgb,
	type WordArtGradientStop,
	wordArtGradientCss,
	wordArtGradientLine,
	wordArtGradientPaint,
	wordArtOpacity,
} from './word-art-gradient';
import { resolveWordArtTheme, wordArtColors } from './word-art-theme';
import { keepGradientFrame, wordArtFillElement } from './word-art-write';
import { wordArtPaintEquals } from './word-art';
import { renderWordArtSvg } from './word-art-svg';

const W14 = 'http://schemas.microsoft.com/office/word/2010/wordml';
const accent: WordArtGradientStop = {
	position: 40000,
	color: { kind: 'scheme', value: 'accent2', transforms: [{ name: 'lumMod', value: '75000' }] },
};
const stops: WordArtGradientStop[] = [
	{ position: 0, color: wordArtSrgb('112233') },
	accent,
	{ position: 100000, color: wordArtSrgb('CCDDEE') },
];

function roundTrip(namespace: string, prefix: 'a' | 'w14') {
	const style = wordArtGradientFrom(stops, 2700000, wordArtColors())!;
	const doc = parseXml(`<${prefix}:rPr xmlns:${prefix}="${namespace}"/>`);
	doc.documentElement!.appendChild(wordArtFillElement(doc, style, namespace, prefix));
	const xml = buildXml(doc);
	return {
		style,
		xml,
		read: readWordArtFill(parseXml(xml).documentElement!, namespace, wordArtColors()),
	};
}

describe('WordArt gradients', () => {
	it('round-trips several stops and theme colours in DrawingML', () => {
		const { style, xml, read } = roundTrip(NS.a, 'a');
		expect(xml).toContain('<a:schemeClr val="accent2"><a:lumMod val="75000"/></a:schemeClr>');
		expect(read).toEqual(style);
		expect(read?.gradient?.stops).toEqual(stops);
	});

	it('writes namespaced attributes in Word 2010 markup', () => {
		const { style, xml, read } = roundTrip(W14, 'w14');
		expect(xml).toContain('<w14:gs w14:pos="40000">');
		expect(xml).toContain('w14:val="accent2"');
		expect(read).toEqual(style);
	});

	it('keeps the short form for two plain colours at the ends', () => {
		const plain = wordArtGradientFrom([stops[2]!, stops[0]!], 0)!;
		expect(plain).toEqual({ fill: '112233', gradient: { end: 'CCDDEE', angle: 0 } });
		expect(wordArtGradientFrom([stops[0]!, { ...stops[2]!, position: 90000 }], 0)).toMatchObject({
			gradient: { stops: [{ position: 0 }, { position: 90000 }] },
		});
	});

	it('resolves theme colours for painting and leaves the style alone', () => {
		const style = wordArtGradientFrom([accent, stops[2]!], 0)!;
		const themed = resolveWordArtTheme(style, { scheme: () => '#808080' });
		expect(wordArtGradientPaint(themed)?.stops).toEqual([
			{ offset: 0.4, color: '606060' },
			{ offset: 1, color: 'CCDDEE' },
		]);
		expect(style.gradient.stops?.[0]?.color.kind).toBe('scheme');
		const plain = { fill: '112233' };
		expect(resolveWordArtTheme(plain, undefined)).toBe(plain);
	});

	it('resolves a solid theme colour, and refuses one it could not save', () => {
		const fillColor = { kind: 'scheme' as const, value: 'accent2', transforms: [] };
		const style = { fill: 'ED7D31', fillColor };
		expect(resolveWordArtTheme(style, { scheme: () => '#808080' })).toEqual({ fill: '808080' });
		const hostile = { ...fillColor, value: 'accent2"/><script' };
		expect(resolveWordArtTheme({ ...style, fillColor: hostile }, undefined).fill).toBe('ED7D31');
		// Two readers may take the stand-in from different themes.
		expect(wordArtPaintEquals(style, { ...style, fill: '000000' })).toBe(true);
		expect(wordArtPaintEquals(style, { fill: 'ED7D31' })).toBe(false);
	});

	it('takes the Office colour of a name the theme lacks', () => {
		const style = wordArtGradientFrom([accent, stops[2]!], 0, wordArtColors())!;
		expect(style.fill).toBe('C55A11');
		expect(resolveWordArtTheme(style, { scheme: () => undefined }).fill).toBe('C55A11');
		const odd = { kind: 'scheme' as const, value: 'constructor', transforms: [] };
		expect(wordArtColors()(odd)).toBe('000000');
	});

	it('tells gradients with different middle stops apart', () => {
		const a = wordArtGradientFrom(stops, 0)!;
		const b = wordArtGradientFrom([stops[0]!, stops[2]!], 0)!;
		expect(wordArtPaintEquals(a, b)).toBe(false);
		expect(wordArtPaintEquals(a, structuredClone(a))).toBe(true);
	});

	it.each([
		'<a:gs pos="0"><a:prstClr val="red"/></a:gs>',
		'<a:gs pos="0"><a:schemeClr val="phClr"/></a:gs>',
		'<a:gs pos="-1"><a:srgbClr val="112233"/></a:gs>',
		'<a:gs pos="100001"><a:srgbClr val="112233"/></a:gs>',
		'',
	])('leaves a gradient it cannot write back to its source: %s', (stop) => {
		const xml = `<a:rPr xmlns:a="${NS.a}"><a:gradFill><a:gsLst>${stop}<a:gs pos="100000"><a:srgbClr val="CCDDEE"/></a:gs></a:gsLst><a:lin ang="0"/></a:gradFill></a:rPr>`;
		expect(readWordArtFill(parseXml(xml).documentElement!, NS.a)).toBeUndefined();
	});

	const readFill = (inner: string, prefix: 'a' | 'w14' = 'a') => {
		const xml = `<x xmlns:a="${NS.a}" xmlns:w14="${W14}">${inner}</x>`;
		return readWordArtFill(parseXml(xml).documentElement!, prefix === 'a' ? NS.a : W14);
	};

	it('reads and writes a gradient along a path with a transparent stop', () => {
		const source =
			'<a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0"><a:srgbClr val="112233"/></a:gs>' +
			'<a:gs pos="100000"><a:srgbClr val="CCDDEE"><a:alpha val="40000"/></a:srgbClr></a:gs></a:gsLst>' +
			'<a:path path="circle"><a:fillToRect l="50000" t="50000" r="50000" b="50000"/></a:path></a:gradFill>';
		const read = readFill(source)!;
		expect(read.gradient).toMatchObject({ path: 'circle', focus: [50000, 50000, 50000, 50000] });
		expect(wordArtOpacity(read.gradient!.stops![1]!.color)).toBe(0.4);
		const xml = buildXml(wordArtFillElement(parseXml('<x/>'), read, NS.a, 'a'));
		expect(xml).toContain('path="circle"');
		expect(xml).toContain('l="50000"');
		expect(xml).toContain('<a:alpha val="40000"/>');
		expect(xml).not.toContain(':lin');
	});

	it('turns the transparency of Word over into opacity, and back', () => {
		const read = readFill(
			'<w14:gradFill><w14:gsLst><w14:gs w14:pos="0"><w14:srgbClr w14:val="112233"><w14:alpha w14:val="30000"/></w14:srgbClr></w14:gs>' +
				'<w14:gs w14:pos="100000"><w14:srgbClr w14:val="CCDDEE"/></w14:gs></w14:gsLst><w14:lin w14:ang="5400000" w14:scaled="0"/></w14:gradFill>',
			'w14',
		)!;
		expect(wordArtOpacity(read.gradient!.stops![0]!.color)).toBe(0.7);
		const xml = buildXml(wordArtFillElement(parseXml('<x/>'), read, W14, 'w14'));
		expect(xml).toContain('<w14:alpha w14:val="30000"/>');
	});

	it('keeps what a gradient had beside its stops', () => {
		const [old] = elements(
			parseXml(
				`<x xmlns:a="${NS.a}"><a:gradFill flip="x" rotWithShape="1"><a:gsLst/><a:lin ang="0"/><a:tileRect l="1"/></a:gradFill></x>`,
			).documentElement!,
		);
		const next = wordArtFillElement(
			parseXml('<x/>'),
			wordArtGradientFrom(stops, 0, wordArtColors())!,
			NS.a,
			'a',
		);
		keepGradientFrame(next, old);
		const xml = buildXml(next);
		expect(xml).toContain('flip="x"');
		expect(xml).toContain('rotWithShape="1"');
		expect(xml).toContain('<a:tileRect l="1"/>');
		expect(xml).not.toContain('scaled');
	});

	it('runs a slanted gradient from corner to corner at the angle of the page', () => {
		// Word 16.0.20625 (PDF export): red to blue at 45 degrees over letters of 345 by 113 px. The
		// share of the way at each place, read from the same colours of a level gradient.
		const [x1, y1, x2, y2] = wordArtGradientLine(45 * 60000, 345 / 113);
		const [dx, dy] = [x2 - x1, y2 - y1];
		const at = (x: number, y: number) => ((x - x1) * dx + (y - y1) * dy) / (dx * dx + dy * dy);
		for (const [x, y, share] of [
			[0.5, 0.05, 0.39],
			[0.97, 0.05, 0.74],
			[0.03, 0.95, 0.25],
			[0.5, 0.5, 0.5],
		] as const)
			expect(Math.abs(at(x, y) - share)).toBeLessThan(0.02);
		expect(at(0, 0)).toBeCloseTo(0);
		expect(at(1, 1)).toBeCloseTo(1);
		expect(wordArtGradientLine(0, 3)).toEqual([0, 0.5, 1, 0.5]);
		expect(wordArtGradientLine(90 * 60000, 3)).toEqual([0.5, 0, 0.5, 1]);
	});

	it('paints a path gradient round its focus, in SVG and in CSS', () => {
		const along = { path: 'circle' as const, focus: [0, 0, 100000, 100000] as const };
		const style = resolveWordArtTheme(
			wordArtGradientFrom(stops, 0, wordArtColors(), along)!,
			undefined,
		);
		const paint = wordArtGradientPaint(style)!;
		expect(paint.center).toEqual({ x: 0, y: 0, circle: true });
		expect(wordArtGradientCss(paint)).toContain('radial-gradient(');
		const svg = renderWordArtSvg({
			...{ id: 'g', style, lines: ['Sales'], width: 200, height: 80, fontPx: 30 },
		});
		expect(svg).toContain('<radialGradient');
		expect(svg).not.toContain('<linearGradient');
	});

	it('bounds the number of stops and rejects bad transforms', () => {
		const many = Array.from({ length: MAX_WORD_ART_GRADIENT_STOPS + 1 }, (_, index) => ({
			position: index,
			color: wordArtSrgb('112233'),
		}));
		expect(normalizeWordArtGradient({ end: '112233', angle: 0, stops: many })).toBeUndefined();
		const hostile = {
			position: 0,
			color: { kind: 'srgb' as const, value: '112233', transforms: [{ name: 'x y', value: '1' }] },
		};
		expect(
			normalizeWordArtGradient({ end: '112233', angle: 0, stops: [hostile, stops[2]!] }),
		).toBeUndefined();
	});

	it('draws every stop in the SVG', () => {
		const svg = renderWordArtSvg({
			id: 'g',
			style: resolveWordArtTheme(wordArtGradientFrom(stops, 0)!, undefined),
			lines: ['Sales'],
			width: 200,
			height: 80,
			fontPx: 30,
		});
		expect(svg.match(/<stop /g)).toHaveLength(3);
		expect(svg).toContain('offset="0.4"');
	});
});
