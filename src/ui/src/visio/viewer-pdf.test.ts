import { describe, expect, it, vi } from 'vitest';
import { demoDocument } from 'ooxml-core/visio/ui';
import { exportPageSvg } from './export-svg';
import { withCopies } from './pdf-copies';
import { buildVectorPdf, PdfVectorPage } from 'ooxml-core/pdf/write';
import { convertSvgPage, drawSvgSubtree } from 'ooxml-core/pdf/write';
import { PdfFontSet } from 'ooxml-core/pdf/write';
import { existsSync, readFileSync } from 'node:fs';
import { inflateSync } from 'node:zlib';
import { exportDocumentPdfDetailed, pdfPageIndexes } from './viewer-pdf';
import { drawingFontFamily } from './font-stack';
import { syntheticTrueType } from '../../../core/text/truetype/test-support/synthetic-truetype';

const latin1 = (bytes: Uint8Array) => String.fromCharCode(...bytes);
/** Each stream of a PDF: its dictionary, and its bytes inflated when the filter is FlateDecode. */
function pdfStreams(bytes: Uint8Array): { dict: string; data: Uint8Array }[] {
	const text = latin1(bytes);
	const found: { dict: string; data: Uint8Array }[] = [];
	const pattern = /<<([^<>]*?)\/Length (\d+) >>\nstream\n/g;
	for (let match = pattern.exec(text); match; match = pattern.exec(text)) {
		const start = match.index + match[0].length;
		const end = start + Number(match[2]);
		const raw = bytes.subarray(start, end);
		const dict = match[1]!;
		found.push({
			dict,
			data: dict.includes('/FlateDecode') ? new Uint8Array(inflateSync(raw)) : raw,
		});
		pattern.lastIndex = end;
	}
	return found;
}
/** The inflated content of every stream, as text, for reading drawing operators. */
const streamText = (bytes: Uint8Array) =>
	pdfStreams(bytes)
		.map((stream) => latin1(stream.data))
		.join('\n');
const scene = () => {
	const model = structuredClone(demoDocument);
	// U+2212 has no WinAnsi code and would (correctly) force the picture fallback.
	for (const page of model.pages)
		for (const shape of page.shapes) shape.text.plainText = shape.text.plainText.replace('−', '-');
	return model;
};
const parse = (svg: string) =>
	new DOMParser().parseFromString(svg, 'image/svg+xml').documentElement;
const convert = (model = scene(), index = 0) => {
	const exported = exportPageSvg(model, index);
	const svg = withCopies(parse(exported.svg));
	return convertSvgPage(svg, exported.width, exported.height, new Map());
};
/** Text drawn by `Tj` operators, in order. */
const shown = (content: string) =>
	[...content.matchAll(/\((.*)\) Tj/g)].map((match) => match[1]!.replace(/\\(.)/g, '$1'));

describe('vector page conversion', () => {
	it('draws shapes as vector paths and text as real text', () => {
		const result = convert();
		expect(result.fallback).toEqual([]);
		const content = result.page!.content;
		expect(content).toMatch(/ m\n/);
		expect(content).toMatch(/ l\n/);
		expect(content).toMatch(/^[\d.]+ [\d.]+ [\d.]+ rg$/m);
		expect(content).toMatch(/^f$|^B$|^S$/m);
		const words = shown(content);
		expect(words).toContain('Start with an idea');
		expect(words).toContain('Review and release');
		expect(words.join(' ')).toContain('Select shapes');
		expect(result.page!.fonts.get('F0')).toBe('Helvetica');
	});

	it('draws stroke weight, dash and arrowheads', () => {
		const model = scene();
		const connector = model.pages[0]!.shapes[1]!;
		connector.style.endArrow = 2;
		connector.style.linePattern = 2;
		connector.style.lineDash = [7, 5];
		connector.style.lineWidth = 0.03;
		const content = convert(model).page!.content;
		expect(content).toMatch(/0\.03 w \d J \d j \[0\.21 0\.15\] 0 d/);
		// The arrowhead glyph is a filled marker path placed with its own transform.
		expect(content.match(/ cm\n/g)!.length).toBeGreaterThan(10);
		expect(content).toMatch(/ l\nf\n/);
	});

	it('lists effects it cannot draw instead of dropping them silently', () => {
		const model = scene();
		const shape = model.pages[0]!.shapes[0]!;
		shape.style.shadow = {
			color: '#000000',
			offsetX: 0.05,
			offsetY: -0.05,
			blur: 0.02,
			opacity: 0.5,
		};
		shape.style.fillGradient = {
			type: 'linear',
			start: [0, 0],
			end: [1, 0],
			stops: [
				{ offset: 0, color: '#ff0000', opacity: 1 },
				{ offset: 1, color: '#0000ff', opacity: 1 },
			],
		} as never;
		const result = convert(model);
		expect(result.fallback).toEqual([]);
		// The gradient is a real shading and the shadow a blurred, soft-masked picture of the shape.
		expect(result.degraded).toEqual([]);
		const shadow = [...result.page!.images.values()];
		expect(shadow).toHaveLength(1);
		expect(shadow[0]!.alpha).toBeDefined();
		expect(result.page!.shadings.size).toBeGreaterThan(0);
		expect(result.page!.content).toMatch(/\/Sh0 sh/);
	});

	it('writes gradients as axial and radial shadings with a stitching function', () => {
		const svg = parse(
			`<svg xmlns="http://www.w3.org/2000/svg"><defs>
				<linearGradient id="l" x1="0" y1="0" x2="1" y2="0"><stop offset="0" stop-color="#ff0000"/><stop offset="0.5" stop-color="#00ff00"/><stop offset="1" stop-color="#0000ff"/></linearGradient>
				<radialGradient id="r" cx="0.5" cy="0.5" r="0.5"><stop offset="0" stop-color="#ffffff"/><stop offset="1" stop-color="#000000" stop-opacity="0.5"/></radialGradient>
			</defs>
			<path d="M 0 0 L 2 0 L 2 1 L 0 1 Z" fill="url(#l)"/>
			<path d="M 0 1 L 2 1 L 2 2 L 0 2 Z" fill="url(#r)"/></svg>`,
		);
		const result = convertSvgPage(svg, 2, 2, new Map());
		expect(result.fallback).toEqual([]);
		expect(result.degraded).toEqual([]);
		const text = latin1(buildVectorPdf([result.page!]));
		expect(text).toContain('/ShadingType 2');
		expect(text).toContain('/ShadingType 3');
		expect(text).toContain('/FunctionType 3');
		expect(text).toContain('/SMask << /S /Luminosity');
		expect(text).toContain('/ShadingType 3 /ColorSpace /DeviceGray');
		expect(text).toContain('/C0 [1] /C1 [0.5]');
		expect(result.page!.content).toContain('/Sh1Mask gs\n2 0 0 1 0 1 cm\n/Sh1 sh');
		expect(text).toMatch(/\/Shading << \/Sh0 << /);
		// Bounding-box units map to the path before the shading is painted inside its clip.
		expect(result.page!.content).toMatch(/W n\n2 0 0 1 0 0 cm\n\/Sh0 sh/);
	});

	it.each(['href', 'xlink:href'])('takes the stops of the gradient that %s names', (name) => {
		const stops =
			'<stop offset="0" stop-color="#ff0000"/><stop offset="0.5" stop-color="#00ff00"/><stop offset="1" stop-color="#0000ff"/>';
		const pdf = (defs: string) => {
			const result = convertSvgPage(
				parse(
					`<svg xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink"><defs>${defs}</defs><path d="M 0 0 L 2 0 L 2 1 L 0 1 Z" fill="url(#l)" stroke="url(#l)"/></svg>`,
				),
				2,
				2,
				new Map(),
			);
			expect(result.fallback).toEqual([]);
			expect(result.degraded).toEqual([]);
			return latin1(buildVectorPdf([result.page!]));
		};
		const place = 'id="l" x1="0" y1="0" x2="1" y2="0"';
		const own = pdf(`<linearGradient ${place}>${stops}</linearGradient>`);
		expect(own).toContain('/ShadingType 2');
		expect(
			pdf(
				`<linearGradient id="colors">${stops}</linearGradient><linearGradient ${place} ${name}="#colors"/>`,
			),
		).toBe(own);
		// A reference to itself or to nothing has no colors and must not hang.
		const parsed = (target: string) =>
			parse(
				`<svg xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink"><defs><linearGradient ${place} ${name}="${target}"/></defs><path d="M 0 0 L 2 0 L 2 1 Z" fill="url(#l)"/></svg>`,
			);
		for (const target of ['#l', '#none'])
			expect(() => convertSvgPage(parsed(target), 2, 2, new Map())).not.toThrow();
	});

	it('combines path opacity and transparent gradient stops without masking the outline', () => {
		const svg = parse(
			`<svg xmlns="http://www.w3.org/2000/svg"><defs>
			<linearGradient id="fade" gradientTransform="translate(0.25 0)">
			<stop offset="0" stop-color="#ff0000" stop-opacity="0"/>
			<stop offset=".3" stop-color="#ff0000" stop-opacity=".8"/>
			<stop offset="1" stop-color="#0000ff" stop-opacity=".2"/></linearGradient></defs>
			<rect x="1" y="2" width="3" height="4" fill="url(#fade)" fill-opacity=".5" stroke="#000000"/></svg>`,
		);
		const { page, degraded } = convertSvgPage(svg, 5, 7, new Map());
		expect(degraded).toEqual([]);
		const text = latin1(buildVectorPdf([page!]));
		expect(text).toContain('/BBox [1 2 4 6]');
		expect(text).toContain('/ca 0.5 /CA 1');
		expect(text).toContain('/ShadingType 2 /ColorSpace /DeviceGray');
		expect(text).toContain('/C0 [0] /C1 [0.8]');
		expect(text).toContain('/C0 [0.8] /C1 [0.2]');
		expect(text.match(/\/Bounds \[0\.3\]/g)).toHaveLength(2);
		expect(page!.content).toContain('/Sh0Mask gs\n3 0 0 4 1 2 cm\n1 0 0 1 0.25 0 cm\n/Sh0 sh\nQ');
	});

	it('draws a glow as a blurred picture of the widened shape', () => {
		const model = scene();
		model.pages[0]!.shapes[0]!.style.glow = { color: '#ffcc00', size: 0.1, opacity: 0.6 } as never;
		const result = convert(model);
		expect(result.fallback).toEqual([]);
		expect(result.degraded).toEqual([]);
		const [glow] = [...result.page!.images.values()];
		expect(glow?.alpha).toBeDefined();
		expect([...glow!.data.slice(0, 3)]).toEqual([255, 204, 0]);
	});

	it('fades a reflection with a soft mask and blurs it as a picture', () => {
		const model = scene();
		const reflection = { size: 0.5, opacity: 0.4, distance: 0.1, blur: 0 };
		model.pages[0]!.shapes[0]!.style.reflection = reflection;
		const sharp = convert(model);
		expect(sharp.fallback).toEqual([]);
		expect(sharp.degraded).toEqual([]);
		expect(sharp.page!.content).toMatch(/\/Gr0Mask gs\n\/Gr0 Do/);
		const text = latin1(buildVectorPdf([sharp.page!]));
		expect(text).toContain('/SMask << /S /Luminosity');
		expect(text).toContain('/C0 [0.4] /C1 [0]');
		// Text without outlines to read stays sharp, which the export reports.
		reflection.blur = 0.05;
		expect(convert(model).degraded).toEqual(['Blur and soft-edge filters are not applied.']);
		model.pages[0]!.shapes[0]!.text.plainText = '';
		const blurred = convert(model);
		expect(blurred.degraded).toEqual([]);
		expect(blurred.page!.groups.get('Gr0')!.content).toMatch(/\/Im\d+ Do/);
	});

	it('shows a shape with soft edges as vectors through a blurred mask', () => {
		const model = scene();
		model.pages[0]!.shapes[0]!.style.softEdges = 0.1;
		const { page, degraded, fallback } = convert(model);
		expect([fallback, degraded]).toEqual([[], []]);
		const group = page!.groups.get('Gr0')!;
		expect('image' in group.mask).toBe(true);
		expect(group.content).toMatch(/ l\n/);
	});

	it('paints a gradient outline along the stroke', () => {
		const svg = parse(
			`<svg xmlns="http://www.w3.org/2000/svg"><defs>
			<linearGradient id="g" gradientUnits="userSpaceOnUse" x1="0" y1="0" x2="3" y2="0"><stop offset="0" stop-color="#ff0000"/><stop offset="1" stop-color="#0000ff"/></linearGradient></defs>
			<path d="M 1 1 L 3 1" fill="none" stroke="url(#g)" stroke-width="0.1"/></svg>`,
		);
		const { page, degraded } = convertSvgPage(svg, 4, 4, new Map());
		expect(degraded).toEqual([]);
		expect(page!.content).toMatch(/\/Pattern CS \/P0 SCN\n0\.1 w/);
		const text = latin1(buildVectorPdf([page!]));
		// The pattern carries the page's own scale: SVG inches, y down.
		expect(text).toContain('/PatternType 2 /Matrix [72 0 0 -72 0 288] /Shading << /ShadingType 2');
	});

	it('writes gradient colours and opacities as the caller writes flat ones', () => {
		const svg = parse(
			`<svg xmlns="http://www.w3.org/2000/svg"><defs>
			<linearGradient id="g" gradientUnits="userSpaceOnUse" x1="0" y1="0" x2="3" y2="0"><stop offset="0" stop-color="#123456"/><stop offset="1" stop-color="#654321"/></linearGradient></defs>
			<path d="M 1 1 L 3 1 L 3 3 Z" fill="url(#g)" stroke="url(#g)" stroke-opacity="0.3" stroke-width="0.1"/></svg>`,
		);
		const page = new PdfVectorPage(100, 100);
		drawSvgSubtree(page, svg, new Map(), undefined, 1, true, {
			mapColorChannel: (value) => Math.round(value * 10) / 10,
			mapOpacity: (value) => Math.round(value * 2) / 2,
		});
		const text = latin1(buildVectorPdf([page]));
		expect(text.match(/\/C0 \[0\.1 0\.2 0\.3\] \/C1 \[0\.4 0\.3 0\.1\]/g)).toHaveLength(2);
		expect(text).toContain('/ca 1 /CA 0.5');
	});

	it('falls back for content the vector path cannot represent', () => {
		const svg = parse(
			'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 2 2"><g><foreignObject/></g></svg>',
		);
		const result = convertSvgPage(svg, 2, 2, new Map());
		expect(result.page).toBeUndefined();
		expect(result.fallback[0]).toMatch(/foreignObject/);
		const pattern = parse(
			'<svg xmlns="http://www.w3.org/2000/svg"><defs><pattern id="p"/></defs><path d="M 0 0 L 1 1" fill="url(#p)"/></svg>',
		);
		expect(convertSvgPage(pattern, 1, 1, new Map()).fallback[0]).toMatch(/pattern fill/);
		// Text outside the standard-font character set cannot be written as real text.
		const unicode = parse(
			'<svg xmlns="http://www.w3.org/2000/svg"><text><tspan x="0" y="1">Zoom − out</tspan></text></svg>',
		);
		expect(convertSvgPage(unicode, 1, 1, new Map()).fallback[0]).toMatch(/WinAnsi/);
		expect(
			convertSvgPage(unicode, 1, 1, new Map(), new PdfFontSet([]), drawingFontFamily).fallback[0],
		).toMatch(/WinAnsi/);
	});

	it('embeds decoded pictures', () => {
		const href = 'data:image/png;base64,AAAA';
		const svg = parse(
			`<svg xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink"><image href="${href}" width="2" height="1"/></svg>`,
		);
		const resource = { width: 1, height: 1, data: new Uint8Array([1, 2, 3]) };
		const result = convertSvgPage(svg, 2, 1, new Map([[href, resource]]));
		expect(result.page!.content).toContain('/Im0 Do');
		const text = latin1(buildVectorPdf([result.page!]));
		expect(text).toContain('/Subtype /Image');
		expect(text).toContain('/Im0');
	});
});

describe('exportDocumentPdfDetailed', () => {
	it('writes one correctly sized page per foreground page with extractable text', async () => {
		const model = scene();
		const { blob, pages } = await exportDocumentPdfDetailed(document, model);
		const bytes = new Uint8Array(await blob.arrayBuffer());
		const text = latin1(bytes);
		expect(text.startsWith('%PDF-1.4')).toBe(true);
		expect(text).toContain('/Count 2');
		expect(text).toContain('/MediaBox [0 0 612 504]');
		expect(text).toContain('/MediaBox [0 0 612 396]');
		expect(pages.map((page) => page.mode)).toEqual(['vector', 'vector']);
		expect(text).toContain('/Filter /FlateDecode');
		expect(shown(streamText(bytes))).toContain('Framework-neutral rendering');
		expect(text).toMatch(/\/BaseFont \/Helvetica /);
	});

	it('writes Hebrew in the order the drawing shows it', async () => {
		const model = scene();
		model.pages[0]!.shapes[0]!.text.plainText = '\u05D0\u05D1 ab';
		const pieces: { x: number; text: string }[] = [];
		const spy = vi.spyOn(PdfVectorPage.prototype, 'embeddedText');
		const latin = vi.spyOn(PdfVectorPage.prototype, 'text');
		try {
			const data = syntheticTrueType([
				[0x5d0, 1],
				[0x5d1, 2],
			]);
			const { pages } = await exportDocumentPdfDetailed(document, model, {
				scope: 'current',
				pageIndex: 0,
				fonts: [{ family: 'Hebrew', data }],
			});
			expect(pages.map(({ mode }) => mode)).toEqual(['vector']);
			for (const [, , x, , text] of [...spy.mock.calls, ...latin.mock.calls])
				if (/^\s*(?:[\u05D0\u05D1]+|ab)\s*$/u.test(text)) pieces.push({ x, text });
		} finally {
			spy.mockRestore();
			latin.mockRestore();
		}
		// The first word stands left of the second, as its paragraph runs, with its last letter first.
		pieces.sort((left, right) => left.x - right.x);
		expect(pieces.map(({ text }) => text.trim())).toEqual(['\u05D1\u05D0', 'ab']);
	});

	it('honours the current-page and range options', async () => {
		const model = scene();
		expect(pdfPageIndexes(model, { scope: 'current', pageIndex: 1 })).toEqual([1]);
		expect(pdfPageIndexes(model, { from: 2, to: 2 })).toEqual([1]);
		expect(pdfPageIndexes(model, { scope: 'current', pageIndex: 9 })).toEqual([]);
		const { blob, pages } = await exportDocumentPdfDetailed(document, model, {
			scope: 'current',
			pageIndex: 1,
		});
		expect(pages.map((page) => page.name)).toEqual(['Architecture']);
		expect(latin1(new Uint8Array(await blob.arrayBuffer()))).toContain('/Count 1');
	});
});

describe('PdfVectorPage', () => {
	it('rejects invalid page sizes and shares fonts and alpha states', () => {
		expect(() => new PdfVectorPage(0, 10)).toThrow();
		const page = new PdfVectorPage(100, 100);
		page.alpha(0.5);
		page.alpha(0.5);
		page.text('Helvetica', 12, 0, 0, 'a');
		page.text('Helvetica', 12, 0, 0, 'b');
		expect(page.alphas.size).toBe(1);
		expect(page.fonts.size).toBe(1);
		const text = latin1(buildVectorPdf([page]));
		const xref = Number(/startxref\n(\d+)/.exec(text)![1]);
		expect(text.slice(xref, xref + 4)).toBe('xref');
	});

	it('Flate-compresses the content stream, which inflates back to the page operators', () => {
		const page = new PdfVectorPage(100, 100);
		page.text('Helvetica', 12, 0, 0, 'Compressed');
		const bytes = buildVectorPdf([page]);
		expect(latin1(bytes)).toContain('/Filter /FlateDecode');
		expect(pdfStreams(bytes).map((stream) => latin1(stream.data))).toContain(page.content);
	});
});

it('writes what prints, not what shows', async () => {
	const model = scene();
	const page = model.pages[0]!;
	const on = (text: string, layerIds: string[], shows: boolean) => {
		const shape = structuredClone(page.shapes[0]!);
		shape.id = text;
		shape.text.plainText = text;
		shape.text.runs = [];
		shape.layerIds = layerIds;
		shape.hidden = !shows;
		shape.visibility = {
			layerHidden: !shows,
			guide: false,
			noShow: false,
			layerPrintSummary: 'unknown',
		};
		return shape;
	};
	const never = on('Never', [], true);
	never.visibility!.nonPrinting = true;
	page.shapes = [on('Prints', ['0'], false), on('Shows', ['1'], true), never];
	page.connectors = [];
	page.layers = [
		{ id: '0', name: 'Prints', visible: false, printable: true, locked: false },
		{ id: '1', name: 'Shows', visible: true, printable: false, locked: false },
	];
	model.pages = [page];
	const { blob } = await exportDocumentPdfDetailed(document, model);
	expect(shown(streamText(new Uint8Array(await blob.arrayBuffer())))).toEqual(['Prints']);
});

describe('embedded fonts', () => {
	const arial = 'C:/Windows/Fonts/arial.ttf';
	const unicode = parse(
		'<svg xmlns="http://www.w3.org/2000/svg"><text><tspan x="0" y="1" font-family="Arial" font-size="0.2">Zoom − out 中</tspan></text></svg>',
	);
	it('refuses fonts in a format it cannot read', async () => {
		const set = new PdfFontSet([{ family: 'Bad', data: new Uint8Array(64) }]);
		expect(set.size).toBe(0);
		const { refusedFonts } = await exportDocumentPdfDetailed(document, scene(), {
			fonts: [{ family: 'Bad', data: new Uint8Array(64) }],
		});
		expect(refusedFonts).toEqual(['Bad']);
	});

	it.skipIf(!existsSync(arial))(
		'keeps text outside WinAnsi as selectable text in a subset font',
		() => {
			const fonts = new PdfFontSet([
				{ family: 'Arial', data: new Uint8Array(readFileSync(arial)) },
			]);
			// Arial has the minus sign but no CJK ideograph: that run still needs a picture.
			expect(
				convertSvgPage(unicode, 1, 1, new Map(), fonts, drawingFontFamily).fallback[0],
			).toMatch(/WinAnsi/);
			const minus = parse(
				'<svg xmlns="http://www.w3.org/2000/svg"><text><tspan x="0" y="1" font-family="Arial" font-size="0.2">Zoom − out</tspan></text></svg>',
			);
			const result = convertSvgPage(minus, 1, 1, new Map(), fonts, drawingFontFamily);
			expect(result.fallback).toEqual([]);
			expect(result.page!.content).toMatch(/\/E0 [\d.]+ Tf .* TJ ET/);
			const bytes = buildVectorPdf([result.page!]);
			const text = latin1(bytes);
			expect(text).toContain('/Subtype /CIDFontType2');
			expect(text).toContain('/Encoding /Identity-H');
			expect(text).toContain('/FontFile2');
			// The font file is Flate-compressed, and inflates to the subset's bytes; /Length1 is their size.
			const fontFile = [...result.page!.embeddedFonts.values()][0]!.build().fontFile;
			const font = pdfStreams(bytes).find((stream) => stream.dict.includes('/Length1'));
			expect(font?.dict).toContain('/Filter /FlateDecode');
			expect(text).toContain(`/Length1 ${fontFile.length} `);
			expect(font?.data).toEqual(fontFile);
			// ToUnicode maps the minus sign back to U+2212.
			expect(streamText(bytes)).toContain('<2212>');
			expect(text.length).toBeLessThan(60_000);
		},
	);
});
