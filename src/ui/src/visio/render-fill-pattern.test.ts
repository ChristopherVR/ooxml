import { expect, it } from 'vitest';
import JSZip from 'jszip';
import { parseVsdx, type VisioFillGradient, type VisioGradientPaint } from 'ooxml-core/visio';
import {
	buildVectorPdf,
	collectSvgImages,
	convertSvgPage,
	loadSvgRegions,
	pdfPictureResource,
} from 'ooxml-core/pdf/write';
import {
	assertViewableDocument,
	copySnapshotScene,
	visioRenderedGradientStops,
} from 'ooxml-core/visio/ui';
import { centreGradient, outlineGradient } from './__fixtures__/pdfa-corpus';
import { createVsdxFixture } from './__fixtures__/fixture.mjs';
import { exportPageSvg } from './export-svg';
import { renderPage } from './render-svg';
import { createPrintSnapshot } from './print-snapshot';

/** The written stops give every sampled color back, though a stop between two of its own color is left out. */
function expectSameBlend(list: Element, paint: VisioGradientPaint): number {
	const written = [...list.children].map((stop) => ({
		offset: Number(stop.getAttribute('offset')),
		color: stop.getAttribute('stop-color')!.toLowerCase(),
	}));
	for (const { offset, color } of visioRenderedGradientStops(paint)) {
		const at = written.find((stop) => stop.offset === offset);
		if (at) expect(at.color).toBe(color.toLowerCase());
		else {
			expect(written.filter((stop) => stop.offset < offset).at(-1)!.color).toBe(
				color.toLowerCase(),
			);
			expect(written.find((stop) => stop.offset > offset)!.color).toBe(color.toLowerCase());
		}
	}
	return written.length;
}

it('renders triangle regions through shared gradient stops and captures immutable print paint', async () => {
	const zip = await JSZip.loadAsync(await createVsdxFixture('Regions'));
	zip.file(
		'visio/pages/page1.xml',
		(await zip.file('visio/pages/page1.xml')!.async('string')).replace(
			'<Text>',
			'<Cell N="FillPattern" V="35"/><Cell N="FillForegnd" V="#ff0000"/><Cell N="FillBkgnd" V="#0000ff"/><Text>',
		),
	);
	const document = await parseVsdx(await zip.generateAsync({ type: 'uint8array' }));
	const live = renderPage(document, document.pages[0]!);
	expect(live.svg.querySelectorAll('pattern path')).toHaveLength(4);
	// The blend of two opaque colors is sampled once for all four.
	expect(live.svg.querySelectorAll('linearGradient')).toHaveLength(5);
	const lists = [...live.svg.querySelectorAll('linearGradient')].filter(
		(list) => list.children.length,
	);
	expect(lists).toHaveLength(1);
	expectSameBlend(lists[0]!, document.pages[0]!.shapes[0]!.style.fillGradient!);
	// The tile fills the box of the outline wherever that is: no turn about the origin of the page.
	expect(live.svg.querySelector('pattern')!.hasAttribute('patternTransform')).toBe(false);
	expect(live.svg.querySelectorAll('pattern path')[2]!.getAttribute('d')).toBe(
		'M 0.5 0.5 L 0 1 L 1 1 z',
	);
	const snapshot = createPrintSnapshot(document, { pageIndices: [0] });
	const paint = document.pages[0]!.shapes[0]!.style.fillGradient!;
	if (paint.type !== 'regions') throw new Error('Expected region fill.');
	const [red] = visioRenderedGradientStops(paint);
	paint.stops[0]!.color = '#00ff00';
	const [green] = visioRenderedGradientStops(paint);
	expect(snapshot.pages[0]!.svg).toContain(red!.color);
	expect(snapshot.pages[0]!.svg).not.toContain(green!.color);
	live.dispose();
});

it('exports triangle regions as clipped axial shadings, not a picture of the page', async () => {
	const document = await parseVsdx(await createVsdxFixture('Regions'));
	for (const gradient of [centreGradient(), outlineGradient()]) {
		const { style } = document.pages[0]!.shapes[0]!;
		style.fillGradient = gradient;
		style.lineGradient = gradient;
		const { svg, width, height } = exportPageSvg(document, 0);
		const parsed = new DOMParser().parseFromString(svg, 'image/svg+xml').documentElement;
		const { page, fallback, degraded } = convertSvgPage(
			parsed,
			width,
			height,
			new Map(),
			undefined,
			undefined,
			await loadSvgRegions(parsed),
		);
		expect([fallback, degraded]).toEqual([[], []]);
		expect(page!.shadings.size).toBe(4);
		expect([...page!.shadings.values()].every(({ kind }) => kind === 'axial')).toBe(true);
		expect(
			[...page!.patterns.values()].map((pattern) =>
				'tile' in pattern ? pattern.tile.shadings.size : 0,
			),
		).toEqual([4]);
	}
});

it('shares normalized radial stops between live, export and immutable print snapshots', async () => {
	const document = await parseVsdx(await createVsdxFixture('Radial'));
	const paint = document.pages[0]!.shapes[0]!.style;
	paint.fillOpacity = 1;
	paint.fillGradient = {
		type: 'radial',
		center: [0, 1],
		radius: 1.4,
		stops: [
			{ offset: 0, color: '#ff0000', opacity: 0.8 },
			{ offset: 1, color: '#0000ff', opacity: 0.5 },
		],
	};
	const live = renderPage(document, document.pages[0]!);
	const gradient = live.svg.querySelector('radialGradient')!;
	expect(gradient.getAttribute('gradientUnits')).toBe('objectBoundingBox');
	expect(gradient.getAttribute('cx')).toBe('0');
	expect(gradient.getAttribute('cy')).toBe('1');
	expect(gradient.getAttribute('r')).toBe('1.4');
	expect(
		[...gradient.querySelectorAll('stop')].map((stop) => stop.getAttribute('stop-opacity')),
	).toEqual(['0.8', '0.5']);
	const exported = exportPageSvg(document).svg;
	const snapshot = createPrintSnapshot(document, { pageIndices: [0] });
	paint.fillGradient.radius = 0.73;
	for (const source of [exported, snapshot.pages[0]!.svg]) {
		expect(source).toContain('radialGradient');
		expect(source).toContain('r="1.4"');
		expect(source).toContain('stop-opacity="0.8"');
	}
	live.dispose();
});

it('keeps the native pattern tile, its alpha and selectable text on a vector PDF page', async () => {
	const zip = await JSZip.loadAsync(await createVsdxFixture('Hatch'));
	const path = 'visio/pages/page1.xml';
	const xml = await zip.file(path)!.async('string');
	zip.file(
		path,
		xml.replace(
			'<Text>',
			'<Cell N="FillPattern" V="2"/><Cell N="FillForegnd" V="#ff0000"/><Cell N="FillBkgnd" V="#0000ff"/><Cell N="FillBkgndTrans" V="0.5"/><Text>',
		),
	);
	const model = await parseVsdx(await zip.generateAsync({ type: 'uint8array' }));
	const exported = exportPageSvg(model);
	const root = new DOMParser().parseFromString(exported.svg, 'image/svg+xml').documentElement;
	const [href] = collectSvgImages(root);
	const image = pdfPictureResource(model.pages[0]!.shapes[0]!.style.fillPattern!.bytes)!;
	const convert = (images: Map<string, typeof image>) =>
		convertSvgPage(root, exported.width, exported.height, images);
	expect(convert(new Map()).fallback[0]).toContain('picture that could not be decoded');
	const result = convert(new Map([[href!, image]]));
	expect(result.fallback).toEqual([]);
	expect(result.page!.content).toContain('/Pattern cs /P0 scn');
	expect(result.page!.content).toContain('(Hatch) Tj');
	const text = new TextDecoder('latin1').decode(buildVectorPdf([result.page!]));
	expect(text).toContain('/PatternType 1');
	expect(text).toContain('/Matrix [6 0 0 -6 ');
	expect(text).toMatch(/\/XObject << \/Im0 \d+ 0 R/);
	expect(text).toContain('/Subtype /Image /Width 8 /Height 8');
	expect(text).toMatch(/\/SMask \d+ 0 R/);
});

it('shares bounded pattern resources between live rendering, portable exports and snapshots', async () => {
	const zip = await JSZip.loadAsync(await createVsdxFixture('Pattern'));
	const page = await zip.file('visio/pages/page1.xml')!.async('string');
	zip.file(
		'visio/pages/page1.xml',
		page.replace(
			'<Text>',
			'<Cell N="FillPattern" V="2"/><Cell N="FillForegnd" V="#ff0000"/><Cell N="FillBkgnd" V="#0000ff"/><Text>',
		),
	);
	const document = await parseVsdx(await zip.generateAsync({ type: 'uint8array' }));
	const tile = document.pages[0]!.shapes[0]!.style.fillPattern!;
	expect(tile).toBeDefined();
	const live = renderPage(document, document.pages[0]!);
	expect(live.svg.querySelector('pattern image')!.getAttribute('href')).toMatch(/^blob:/);
	expect(live.svg.querySelector('path')!.getAttribute('shape-rendering')).toBe('crispEdges');
	const output = exportPageSvg(document);
	expect(output.svg).toContain('data:image/png;base64,');
	expect(output.svg).toContain('patternUnits="userSpaceOnUse"');
	expect(output.svg).not.toContain('blob:');
	const snapshot = copySnapshotScene(document);
	const copied = snapshot.pages[0]!.shapes[0]!.style.fillPattern!;
	expect(copied.bytes).toEqual(tile.bytes);
	expect(copied.bytes).not.toBe(tile.bytes);
	tile.width = 0;
	expect(() => assertViewableDocument(document)).toThrow('fill pattern width');
	tile.width = 1 / 12;
	tile.bytes[0] = 0;
	expect(() => assertViewableDocument(document)).toThrow();
	assertViewableDocument(snapshot);
	live.dispose();
});

it('writes a gradient between two equal colors with its two ends only', async () => {
	const document = await parseVsdx(await createVsdxFixture('Flat'));
	const paint: VisioFillGradient = {
		type: 'linear',
		start: [0, 0],
		end: [1, 0],
		interpolation: 'sigma-gamma22',
		stops: [
			{ offset: 0, color: '#c0c0c0', opacity: 1 },
			{ offset: 1, color: '#c0c0c0', opacity: 1 },
		],
	};
	document.pages[0]!.shapes[0]!.style.fillGradient = paint;
	const view = renderPage(document, document.pages[0]!);
	const list = [...view.svg.querySelectorAll('linearGradient')].find(
		(item) => item.children.length,
	)!;
	expect(expectSameBlend(list, paint)).toBe(2);
	view.dispose();
});
