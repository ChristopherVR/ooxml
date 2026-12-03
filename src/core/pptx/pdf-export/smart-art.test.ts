import { readFile } from 'node:fs/promises';
import { expect, it } from 'vitest';

import { openPdf } from '../../pdf';
import { PptxHandler } from '../index';
import { SvgExporter } from '../converter';
import { drawingTextBodyXml } from '../core/core/runtime/smartart-fabrication-text';
import { relayoutSmartArt } from '../core/utils/smartart-relayout';
import { exportPptxPdf } from './index';

it('keeps folded SmartArt paragraphs anchored and spaced after regenerating the drawing', async () => {
	const source = await readFile(
		new URL('../__tests__/fixtures/smartart-gallery/basic-block-list--hier5.pptx', import.meta.url),
	);
	const handler = new PptxHandler();
	try {
		const deck = await handler.load(new Uint8Array(source).buffer);
		const art = deck.slides[0]?.elements.find((element) => element.type === 'smartArt');
		const model = art?.smartArtData;
		if (!art || !model) throw new Error('Expected the Basic Block List');
		const renderLabels = async () => {
			const { bytes } = await exportPptxPdf(deck);
			return (await (await openPdf(bytes)).page(0)).spans.slice(0, 2);
		};
		const [cachedRoot, cachedChild] = await renderLabels();
		model.drawingShapes = undefined;
		const [root, child] = await renderLabels();
		expect(root?.text).toBe('Node One');
		expect(child?.text).toBe('•Node Two has a longer label');
		expect(root?.y).toBeCloseTo(143.28, 1);
		expect(root?.x).toBeCloseTo(cachedRoot?.x ?? 0, 0);
		const cachedPitch = (cachedChild?.y ?? 0) - (cachedRoot?.y ?? 0);
		expect(cachedPitch).toBeGreaterThan(60);
		expect((child?.y ?? 0) - (root?.y ?? 0)).toBeCloseTo(cachedPitch, 0);
		const panel = relayoutSmartArt(model, art.width, art.height).find((s) =>
			s.text?.startsWith('Node One\n'),
		);
		if (!panel) throw new Error('Expected a regenerated folded panel');
		const xml = drawingTextBodyXml(panel);
		expect(xml).toContain('anchor="t" lIns="182880"');
		expect(xml).toContain('<a:lnSpc><a:spcPct val="90000"/></a:lnSpc>');
		expect(xml).toContain('<a:spcAft><a:spcPts val="2051"/></a:spcAft>');
	} finally {
		handler.dispose();
	}
});

it('preserves cached SmartArt arrows, rounded panels, connectors and trapezoids in the PDF', async () => {
	const source = await readFile(
		new URL('../__tests__/fixtures/corpus/smartart-chart-table-mix.pptx', import.meta.url),
	);
	const deck = await new PptxHandler().load(new Uint8Array(source).buffer);
	const { bytes, report } = await exportPptxPdf(deck, { slides: [1, 2, 3, 4] });
	const pdf = await openPdf(bytes);
	expect(report.omitted).toEqual([]);

	const process = await pdf.page(0);
	const arrows = process.paths?.filter((path) => path.fill === '#aab6c1');
	expect(arrows).toHaveLength(2);
	expect(arrows?.map((path) => path.segments.map(({ op }) => op).join(''))).toEqual([
		'MLLLLLLZ',
		'MLLLLLLZ',
	]);
	const panels = process.paths?.filter((path) => path.fill === '#156082');
	expect(panels).toHaveLength(3);
	expect(panels?.map((path) => path.lineWidth)).toEqual([1.5, 1.5, 1.5]);
	expect(panels?.every((path) => path.segments.some(({ op }) => op === 'C'))).toBe(true);

	const cycle = await pdf.page(1);
	expect(cycle.paths?.filter((path) => path.fill === '#aab6c1')).toHaveLength(5);

	const hierarchy = await pdf.page(2);
	const connectors = hierarchy.rules.filter((rule) => rule.kind === 'line' && rule.stroked);
	expect(connectors).toHaveLength(13);
	expect(connectors.every(({ filled, lineWidth }) => !filled && lineWidth === 1.5)).toBe(true);
	expect(hierarchy.spans.map(({ text, color }) => [text, color])).toEqual(
		// Native PowerPoint writes these implicit dark labels as pure black.
		['CEO', 'VP Eng', 'VP Sales', 'Team A', 'Team B'].map((label) => [label, '#000000']),
	);

	const stack = await pdf.page(3);
	expect(stack.paths?.filter((path) => path.fill === '#156082')).toHaveLength(3);
	expect(stack.spans.map(({ text }) => text)).toEqual(['Vision', 'Strategy', 'Execution']);
	// Baselines in the native PowerPoint PDF for the same four source slide parts.
	const nativeLabels = [
		[process, [188.38, 188.38, 188.38]],
		[cycle, [135.1, 268.34, 483.94, 483.94]],
		[hierarchy, [122.98, 301.58, 480.19, 480.19, 301.58]],
		[stack, [130.78, 297.48, 464.18]],
	] as const;
	for (const [page, native] of nativeLabels) {
		expect(page.spans).toHaveLength(native.length);
		for (const [index, baseline] of native.entries())
			expect(Math.abs((page.spans[index]?.y ?? 0) - baseline)).toBeLessThan(0.25);
	}
});

it('shades cached SmartArt gradients as vector fills and uses their stops for label contrast', async () => {
	const source = await readFile(
		new URL('../__tests__/fixtures/corpus/smartart-chart-table-mix.pptx', import.meta.url),
	);
	const deck = await new PptxHandler().load(new Uint8Array(source).buffer);
	const art = deck.slides[1]!.elements.find((element) => element.type === 'smartArt');
	const panel = art?.smartArtData?.drawingShapes?.find((shape) => shape.text === 'Discover');
	if (!panel) throw new Error('Expected the Discover panel');
	panel.fontColor = undefined;
	panel.fillGradientStops = [
		{ position: 0, color: '#ffeedd' },
		{ position: 100, color: '#ffffff' },
	];
	const { bytes, report } = await exportPptxPdf(deck, { slides: [1] });
	expect(report.omitted).toEqual([]);
	expect(new TextDecoder().decode(bytes)).toContain('/ShadingType 2');
	const spans = (await (await openPdf(bytes)).page(0)).spans;
	expect(spans.find(({ text }) => text === 'Discover')?.color).toBe('#000000');
	const svg = SvgExporter.exportSlide(deck.slides[1]!, deck.width, deck.height, {
		wrapSmartArtLabels: true,
		measureText: (text) => text.length * 35,
	});
	expect(svg).toContain('>Discove</text>');
	expect(svg).toContain('>r</text>');
});

it('reports 3-D SmartArt styling while keeping its labels selectable', async () => {
	const source = await readFile(
		new URL('../__tests__/fixtures/e2e/three-d-parity/three-d-smartart.pptx', import.meta.url),
	);
	const deck = await new PptxHandler().load(new Uint8Array(source).buffer);
	const withDepth = deck.slides.findIndex((slide) =>
		slide.elements.some(
			(element) =>
				element.type === 'smartArt' &&
				element.smartArtData?.drawingShapes?.some(({ shape3d }) => shape3d),
		),
	);
	expect(withDepth).toBeGreaterThanOrEqual(0);
	const { bytes, report } = await exportPptxPdf(deck, { slides: [withDepth] });
	expect(report.notes).toContain('3-D SmartArt is drawn flat without its lighting or perspective.');
	expect((await (await openPdf(bytes)).page(0)).spans.some(({ text }) => text === 'Alpha')).toBe(
		true,
	);
});
