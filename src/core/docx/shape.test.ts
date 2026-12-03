import { describe, expect, it } from 'vitest';
import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import { loadDocx, saveDocx } from './index';
import type { DocumentModel, InlineImage, Paragraph } from './model';
import { expectParagraph } from './test-support/access';
import { newShape } from './shape-model';
import { SHAPE_PALETTE } from '../drawingml/shape-palette';
import { shapeSvg } from './shape-svg';
import { createDocument } from './model';
import { parseXml } from '../xml';

const fixture = new URL('./__fixtures__/shapes/shapes.docx', import.meta.url);
const load = async () => loadDocx(new Uint8Array(await readFile(fixture)));
const xmlOf = async (bytes: Uint8Array) =>
	(await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string')) as string;
const shapes = (paragraph: Paragraph): InlineImage[] =>
	paragraph.runs.flatMap((run) => (run.image?.shape ? [run.image] : []));

describe('shapes authored by Word', () => {
	it('reads preset geometry, fill, outline, text, size and floating position', async () => {
		const { model } = await load();
		const found = shapes(expectParagraph(model.blocks[0]));
		const byPreset = (preset: string) => found.find((image) => image.shape?.preset === preset)!;
		expect(found.map((image) => image.shape?.preset).sort()).toEqual([
			'ellipse',
			'line',
			'rect',
			'rightArrow',
		]);
		const rect = byPreset('rect');
		expect(rect.shape).toMatchObject({
			fill: { kind: 'solid', color: { kind: 'srgb', value: 'FF0000' } },
			line: { widthEmu: 38100 },
			text: ['Red box'],
			textEditable: true,
		});
		expect(rect).toMatchObject({ unsupported: 'Shape', anchored: true });
		expect(rect.widthPx).toBeCloseTo(1778000 / 9525);
		expect(rect.placement).toMatchObject({ wrap: 'none', relativeFromV: 'paragraph' });
		expect(byPreset('rightArrow').placement?.wrap).toBe('square');
		expect(byPreset('ellipse').shape?.fill).toEqual({ kind: 'none' });
	});

	it('keeps the drawings byte-for-byte when the paragraph text is edited', async () => {
		const loaded = await load();
		const paragraph = expectParagraph(loaded.model.blocks[0]);
		paragraph.runs[paragraph.runs.length - 1]!.text = 'Edited';
		const xml = await xmlOf(await loaded.save(loaded.model));
		expect(xml).toContain('<w:t>Edited</w:t>');
		expect(xml.match(/<mc:AlternateContent>/g)).toHaveLength(4);
		expect(xml).toContain('prst="rightArrow"');
		expect(xml).toContain('<v:rect');
	});

	it('rebuilds an edited shape in its mc:Choice and keeps its identity, style and fallback', async () => {
		const loaded = await load();
		const paragraph = expectParagraph(loaded.model.blocks[0]);
		const rect = shapes(paragraph).find((image) => image.shape?.preset === 'rect')!;
		const before = await xmlOf(await loaded.save(loaded.model));
		const docPr = /<wp:docPr id="(\d+)" name="Rectangle 1"/.exec(before)!;
		rect.shape = {
			...rect.shape!,
			preset: 'roundRect',
			fill: { kind: 'solid', color: { kind: 'srgb', value: '112233', transforms: [] } },
			text: ['Changed text'],
		};
		rect.widthPx = 200;
		rect.placement = { ...rect.placement!, wrap: 'topAndBottom', offsetXPx: 10 };
		const xml = await xmlOf(await loaded.save(loaded.model));
		expect(xml).toContain('prst="roundRect"');
		expect(xml).toContain('val="112233"');
		expect(xml).toContain('<w:t>Changed text</w:t>');
		expect(xml).toContain('<wp:wrapTopAndBottom/>');
		expect(xml).toContain(`<wp:docPr id="${docPr[1]}" name="Rectangle 1"`);
		expect(xml).toContain('<wp:posOffset>95250</wp:posOffset>');
		// The wrapper and the VML fallback stay; the fallback follows the resize (200px = 150pt).
		expect(xml).toContain('<v:rect');
		expect(xml).toContain('width:150pt;height:70pt');
		expect(xml).toContain('<w:t>Changed text</w:t>');
		expect(xml.match(/<mc:AlternateContent>/g)).toHaveLength(4);
		const reopened = await loadDocx(await loaded.save(loaded.model));
		const again = shapes(expectParagraph(reopened.model.blocks[0])).find(
			(image) => image.shape?.preset === 'roundRect',
		)!;
		expect(again).toMatchObject({
			widthPx: 200,
			placement: { wrap: 'topAndBottom', offsetXPx: 10 },
		});
	});
});

describe('new shapes', () => {
	const withShape = (image: InlineImage): DocumentModel => {
		const model = createDocument();
		model.blocks = [{ type: 'paragraph', id: 'p', runs: [{ text: 'Text ' }, { text: '', image }] }];
		return model;
	};

	it('round trips the signed effects on an inline group', async () => {
		const inlineEffectExtentPx = { left: 1, top: 2, right: -1, bottom: 3 };
		const bytes = await saveDocx(
			withShape({
				relId: '',
				partName: '',
				contentType: 'application/octet-stream',
				widthPx: 100,
				heightPx: 50,
				inlineEffectExtentPx,
				shape: {
					preset: 'group',
					groupChildren: [{ xPx: 0, yPx: 0, widthPx: 100, heightPx: 50, shape: newShape('rect') }],
				},
			}),
		);
		const { model } = await loadDocx(bytes);
		expect(shapes(expectParagraph(model.blocks[0]))[0]).toMatchObject({ inlineEffectExtentPx });
	});

	it('writes a floating shape with the default style and reads it back', async () => {
		const model = withShape({
			relId: '',
			partName: '',
			contentType: 'application/octet-stream',
			widthPx: 144,
			heightPx: 72,
			anchored: true,
			unsupported: 'Shape',
			placement: {
				wrap: 'none',
				relativeFrom: 'column',
				offsetXPx: 30,
				relativeFromV: 'paragraph',
				offsetYPx: 12,
				relativeSize: { width: { from: 'margin', fraction: 0.5 } },
				effectExtentPx: { left: 0, top: 0, right: 2, bottom: 0 },
			},
			shape: { ...newShape('rightArrow'), text: ['Go'] },
		});
		const bytes = await saveDocx(model);
		const xml = await xmlOf(bytes);
		expect(xml).toContain('<wp:anchor');
		expect(xml).toContain(
			'<wp:positionH relativeFrom="column"><wp:posOffset>285750</wp:posOffset>',
		);
		expect(xml).toContain(
			'<wp:positionV relativeFrom="paragraph"><wp:posOffset>114300</wp:posOffset>',
		);
		expect(xml).toContain('<wp:wrapNone/>');
		expect(xml).toContain('<wp:effectExtent l="0" t="0" r="19050" b="0"/>');
		const sizeNamespace = 'http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing';
		const compatibilityNamespace = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
		const size = parseXml(xml).getElementsByTagNameNS(sizeNamespace, 'sizeRelH')[0];
		expect(size?.getAttribute('relativeFrom')).toBe('margin');
		expect(size?.getAttributeNS(compatibilityNamespace, 'Ignorable')).toBe('wp14');
		expect(size?.getElementsByTagNameNS(sizeNamespace, 'pctWidth')[0]?.textContent).toBe('50000');
		expect(xml).toContain('<a:prstGeom prst="rightArrow">');
		expect(xml).toContain('<wps:style>');
		expect(xml).toContain('<w:t>Go</w:t>');
		expect(xml).not.toContain('<a:solidFill><a:srgbClr');
		const reopened = await loadDocx(bytes);
		const [shape] = shapes(expectParagraph(reopened.model.blocks[0]));
		expect(shape).toMatchObject({
			anchored: true,
			widthPx: 144,
			heightPx: 72,
			placement: {
				relativeSize: { width: { from: 'margin', fraction: 0.5 } },
				effectExtentPx: { left: 0, top: 0, right: 2, bottom: 0 },
			},
			shape: { preset: 'rightArrow', text: ['Go'], editable: true },
		});
	});

	it('writes explicit fill, outline and an inline shape', async () => {
		const model = withShape({
			relId: '',
			partName: '',
			contentType: 'application/octet-stream',
			widthPx: 96,
			heightPx: 96,
			unsupported: 'Shape',
			shape: {
				...newShape('ellipse'),
				fill: { kind: 'solid', color: { kind: 'srgb', value: 'FFFF00', transforms: [] } },
				line: { widthEmu: 28575, fill: { kind: 'none' } },
				text: ['Light'],
			},
		});
		const xml = await xmlOf(await saveDocx(model));
		expect(xml).toContain('<wp:inline');
		expect(xml).toContain('val="FFFF00"/>');
		expect(xml).toMatch(/<a:ln w="28575"><a:noFill\/><\/a:ln>/);
		// Text on a light explicit fill is black so it stays readable.
		expect(xml).toContain('<w:color w:val="000000"/>');
	});
});

describe('shape palette', () => {
	it('offers only presets that can be drawn, each once', () => {
		const presets = SHAPE_PALETTE.flatMap((group) => group.shapes.map((item) => item.preset));
		expect(new Set(presets).size).toBe(presets.length);
		for (const preset of presets)
			expect(shapeSvg(newShape(preset), 60, 40), preset).toContain('<path');
		expect(SHAPE_PALETTE.map((group) => group.name)).toEqual([
			'Lines',
			'Rectangles',
			'Basic Shapes',
			'Block Arrows',
			'Flowchart',
			'Callouts',
			'Stars and Banners',
		]);
	});
});

describe('shape drawing', () => {
	it('draws a rounded rectangle at the whole-twip extent Word uses for its outline', () => {
		const spec = newShape('roundRect');
		const path = (width: number, height: number) =>
			parseXml(shapeSvg(spec, width, height)!)
				.documentElement.getElementsByTagName('path')[0]
				?.getAttribute('d');
		expect(path(20.05, 25.06)).toBe(path(20, 25));
		expect(path(20.07, 25.07)).not.toBe(path(20, 25));
	});

	it('draws preset geometry with the default style, an explicit fill and text', () => {
		const plain = shapeSvg(newShape('rect'), 100, 50)!;
		expect(plain).toContain('fill="#4472C4"');
		expect(plain).toContain('stroke="#2F528F"');
		expect(plain).toContain('viewBox="0 0 100 50"');
		const custom = shapeSvg(
			{
				...newShape('roundRect'),
				fill: { kind: 'solid', color: { kind: 'srgb', value: '00FF00', transforms: [] } },
				line: { widthEmu: 19050, fill: { kind: 'none' } },
				text: ['Hello world'],
			},
			120,
			60,
		)!;
		expect(custom).toContain('fill="#00FF00"');
		expect(custom).toContain('stroke="none"');
		expect(custom).toContain('>Hello world<');
		expect(custom).toContain('fill="#000000"');
		expect(shapeSvg(newShape('notAShape'), 10, 10)).toBeUndefined();
	});

	it.each([
		['rect', 'round'],
		['rtTriangle', 'round'],
		['rightArrow', 'miter'],
		['chevron', 'miter'],
	])('paints the default join of %s as %s', (preset, join) => {
		expect(shapeSvg(newShape(preset), 80, 60)).toContain(`stroke-linejoin="${join}"`);
	});

	it('serializes shape text as text and uses the default color for malformed run paint', () => {
		const text = 'A < B & C > D';
		const svg = parseXml(
			shapeSvg(
				{
					...newShape('rect'),
					text: [text],
					textColor: '123456" data-extra="unexpected',
				},
				200,
				50,
			)!,
		).documentElement;
		const label = svg.getElementsByTagName('text')[0]!;
		expect(label.textContent).toBe(text);
		expect(label.getAttribute('fill')).toBe('#000000');
		expect(label.hasAttribute('data-extra')).toBe(false);
	});

	it('draws lines unfilled and every gallery family', () => {
		const line = shapeSvg(newShape('line'), 100, 40)!;
		expect(line).toContain('fill="none"');
		for (const preset of [
			'rect',
			'ellipse',
			'triangle',
			'rightArrow',
			'flowChartProcess',
			'flowChartDecision',
			'wedgeRectCallout',
			'star5',
			'straightConnector1',
		])
			expect(shapeSvg(newShape(preset), 80, 60), preset).toContain('<path');
	});
});

describe('shape svg of a zero-extent line', () => {
	it('keeps the line level and gives an effect filter a region in user space', () => {
		const spec = {
			...newShape('line'),
			effects: {
				effects: [
					{
						kind: 'outerShadow' as const,
						blurRadiusEmu: 38100,
						distanceEmu: 38100,
						directionAngle: 2700000,
						color: { kind: 'srgb' as const, value: '000000', transforms: [] },
					},
				],
			},
		};
		const svg = shapeSvg(spec as never, 100, 0)!;
		expect(svg).toContain('filterUnits="userSpaceOnUse"');
		expect(svg).toMatch(/<filter [^>]*height="400"/);
		expect(shapeSvg(newShape('line'), 100, 0)).not.toContain('filterUnits');
	});
});
