import { describe, it, expect } from 'vitest';

import type { PptxElement, PptxSmartArtDrawingShape } from '../../types';
import {
	buildFabricatedDrawingXml,
	smartArtElementsToDrawingShapes,
} from './smartart-fabrication-drawing';

const GUIDS = [
	'{11111111-1111-1111-1111-111111111111}',
	'{22222222-2222-2222-2222-222222222222}',
	'{33333333-3333-3333-3333-333333333333}',
];

const SHAPES: PptxSmartArtDrawingShape[] = [
	{ id: 'engine-n1', shapeType: 'triangle', x: 250, y: 40, width: 100, height: 90, text: 'Top' },
	{ id: 'engine-n2', shapeType: 'trapezoid', x: 200, y: 140, width: 200, height: 90, text: 'Mid' },
	{ id: 'engine-n3', shapeType: 'trapezoid', x: 150, y: 240, width: 300, height: 90 },
];

describe('buildFabricatedDrawingXml', () => {
	it('returns undefined when there are no shapes', () => {
		expect(buildFabricatedDrawingXml(undefined, GUIDS)).toBeUndefined();
		expect(buildFabricatedDrawingXml([], GUIDS)).toBeUndefined();
	});

	it('leaves out a shape without a presentation point', () => {
		const xml = buildFabricatedDrawingXml(SHAPES, [GUIDS[0], undefined, GUIDS[2]])!;
		expect(xml.match(/<dsp:sp modelId="[^"]*"/gu)).toEqual(
			[GUIDS[0], GUIDS[2]].map((id) => `<dsp:sp modelId="${id}"`),
		);
		expect(buildFabricatedDrawingXml(SHAPES, [])).toBeUndefined();
	});

	it('serializes each shape with its own preset geometry', () => {
		const xml = buildFabricatedDrawingXml(SHAPES, GUIDS)!;
		expect(xml).toContain('prst="triangle"');
		expect(xml).toContain('prst="trapezoid"');
		expect(xml).not.toContain('prst="roundRect"');
		expect(xml.match(/<dsp:sp\b/gu) || []).toHaveLength(3);
	});

	it('keeps preset adjustments and a solid fill alpha', () => {
		const xml = buildFabricatedDrawingXml(
			[
				{ ...SHAPES[1]!, shapeAdjustments: { adj: 95238 } },
				{ ...SHAPES[2]!, fillColor: '#156082', fillOpacity: 0.5 },
			],
			GUIDS,
		)!;
		expect(xml).toContain('<a:avLst><a:gd name="adj" fmla="val 95238"/></a:avLst>');
		expect(xml).toMatch(
			/<a:solidFill><a:srgbClr[^>]*val="156082"[^>]*><a:alpha val="50000"\/><\/a:srgbClr><\/a:solidFill>/,
		);
	});

	it('writes the presentation point of each shape as its model id', () => {
		const xml = buildFabricatedDrawingXml(SHAPES, GUIDS)!;
		expect(xml).toContain('modelId="{11111111-1111-1111-1111-111111111111}"');
		expect(xml).toContain('modelId="{22222222-2222-2222-2222-222222222222}"');
		expect(xml).toContain('modelId="{33333333-3333-3333-3333-333333333333}"');
	});

	it('converts EMU-pixel coordinates to whole EMU', () => {
		const xml = buildFabricatedDrawingXml([SHAPES[0]!], GUIDS)!;
		// 250px * 9525 = 2381250, 40px * 9525 = 381000
		expect(xml).toContain('<a:off x="2381250" y="381000"/>');
		expect(xml).toContain('<a:ext cx="952500" cy="857250"/>');
		expect(xml).toContain('<dsp:txXfrm>');
	});

	it('serializes cached shape rotation and skew transforms', () => {
		const xml = buildFabricatedDrawingXml(
			[
				{
					...SHAPES[0]!,
					rotation: 15,
					skewX: 10,
					skewY: -5,
				},
			],
			GUIDS,
		)!;
		expect(xml).toContain('<a:xfrm rot="900000" skewX="600000" skewY="-300000">');
	});

	it('escapes shape text', () => {
		const xml = buildFabricatedDrawingXml(
			[{ id: 'engine-n1', shapeType: 'rect', x: 0, y: 0, width: 10, height: 10, text: 'A & <B>' }],
			GUIDS,
		)!;
		expect(xml).toContain('A &amp; &lt;B&gt;');
	});

	it('writes no text body, not even an empty one, for a shape without words', () => {
		// Measured: PowerPoint drops the whole drawing when the background of a hierarchy item has one.
		const box = { shapeType: 'roundRect', x: 0, y: 0, width: 100, height: 50 };
		const xml = buildFabricatedDrawingXml(
			[
				{ ...box, id: 'background', text: '' },
				{ ...box, id: 'cleared', text: '', textSegments: [{ text: 'old', style: {} }] },
				{ ...box, id: 'text', text: 'Boss' },
			],
			GUIDS,
		)!;
		expect(xml.match(/<dsp:txBody>/gu)).toHaveLength(1);
		expect(xml.match(/<dsp:txXfrm/gu)).toHaveLength(1);
		expect(xml).toMatch(/modelId="\{33333333[^"]*">(?:(?!<\/dsp:sp>).)*<dsp:txBody>/u);
	});

	it('defaults missing geometry to rect', () => {
		const xml = buildFabricatedDrawingXml([{ id: 'x', x: 0, y: 0, width: 10, height: 10 }], GUIDS)!;
		expect(xml).toContain('prst="rect"');
	});

	it('serializes structured custom geometry instead of a rectangle', () => {
		const xml = buildFabricatedDrawingXml(
			[
				{
					id: 'engine-n1',
					shapeType: 'custom',
					x: 0,
					y: 0,
					width: 100,
					height: 100,
					customGeometryPaths: [
						{
							width: 100,
							height: 100,
							segments: [
								{ type: 'moveTo', pt: { x: 100, y: 50 } },
								{ type: 'arcTo', wR: 50, hR: 50, stAng: 0, swAng: 10800000 },
							],
						},
					],
				},
			],
			GUIDS,
		)!;
		expect(xml).toContain('<a:custGeom>');
		expect(xml).toContain('<a:arcTo wR="50" hR="50" stAng="0" swAng="10800000"/>');
		expect(xml).not.toContain('<a:prstGeom');
	});

	it('writes the label colour of each shape where it is read back from', () => {
		const box = { shapeType: 'rect', x: 0, y: 0, width: 100, height: 50, text: 'A' };
		const fontRefs = (shapes: Parameters<typeof buildFabricatedDrawingXml>[0]) =>
			[
				...buildFabricatedDrawingXml(shapes, ['{1}', '{2}', '{3}', '{4}'])!.matchAll(
					/<a:fontRef idx="minor">(.*?)<\/a:fontRef>/gu,
				),
			].map((match) => match[1]);
		expect(
			fontRefs([
				{ ...box, id: 'dark words', fillColor: '#FFFFFF', fontColor: '#000000' },
				{ ...box, id: 'light words', fillColor: '#156082', fontColor: '#FFFFFF' },
				{ ...box, id: 'no colour on a light fill', fillColor: '#FFFFFF' },
				{ ...box, id: 'no colour on the accent of the style' },
			]),
		).toEqual([
			'<a:srgbClr val="000000"/>',
			'<a:schemeClr val="lt1"/>',
			'',
			'<a:schemeClr val="lt1"/>',
		]);
	});
});

describe('smartArtElementsToDrawingShapes', () => {
	it('maps shape elements and skips connectors', () => {
		const elements: PptxElement[] = [
			{
				id: 's1',
				type: 'shape',
				x: 10,
				y: 20,
				width: 100,
				height: 50,
				shapeType: 'ellipse',
				shapeStyle: { fillColor: '#123456', strokeColor: '#654321', strokeWidth: 2 },
				text: 'Hi',
				textStyle: { fontSize: 12, color: '#FFFFFF' },
			} as unknown as PptxElement,
			{ id: 'c1', type: 'connector', x: 0, y: 0, width: 1, height: 1 } as unknown as PptxElement,
		];
		const shapes = smartArtElementsToDrawingShapes(elements);
		expect(shapes).toHaveLength(1);
		expect(shapes[0]).toStrictEqual({
			id: 's1',
			shapeType: 'ellipse',
			x: 10,
			y: 20,
			width: 100,
			height: 50,
			rotation: undefined,
			skewX: undefined,
			skewY: undefined,
			fillColor: '#123456',
			strokeColor: '#654321',
			strokeWidth: 2,
			text: 'Hi',
			fontSize: 12,
			fontColor: '#FFFFFF',
		});
	});

	it('carries fill opacity and preset adjustments back onto the drawing shape', () => {
		const [shape] = smartArtElementsToDrawingShapes([
			{
				id: 's1',
				type: 'shape',
				x: 0,
				y: 0,
				width: 100,
				height: 50,
				shapeType: 'trapezoid',
				shapeAdjustments: { adj: 95238 },
				shapeStyle: { fillColor: '#156082', fillOpacity: 0.5 },
			} as unknown as PptxElement,
		]);
		expect(shape?.fillOpacity).toBe(0.5);
		expect(shape?.shapeAdjustments).toStrictEqual({ adj: 95238 });
	});

	it('returns an empty array for missing or empty input', () => {
		expect(smartArtElementsToDrawingShapes(undefined)).toStrictEqual([]);
		expect(smartArtElementsToDrawingShapes([])).toStrictEqual([]);
	});
});
