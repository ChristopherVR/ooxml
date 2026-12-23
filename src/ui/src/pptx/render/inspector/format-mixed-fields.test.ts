import type { PptxElement, TablePptxElement } from 'ooxml-core/pptx';
import { describe, expect, it } from 'vitest';

import { planFormatFanOut } from './format-fan-out';
import { formatMixedFieldPatch, formatMixedFields, formatMixedProps } from './format-mixed-fields';
import type { FormatSectionId } from './format-sections';
import { TABLE_TEXT_SECTIONS } from './table-text-fields';
import { tableTextStyleOf } from './table-text-style';
import { inspectorFieldPatch } from './inspector-field-model';

const t = (key: string) => key;
const box = { x: 0, y: 0, width: 100, height: 50 };
const shape = (id: string, rest: object = {}) =>
	({ id, type: 'shape', shapeType: 'rect', ...box, ...rest }) as unknown as PptxElement;
const table = (id: string, size: number) =>
	({
		id,
		type: 'table',
		...box,
		tableData: {
			columnWidths: [0.5, 0.5],
			rows: [
				{
					cells: ['a', 'b'].map((text) => ({
						text,
						style: { fontSize: size },
						textRuns: [{ text, fontSize: size }],
					})),
				},
			],
		},
	}) as unknown as TablePptxElement;

const ids = (selection: PptxElement[], section: FormatSectionId) =>
	formatMixedFields(selection, section, t).map((field) => field.id);

/** The selection after `field` of `section` was given to all of it. */
function applied(selection: PptxElement[], section: FormatSectionId, field: string) {
	const patch = formatMixedFieldPatch(selection, section, field)!;
	const others = planFormatFanOut(selection[0]!, patch, selection);
	return selection.map((element, index) => ({
		...element,
		...(index === 0 ? patch : others.find((entry) => entry.id === element.id)?.patch),
	})) as PptxElement[];
}

describe('mixed fields of a multi-selection', () => {
	it('lists only the fields that differ, and none for one element', () => {
		const a = shape('a', { shapeStyle: { strokeColor: '#ff0000', strokeWidth: 2 } });
		const b = shape('b', { shapeStyle: { strokeColor: '#ff0000', strokeWidth: 5 } });
		expect(ids([a, b], 'outline')).toEqual(['strokeWidth']);
		expect(ids([a], 'outline')).toEqual([]);
		expect(formatMixedProps([a, b], 'fill', t)).toMatchObject({ mixed: false, mixedFields: [] });
	});

	it("gives the primary's value to the others, which then agree", () => {
		const a = shape('a', {
			rotation: 30,
			shapeStyle: { strokeColor: '#ff0000', strokeWidth: 2, glowColor: '#00ff00', glowRadius: 4 },
		});
		const b = shape('b', { width: 300, shapeStyle: { strokeColor: '#0000ff', strokeWidth: 5 } });
		for (const [section, fields] of [
			['outline', ['strokeColor', 'strokeWidth']],
			['effects', ['glow']],
			['arrange', ['width', 'rotation']],
		] as const) {
			expect(ids([a, b], section)).toEqual(fields);
			let selection = [a, b];
			for (const field of fields) selection = applied(selection, section, field);
			expect(ids(selection, section)).toEqual([]);
			expect(selection[0]).toMatchObject(a);
		}
	});

	it('replaces a gradient by a solid fill and keeps the transparency of each', () => {
		const a = shape('a', { shapeStyle: { fillMode: 'solid', fillColor: '#ff0000' } });
		const b = shape('b', {
			shapeStyle: {
				fillMode: 'gradient',
				fillGradientStops: [{ color: '#111111', position: 0 }],
				fillOpacity: 0.5,
			},
		});
		const [, next] = applied([a, b], 'fill', 'fill');
		expect(next).toMatchObject({
			shapeStyle: { fillMode: 'solid', fillColor: '#ff0000', fillOpacity: 0.5 },
		});
		expect(ids([a, next!], 'fill')).toEqual(['fillOpacity']);
	});

	it('offers no action where the primary has no value that can travel', () => {
		const picture = shape('a', { shapeStyle: { fillMode: 'image', fillImageUrl: 'blob:1' } });
		const solid = shape('b', { shapeStyle: { fillMode: 'solid', fillColor: '#ff0000' } });
		expect(formatMixedFields([picture, solid], 'fill', t)).toEqual([
			{ id: 'fill', label: 'pptx.inspector.fill' },
		]);
		expect(formatMixedFieldPatch([picture, solid], 'fill', 'fill')).toBeUndefined();
		const group = { id: 'g', type: 'group', ...box, width: 10 } as unknown as PptxElement;
		const [width] = formatMixedFields([solid, group], 'arrange', t).filter(
			(field) => field.id === 'width',
		);
		expect(width).toEqual({ id: 'width', label: 'pptx.arrange.width' });
	});

	it('compares and copies picture effects and crop', () => {
		const picture = (id: string, rest: object) =>
			({ id, type: 'image', ...box, ...rest }) as unknown as PptxElement;
		const a = picture('a', { cropLeft: 0.1, imageEffects: { brightness: 20 } });
		const b = picture('b', { cropTop: 0.2, imageEffects: { contrast: 5 } });
		expect(ids([a, b], 'picture')).toEqual(['brightness', 'contrast', 'crop']);
		const [, cropped] = applied([a, b], 'picture', 'crop');
		expect(cropped).toMatchObject({ cropLeft: 0.1, cropTop: undefined });
		const [, bright] = applied([a, b], 'picture', 'brightness');
		expect(bright).toMatchObject({ imageEffects: { brightness: 20, contrast: 5 } });
	});
});

describe('the whole-table Font section', () => {
	it('formats every run of every cell, and of a text box and table selected with it', () => {
		const first = table('t1', 18);
		const second = table('t2', 12);
		const text = shape('s', { textStyle: { fontSize: 10 }, text: 'x' });
		const patch = inspectorFieldPatch<PptxElement, Partial<PptxElement>>(
			TABLE_TEXT_SECTIONS.font,
			'tableTextFont',
			'fontSize',
			first,
			'24',
		)!;
		const sizes = (value: Partial<PptxElement>) =>
			(value as TablePptxElement).tableData!.rows[0]!.cells.map(
				(cell) => cell.textRuns![0]!.fontSize,
			);
		expect(sizes(patch)).toEqual([24, 24]);
		const others = planFormatFanOut(first, patch, [first, second, text]);
		expect(sizes(others[0]!.patch)).toEqual([24, 24]);
		// Points in a cell, model pixels in a text box.
		expect(others[1]!.patch).toMatchObject({ textStyle: { fontSize: 32 } });
		expect(ids([first, second], 'font')).toEqual(['fontSize']);
	});

	it('keeps a theme colour a theme colour between a text box and a table, both ways', () => {
		const colorRef = { scheme: 'accent1' } as const;
		const run = (color: string, ref?: object) => ({
			text: 'x',
			style: { color, ...(ref && { colorRef: ref }) },
		});
		const text = shape('s', {
			text: 'x',
			textStyle: { color: '#4472c4', colorRef },
			textSegments: [run('#4472c4', colorRef)],
		});
		const plain = table('t', 12);
		const [, themed] = applied([text, plain], 'font', 'color');
		const cells = (themed as TablePptxElement).tableData!.rows[0]!.cells;
		expect(cells.map((cell) => cell.style)).toEqual(
			cells.map(() => expect.objectContaining({ color: '#4472c4', colorRef })),
		);
		expect(tableTextStyleOf(themed!)).toMatchObject({ color: '#4472c4', colorRef });

		const fixed = shape('f', {
			text: 'x',
			textStyle: { color: '#ff0000' },
			textSegments: [run('#ff0000')],
		});
		const [, box] = applied([themed!, fixed], 'font', 'color');
		expect(box).toMatchObject({
			textStyle: { color: '#4472c4', colorRef },
			textSegments: [{ style: { color: '#4472c4', colorRef } }],
		});
		// A fixed colour takes the link away again.
		const [, unlinked] = applied([fixed, themed!], 'font', 'color');
		expect(tableTextStyleOf(unlinked!)).toMatchObject({ color: '#ff0000', colorRef: undefined });
	});
});

describe('fields added to Apply to all', () => {
	const segments = (text: string, paragraphProperties: object) => [
		{ text, style: {}, paragraphProperties },
	];

	it('evens out a gradient line, its caps and joins', () => {
		const stops = [
			{ color: '#111111', position: 0 },
			{ color: '#222222', position: 100 },
		];
		const a = shape('a', {
			shapeStyle: {
				strokeFillMode: 'gradient',
				strokeGradientStops: stops,
				strokeGradientXml: { 'a:gsLst': {} },
				strokeWidth: 2,
				lineCap: 'rnd',
			},
		});
		const b = shape('b', {
			shapeStyle: { strokeColor: '#ff0000', strokeWidth: 2, lineJoin: 'miter' },
		});
		expect(ids([a, b], 'outline')).toEqual(['strokeColor', 'lineJoin', 'lineCap']);
		let selection = [a, b];
		for (const field of ['strokeColor', 'lineJoin', 'lineCap']) {
			selection = applied(selection, 'outline', field);
		}
		expect(ids(selection, 'outline')).toEqual([]);
		expect(selection[1]).toMatchObject({
			shapeStyle: { strokeFillMode: 'gradient', strokeGradientXml: { 'a:gsLst': {} } },
		});
	});

	it('gives indents and spacing to text boxes and to every cell of a table', () => {
		const a = shape('a', {
			text: 'A',
			textStyle: { paragraphMarginLeft: 24, paragraphSpacingAfter: 6 },
			textSegments: segments('A', {}),
		});
		const b = shape('b', {
			text: 'B',
			textStyle: {},
			textSegments: segments('B', { paragraphMarginLeft: 48 }),
		});
		expect(ids([a, b], 'paragraph')).toEqual(
			expect.arrayContaining(['paragraphMarginLeft', 'paragraphSpacingAfter']),
		);
		const [, next] = applied([a, b], 'paragraph', 'paragraphMarginLeft');
		expect(next).toMatchObject({ textStyle: { paragraphMarginLeft: 24 } });
		const [, cells] = applied([a, table('t', 12)], 'paragraph', 'paragraphMarginLeft');
		expect(
			(cells as TablePptxElement).tableData!.rows[0]!.cells.map((cell) => cell.paragraphs),
		).toEqual([[{ paragraphMarginLeft: 24 }], [{ paragraphMarginLeft: 24 }]]);
		expect(ids([a, cells!], 'paragraph')).not.toContain('paragraphMarginLeft');
	});

	it('gives an artistic effect to the other pictures', () => {
		const picture = (id: string, imageEffects: object) =>
			({ id, type: 'picture', ...box, imageEffects }) as unknown as PptxElement;
		const a = picture('a', { artisticEffect: 'blur', artisticRadius: 20 });
		const b = picture('b', { brightness: 10 });
		expect(ids([a, b], 'picture')).toContain('artisticEffect');
		const [, next] = applied([a, b], 'picture', 'artisticEffect');
		expect(next).toMatchObject({
			imageEffects: { artisticEffect: 'blur', artisticRadius: 20, brightness: 10 },
		});
	});
});
