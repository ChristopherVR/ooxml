import type { ShapeStyle } from 'ooxml-core/pptx';
import { describe, expect, it } from 'vitest';

import { inspectorFieldPatch, resolveInspectorSections } from './inspector-field-model';
import { SHAPE_FILL_OPTIONS_SECTIONS } from './shape-fill-fields';
import { pictureFillModeChange } from './shape-fill-picture-fields';

const tiled: ShapeStyle = {
	fillMode: 'image',
	fillImageUrl: 'data:image/png;base64,AAAA',
	fillImageMode: 'tile',
	fillImageLayout: {
		tileOffsetX: 8,
		tileOffsetY: -4,
		tileScaleX: 0.5,
		tileScaleY: 2,
		tileAlignment: 'ctr',
		tileFlip: 'x',
	},
};

const values = (style: ShapeStyle) =>
	Object.fromEntries(
		resolveInspectorSections(SHAPE_FILL_OPTIONS_SECTIONS, style)[0]!.fields.map((f) => [
			f.id,
			f.value,
		]),
	);

const patch = (style: ShapeStyle, field: string, raw: string) =>
	inspectorFieldPatch(SHAPE_FILL_OPTIONS_SECTIONS, 'fillOptions', field, style, raw);

describe('picture fill fields', () => {
	it('shows the tile in points and percent', () => {
		expect(values(tiled)).toMatchObject({
			fillImageMode: 'tile',
			fillTileOffsetX: 6,
			fillTileOffsetY: -3,
			fillTileScaleX: 50,
			fillTileScaleY: 200,
			fillTileAlignment: 'ctr',
			fillTileMirror: 'x',
		});
	});

	it('writes each tile field into the layout, keeping the others', () => {
		expect(patch(tiled, 'fillTileOffsetX', '12')?.fillImageLayout).toMatchObject({
			tileOffsetX: 16,
			tileScaleX: 0.5,
		});
		expect(patch(tiled, 'fillTileScaleY', '150')?.fillImageLayout?.tileScaleY).toBe(1.5);
		expect(patch(tiled, 'fillTileScaleY', '0')?.fillImageLayout?.tileScaleY).toBe(0.01);
		expect(patch(tiled, 'fillTileAlignment', 'br')?.fillImageLayout?.tileAlignment).toBe('br');
		expect(patch(tiled, 'fillTileMirror', 'xy')?.fillImageLayout?.tileFlip).toBe('xy');
		expect(patch(tiled, 'fillTileMirror', 'bogus')?.fillImageLayout?.tileFlip).toBe('none');
	});

	it('shows and writes the stretch offsets of a stretched picture', () => {
		const stretched: ShapeStyle = {
			fillMode: 'image',
			fillImageMode: 'stretch',
			fillImageLayout: { fillRectLeft: 0.1, fillRectBottom: -0.25 },
		};
		expect(values(stretched)).toMatchObject({
			fillStretchLeft: 10,
			fillStretchRight: 0,
			fillStretchTop: 0,
			fillStretchBottom: -25,
		});
		expect(patch(stretched, 'fillStretchRight', '-50')?.fillImageLayout).toStrictEqual({
			fillRectLeft: 0.1,
			fillRectBottom: -0.25,
			fillRectRight: -0.5,
		});
	});

	it('switches between tiling and stretching, each with its own fields', () => {
		expect(pictureFillModeChange(tiled, 'stretch')).toStrictEqual({
			fillImageMode: 'stretch',
			fillImageLayout: {},
		});
		expect(
			pictureFillModeChange(
				{ fillMode: 'image', fillImageLayout: { fillRectLeft: 0.2, tileScaleX: 3 } },
				'tile',
			),
		).toStrictEqual({
			fillImageMode: 'tile',
			fillImageLayout: {
				tileOffsetX: 0,
				tileOffsetY: 0,
				tileScaleX: 3,
				tileScaleY: 1,
				tileAlignment: 'tl',
				tileFlip: 'none',
			},
		});
	});
});
