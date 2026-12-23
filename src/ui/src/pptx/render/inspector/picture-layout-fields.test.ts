import type { PptxElement } from 'ooxml-core/pptx';
import { describe, expect, it } from 'vitest';

import { planFormatFanOut } from './format-fan-out';
import { inspectorFieldPatch, resolveInspectorSections } from './inspector-field-model';
import { PICTURE_LAYOUT_SECTIONS } from './picture-layout-fields';

const picture = (more: object = {}): PptxElement =>
	({
		id: 'a',
		type: 'picture',
		x: 0,
		y: 0,
		width: 10,
		height: 10,
		rawXml: { 'p:nvPicPr': {} },
		...more,
	}) as unknown as PptxElement;

const fieldsOf = (element: PptxElement) =>
	resolveInspectorSections(PICTURE_LAYOUT_SECTIONS, element).flatMap((section) =>
		section.fields.map((field) => [field.testId, field.value]),
	);
const edit = (element: PptxElement, field: string, value: string | number) =>
	inspectorFieldPatch(PICTURE_LAYOUT_SECTIONS, 'pictureLayout', field, element, value)!;

describe('the tile and stretch of a picture', () => {
	it('shows the stretch offsets of a picture, zero without any', () => {
		expect(fieldsOf(picture({ fillRectLeft: 0.1 }))).toEqual([
			['picture-image-mode', 'stretch'],
			['picture-stretch-left', 10],
			['picture-stretch-right', 0],
			['picture-stretch-top', 0],
			['picture-stretch-bottom', 0],
		]);
	});

	it('shows the tile of a tiled picture', () => {
		const tiled = picture({ tileScaleX: 0.5, tileOffsetX: 8, tileFlip: 'x' });
		expect(fieldsOf(tiled)).toEqual([
			['picture-image-mode', 'tile'],
			['picture-tile-offset-x', 6],
			['picture-tile-offset-y', 0],
			['picture-tile-scale-x', 50],
			['picture-tile-scale-y', 100],
			['picture-tile-alignment', 'tl'],
			['picture-tile-mirror', 'x'],
		]);
	});

	it('has nothing to say about a picture-filled shape or anything else', () => {
		const filled = picture({
			shapeStyle: { fillMode: 'image' },
			rawXml: { 'p:nvSpPr': {}, 'p:spPr': { 'a:blipFill': {} } },
		});
		expect(fieldsOf(filled)).toEqual([]);
		expect(fieldsOf(picture({ type: 'shape' }))).toEqual([]);
	});

	it('writes the fields of the picture itself', () => {
		expect(edit(picture({ fillRectLeft: 0.1 }), 'fillStretchTop', 20)).toMatchObject({
			fillRectLeft: 0.1,
			fillRectTop: 0.2,
		});
		expect(edit(picture({ tileScaleX: 1 }), 'fillTileScaleX', 25)).toMatchObject({
			tileScaleX: 0.25,
		});
	});

	it('starts a tile from the defaults and drops the offsets, and back', () => {
		const tiled = edit(picture({ fillRectLeft: 0.1 }), 'fillImageMode', 'tile') as Record<
			string,
			unknown
		>;
		expect(tiled).toMatchObject({ tileScaleX: 1, tileScaleY: 1, tileAlignment: 'tl' });
		expect(tiled.fillRectLeft).toBeUndefined();
		const back = edit(picture(tiled), 'fillImageMode', 'stretch') as Record<string, unknown>;
		expect(back.tileScaleX).toBeUndefined();
		// A room drops cleared fields; the zero offset tells it that the picture was stretched.
		expect(back.fillRectLeft).toBe(0);
	});
});

describe('the tile and stretch of a selection of pictures', () => {
	const plan = (primary: PptxElement, patch: Partial<PptxElement>, others: PptxElement[]) =>
		planFormatFanOut(primary, patch, [primary, ...others]);

	it('makes every picture tile and leaves one that tiles already', () => {
		const primary = picture();
		const other = picture({ id: 'b', fillRectTop: 0.5 });
		const tiled = picture({ id: 'c', tileScaleX: 0.25 });
		const entries = plan(primary, edit(primary, 'fillImageMode', 'tile'), [other, tiled]);
		expect(entries.map((entry) => entry.id)).toEqual(['b']);
		expect(entries[0]!.patch).toMatchObject({ tileScaleX: 1, tileAlignment: 'tl' });
		expect((entries[0]!.patch as { fillRectTop?: number }).fillRectTop).toBeUndefined();
	});

	it('lets the others follow a mode the first picture has already', () => {
		const primary = picture({ tileScaleX: 1 });
		const entries = plan(primary, edit(primary, 'fillImageMode', 'tile'), [picture({ id: 'b' })]);
		expect(entries).toHaveLength(1);
		expect(entries[0]!.patch).toMatchObject({ tileScaleX: 1, tileAlignment: 'tl' });
	});

	it('gives the changed field to the pictures of the same mode only', () => {
		const primary = picture({ tileScaleX: 1, tileScaleY: 1 });
		const tiled = picture({ id: 'b', tileScaleX: 2, tileScaleY: 2 });
		const stretched = picture({ id: 'c' });
		const shape = picture({ id: 'd', type: 'shape', rawXml: undefined });
		const entries = plan(primary, edit(primary, 'fillTileScaleX', 50), [tiled, stretched, shape]);
		expect(entries.map((entry) => entry.id)).toEqual(['b']);
		expect(entries[0]!.patch).toMatchObject({ tileScaleX: 0.5, tileScaleY: 2 });
	});

	it('leaves the placement of the others alone when something else changes', () => {
		const primary = picture({ tileScaleX: 1 });
		const other = picture({ id: 'b', tileScaleX: 2 });
		const [entry] = plan(primary, { cropLeft: 0.1 } as Partial<PptxElement>, [other]);
		expect(entry!.patch).not.toHaveProperty('tileScaleX');
	});
});
