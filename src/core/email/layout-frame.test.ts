import { describe, expect, it } from 'vitest';
import type { PdfImageResource } from '../pdf/write/index';
import type { EmailBackgroundImage } from './html-blocks';
import { backdropOp, borderRect, MAX_TILES } from './layout-frame';

const picture = (width: number, height: number) =>
	({ width, height, data: new Uint8Array(width * height * 3) }) as PdfImageResource;
const area = { x: 10, y: 20, w: 300, h: 200 };
const tileOf = (image: EmailBackgroundImage, resource = picture(40, 20)) => {
	const op = backdropOp({ image, resource }, area, -1000, 1000);
	if (op?.kind !== 'backdrop') throw new Error('no backdrop');
	return op;
};

describe('backdropOp', () => {
	it('places one picture by keyword, percentage or length, clipped to it', () => {
		const corner = tileOf({
			src: 'cid:a',
			repeat: 'no-repeat',
			position: [{ percent: 100 }, { percent: 100 }],
		});
		expect(corner.tile).toEqual({ x: 280, y: 205, w: 30, h: 15 });
		expect(corner).toMatchObject({ x: 280, y: 205, w: 30, h: 15, repeat: false });
		const offset = tileOf({ src: 'cid:a', repeat: 'repeat-x', position: [{ pt: 5 }, { pt: 50 }] });
		expect(offset).toMatchObject({ x: 10, y: 70, w: 300, h: 15, repeat: true });
	});

	it('sizes the picture to cover, contain or a given width', () => {
		expect(tileOf({ src: 'cid:a', repeat: 'no-repeat', size: 'cover' }).tile).toMatchObject({
			w: 400,
			h: 200,
		});
		expect(tileOf({ src: 'cid:a', repeat: 'no-repeat', size: 'contain' }).tile).toMatchObject({
			w: 300,
			h: 150,
		});
		expect(
			tileOf({ src: 'cid:a', repeat: 'repeat', size: [{ percent: 50 }, undefined] }).tile,
		).toMatchObject({ w: 150, h: 75 });
	});

	it('draws a tiny repeated tile larger so a box never holds more than the bound of tiles', () => {
		const op = tileOf({ src: 'cid:a', repeat: 'repeat' }, picture(1, 1));
		expect((area.w / op.tile.w) * (area.h / op.tile.h)).toBeLessThanOrEqual(MAX_TILES + 1);
		expect(op.tile.w).toBeCloseTo(op.tile.h, 5);
	});

	it('shows nothing outside the slice rows it is asked for', () => {
		const image: EmailBackgroundImage = { src: 'cid:a', repeat: 'no-repeat' };
		expect(backdropOp({ image, resource: picture(40, 20) }, area, 100, 150)).toBeUndefined();
	});
});

describe('borderRect', () => {
	it('marks dashed, dotted and wide double borders, and draws a thin double one solid', () => {
		const at = { x: 0, y: 0, w: 10, h: 1 };
		expect(borderRect({ width: 1, color: '000000', style: 'dashed' }, at, false).border).toEqual({
			style: 'dashed',
			vertical: false,
		});
		expect(
			borderRect({ width: 1, color: '000000', style: 'double' }, at, true).border,
		).toBeUndefined();
		expect(borderRect({ width: 3, color: '000000', style: 'double' }, at, true).border).toEqual({
			style: 'double',
			vertical: true,
		});
		expect(
			borderRect({ width: 1, color: '000000', style: 'solid' }, at, false).border,
		).toBeUndefined();
	});
});
