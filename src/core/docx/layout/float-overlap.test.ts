import { describe, expect, it } from 'vitest';
import { loadDocx } from '../index';
import { anchoredPicture, picturePackage } from '../test-support/picture-package';
import { createFakeMeasurer, layoutDocumentModel } from './index';

const text = '<w:r><w:t>Text.</w:t></w:r>';

/** The floating pictures' page boxes, in points, in document order. */
async function boxes(body: string) {
	const { model } = await loadDocx(await picturePackage(body));
	const page = layoutDocumentModel(model, createFakeMeasurer()).pages[0]!;
	return [...(page.floats ?? [])]
		.sort((a, b) => a.index - b.index)
		.map((box) => [box.xPx, box.yPx].map((px) => Math.round(px * 75) / 100));
}

const square = (id: number, x: number, y: number, extra: { cx?: number; overlap?: string } = {}) =>
	anchoredPicture({
		id,
		h: ['column', x],
		v: ['paragraph', y],
		...(extra.cx ? { cx: extra.cx } : {}),
		attributes: `allowOverlap="${extra.overlap ?? '0'}"`,
	}).replace('allowOverlap="1" ', '');

// Positions from Word 16's PDF export of the same documents (1 in margins, 120 x 80 pt pictures).
describe('allowOverlap="0"', () => {
	it('moves the later picture right, one twip short of the earlier one', async () => {
		expect(await boxes(`<w:p>${square(1, 0, 0)}${square(2, 50, 20)}${text}</w:p>`)).toEqual([
			[72, 72],
			[191.95, 92],
		]);
		// Either picture disallowing overlap is enough.
		expect(
			await boxes(`<w:p>${square(1, 0, 0, { overlap: '1' })}${square(2, 50, 20)}${text}</w:p>`),
		).toEqual([
			[72, 72],
			[191.95, 92],
		]);
	});

	it('keeps overlapping pictures that both allow it', async () => {
		expect(
			await boxes(
				`<w:p>${square(1, 0, 0, { overlap: '1' })}${square(2, 50, 20, { overlap: '1' })}${text}</w:p>`,
			),
		).toEqual([
			[72, 72],
			[122, 92],
		]);
	});

	it('moves a chain of pictures right, and down when the column has no room', async () => {
		expect(
			await boxes(`<w:p>${square(1, 0, 0)}${square(2, 20, 0)}${square(3, 40, 0)}${text}</w:p>`),
		).toEqual([
			[72, 72],
			[191.95, 72],
			[311.9, 72],
		]);
		expect(
			await boxes(`<w:p>${square(1, 0, 0, { cx: 400 * 12700 })}${square(2, 50, 20)}${text}</w:p>`),
		).toEqual([
			[72, 72],
			[122, 151.95],
		]);
	});
});

describe('simplePos="1"', () => {
	it('ignores the coordinates and offsets as Word 16 does', async () => {
		const simple = (h: [string, number], v: [string, number]) =>
			anchoredPicture({ id: 1, h, v })
				.replace('simplePos="0"', 'simplePos="1"')
				.replace('<wp:simplePos x="0" y="0"/>', '<wp:simplePos x="1270000" y="1270000"/>');
		expect(await boxes(`<w:p>${simple(['page', 300], ['page', 400])}${text}</w:p>`)).toEqual([
			[-31.5, -37.4],
		]);
		const [[x]] = (await boxes(
			`<w:p>${simple(['column', 100], ['paragraph', 0])}${text}</w:p>`,
		)) as [[number, number]];
		expect(x).toBe(40.5);
	});
});

describe('a column-relative drawing beside a wrapped float', () => {
	const first = anchoredPicture({ id: 1, h: ['column', 0], v: ['paragraph', 0] });
	const second = (h: [string, number]) =>
		anchoredPicture({ id: 2, h, v: ['paragraph', 0] }) + '<w:r><w:t>Lorem ipsum.</w:t></w:r>';
	const x = async (h: [string, number]) =>
		(await boxes(`<w:p>${first}<w:r><w:t>Short.</w:t></w:r></w:p><w:p>${second(h)}</w:p>`))[1]![0];

	it('is measured from where the anchor line starts, as Word 16 places it', async () => {
		// Word: the line starts at 201 pt (the picture's right edge plus its 9 pt wrap distance).
		expect(await x(['column', 50])).toBe(251);
		// The margin is not narrowed.
		expect(await x(['margin', 50])).toBe(122);
	});
});
