import { describe, expect, it } from 'vitest';
import { createGridMetrics, createWorksheet, putCell } from '../../index';
import { buildItems } from './cell-items';
import { GridGeometry, QUADRANTS } from './geometry';

const sheet = createWorksheet('S', 1);
type Input = ConstructorParameters<typeof GridGeometry>[0];

/** The same window on a sheet in both directions. */
const pair = (over: Partial<Input> = {}) => {
	const make = (rightToLeft: boolean) =>
		new GridGeometry({
			metrics: createGridMetrics(sheet, { zoom: 100, rightToLeft }),
			freeze: undefined,
			headerW: 30,
			headerH: 20,
			width: 530,
			height: 320,
			scrollLeft: 0,
			scrollTop: 0,
			...over,
		});
	return { ltr: make(false), rtl: make(true) };
};

const windows: Record<string, Partial<Input>> = {
	plain: {},
	scrolled: { scrollLeft: 150, scrollTop: 90 },
	frozen: { scrollLeft: 70, freeze: { rows: 1, cols: 2, topLeft: undefined } as never },
	split: { scrollLeft: 640, scrollTop: 400, split: { x: 128, y: 40, left: 64, top: 20 } },
};

describe('the geometry of a right-to-left window', () => {
	it.each(Object.keys(windows))('mirrors the %s window about its middle', (name) => {
		const { ltr, rtl } = pair(windows[name]);
		for (const q of QUADRANTS) {
			const from = ltr.box(q);
			expect(rtl.box(q)).toEqual({ ...from, x: 530 - from.x - from.w });
		}
		for (let x = 0.5; x < 530; x += 7) {
			expect(rtl.hit(530 - x, 100)).toEqual(ltr.hit(x, 100));
			expect(rtl.hit(530 - x, 5)).toEqual(ltr.hit(x, 5));
			expect(rtl.paneAt(530 - x, 30)).toBe(ltr.paneAt(x, 30));
			expect(rtl.colBorderAt(530 - x)).toBe(ltr.colBorderAt(x));
		}
	});

	it.each(Object.keys(windows))('paints the plane of the %s window where it is hit', (name) => {
		const { rtl } = pair(windows[name]);
		for (let x = 3; x < 500; x += 11) {
			const { row, col } = rtl.hit(x, 200);
			const box = rtl.rangeBox({ start: { row, col }, end: { row, col } });
			expect(x).toBeGreaterThanOrEqual(box.x);
			expect(x).toBeLessThanOrEqual(box.x + box.w);
			const plane = rtl.planeAt(x, 200);
			const quadrant = QUADRANTS.find((q) => {
				const b = rtl.box(q);
				return x >= b.x && x < b.x + b.w && 200 >= b.y && 200 < b.y + b.h;
			})!;
			expect(rtl.box(quadrant).x + plane.x - rtl.origin(quadrant).ox).toBeCloseTo(x);
		}
	});

	it.each(Object.keys(windows))('gives each pixel of the %s window to what it shows', (name) => {
		const { ltr, rtl } = pair(windows[name]);
		// The pointer reports the left edge of a pixel, in either direction.
		for (let x = 0; x < 530; x++) {
			for (const y of [5, 30, 200]) expect(rtl.hit(529 - x, y)).toEqual(ltr.hit(x, y));
			expect(rtl.paneAt(529 - x, 30)).toBe(ltr.paneAt(x, 30));
		}
	});

	it('starts the columns at the headings on the right', () => {
		const { rtl } = pair();
		expect(rtl.hit(529, 100).area).toBe('row-header');
		expect(rtl.hit(499, 100)).toEqual({ area: 'cell', row: 4, col: 0 });
		expect(rtl.colX(0)).toBe(436);
		expect(rtl.colEdge(0)).toBe(500);
		expect(rtl.past({ x: 436, w: 64 }, 1, 17)).toBe(418);
	});
});

describe('the cells of a right-to-left sheet', () => {
	const items = (rightToLeft: boolean) => {
		const own = createWorksheet('S', 1);
		putCell(own, 0, 2, { value: 'long enough for two columns' });
		return buildItems({
			sheet: own,
			metrics: createGridMetrics(own, { zoom: 100, rightToLeft }),
			zoom: 100,
			rows: [0],
			cols: [0, 1, 2, 3, 4, 5],
			view: (_, col) =>
				col === 2
					? ({ ...base, text: 'long enough for two columns', overflow: true } as never)
					: null,
			measure: () => 100,
			hasFormula: () => false,
			hasErrorMark: () => false,
			fitNumber: () => '',
		});
	};
	const edge = { style: 'thin', widthPx: 1, color: '#000' };
	const base = {
		text: '',
		hAlign: 'left',
		vAlign: 'bottom',
		font: { family: 'Calibri', sizePx: 15, color: '#000' },
		borders: { left: edge },
		indentPx: 0,
	};

	it('keeps the alignment, puts the leading border right and lets text run over the screen', () => {
		const [plain] = items(false);
		const [turned] = items(true);
		expect(plain).toMatchObject({ x: 128, textLeft: 0, textWidth: 128 });
		// Left-aligned text overflows to its right on screen: the earlier columns.
		expect(turned).toMatchObject({ x: -192, w: 64, textLeft: 0, textWidth: 128 });
		expect(turned!.view.hAlign).toBe('left');
		expect(turned!.view.borders).toEqual({ right: edge });
		expect(plain!.view.borders).toEqual({ left: edge });
	});
});
