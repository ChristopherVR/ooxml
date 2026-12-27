import { describe, expect, it } from 'vitest';
import type { PicturePlacement } from '../inline-model';
import { pictureFloatStyle } from './picture-float-style';

const style = (placement: PicturePlacement, width = 100) =>
	pictureFloatStyle(JSON.stringify(placement), width);

describe('pictureFloatStyle', () => {
	it('puts a picture in front of the text at its offset from the column', () => {
		expect(style({ wrap: 'none', relativeFrom: 'column', offsetXPx: 200, offsetYPx: 30 })).toEqual({
			classes: ['dve-float-absolute', 'dve-float-front'],
			style: { left: '200px', top: '30px' },
		});
	});

	it('puts a Behind Text picture under the text, placed against the page', () => {
		expect(
			style({
				wrap: 'none',
				behindText: true,
				relativeFrom: 'page',
				align: 'center',
				relativeFromV: 'page',
				offsetYPx: 48,
			}),
		).toEqual({
			classes: ['dve-float-absolute', 'dve-float-behind'],
			style: {
				left: 'calc((-1 * var(--dve-margin-left, 96px)) + (var(--dve-page-width, 816px) - 100px) * 0.5)',
				top: 'calc(48px - var(--dve-margin-top, 96px))',
			},
		});
	});

	it('floats square wrapping to the nearer side at its offset, with its wrap distances', () => {
		const left = style({
			wrap: 'square',
			relativeFrom: 'column',
			offsetXPx: 40,
			offsetYPx: 10,
			wrapSidesPx: { left: 12, right: 16 },
		});
		expect(left?.classes).toEqual(['dve-float-side', 'dve-float-side-left']);
		expect(left?.style).toMatchObject({
			'margin-left': '40px',
			'margin-right': '16px',
			'margin-top': '10px',
		});
		const right = style({ wrap: 'tight', relativeFrom: 'column', offsetXPx: 500 });
		expect(right?.classes).toEqual(['dve-float-side', 'dve-float-side-right']);
		expect(right?.style['margin-right']).toBe('calc(100% - 500px - 100px)');
	});

	it('wraps Tight and Through text around the authored wrap polygon', () => {
		const tight = style({
			wrap: 'tight',
			relativeFrom: 'column',
			offsetXPx: 0,
			wrapPolygon: {
				vertices: [
					{ x: 0, y: 0 },
					{ x: 0.5, y: 1 },
					{ x: 1, y: 0 },
				],
				leftPx: 12,
				rightPx: 12,
			},
		});
		expect(tight?.style).toMatchObject({
			'shape-outside': 'polygon(0% 0%, 50% 100%, 100% 0%) content-box',
			'shape-margin': '12px',
		});
		// Square wrapping keeps the box.
		expect(style({ wrap: 'square', offsetXPx: 0 })?.style['shape-outside']).toBeUndefined();
	});

	it('gives top and bottom wrapping a line of its own at its position', () => {
		expect(
			style({
				wrap: 'topAndBottom',
				relativeFrom: 'margin',
				offsetXPercent: 25,
				wrapVerticalPx: { top: 4, bottom: 8 },
			}),
		).toEqual({
			classes: ['dve-float-line'],
			style: {
				'margin-left': 'calc(0px + 100% * 0.25)',
				'margin-top': '4px',
				'margin-bottom': '8px',
			},
		});
	});

	it('has nothing for a picture without a placement', () => {
		expect(pictureFloatStyle(null, 10)).toBeUndefined();
		expect(pictureFloatStyle('not json', 10)).toBeUndefined();
	});

	it('turns and flips the outline of Tight wrapping with the picture', () => {
		const placement: PicturePlacement = {
			wrap: 'tight',
			wrapPolygon: {
				vertices: [
					{ x: 0.5, y: 0 },
					{ x: 0, y: 1 },
					{ x: 1, y: 1 },
				],
				leftPx: 5,
				rightPx: 5,
			},
		};
		const outline = (transform: object) =>
			pictureFloatStyle(JSON.stringify(placement), 200, 100, transform)?.style['shape-outside'];
		expect(outline({})).toBe('polygon(50% 0%, 0% 100%, 100% 100%) content-box');
		expect(outline({ flipV: true })).toBe('polygon(50% 100%, 0% 0%, 100% 0%) content-box');
		expect(outline({ rotation: 90 })).toBe('polygon(75% 50%, 25% -50%, 25% 150%) content-box');
	});
});
