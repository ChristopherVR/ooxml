import { describe, expect, it } from 'vitest';

import { hasReflection, reflectionCss, textReflectionStyle } from './effect-placement';

/** An object that is not turned. */
const FRAME = { width: 200, height: 100 };
const MIRRORED = { reflectionScaleY: -100_000 };

describe('reflectionCss', () => {
	it('gives what is left out the defaults PowerPoint has: upright, to the right, fully opaque', () => {
		expect(reflectionCss({ reflectionDistance: 5 }, FRAME)).toStrictEqual({
			transform: 'matrix(1, 0, 0, 1, 5, 0)',
			transformOrigin: '50% 100%',
			maskImage: 'linear-gradient(180deg, rgba(0,0,0,1) 0%, rgba(0,0,0,0) 100%)',
		});
	});

	it("draws PowerPoint's preset below the object, most opaque where they touch", () => {
		expect(
			reflectionCss(
				{
					...MIRRORED,
					reflectionDirection: 90,
					reflectionDistance: 12,
					reflectionStartOpacity: 0.52,
					reflectionEndPosition: 0.35,
					reflectionBlurRadius: 2,
					reflectionAlignment: 'bl',
					reflectionRotateWithShape: false,
				},
				FRAME,
			),
		).toStrictEqual({
			transform: 'matrix(1, 0, 0, -1, 0, 12)',
			transformOrigin: '0% 100%',
			maskImage: 'linear-gradient(0deg, rgba(0,0,0,0.52) 0%, rgba(0,0,0,0) 35%)',
			filter: 'blur(1px)',
		});
	});

	it('scales and skews about the point that `algn` names', () => {
		const css = reflectionCss(
			{
				reflectionScaleX: 50_000,
				reflectionScaleY: -80_000,
				reflectionSkewX: 1_200_000,
				reflectionAlignment: 'tr',
			},
			FRAME,
		);
		expect(css.transform).toBe('matrix(0.5, 0, 0.364, -0.8, 0, 0)');
		expect(css.transformOrigin).toBe('100% 0%');
		// `ctr` ends in r and is not a right edge.
		expect(reflectionCss({ reflectionAlignment: 'ctr' }, FRAME).transformOrigin).toBe('50% 50%');
	});

	it('turns the mask so that the fade runs along `fadeDir` on the slide', () => {
		const mask = (reflectionFadeDirection: number) =>
			/\((-?\d+)deg/u.exec(
				reflectionCss({ ...MIRRORED, reflectionFadeDirection }, FRAME).maskImage,
			)?.[1];
		expect([mask(0), mask(90), mask(270)]).toStrictEqual(['90', '0', '-180']);
	});

	it('holds the start opacity up to `stPos`', () => {
		expect(
			reflectionCss({ reflectionStartPosition: 0.2, reflectionEndPosition: 0.5 }, FRAME).maskImage,
		).toBe('linear-gradient(180deg, rgba(0,0,0,1) 0%, rgba(0,0,0,1) 20%, rgba(0,0,0,0) 50%)');
	});

	it('keeps a reflection that does not turn with its object below it', () => {
		const still = { ...MIRRORED, reflectionRotateWithShape: false };
		// A quarter turn: the lowest side is the right one of the object's own axes.
		expect(reflectionCss(still, { ...FRAME, rotation: 90 })).toStrictEqual({
			transform: 'matrix(-1, 0, 0, 1, 400, 0)',
			transformOrigin: '0 0',
			maskImage: 'linear-gradient(-90deg, rgba(0,0,0,1) 0%, rgba(0,0,0,0) 100%)',
		});
		expect(
			reflectionCss(
				{ ...still, reflectionDirection: 90, reflectionDistance: 10 },
				{ ...FRAME, flipVertical: true },
			).transform,
		).toBe('matrix(1, 0, 0, -1, 0, -10)');
	});

	it('writes no number that is not finite', () => {
		const css = reflectionCss(
			{
				reflectionScaleX: Number.POSITIVE_INFINITY,
				reflectionScaleY: Number.NaN,
				reflectionSkewY: Number.NaN,
				reflectionDistance: -3,
				reflectionDirection: Number.NaN,
				reflectionStartOpacity: 7,
				reflectionEndPosition: -1,
				reflectionBlurRadius: Number.NEGATIVE_INFINITY,
			},
			FRAME,
		);
		expect(css).toStrictEqual({
			transform: 'matrix(1, 0, 0, 1, 0, 0)',
			transformOrigin: '50% 100%',
			maskImage: 'linear-gradient(180deg, rgba(0,0,0,1) 0%, rgba(0,0,0,0) 0%)',
		});
	});
});

describe('textReflectionStyle', () => {
	it('mirrors a run at its baseline', () => {
		const style = textReflectionStyle({ textReflection: true, textReflectionScaleY: -100_000 }, 40);
		expect(reflectionCss(style!)).toStrictEqual({
			transform: 'matrix(1, 0, 0, -1, 0, 0)',
			transformOrigin: '50% 79%',
			maskImage: 'linear-gradient(0deg, rgba(0,0,0,1) 21%, rgba(0,0,0,0) 100%)',
		});
	});

	it('moves with the font size', () => {
		const reach = (size: number) =>
			textReflectionStyle({ textReflection: true, textReflectionOffset: 20 }, size)
				?.reflectionDistance;
		// 15 pt at 24 pt and at 72 pt: PowerPoint moves it by 23.5 and 70.75 pt.
		expect(reach(32)! * 0.75).toBeCloseTo(23.6, 1);
		expect(reach(96)! * 0.75).toBeCloseTo(70.8, 1);
	});

	it('is nothing without a reflection', () => {
		expect(textReflectionStyle(undefined, 24)).toBeUndefined();
		expect(textReflectionStyle({ textReflectionOffset: 4 }, 24)).toBeUndefined();
	});
});

describe('hasReflection', () => {
	it('knows one that names only its scale from one that was switched off', () => {
		expect(hasReflection(MIRRORED)).toBeTruthy();
		expect(hasReflection({ reflectionStartOpacity: 0.5 })).toBeTruthy();
		expect(hasReflection({ ...MIRRORED, reflectionStartOpacity: 0 })).toBeFalsy();
		expect(hasReflection({})).toBeFalsy();
	});
});
