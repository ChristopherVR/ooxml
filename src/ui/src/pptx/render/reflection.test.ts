import { describe, expect, it } from 'vitest';

import { getReflectionWrapperStyle, getTextReflectionWrapperStyle } from './reflection';

// The placement and the fade themselves are tested with the rule, in the core's
// `editor/render/effect-placement.test.ts`.
const FRAME = { width: 200, height: 100 };

describe('getReflectionWrapperStyle', () => {
	it('returns undefined without a reflection', () => {
		expect(getReflectionWrapperStyle(undefined, FRAME)).toBeUndefined();
		expect(getReflectionWrapperStyle({}, FRAME)).toBeUndefined();
		expect(
			getReflectionWrapperStyle({ reflectionStartOpacity: 0, reflectionScaleY: -100000 }, FRAME),
		).toBeUndefined();
	});

	it('lays the copy on the object and mirrors it from there, without -webkit-box-reflect', () => {
		const maskImage = 'linear-gradient(0deg, rgba(0,0,0,0.5) 0%, rgba(0,0,0,0) 100%)';
		expect(
			getReflectionWrapperStyle(
				{ reflectionStartOpacity: 0.5, reflectionScaleY: -100000, reflectionAlignment: 'bl' },
				FRAME,
			),
		).toStrictEqual({
			position: 'absolute',
			left: '0',
			top: '0',
			width: '100%',
			height: '100%',
			transform: 'matrix(1, 0, 0, -1, 0, 0)',
			transformOrigin: '0% 100%',
			maskImage,
			WebkitMaskImage: maskImage,
			pointerEvents: 'none',
		});
	});
});

describe('getTextReflectionWrapperStyle', () => {
	it('returns undefined when the run has none', () => {
		expect(getTextReflectionWrapperStyle(undefined, 20)).toBeUndefined();
		expect(getTextReflectionWrapperStyle({ textReflection: false }, 20)).toBeUndefined();
	});

	it("mirrors PowerPoint's own preset at the baseline", () => {
		const wrapper = getTextReflectionWrapperStyle(
			{
				textReflection: true,
				textReflectionStartOpacity: 0.4,
				textReflectionEndOpacity: 0.1,
				textReflectionBlur: 2,
				textReflectionScaleY: -100000,
			},
			20,
		);
		expect(wrapper?.transform).toBe('matrix(1, 0, 0, -1, 0, 0)');
		expect(wrapper?.transformOrigin).toBe('50% 79%');
		expect(wrapper?.maskImage).toBe(
			'linear-gradient(0deg, rgba(0,0,0,0.4) 21%, rgba(0,0,0,0.1) 100%)',
		);
		expect(wrapper?.filter).toBe('blur(1px)');
	});
});
