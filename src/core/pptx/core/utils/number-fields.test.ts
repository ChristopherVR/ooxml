import { describe, expect, it } from 'vitest';

import type {
	PptxElementBase,
	PptxNativeAnimation,
	PptxTableCellStyle,
	ShapeStyle,
	TextStyle,
} from '../types';
import {
	isNumberField,
	numberFieldText,
	withFiniteGeometry,
	withNumberFields,
} from './number-fields';

type NumberKeys<T> = {
	[K in keyof T]-?: number extends NonNullable<T[K]> ? K : never;
}[keyof T];

/**
 * Every number of the types that styles and keyframes are written from. A number added to one of
 * them does not compile here until it is listed; `false` is one that no style is written from.
 */
type Numbers<T> = Record<NumberKeys<T>, boolean>;

const BOX: Numbers<PptxElementBase> = {
	x: true,
	y: true,
	width: true,
	height: true,
	xEmu: true,
	yEmu: true,
	widthEmu: true,
	heightEmu: true,
	rotation: true,
	skewX: true,
	skewY: true,
	opacity: true,
};

const SHAPE: Numbers<ShapeStyle> = {
	fillGradientAngle: true,
	fillOpacity: true,
	strokeGradientAngle: true,
	strokeWidth: true,
	strokeOpacity: true,
	miterLimit: true,
	outerShadowOriginalOpacity: true,
	shadowBlur: true,
	shadowOffsetX: true,
	shadowOffsetY: true,
	shadowOpacity: true,
	shadowAngle: true,
	shadowDistance: true,
	shadowScaleX: true,
	shadowScaleY: true,
	shadowSkewX: true,
	shadowSkewY: true,
	reflectionFadeDirection: true,
	reflectionScaleX: true,
	reflectionScaleY: true,
	reflectionSkewX: true,
	reflectionSkewY: true,
	reflectionStartPosition: true,
	glowOriginalOpacity: true,
	glowRadius: true,
	glowOpacity: true,
	softEdgeRadius: true,
	innerShadowOriginalOpacity: true,
	innerShadowOpacity: true,
	innerShadowBlur: true,
	innerShadowOffsetX: true,
	innerShadowOffsetY: true,
	reflectionBlurRadius: true,
	reflectionStartOpacity: true,
	reflectionEndOpacity: true,
	reflectionEndPosition: true,
	reflectionDirection: true,
	reflectionRotation: true,
	reflectionDistance: true,
	blurRadius: true,
	lineShadowOpacity: true,
	lineShadowBlur: true,
	lineShadowOffsetX: true,
	lineShadowOffsetY: true,
	lineGlowRadius: true,
	lineGlowOpacity: true,
	dagBiLevel: true,
	dagLumBrightness: true,
	dagLumContrast: true,
	dagHslHue: true,
	dagHslSaturation: true,
	dagHslLuminance: true,
	dagAlphaModFix: true,
	dagTintHue: true,
	dagTintAmount: true,
	dagFillOverlayOpacity: true,
	shapeFillOverlayOpacity: true,
	shapeFillOverlayOriginalOpacity: true,
	lnRefIdx: true,
	fillRefIdx: true,
	effectRefIdx: true,
};

const TEXT: Numbers<TextStyle> = {
	fontSize: true,
	autoFitFontScale: true,
	autoFitLineSpacingReduction: true,
	textOutlineWidth: true,
	baseline: true,
	characterSpacing: true,
	kerning: true,
	textFillGradientAngle: true,
	hyperlinkTargetSlideIndex: true,
	columnCount: true,
	columnSpacing: true,
	bodyInsetLeft: true,
	bodyInsetTop: true,
	bodyInsetRight: true,
	bodyInsetBottom: true,
	paragraphSpacingBefore: true,
	paragraphSpacingAfter: true,
	lineSpacing: true,
	lineSpacingExactPt: true,
	paragraphMarginLeft: true,
	paragraphMarginRight: true,
	paragraphIndent: true,
	textWarpAdj: true,
	textWarpAdj2: true,
	smartTagId: false,
	latinFontPitchFamily: false,
	latinFontCharset: false,
	eastAsiaFontPitchFamily: false,
	eastAsiaFontCharset: false,
	complexScriptFontPitchFamily: false,
	complexScriptFontCharset: false,
	symbolFontPitchFamily: false,
	symbolFontCharset: false,
	defaultTabSize: true,
	textBodyRotation: true,
	textShadowBlur: true,
	textShadowOffsetX: true,
	textShadowOffsetY: true,
	textShadowOpacity: true,
	textInnerShadowOpacity: true,
	textInnerShadowBlur: true,
	textInnerShadowOffsetX: true,
	textInnerShadowOffsetY: true,
	textPresetShadowOpacity: true,
	textPresetShadowDistance: true,
	textPresetShadowDirection: true,
	textBlurRadius: true,
	textSoftEdgeRadius: true,
	textAlphaModFix: true,
	textAlphaMod: true,
	textHslHue: true,
	textHslSaturation: true,
	textHslLuminance: true,
	textGlowRadius: true,
	textGlowOpacity: true,
	textReflectionBlur: true,
	textReflectionStartOpacity: true,
	textReflectionEndOpacity: true,
	textReflectionOffset: true,
	textReflectionEndPosition: true,
	textReflectionDirection: true,
	textReflectionFadeDirection: true,
	textReflectionScaleX: true,
	textReflectionScaleY: true,
	textReflectionSkewX: true,
	textReflectionSkewY: true,
	textReflectionRotation: true,
};

const CELL: Numbers<PptxTableCellStyle> = {
	fontSize: true,
	borderTopWidth: true,
	borderBottomWidth: true,
	borderLeftWidth: true,
	borderRightWidth: true,
	marginLeft: true,
	marginRight: true,
	marginTop: true,
	marginBottom: true,
	borderDiagDownWidth: true,
	borderDiagUpWidth: true,
	textShadowBlur: true,
	textShadowOffsetX: true,
	textShadowOffsetY: true,
	textShadowOpacity: true,
	textGlowRadius: true,
	textGlowOpacity: true,
	gradientFillAngle: true,
	backgroundImageFillOpacity: true,
};

const MOTION: Numbers<PptxNativeAnimation> = {
	presetId: false,
	presetSubtype: false,
	durationMs: true,
	delayMs: true,
	accel: true,
	decel: true,
	triggerDelayMs: true,
	motionPathRotationAngle: true,
	motionPathRotationCenterX: true,
	motionPathRotationCenterY: true,
	rotationBy: true,
	rotationFrom: true,
	rotationTo: true,
	scaleByX: true,
	scaleByY: true,
	scaleFromX: true,
	scaleFromY: true,
	scaleToX: true,
	scaleToY: true,
	repeatCount: true,
	buildLevel: false,
	repeatDurMs: true,
	speedPct: true,
	buildAdvAutoMs: true,
	parGroupIndex: true,
	parGroupDelayMs: true,
	exclGroupId: false,
	nodeId: false,
};

const TWO_VALUES = '1px;color:red';

describe('number fields', () => {
	it('knows every number that a style is written from', () => {
		const fields = [BOX, SHAPE, TEXT, CELL, MOTION].flatMap((numbers) => Object.entries(numbers));
		const written = fields.filter(([, reachesStyle]) => reachesStyle).map(([field]) => field);
		expect(written.filter((field) => !isNumberField(field))).toEqual([]);
		expect(written.filter((field) => numberFieldText(field, TWO_VALUES) !== undefined)).toEqual([]);
	});

	it('keeps the words that a number field takes instead', () => {
		const words = [
			['connectorEndArrowWidth', 'lg'],
			['dataLabelPosition', 'outEnd'],
			['direction', 'left'],
			['paperWidth', '210mm'],
			['speed', 'med'],
			['width', '12.5'],
			['offset', '-1e-7'],
		] as const;
		for (const [field, word] of words) expect(numberFieldText(field, word), field).toBe(word);
	});

	it('lets any text stand in a field that holds text', () => {
		for (const field of ['text', 'name', 'altText', 'fontFamily', 'title', 'formula']) {
			expect(numberFieldText(field, 'a; b (c)'), field).toBe('a; b (c)');
		}
	});
});

describe('withFiniteGeometry', () => {
	it('gives back the same element when its box is made of numbers', () => {
		const element = { x: 0, y: -1.5, width: 10, height: 10, rotation: 45, opacity: 0.5 };
		expect(withFiniteGeometry(element)).toBe(element);
		const bare = { x: 1, y: 2, width: 3, height: 4 };
		expect(withFiniteGeometry(bare)).toBe(bare);
	});

	it('puts 0 for a place or size and takes a turn or opacity away', () => {
		const refused: string[] = [];
		const element = {
			x: TWO_VALUES,
			y: Number.NaN,
			width: '40',
			height: 10,
			rotation: `0deg) ${TWO_VALUES}`,
			opacity: Number.POSITIVE_INFINITY,
		};
		expect(withFiniteGeometry(element, (field) => refused.push(field))).toEqual({
			x: 0,
			y: 0,
			width: 40,
			height: 10,
		});
		expect(refused).toEqual(['x', 'y', 'rotation', 'opacity']);
		expect(element.x).toBe(TWO_VALUES);
	});
});

describe('withNumberFields', () => {
	it('gives back the same slide when nothing has to change', () => {
		const slide = {
			id: 's',
			elements: [{ id: 'a', x: 0, y: 0, width: 1, height: 1, children: [{ id: 'b', x: 0 }] }],
		};
		expect(withNumberFields(slide)).toBe(slide);
	});

	it('reaches the children of groups, runs and animations', () => {
		const slide = {
			elements: [
				{
					id: 'g',
					x: 0,
					children: [
						{ id: 'c', x: 'left', rotation: TWO_VALUES },
						{
							id: 't',
							x: 1,
							textSegments: [{ text: TWO_VALUES, style: { fontSize: TWO_VALUES } }],
						},
					],
				},
			],
			nativeAnimations: [{ targetId: 'c', durationMs: TWO_VALUES }],
		};
		expect(withNumberFields(slide)).toEqual({
			elements: [
				{
					id: 'g',
					x: 0,
					children: [
						{ id: 'c', x: 0 },
						{ id: 't', x: 1, textSegments: [{ text: TWO_VALUES, style: {} }] },
					],
				},
			],
			nativeAnimations: [{ targetId: 'c' }],
		});
	});

	it('takes a list of animations', () => {
		expect(withNumberFields([{ delayMs: TWO_VALUES }, { delayMs: 5 }])).toEqual([
			{},
			{ delayMs: 5 },
		]);
	});
});
