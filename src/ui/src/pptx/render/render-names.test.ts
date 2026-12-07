import type { PptxNativeAnimation } from 'ooxml-core/pptx';
import { describe, expect, it } from 'vitest';

import { createAttributeTransformModel } from './animation-attribute-transform';
import {
	resolveColorAnimationTargets,
	resolveCssProperties,
	buildColorAnimationKeyframes,
} from './animation-color';
import { resolveFilterEffect } from './animation-filter-effects';
import { evaluatePptFormula } from './animation-ppt-formula';
import { slideFilterEffectName } from './animation-slide-filter';
import { resolveTextStyleAnimation } from './animation-text-style-resolve';
import { normalizeStrokeDashType } from './element-style-transform';
import { findMetricCompatibleGoogleFontsFamily } from './google-webfonts-metric-clones';
import { resolveUnderlineLineDecoration } from './text-decoration';
import { resolveFieldDateText, substituteFieldText } from './text-field-substitution';
import { resolveTextOutlineDashCss } from './text-outline-dash';

// A name read from the file is looked up in a table of known names; a name
// that is only a member of Object.prototype must read as an unknown name.
// Names the code lower-cases first can only be `constructor` or `__proto__`.
const LOWERED = ['constructor', '__proto__'];
const VERBATIM = ['constructor', '__proto__', 'toString', 'valueOf', 'hasOwnProperty'];

describe('animation attribute names', () => {
	for (const name of LOWERED) {
		it(`generic p:anim transform reads ${name} like an unknown attribute`, () => {
			const make = (
				attrName: string,
			): Pick<PptxNativeAnimation, 'attributeAnimations' | 'durationMs'> => ({
				durationMs: 1000,
				attributeAnimations: [
					{
						attrName,
						durationMs: 1000,
						keyframes: [
							{ tm: 0, value: 0, valueType: 'flt' },
							{ tm: 100000, value: 1, valueType: 'flt' },
						],
					},
				],
			});
			expect(createAttributeTransformModel(make('notAName'))).toBeUndefined();
			expect(createAttributeTransformModel(make(name))).toBeUndefined();
		});

		it(`colour animation reads ${name} like an unknown attribute`, () => {
			expect(resolveCssProperties(name)).toEqual(resolveCssProperties('notAName'));
			expect(resolveColorAnimationTargets(name)).toEqual(resolveColorAnimationTargets('notAName'));
			const anim = (targetAttribute: string) => ({
				toColor: '#FF0000',
				fromColor: '#0000FF',
				targetAttribute,
			});
			expect(buildColorAnimationKeyframes(anim(name) as never, 'k', 2)).toEqual(
				buildColorAnimationKeyframes(anim('notAName') as never, 'k', 2),
			);
		});

		it(`font-style p:set reads ${name} like an unknown attribute`, () => {
			const make = (attrName: string) => ({
				setAnimations: [{ attrName, value: 'bold', valueType: 'str' as const }],
			});
			expect(resolveTextStyleAnimation(make('notAName'))).toBeUndefined();
			expect(resolveTextStyleAnimation(make(name))).toBeUndefined();
		});
	}
});

describe('animation filter subtypes', () => {
	for (const name of VERBATIM) {
		it(`slide reads ${name} like an unknown subtype`, () => {
			expect(slideFilterEffectName(name, false)).toBe(slideFilterEffectName('notAName', false));
			expect(slideFilterEffectName(name, true)).toBe(slideFilterEffectName('notAName', true));
		});

		it(`stretch reads ${name} like an unknown subtype`, () => {
			for (const presetClass of ['entr', 'exit'] as const) {
				const make = (subtype: string): PptxNativeAnimation => ({
					presetClass,
					effectFilter: { family: 'stretch', subtype, raw: `stretch(${subtype})` },
				});
				expect(resolveFilterEffect(make(name))).toBe(resolveFilterEffect(make('notAName')));
			}
		});
	}
});

describe('animation formula function names', () => {
	for (const name of LOWERED) {
		it(`reads ${name}(...) as an unknown function`, () => {
			expect(evaluatePptFormula(`${name}(1)`)).toBeUndefined();
			expect(evaluatePptFormula(`2*${name}(3)`)).toBeUndefined();
			expect(evaluatePptFormula('2*notAName(3)')).toBeUndefined();
		});
	}
});

describe('dash names', () => {
	for (const name of LOWERED) {
		it(`line dash ${name} is an unknown dash type`, () => {
			expect(normalizeStrokeDashType(name)).toBeUndefined();
		});
	}
	for (const name of VERBATIM) {
		it(`underline dash ${name} adds no decoration style`, () => {
			expect(resolveUnderlineLineDecoration({ prstDash: name }, true)).toEqual(
				resolveUnderlineLineDecoration({ prstDash: 'notAName' }, true),
			);
		});
		it(`text outline dash ${name} is not dashed`, () => {
			const make = (textOutlineDash: string) =>
				resolveTextOutlineDashCss({ textOutlineWidth: 2, textOutlineDash } as never, '#112233');
			expect(make('notAName')).toBeUndefined();
			expect(make(name)).toBeUndefined();
		});
	}
});

describe('font family and date field names', () => {
	for (const name of VERBATIM) {
		it(`font family ${name} has no metric clone`, () => {
			expect(findMetricCompatibleGoogleFontsFamily(name)).toBe(
				findMetricCompatibleGoogleFontsFamily('notAName'),
			);
		});
	}
	for (const name of LOWERED) {
		it(`master date type ${name} reads like an unknown date type`, () => {
			expect(resolveFieldDateText('datetime', name)).toBe(
				resolveFieldDateText('datetime', 'notAName'),
			);
			expect(substituteFieldText('x', 'datetime', { dateFormat: name })).toBe(
				substituteFieldText('x', 'datetime', { dateFormat: 'notAName' }),
			);
		});
	}
});
