import { describe, expect, it } from 'vitest';
import {
	normalizeAfterAnimation,
	normalizeAnimationPreset,
	normalizeDirection,
	normalizeRepeatMode,
	normalizeSequence,
	normalizeTimingCurve,
	normalizeTrigger,
} from './editor-animation-normalizers';

// Editor-meta animation attributes are file-supplied names; an Object.prototype
// member name must normalise like an unknown name (undefined), never to a function.
const normalizers = {
	normalizeAnimationPreset,
	normalizeTrigger,
	normalizeTimingCurve,
	normalizeRepeatMode,
	normalizeDirection,
	normalizeSequence,
	normalizeAfterAnimation,
};
const NAMES = ['constructor', '__proto__', 'toString', 'valueOf', 'hasOwnProperty'];

describe('editor animation normalizers with prototype member names', () => {
	it.each(Object.entries(normalizers))('%s gives an unknown name no value', (_label, normalize) => {
		expect(normalize('notAName')).toBeUndefined();
		for (const name of NAMES) {
			expect(normalize(name), name).toBeUndefined();
		}
	});
	it('keeps the known names', () => {
		expect(normalizeAnimationPreset('FadeIn')).toBe('fadeIn');
		expect(normalizeTrigger('onClick')).toBe('onClick');
		expect(normalizeTimingCurve('ease-in')).toBe('ease-in');
		expect(normalizeRepeatMode('untilNextClick')).toBe('untilNextClick');
		expect(normalizeDirection('fromLeft')).toBe('fromLeft');
		expect(normalizeSequence('byWord')).toBe('byWord');
		expect(normalizeAfterAnimation('dimToColor')).toBe('dimToColor');
	});
});
