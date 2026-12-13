import { describe, expect, it } from 'vitest';

import type { PptxNativeAnimation } from '../types';
import { groupParagraphBuildSteps } from './native-animation-paragraph-steps';

const step = (start: number, end: number, extra: Partial<PptxNativeAnimation> = {}) =>
	({
		targetId: '4',
		presetClass: 'entr',
		presetId: 10,
		presetSubtype: 0,
		groupId: '0',
		textTarget: { type: 'pRg', start, end },
		...extra,
	}) as PptxNativeAnimation;

describe('groupParagraphBuildSteps', () => {
	it('reads the steps of one by-paragraph build as one animation', () => {
		const effects = [step(0, 1), step(1, 3), step(3, 4)];
		const builds = groupParagraphBuildSteps(effects);
		expect(builds).toHaveLength(1);
		expect(builds[0]!.first).toBe(effects[0]);
		expect(builds[0]!.steps).toStrictEqual(effects);
	});

	it('keeps whole-shape effects and other builds apart', () => {
		const whole = { targetId: '4', presetClass: 'entr', presetId: 10 } as PptxNativeAnimation;
		const builds = groupParagraphBuildSteps([
			whole,
			step(0, 1),
			step(1, 2),
			step(0, 1, { presetClass: 'exit' }),
			step(1, 2, { presetClass: 'exit', presetId: 2 }),
			step(0, 1, { targetId: '5' }),
		]);
		expect(builds.map((build) => build.steps.length)).toStrictEqual([1, 2, 1, 1, 1]);
	});

	it('starts a new build when the paragraphs go back to the top', () => {
		expect(
			groupParagraphBuildSteps([step(0, 1), step(1, 2), step(0, 1), step(1, 2)]).map(
				(build) => build.steps.length,
			),
		).toStrictEqual([2, 2]);
	});
});
