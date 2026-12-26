import { describe, expect, it } from 'vitest';

import { suggestDesigns } from './index';
import { readDesignPlans } from './provider';
import { body, picture, slide, title } from './slides';

const box = { x: 60, y: 60, width: 1160, height: 160 };
const plan = {
	place: [
		{ elementId: 'title', ...box },
		{ elementId: 'body', ...box, y: 260, height: 400 },
	],
	decorate: [{ shape: 'rect', x: 0, y: 0, width: 1280, height: 240, fill: { scheme: 'accent1' } }],
};
const input = slide([title(), body(['One', 'Two'])]);
const offered = async (...providerPlans: unknown[]) =>
	(await suggestDesigns(input, { providerPlans, hasOnlyProviderPlans: true })).ideas;

describe('a provider’s plans', () => {
	it('become ideas like the built-in ones', async () => {
		const [idea, ...rest] = await offered(plan);
		expect(rest).toEqual([]);
		expect(idea).toMatchObject({ id: 'provider:1', family: 'provider' });
		expect(idea!.elements.find(({ id }) => id === 'title')).toMatchObject(box);
	});

	it.each<[string, unknown]>([
		['no plan', null],
		[
			'a number that is none',
			{ ...plan, place: [{ ...plan.place[0], x: Number.NaN }, plan.place[1]] },
		],
		['a fixed colour', { ...plan, decorate: [{ ...plan.decorate[0], fill: '#ff0000' }] }],
		[
			'an unknown colour',
			{ ...plan, decorate: [{ ...plan.decorate[0], fill: { scheme: '__proto__' } }] },
		],
		['an unknown shape', { ...plan, decorate: [{ ...plan.decorate[0], shape: 'script' }] }],
		['too many areas', { ...plan, decorate: Array.from({ length: 13 }, () => plan.decorate[0]) }],
		['a broken diagram', { ...plan, smartArt: { elementId: 'body' } }],
	])('are not read with %s', (_, answer) => {
		expect(readDesignPlans([answer, plan])).toHaveLength(1);
	});

	it.each<[string, unknown]>([
		[
			'an element that is not there',
			{ ...plan, place: [plan.place[0], { ...plan.place[1], elementId: 'x' }] },
		],
		['an element left out', { ...plan, place: [plan.place[0]] }],
		['the same element twice', { ...plan, place: [plan.place[0], plan.place[0]] }],
		['text over text', { ...plan, place: [plan.place[0], { ...plan.place[1], y: 100 }] }],
		[
			'content outside the slide',
			{ ...plan, place: [plan.place[0], { ...plan.place[1], y: 600 }] },
		],
		[
			'a box too small for its text',
			{ ...plan, place: [{ ...plan.place[0], height: 10 }, plan.place[1]] },
		],
	])('are not offered with %s', async (_, answer) => {
		expect(await offered(answer)).toEqual([]);
	});

	it('cannot put text on a bare picture', async () => {
		const full = {
			elementId: 'p1',
			x: 0,
			y: 0,
			width: 1280,
			height: 720,
			isBehind: true,
			isCropped: true,
		};
		const answer = [{ place: [{ elementId: 'title', ...box }, full] }];
		const result = await suggestDesigns(slide([title(), picture('p1')]), {
			providerPlans: answer,
			hasOnlyProviderPlans: true,
		});
		expect(result).toEqual({ ideas: [], reason: 'noFit', isPartial: false });
	});

	it('reads anything but a list as no plans', () => {
		for (const answer of [undefined, {}, 'plans', 4]) expect(readDesignPlans(answer)).toEqual([]);
	});
});
