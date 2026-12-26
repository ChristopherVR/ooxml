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

	describe('with a picture at the back', () => {
		const full = { x: 0, y: 0, width: 1280, height: 720, isBehind: true, isCropped: true };
		const back = { elementId: 'p1', ...full };
		const area = { ...plan.decorate[0], height: 280 };
		const answer = async (elements: Parameters<typeof slide>[0], own: unknown) =>
			(await suggestDesigns(slide(elements), { providerPlans: [own], hasOnlyProviderPlans: true }))
				.ideas.length;

		it('are offered when all of the text is on a coloured area', async () => {
			const place = [{ elementId: 'title', ...box }, back];
			expect(await answer([title(), picture('p1')], { place, decorate: [area] })).toBe(1);
		});

		it('cannot hide text, another picture or the picture itself', async () => {
			const text = { place: [{ elementId: 'title', ...box, isBehind: true }], decorate: [area] };
			expect(await answer([title()], text)).toBe(0);
			const two = {
				place: [{ elementId: 'title', ...box }, back, { ...back, elementId: 'p2' }],
				decorate: [area],
			};
			expect(await answer([title(), picture('p1'), picture('p2')], two)).toBe(0);
			const covered = {
				place: [{ elementId: 'title', ...box }, back],
				decorate: [{ ...area, height: 720 }],
			};
			expect(await answer([title(), picture('p1')], covered)).toBe(0);
		});

		it('cannot leave the corners of the text outside of a round area', async () => {
			const place = [{ elementId: 'title', ...box }, back];
			const round = { ...area, shape: 'ellipse', x: 40, y: 40, width: 1200, height: 200 };
			expect(await answer([title(), picture('p1')], { place, decorate: [round] })).toBe(0);
		});
	});

	it('reads anything but a list as no plans', () => {
		for (const answer of [undefined, {}, 'plans', 4]) expect(readDesignPlans(answer)).toEqual([]);
	});
});
