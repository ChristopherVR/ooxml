import { describe, expect, it } from 'vitest';

import type { PptxElement, PptxNativeAnimation } from '../../core/types';
import { animationsOnSlide } from './animations-on-slide';

const element = (id: string, type = 'text') =>
	({ id, type, x: 0, y: 0, width: 1, height: 1, text: '' }) as unknown as PptxElement;
const effect = (
	targetId: string,
	more: Partial<PptxNativeAnimation> = {},
): PptxNativeAnimation => ({
	targetId,
	presetClass: 'entr',
	trigger: 'onClick',
	...more,
});
const play = (elements: PptxElement[], animations: PptxNativeAnimation[]) =>
	animationsOnSlide(elements, animations).map(
		({ targetId, trigger }) => `${targetId}:${String(trigger)}`,
	);

describe('animationsOnSlide', () => {
	it('keeps the effects of a slide that was not edited as they are', () => {
		const group = { ...element('g', 'group'), children: [element('child')] } as PptxElement;
		const animations = [
			effect('a', { buildType: 'byParagraph' }),
			effect('child', { trigger: 'withPrevious' }),
			effect('a', { trigger: 'onShapeClick', triggerShapeId: 'child', interactiveSequence: true }),
			// Never matched to an element by the loader; not a deletion.
			effect('17', { triggerShapeId: '18' }),
			{ trigger: 'afterPrevious', nativeKind: 'media' } as PptxNativeAnimation,
		];
		expect(animationsOnSlide([element('a'), group], animations)).toEqual(animations);
	});

	it('leaves out a deleted shape; what played with it waits for the same click', () => {
		expect(
			play(
				[element('a'), element('b')],
				[
					effect('a'),
					effect('deleted'),
					effect('deleted', { trigger: 'afterPrevious' }),
					effect('b', { trigger: 'withPrevious' }),
					effect('a', { trigger: 'withPrevious' }),
					effect('deleted'),
					effect('b'),
				],
			),
		).toEqual(['a:onClick', 'b:onClick', 'a:withPrevious', 'b:onClick']);
	});

	it('makes a build by paragraph one effect on the graphic that replaced the text', () => {
		const step = (index: number) =>
			effect('a', {
				buildType: 'byParagraph',
				groupId: '0',
				textTarget: { type: 'pRg', start: index, end: index },
			} as Partial<PptxNativeAnimation>);
		expect(
			animationsOnSlide(
				[element('a', 'smartArt')],
				[step(0), step(1), effect('a', { groupId: '1' })],
			),
		).toEqual([effect('a', { groupId: '0' }), effect('a', { groupId: '1' })]);
	});

	it('starts effects on a click, after the others, once their trigger is deleted', () => {
		const byShape = { triggerShapeId: 'deleted', interactiveSequence: true };
		const byBookmark = {
			triggerShapeId: 'deleted',
			triggerBookmark: 'Bookmark 1',
			trigger: 'onMediaBookmark',
			groupAutoStart: true,
		} as const;
		const all = ['a', 'b', 'c', 'd', 'e'].map((id) => element(id));
		const animations = [
			effect('a', { ...byBookmark, startMode: 'onClick' }),
			effect('b', { ...byBookmark, startMode: 'withPrevious' }),
			effect('c'),
			effect('d', { ...byShape, trigger: 'onShapeClick' }),
			effect('e', { ...byShape, trigger: 'withPrevious' }),
		];
		expect(play(all, animations)).toEqual([
			'c:onClick',
			'a:onClick',
			'b:withPrevious',
			'd:onClick',
			'e:withPrevious',
		]);
		expect(JSON.stringify(animationsOnSlide(all, animations))).not.toMatch(
			/deleted|interactive|groupAutoStart/u,
		);
	});
});
