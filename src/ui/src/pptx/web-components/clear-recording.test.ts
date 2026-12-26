// @vitest-environment jsdom
/** Record > Clear Recording: four commands, each only where there is something to clear. */
import type { MediaPptxElement, PptxSlide } from 'ooxml-core/pptx';
import { afterEach, expect, it, vi } from 'vitest';

import { clearRecording } from './clear-recording';

const sound = (id: string, isNarration: boolean): MediaPptxElement => ({
	id,
	type: 'media',
	mediaType: 'audio',
	x: 0,
	y: 0,
	width: 1,
	height: 1,
	isNarration,
});
const slide = (id: string, elements: PptxSlide['elements'], isTimed: boolean): PptxSlide => ({
	id,
	rId: id,
	slideNumber: 1,
	elements,
	...(isTimed && { transition: { type: 'fade', advanceAfterMs: 900 } }),
});

afterEach(() => document.body.replaceChildren());

function open(slides: PptxSlide[], slideIndex = 0) {
	const deck = { slides };
	const commitSlides = vi.fn((next: PptxSlide[]) => void (deck.slides = next));
	const host = document.body.appendChild(document.createElement('div'));
	const target = () => ({
		slides: deck.slides,
		slideIndex,
		canvasSize: { width: 960, height: 540 },
		insert: vi.fn(),
		commitSlides,
	});
	clearRecording(host, target, (key) => key.replace('pptx.record.', ''));
	const buttons = [...host.querySelectorAll<HTMLButtonElement>('.pptx-clear-recording button')];
	return { host, deck, commitSlides, buttons };
}
/** What is left on each slide: its sounds, and whether it goes on by itself. */
const left = (slides: PptxSlide[]) =>
	slides.map(({ elements, transition }) => [
		elements.map(({ id }) => id).join(' '),
		transition?.advanceAfterMs !== undefined,
	]);
const recorded = () => [
	slide('a', [sound('song', false), sound('told', true)], true),
	slide('b', [sound('more', true)], true),
];

it.each([
	[
		'clearTiming',
		[
			['song told', false],
			['more', true],
		],
	],
	[
		'clearAllTimings',
		[
			['song told', false],
			['more', false],
		],
	],
	[
		'clearNarration',
		[
			['song', true],
			['more', true],
		],
	],
	[
		'clearAllNarrations',
		[
			['song', true],
			['', true],
		],
	],
])('%s', (label, expected) => {
	const { host, deck, commitSlides, buttons } = open(recorded());
	expect(buttons.map((button) => button.disabled)).toEqual([false, false, false, false]);
	buttons.find((button) => button.textContent === label)!.click();
	expect(commitSlides).toHaveBeenCalledOnce();
	expect(left(deck.slides)).toEqual(expected);
	expect(deck.slides[0]?.transition?.type).toBe('fade');
	expect(host.querySelector('office-ui-dialog[open]')).toBeNull();
});

it('offers only what there is', () => {
	const inserted = slide('a', [sound('song', false)], false);
	const { buttons, commitSlides, deck } = open([inserted, slide('b', [], true)]);
	expect(buttons.map((button) => button.disabled)).toEqual([true, false, true, true]);
	// Somebody else cleared it meanwhile.
	deck.slides = [inserted];
	buttons[1]!.click();
	expect(commitSlides).not.toHaveBeenCalled();
});
