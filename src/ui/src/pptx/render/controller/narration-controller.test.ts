// @vitest-environment jsdom
/** Recording a narration from the command to the slides, with a microphone that the test plays. */
import type { MediaPptxElement, PptxSlide } from 'ooxml-core/pptx';
import { afterEach, beforeEach, expect, it, vi } from 'vitest';

import type { PptxUiCoachBar } from '../../coach/coach-bar';
import { fakeSound, type FakeSound } from '../../coach/coach.test-support';
import type { PptxUiNarrationResult } from '../../narration/narration-result';
import type { PptxUiNarrationStart } from '../../narration/narration-start';
import { decoded, FakeRecorder } from '../../narration/narration.test-support';
import { isRecordingShow } from '../recording-show';
import type { RunningShow } from './live-show';
import { createNarrationController, type NarrationController } from './narration-controller';

let controller: NarrationController | undefined;
let sound: FakeSound;
let show: RunningShow | undefined;
/** Another presentation takes the place of the open one. */
let replace: (() => void) | undefined;
/** The sessions that have not ended yet: a cancelled one still waits for the end of the show. */
let open = 0;
let slideId: string;
let now = 0;
const decode = vi.fn();

const old: MediaPptxElement = {
	id: 'old',
	type: 'media',
	mediaType: 'audio',
	x: 0,
	y: 0,
	width: 1,
	height: 1,
	isNarration: true,
};
const slide = (id: string, elements: PptxSlide['elements'] = []): PptxSlide => ({
	id,
	rId: id,
	slideNumber: 1,
	elements,
});

beforeEach(() => {
	sound = fakeSound();
	FakeRecorder.made = [];
	slideId = 'a';
	now = 0;
	vi.spyOn(performance, 'now').mockImplementation(() => now);
	decode.mockImplementation(async () => decoded(3, 0.5));
	vi.stubGlobal('MediaRecorder', FakeRecorder);
	vi.stubGlobal(
		'OfflineAudioContext',
		class {
			decodeAudioData = decode;
		},
	);
	// No canvas in this environment: the sound has no icon then.
	vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue(null);
});
afterEach(async () => {
	controller?.dispose();
	// It uses the page until then, which goes after the last test.
	await vi.waitFor(() => expect(open).toBe(0), 10_000);
	controller = show = replace = undefined;
	vi.restoreAllMocks();
	decode.mockReset();
	document.body.replaceChildren();
	vi.unstubAllGlobals();
});

function create(slides = [slide('a'), slide('b')]) {
	const root = document.body.appendChild(document.createElement('div'));
	const deck = { slides, canEdit: true };
	const startShow = vi.fn(() => {
		show = {
			stage: () => null,
			slideId: () => slideId,
			changing: () => undefined,
			end: () => (show = undefined),
		};
	});
	const commitSlides = vi.fn((next: PptxSlide[]) => void (deck.slides = next));
	controller = createNarrationController({
		root: () => root,
		slides: () => deck.slides,
		canvasSize: () => ({ width: 960, height: 540 }),
		canEdit: () => deck.canEdit,
		startShow,
		live: {
			runningShow: () => show,
			onReplaced: (listener) => {
				replace = listener;
				open++;
				return () => {
					open--;
					replace = undefined;
				};
			},
		},
		commitSlides,
		locale: () => 'en',
		translate: (key) => key,
	});
	return { controller, root, deck, startShow, commitSlides };
}

async function find<T extends Element>(tag: string): Promise<T> {
	await vi.waitFor(() => expect(document.querySelector(tag)).not.toBeNull(), 20_000);
	return document.querySelector<T>(tag)!;
}
const send = (element: Element, type: string) => element.dispatchEvent(new CustomEvent(type));

async function record() {
	send(await find<PptxUiNarrationStart>('pptx-ui-narration-start'), 'narration-start');
	const bar = await find<PptxUiCoachBar>('pptx-ui-coach-bar');
	await vi.waitFor(() => expect(FakeRecorder.made).toHaveLength(1));
	return bar;
}
/** The next slide, once the recorder has seen it. */
async function turnTo(id: string) {
	const count = FakeRecorder.made.length;
	slideId = id;
	await vi.waitFor(() => expect(FakeRecorder.made).toHaveLength(count + 1));
}
async function finished() {
	const result = await find<PptxUiNarrationResult>('pptx-ui-narration-result');
	await vi.waitFor(() => expect(result.view?.progress).toBeUndefined());
	return result;
}
const closed = () =>
	vi.waitFor(() => expect(document.querySelector('pptx-ui-narration-result')).toBeNull());

it('asks first, records slide by slide, and keeps the sound in one step', async () => {
	const { controller, startShow, commitSlides, deck } = create();
	controller.start('current');
	controller.start('beginning');
	await find('pptx-ui-narration-start');
	expect(document.querySelectorAll('pptx-ui-narration-start')).toHaveLength(1);
	expect(sound.getUserMedia).not.toHaveBeenCalled();

	const bar = await record();
	expect(startShow).toHaveBeenCalledExactlyOnceWith('current');
	expect(isRecordingShow()).toBe(true);
	now += 3000;
	await turnTo('b');
	send(bar, 'coach-pause');
	expect(sound.track.enabled).toBe(false);
	expect(FakeRecorder.made[1]!.state).toBe('paused');
	send(bar, 'coach-pause');
	now += 4000;
	send(bar, 'coach-stop');

	const result = await finished();
	expect(isRecordingShow()).toBe(false);
	expect(document.querySelector('pptx-ui-coach-bar')).toBeNull();
	expect(sound.track.stop).toHaveBeenCalled();
	expect(result.view?.slides).toEqual([
		{ label: 'Slide 1: 0:03', problem: undefined },
		{ label: 'Slide 2: 0:04', problem: undefined },
	]);
	expect(commitSlides).not.toHaveBeenCalled();
	send(result, 'narration-keep');
	await closed();
	expect(commitSlides).toHaveBeenCalledOnce();
	expect(deck.slides.map(({ transition }) => transition?.advanceAfterMs)).toEqual([3000, 4000]);
	expect(deck.slides.map(({ elements }) => elements)).toMatchObject([
		[{ isNarration: true, name: 'Narration' }],
		[{ isNarration: true }],
	]);
});

it('starts nothing when the microphone is refused or the deck only read', async () => {
	sound.getUserMedia.mockRejectedValue(new DOMException('No', 'NotAllowedError'));
	const { controller, startShow, deck } = create();
	deck.canEdit = false;
	controller.start('beginning');
	deck.canEdit = true;
	controller.start('beginning');
	const dialog = await find<PptxUiNarrationStart>('pptx-ui-narration-start');
	send(dialog, 'narration-start');
	await vi.waitFor(() => expect(dialog.view?.failure).toBe('denied'));
	expect(startShow).not.toHaveBeenCalled();
	send(dialog, 'narration-close');
	expect(document.querySelector('pptx-ui-narration-start')).toBeNull();
});

it('keeps what was recorded until the microphone went away', async () => {
	const { controller, deck } = create();
	controller.start('beginning');
	const bar = await record();
	now += 2000;
	sound.track.dispatchEvent(new Event('ended'));
	await vi.waitFor(() => expect(bar.view?.notice).toContain('The microphone is gone'));
	expect(bar.view).toMatchObject({ isPaused: true, canPause: false });
	slideId = 'b';
	now += 60_000;
	send(bar, 'coach-stop');
	const result = await finished();
	expect(result.view?.notice).toContain('The microphone is gone');
	expect(result.view?.slides.map(({ label }) => label)).toEqual(['Slide 1: 0:02']);
	send(result, 'narration-keep');
	await closed();
	expect(deck.slides[0]?.elements).toHaveLength(1);
	expect(deck.slides[1]).toEqual(slide('b'));
});

it('keeps the earlier narration of a slide whose new sound cannot be read', async () => {
	decode.mockRejectedValueOnce(new Error('No sound'));
	const { controller, deck } = create([slide('a', [old]), slide('b', [old])]);
	controller.start('beginning');
	const bar = await record();
	now += 3000;
	await turnTo('b');
	now += 3000;
	send(bar, 'coach-stop');
	const result = await finished();
	expect(result.view?.slides.map(({ problem }) => problem)).toEqual([
		'The sound could not be saved. The slide keeps the narration it had.',
		undefined,
	]);
	send(result, 'narration-keep');
	await closed();
	expect(deck.slides[0]?.elements).toEqual([old]);
	expect(deck.slides[1]?.elements).toHaveLength(1);
	expect(deck.slides[1]?.elements[0]?.id).not.toBe('old');
});

it('changes nothing when the person throws the recording away', async () => {
	const { controller, commitSlides } = create();
	controller.start('beginning');
	const bar = await record();
	now += 3000;
	send(bar, 'coach-stop');
	send(await finished(), 'narration-discard');
	await closed();
	expect(commitSlides).not.toHaveBeenCalled();
});

it('holds on to the recording while the presentation cannot be changed', async () => {
	const { controller, commitSlides, deck } = create();
	controller.start('beginning');
	const bar = await record();
	now += 3000;
	send(bar, 'coach-stop');
	const result = await finished();
	deck.canEdit = false;
	send(result, 'narration-keep');
	expect(result.view?.notice).toContain('cannot be changed');
	expect(commitSlides).not.toHaveBeenCalled();
	deck.canEdit = true;
	send(result, 'narration-keep');
	await closed();
	expect(commitSlides).toHaveBeenCalledOnce();
});

it('lets go of the microphone when the viewer goes away during the show', async () => {
	const { controller, commitSlides } = create();
	controller.start('beginning');
	await record();
	controller.dispose();
	expect(sound.track.stop).toHaveBeenCalled();
	expect(document.querySelector('pptx-ui-coach-bar')).toBeNull();
	expect(isRecordingShow()).toBe(false);
	expect(commitSlides).not.toHaveBeenCalled();
});

it('ends when another presentation is opened, whose slides may have the same ids', async () => {
	const { controller, commitSlides } = create();
	controller.start('beginning');
	const bar = await record();
	// What others stored waits meanwhile.
	expect(document.querySelectorAll('[data-pptx-held-text]')).toHaveLength(1);
	now += 3000;
	replace?.();
	expect(sound.track.stop).toHaveBeenCalled();
	expect(bar.isConnected).toBe(false);
	await vi.waitFor(() => expect(replace).toBeUndefined());
	expect(document.querySelector('[data-pptx-held-text]')).toBeNull();
	expect(document.querySelector('pptx-ui-narration-result')).toBeNull();
	expect(commitSlides).not.toHaveBeenCalled();
});

it('hears nothing while the dialog waits for a second click', async () => {
	Object.assign(navigator, { userActivation: { isActive: false } });
	const { controller, startShow } = create();
	controller.start('beginning');
	const dialog = await find<PptxUiNarrationStart>('pptx-ui-narration-start');
	send(dialog, 'narration-start');
	await vi.waitFor(() => expect(dialog.view?.isReady).toBe(true));
	expect(sound.track.enabled).toBe(false);
	expect(startShow).not.toHaveBeenCalled();
	Object.assign(navigator, { userActivation: { isActive: true } });
	await record();
	expect(sound.track.enabled).toBe(true);
	expect(sound.getUserMedia).toHaveBeenCalledOnce();
});
