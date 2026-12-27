// @vitest-environment jsdom
/** Rehearse with Coach from the command to the report, with a microphone that the test plays. */
import type { PptxSlide } from 'ooxml-core/pptx';
import type { CoachHostOptions } from 'ooxml-core/speech';
import { afterEach, beforeEach, expect, it, vi } from 'vitest';

import type { PptxUiCoachBar } from '../../coach/coach-bar';
import type { PptxUiCoachReport } from '../../coach/coach-report';
import type { PptxUiCoachStart } from '../../coach/coach-start';
import { fakeRecognition, fakeSound, type FakeSound } from '../../coach/coach.test-support';
import { createCoachController, type CoachController } from './coach-controller';
import type { RunningShow } from './live-show';

let controller: CoachController | undefined;
let sound: FakeSound;
let show: RunningShow | undefined;
/** The show is over and asks about its ink. */
let isAsking = false;
/** Another presentation takes the place of the open one. */
let replace: (() => void) | undefined;

beforeEach(() => {
	sound = fakeSound();
});
afterEach(() => {
	controller?.dispose();
	controller = show = undefined;
	isAsking = false;
	vi.restoreAllMocks();
	document.body.replaceChildren();
	vi.unstubAllGlobals();
});

const slides = [{ id: 'a', elements: [] }] as unknown as PptxSlide[];
function create(options: CoachHostOptions = {}, more: { slides?: PptxSlide[] } = {}) {
	const root = document.body.appendChild(document.createElement('div'));
	const startShow = vi.fn(() => {
		show = {
			stage: () => null,
			slideId: () => 'a',
			changing: () => undefined,
			end: () => (show = undefined),
			isOver: () => isAsking,
		};
	});
	controller = createCoachController({
		root: () => root,
		slides: () => more.slides ?? slides,
		startShow,
		live: {
			runningShow: () => show,
			onReplaced(listener) {
				replace = listener;
				return () => undefined;
			},
		},
		options: () => options,
		locale: () => 'en',
		translate: (key) => key,
	});
	return { controller, root, startShow };
}

/** The element `tag` once it is on the page. */
async function find<T extends Element>(tag: string): Promise<T> {
	await vi.waitFor(() => expect(document.querySelector(tag)).not.toBeNull(), 5_000);
	return document.querySelector<T>(tag)!;
}
const isKnown = (dialog: PptxUiCoachStart) =>
	vi.waitFor(() => expect(dialog.view?.device).toBeDefined());
const send = (element: Element, type: string, detail?: object) =>
	element.dispatchEvent(new CustomEvent(type, { detail }));

it('asks first, listens during the show, and ends with a report', async () => {
	const { controller, startShow } = create();
	controller.start();
	controller.start();
	const dialog = await find<PptxUiCoachStart>('pptx-ui-coach-start');
	await isKnown(dialog);
	expect(document.querySelectorAll('pptx-ui-coach-start')).toHaveLength(1);
	expect(dialog.view?.device).toBe('unavailable');
	expect(sound.getUserMedia).not.toHaveBeenCalled();
	expect(startShow).not.toHaveBeenCalled();

	send(dialog, 'coach-start');
	const bar = await find<PptxUiCoachBar>('pptx-ui-coach-bar');
	expect(startShow).toHaveBeenCalledOnce();
	send(bar, 'coach-pause');
	expect(bar.view?.isPaused).toBe(true);
	expect(sound.track.enabled).toBe(false);
	send(bar, 'coach-pause');
	expect(sound.track.enabled).toBe(true);

	send(bar, 'coach-stop');
	const report = await find<PptxUiCoachReport>('pptx-ui-coach-report');
	expect(document.querySelector('pptx-ui-coach-bar')).toBeNull();
	expect(sound.track.stop).toHaveBeenCalled();
	expect(report.view?.sections[0]).toMatchObject({ id: 'summary' });

	send(report, 'coach-again');
	const again = await find<PptxUiCoachStart>('pptx-ui-coach-start');
	send(again, 'coach-close');
	await vi.waitFor(() => expect(document.querySelector('pptx-ui-coach-start')).toBeNull());
	expect(document.querySelector('pptx-ui-coach-report')).toBeNull();
});

it('says that the microphone was refused and starts no show', async () => {
	sound.getUserMedia.mockRejectedValue(new DOMException('No', 'NotAllowedError'));
	const { controller, startShow } = create();
	controller.start();
	const dialog = await find<PptxUiCoachStart>('pptx-ui-coach-start');
	await isKnown(dialog);
	send(dialog, 'coach-start');
	await vi.waitFor(() => expect(dialog.view?.failure).toBe('denied'));
	expect(dialog.view?.isBusy).toBe(false);
	expect(startShow).not.toHaveBeenCalled();
});

it('offers online recognition only when the host allows it, and never ticks it itself', async () => {
	fakeRecognition(false);
	const plain = create();
	plain.controller.start();
	const first = await find<PptxUiCoachStart>('pptx-ui-coach-start');
	expect(first.view?.choice.usesOnline).toBeUndefined();
	plain.controller.dispose();
	expect(document.querySelector('pptx-ui-coach-start')).toBeNull();

	const speech = fakeRecognition(false);
	create({ allowsOnlineSpeech: true }).controller.start();
	const dialog = await find<PptxUiCoachStart>('pptx-ui-coach-start');
	await isKnown(dialog);
	expect(dialog.view?.choice.usesOnline).toBe(false);
	send(dialog, 'coach-choice', { usesOnline: true });
	expect(dialog.view?.choice.usesOnline).toBe(true);
	send(dialog, 'coach-start');
	send(await find('pptx-ui-coach-bar'), 'coach-stop');
	await vi.waitFor(() => expect(speech.made).toHaveLength(1));
	send(await find('pptx-ui-coach-report'), 'coach-again');
	const again = await find<PptxUiCoachStart>('pptx-ui-coach-start');
	expect(again.view?.choice.usesOnline).toBe(false);
});

it('looks for no recognition on the device when the host turned it off', async () => {
	const { available } = fakeRecognition(true);
	create({ allowsDeviceSpeech: false }).controller.start();
	const dialog = await find<PptxUiCoachStart>('pptx-ui-coach-start');
	await isKnown(dialog);
	expect(dialog.view?.device).toBe('unavailable');
	expect(available).not.toHaveBeenCalled();
});

it('lets go of the microphone when the viewer goes away during a rehearsal', async () => {
	const { controller } = create();
	controller.start();
	const dialog = await find<PptxUiCoachStart>('pptx-ui-coach-start');
	await isKnown(dialog);
	send(dialog, 'coach-start');
	await find('pptx-ui-coach-bar');
	controller.dispose();
	expect(document.querySelector('pptx-ui-coach-bar')).toBeNull();
	expect(sound.track.stop).toHaveBeenCalled();
	await Promise.resolve();
	expect(document.querySelector('pptx-ui-coach-report')).toBeNull();
});

/** From the command to the bar of the running rehearsal. */
async function rehearse(options: CoachHostOptions = {}) {
	const made = create(options);
	made.controller.start();
	const dialog = await find<PptxUiCoachStart>('pptx-ui-coach-start');
	await isKnown(dialog);
	send(dialog, 'coach-start');
	const bar = await find<PptxUiCoachBar>('pptx-ui-coach-bar');
	return { ...made, bar };
}

it('takes a break while the page is hidden, and goes on by itself', async () => {
	const speech = fakeRecognition(true);
	const { bar } = await rehearse();
	expect(speech.made.at(-1)?.isOn).toBe(true);
	const state = vi.spyOn(document, 'visibilityState', 'get').mockReturnValue('hidden');
	document.dispatchEvent(new Event('visibilitychange'));
	expect(sound.track.enabled).toBe(false);
	expect(speech.made.at(-1)?.isOn).toBe(false);
	expect(bar.view?.isPaused).toBe(true);

	state.mockReturnValue('visible');
	document.dispatchEvent(new Event('visibilitychange'));
	expect(sound.track.enabled).toBe(true);
	expect(speech.made.at(-1)?.isOn).toBe(true);

	// A break of the speaker stays one.
	send(bar, 'coach-pause');
	state.mockReturnValue('hidden');
	document.dispatchEvent(new Event('visibilitychange'));
	state.mockReturnValue('visible');
	document.dispatchEvent(new Event('visibilitychange'));
	expect(bar.view?.isPaused).toBe(true);
	expect(sound.track.enabled).toBe(false);
});

it('stops listening altogether when the microphone is unplugged', async () => {
	const speech = fakeRecognition(true);
	const { bar } = await rehearse();
	sound.track.dispatchEvent(new Event('ended'));
	expect(speech.made.at(-1)?.isOn).toBe(false);
	expect(sound.isClosed()).toBe(true);
	expect(bar.view).toMatchObject({ isPaused: true, canPause: false });
	await vi.waitFor(() => expect(bar.view?.notice).toBe('No microphone was found.'));
	send(bar, 'coach-stop');
	await find('pptx-ui-coach-report');
});

it('lets go of the microphone when the show is over but still asks about its ink', async () => {
	const { root } = await rehearse();
	const question = root.appendChild(document.createElement('div'));
	question.setAttribute('role', 'alertdialog');
	question.setAttribute('aria-modal', 'true');
	isAsking = true;
	await vi.waitFor(() => expect(sound.track.stop).toHaveBeenCalled());
	expect(document.querySelector('pptx-ui-coach-bar')).toBeNull();
	question.remove();
	show = undefined;
	await find('pptx-ui-coach-report');
});

it('lets go of the microphone when the show cannot start', async () => {
	const { controller, startShow } = create();
	startShow.mockImplementation(() => {
		throw new Error('No show');
	});
	controller.start();
	const dialog = await find<PptxUiCoachStart>('pptx-ui-coach-start');
	await isKnown(dialog);
	send(dialog, 'coach-start');
	await vi.waitFor(() => expect(dialog.isConnected).toBe(false));
	expect(sound.track.stop).toHaveBeenCalled();
	expect(document.querySelector('pptx-ui-coach-bar')).toBeNull();
	const again = await find<PptxUiCoachStart>('pptx-ui-coach-start');
	expect(again.view?.failure).toBe('noShow');
});

it('offers no provider that cannot listen, and takes no broken word lists', async () => {
	const broken = { speech: { name: 'Own' }, fillers: [1], wording: [null], pace: 5 };
	const { bar } = await rehearse(broken as unknown as CoachHostOptions);
	expect(bar.view?.isPaused).toBe(false);
	send(bar, 'coach-stop');
	await find('pptx-ui-coach-report');
	expect(sound.track.stop).toHaveBeenCalled();
});

it('does nothing when the host turned it off, or without slides', async () => {
	create({ enabled: false }).controller.start();
	create({}, { slides: [] }).controller.start();
	await new Promise((resolve) => setTimeout(resolve, 50));
	expect(document.querySelector('pptx-ui-coach-start')).toBeNull();
});

it('ends with the presentation it runs in, but keeps the report of a show that is over', async () => {
	const { bar } = await rehearse();
	expect(document.querySelector('[data-pptx-held-text]')).toBeNull();
	replace?.();
	expect(sound.track.stop).toHaveBeenCalled();
	expect(bar.isConnected).toBe(false);

	show = undefined;
	send((await rehearse()).bar, 'coach-stop');
	const report = await find<PptxUiCoachReport>('pptx-ui-coach-report');
	replace?.();
	expect(report.isConnected).toBe(true);
});
