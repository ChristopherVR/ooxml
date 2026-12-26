// @vitest-environment jsdom
/** Keep Slides Updated around a running slide show, and the viewer its controls belong to. */
import type { PptxSlide } from 'ooxml-core/pptx';
import { afterEach, expect, it, vi } from 'vitest';

import { createViewerOptionsStore } from '../options/viewer-options-store';
import {
	createLiveShow,
	isStageAtRest,
	watchLiveShow,
	type LiveShow,
	type LiveShowDeps,
	type LiveShowView,
	type RunningShow,
} from './live-show';

const shows: LiveShow[] = [];
afterEach(() => {
	shows.splice(0).forEach((show) => show.stop());
	document.body.replaceChildren();
});

type State = ReturnType<LiveShowDeps['state']>;
const live = (more: Partial<State> = {}): State => ({
	isShared: false,
	status: { state: 'on', waiting: false },
	...more,
});

function setup(state: State = live()) {
	const root = document.body.appendChild(document.createElement('div'));
	const options = createViewerOptionsStore({ persist: false });
	const now = { state };
	const updateShow = vi.fn();
	const show = createLiveShow({
		root: () => root,
		options: () => options,
		translate: (key) => key.replace('pptx.slideShow.', ''),
		state: () => now.state,
		updateShow,
	});
	shows.push(show);
	show.changed();
	return { root, options, now, updateShow, show };
}
const running = (more: Partial<RunningShow> = {}): RunningShow => ({
	stage: () => null,
	slideId: () => 'a',
	changing: () => undefined,
	...more,
});
function watch(element: Element): LiveShowView[] {
	const seen: LiveShowView[] = [];
	watchLiveShow(element, (source) => source && seen.push(source.view()));
	return seen;
}

it('can be changed only where others can change the file', () => {
	const { show, now } = setup();
	expect(show.view()).toMatchObject({ isChecked: true, isEnabled: true, hint: 'keepUpdatedHint' });
	now.state = live({ status: { state: 'off', waiting: false } });
	expect(show.view()).toMatchObject({
		isChecked: false,
		isEnabled: false,
		hint: 'keepUpdatedAutoSave',
	});
	now.state = { isShared: false };
	expect(show.view()).toMatchObject({
		isChecked: false,
		isEnabled: false,
		hint: 'keepUpdatedUnavailable',
	});
	// A room always shows what the others do.
	now.state = { isShared: true };
	expect(show.view()).toMatchObject({
		isChecked: true,
		isEnabled: false,
		hint: 'keepUpdatedShared',
	});
});

it('is a setting of the viewer, which tells its controls', () => {
	const { show, options, root } = setup();
	const seen = watch(root.appendChild(document.createElement('i')));
	show.setKeepUpdated(false);
	expect(options.getOptions().advanced.slideShowKeepUpdated).toBe(false);
	expect(seen.map((view) => view.isChecked)).toEqual([true, false]);
	show.start(running());
	expect(show.running()).toMatchObject({ isKeptUpdated: false, slideId: 'a' });
});

it('offers a version that waits only while a show runs', () => {
	const status = { state: 'on', waiting: true };
	const { show } = setup(live({ status, canUpdateShow: true }));
	expect(show.view().notice).toBeUndefined();
	const end = show.start(running());
	expect(show.view().notice).toEqual({ text: 'updateWaiting', update: 'updateSlides' });
	end();
	expect(show.view().notice).toBeUndefined();
	expect(show.running()).toBeUndefined();
});

it('ends only the show that it started', () => {
	const { show } = setup();
	const endFirst = show.start(running());
	show.start(running({ slideId: () => 'b' }));
	endFirst();
	expect(show.running()?.slideId).toBe('b');
});

it('tells the show where each slide went', () => {
	const { show } = setup();
	const changing = vi.fn();
	show.start(running({ changing }));
	const slides = (...ids: string[]) => ids.map((id) => ({ id })) as PptxSlide[];
	show.changing({ before: slides('a', 'b', 'c'), now: slides('c', 'a'), slideAt: () => 1 });
	const { place, slideAt } = changing.mock.calls[0]![0];
	expect([place(0), place(1), place(2)]).toEqual([1, undefined, 0]);
	expect(slideAt(0)).toBe(1);
});

it.each<[string, { order?: number[]; at: number; hidden?: string[]; now: string; next: string }]>([
	['the next slide', { at: 1, now: 'acd', next: 'c' }],
	['not a slide that is hidden', { order: [0, 1, 3], at: 1, hidden: ['c'], now: 'acd', next: 'd' }],
	['the next of a custom show', { order: [3, 1, 0], at: 1, now: 'acd', next: 'a' }],
	['the one before at the end of the order', { order: [2, 0, 1], at: 1, now: 'acd', next: 'a' }],
	['past others that went with it', { at: 0, now: 'd', next: 'd' }],
	['near a hidden slide that was shown', { order: [0, 3], at: 1, now: 'acd', next: 'd' }],
])('goes on with %s when the slide on screen is gone', (_, { order, at, hidden, now, next }) => {
	const { show } = setup();
	const slides = (ids: string) =>
		[...ids].map((id) => ({ id, hidden: hidden?.includes(id) })) as PptxSlide[];
	const changing = vi.fn();
	show.start(running({ changing, ...(order && { order: () => order }) }));
	const after = slides(now);
	const slideAt = show.changing({ before: slides('abcd'), now: after, slideAt: () => 0 });
	expect(after[slideAt(at)]?.id).toBe(next);
	// The show and the rest of the viewer go on at the same slide.
	expect(changing.mock.calls[0]![0].slideAt(at)).toBe(slideAt(at));
});

it('passes by a slide that the same change hides', () => {
	const { show } = setup();
	show.start(running());
	const slide = (id: string, hidden = false) => ({ id, hidden }) as PptxSlide;
	const now = [slide('b', true), slide('c')];
	const slideAt = show.changing({
		before: [slide('a'), slide('b'), slide('c')],
		now,
		slideAt: () => 0,
	});
	expect(now[slideAt(0)]?.id).toBe('c');
});

it('gives a control the viewer it is in, also through a shadow root and from the stage', () => {
	const first = setup();
	const second = setup(live({ isShared: true }));
	const stage = document.body.appendChild(document.createElement('div'));
	second.show.start(running({ stage: () => stage }));
	const host = first.root.appendChild(document.createElement('div'));
	const inside = host.attachShadow({ mode: 'open' }).appendChild(document.createElement('i'));
	expect(watch(inside).at(-1)?.isEnabled).toBe(true);
	expect(watch(stage.appendChild(document.createElement('i'))).at(-1)?.isEnabled).toBe(false);
	// A dialog at the end of the page could belong to either of them, until one is gone.
	const loose = watch(document.body.appendChild(document.createElement('i')));
	expect(loose).toEqual([]);
	second.show.stop();
	expect(loose.at(-1)?.isEnabled).toBe(true);
});

it('tells which show runs, so that another feature can end it', () => {
	const { show } = setup();
	expect(show.current()).toBeUndefined();
	const end = vi.fn();
	const own = running({ end });
	const leave = show.start(own);
	expect(show.current()).toBe(own);
	show.current()?.end?.();
	expect(end).toHaveBeenCalledOnce();
	leave();
	expect(show.current()).toBeUndefined();
});

it('waits for the effects of the slide, not for the chrome or for one that never ends', () => {
	const stage = document.body.appendChild(document.createElement('div'));
	const shape = stage.appendChild(document.createElement('div'));
	const animation = (more: object, target: Element = shape, endTime = 500) => ({
		playState: 'running',
		effect: { target, getComputedTiming: () => ({ endTime }) },
		...more,
	});
	const isAtRest = (item: object) => {
		Object.assign(document, { getAnimations: () => [item] });
		try {
			return isStageAtRest(stage);
		} finally {
			Reflect.deleteProperty(document, 'getAnimations');
		}
	};
	expect(isAtRest(animation({}))).toBe(false);
	expect(isAtRest(animation({ playState: 'finished' }))).toBe(true);
	expect(isAtRest(animation({ transitionProperty: 'opacity' }))).toBe(true);
	expect(isAtRest(animation({}, shape, Infinity))).toBe(true);
	expect(isAtRest(animation({}, document.body))).toBe(true);
	expect(isStageAtRest(stage)).toBe(true);
});
