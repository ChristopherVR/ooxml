import type { PptxSlide } from 'ooxml-core/pptx';
import { describe, expect, it } from 'vitest';

import {
	createShowGate,
	decideShowUpdate,
	shownSlideChange,
	type ShownSlideChange,
} from './show-gate';
import {
	continuesAutoAdvance,
	continuesPlayback,
	showUpdateNotice,
	slideContinuity,
	type LiveSlideShow,
} from './show-updates';

const show = (more: Partial<LiveSlideShow> = {}): LiveSlideShow => ({
	isKeptUpdated: true,
	isAtRest: true,
	slideId: 'b',
	isPlaying: false,
	...more,
});
const change = (more: Partial<ShownSlideChange> = {}): ShownSlideChange => ({
	isRemoved: false,
	isChanged: false,
	hasOtherAnimations: false,
	...more,
});

describe('decideShowUpdate', () => {
	it.each([
		['another slide changed', {}, {}, false, 'apply'],
		['the slide on screen changed', {}, { isChanged: true }, false, 'apply'],
		['a video of another slide version plays', { isPlaying: true }, {}, false, 'apply'],
		['it changed under a video', { isPlaying: true }, { isChanged: true }, false, 'wait'],
		['its effects changed', {}, { isChanged: true, hasOtherAnimations: true }, false, 'wait'],
		['it is gone', {}, { isRemoved: true, isChanged: true }, false, 'wait'],
		['it is gone and the presenter asks', {}, { isRemoved: true, isChanged: true }, true, 'apply'],
		['the show is not kept updated', { isKeptUpdated: false }, {}, false, 'hold'],
		['the presenter asks in such a show', { isKeptUpdated: false }, {}, true, 'apply'],
		['a transition runs', { isAtRest: false }, {}, false, 'later'],
		['a transition runs and the presenter asks', { isAtRest: false }, {}, true, 'later'],
	] as const)('when %s', (_name, now, what, isAsked, decision) => {
		expect(decideShowUpdate(show(now), change(what), isAsked)).toBe(decision);
	});
});

describe('shownSlideChange', () => {
	const slide = (id: string, more: Partial<PptxSlide> = {}) =>
		({ id, elements: [], slideNumber: 1, rId: id, ...more }) as unknown as PptxSlide;
	const deck = (slides: PptxSlide[], templates = {}, width = 960) => ({
		slides,
		templates,
		canvasSize: { width, height: 540 },
	});
	const [a, b] = [slide('a'), slide('b', { nativeAnimations: [] })];

	it('finds the slide by its id, wherever it moved', () => {
		expect(shownSlideChange('b', deck([a!, b!]), deck([b!, slide('a')]))).toEqual(change());
		expect(shownSlideChange('b', deck([a!, b!]), deck([a!]))).toMatchObject({ isRemoved: true });
		expect(shownSlideChange(undefined, deck([a!]), deck([b!]))).toEqual(change());
	});

	it('tells its own content, its layout and its size from its effects', () => {
		const isChanged = change({ isChanged: true });
		const before = deck([a!, b!], { b: [] });
		const same = before.templates;
		expect(shownSlideChange('b', before, deck([a!, { ...b! }], same))).toEqual(isChanged);
		expect(shownSlideChange('b', before, deck([a!, b!], { b: [] }))).toEqual(isChanged);
		expect(shownSlideChange('b', before, deck([a!, b!], same, 1280))).toEqual(isChanged);
		const other = { ...b!, rawTiming: { 'p:tnLst': {} } } as PptxSlide;
		expect(shownSlideChange('b', before, deck([a!, other], same))).toEqual({
			...isChanged,
			hasOtherAnimations: true,
		});
	});
});

describe('createShowGate', () => {
	const setup = () => {
		const state: { show: LiveSlideShow | undefined } = { show: show() };
		const gate = createShowGate(() => state.show);
		const admits = (what: Partial<ShownSlideChange>, isAsked = false) => {
			try {
				gate.admit(() => change(what), isAsked);
				return true;
			} catch (error) {
				expect(error).toMatchObject({ code: 'busy' });
				return false;
			}
		};
		return { state, gate, admits };
	};

	it('holds nothing while no show runs', () => {
		const { state, gate, admits } = setup();
		state.show = undefined;
		expect([gate.isMoving(), gate.isHeld(), gate.isBlocked()]).toEqual([false, false, false]);
		expect(admits({ isRemoved: true })).toBe(true);
		expect(() => gate.admitReopening()).not.toThrow();
	});

	it('asks for nothing until the slide that would be disturbed is left', () => {
		const { state, gate, admits } = setup();
		expect(gate.isHeld()).toBe(false);
		expect(admits({ isRemoved: true })).toBe(false);
		expect(gate.isHeld()).toBe(true);
		expect(gate.isBlocked()).toBe(false);
		state.show = show({ slideId: 'c' });
		expect(gate.isHeld()).toBe(false);
		// Back on it, the version is looked at again.
		state.show = show();
		expect(gate.isHeld()).toBe(false);
	});

	it('goes on once the version is shown after all', () => {
		const { gate, admits } = setup();
		admits({ isRemoved: true });
		expect(admits({ isRemoved: true }, true)).toBe(true);
		gate.shown();
		expect(gate.isHeld()).toBe(false);
	});

	it('leaves a version that needs the presentation reopened to the end of the show', () => {
		const { state, gate } = setup();
		expect(() => gate.admitReopening()).toThrow();
		state.show = show({ slideId: 'c' });
		expect([gate.isHeld(), gate.isBlocked()]).toEqual([true, true]);
		state.show = undefined;
		expect([gate.isHeld(), gate.isBlocked()]).toEqual([false, false]);
		state.show = show();
		expect(gate.isHeld()).toBe(false);
	});
});

it('tells the presenter of a version that waits, and whether it can be shown now', () => {
	const status = { waiting: true };
	expect(showUpdateNotice({})).toBeUndefined();
	expect(showUpdateNotice({ status: { waiting: false }, canUpdateShow: false })).toBeUndefined();
	expect(showUpdateNotice({ status, canUpdateShow: true })).toBe('canUpdate');
	expect(showUpdateNotice({ status, canUpdateShow: false })).toBe('afterShow');
});

it('goes on at the step it is at while only the content of the slide changes', () => {
	const slide = (more: object) => ({ id: 'a', elements: [], ...more }) as unknown as PptxSlide;
	const before = slide({ animations: [{ elementId: 'x' }] });
	expect(continuesPlayback(before, { ...before, notes: 'New' })).toBe(true);
	expect(continuesPlayback(before, slide({ animations: [] }))).toBe(false);
	expect(continuesPlayback(before, { ...before, id: 'b' })).toBe(false);
	expect(continuesPlayback(before, undefined)).toBe(false);
	expect(continuesAutoAdvance(before, { ...before, notes: 'New' })).toBe(true);
	const timed = slide({ ...before, transition: { advanceAfterMs: 5 } });
	expect(continuesPlayback(before, timed)).toBe(true);
	expect(continuesAutoAdvance(before, timed)).toBe(false);
});

it('goes on only when the same slide got other content', () => {
	const slide = (id: string, more: object = {}) =>
		({ id, elements: [], ...more }) as unknown as PptxSlide;
	const goesOn = slideContinuity('playback');
	const first = slide('a');
	expect(goesOn(first, true)).toBe(false);
	// Nothing of the slide changed, so something else asks to start it again.
	expect(goesOn(first, true)).toBe(false);
	expect(goesOn(slide('a', { notes: 'New' }), true)).toBe(true);
	expect(goesOn(slide('a'), false)).toBe(false);
	expect(goesOn(slide('b'), false)).toBe(false);
});
