import type { PresentationSnapshot } from 'ooxml-ui/pptx';
import { afterEach, describe, expect, it, vi } from 'vitest';

import { createPresenterViewKeys } from './presenter-view-keys';

afterEach(() => document.body.replaceChildren());

function setup(at = 0, showIndexes: readonly number[] = [0, 2, 3]) {
	let snapshot: PresentationSnapshot = {
		slideIndex: at,
		buildStep: 0,
		sequence: 0,
		blackout: 'none',
		paused: false,
		elapsedMs: 0,
	};
	let isListOpen = false;
	const goTo = vi.fn();
	const move = vi.fn();
	const end = vi.fn();
	const toggleSubtitles = vi.fn();
	const handle = createPresenterViewKeys({
		snapshot: () => snapshot,
		update: (patch) => {
			snapshot = { ...snapshot, ...patch };
		},
		slideCount: () => 4,
		activeSlideIndex: () => at,
		showIndexes: () => showIndexes,
		goTo,
		move,
		slideListOpen: () => isListOpen,
		setSlideListOpen: (isOpen) => {
			isListOpen = isOpen;
		},
		toggleSubtitles,
		end,
	});
	document.body.addEventListener('keydown', handle);
	return {
		press(key: string, init: KeyboardEventInit = {}, target: Element = document.body) {
			const event = new KeyboardEvent('keydown', {
				key,
				bubbles: true,
				cancelable: true,
				composed: true,
				...init,
			});
			target.dispatchEvent(event);
			return event;
		},
		stop: () => document.body.removeEventListener('keydown', handle),
		snapshot: () => snapshot,
		isListOpen: () => isListOpen,
		goTo,
		move,
		end,
		toggleSubtitles,
	};
}

describe('the keys of Presenter View', () => {
	it('ends the show with Escape, after the slide list', () => {
		const view = setup();
		view.press('s', { ctrlKey: true });
		expect(view.isListOpen()).toBe(true);
		view.press('Escape');
		expect(view.isListOpen()).toBe(false);
		expect(view.end).not.toHaveBeenCalled();
		view.press('Escape');
		expect(view.end).toHaveBeenCalledOnce();
		view.stop();
	});

	it('blanks the screen with B and W, and shows the slide again', () => {
		const view = setup();
		view.press('b');
		expect(view.snapshot().blackout).toBe('black');
		view.press('w');
		expect(view.snapshot().blackout).toBe('white');
		view.press('w');
		expect(view.snapshot().blackout).toBe('none');
		view.stop();
	});

	it('picks the pointer tools and clears the ink of this slide only', () => {
		const view = setup();
		view.press('p', { ctrlKey: true });
		expect(view.snapshot().pointer?.tool).toBe('pen');
		view.press('l', { ctrlKey: true });
		expect(view.snapshot().pointer?.tool).toBe('laser');
		view.press('a', { ctrlKey: true });
		expect(view.snapshot().pointer?.tool).toBe('none');
		view.press('m', { ctrlKey: true });
		expect(view.snapshot().inkMarkupVisible).toBe(false);
		const stroke = { tool: 'pen' as const, color: '#f00', width: 2, points: [] };
		view.snapshot().inkStrokes = [
			{ ...stroke, id: 'a', slideIndex: 0 },
			{ ...stroke, id: 'b', slideIndex: 1 },
		];
		view.press('e');
		expect(view.snapshot().inkStrokes?.map(({ id }) => id)).toEqual(['b']);
		view.stop();
	});

	it('steps through the show and goes to a typed number', () => {
		const view = setup(0);
		view.press('ArrowRight');
		view.press('End');
		view.press('2');
		view.press('Enter');
		view.press('ArrowLeft');
		expect(view.move.mock.calls).toEqual([[1], [-1]]);
		expect(view.goTo.mock.calls).toEqual([[3], [1]]);
		view.stop();
	});

	it('leaves keys to a focused button or text field', () => {
		const view = setup();
		const button = document.body.appendChild(document.createElement('button'));
		button.dataset['pptxPresenterControl'] = 'pen';
		const notes = document.body.appendChild(document.createElement('section'));
		notes.dataset['pptxPresenterNotes'] = '';
		const field = notes.appendChild(document.createElement('textarea'));
		view.press('Tab');
		expect(view.press('Enter', {}, button).defaultPrevented).toBe(false);
		expect(view.press('b', {}, field).defaultPrevented).toBe(false);
		expect(view.press('b', {}, button).defaultPrevented).toBe(true);
		expect(view.goTo).not.toHaveBeenCalled();
		view.stop();
	});
});
