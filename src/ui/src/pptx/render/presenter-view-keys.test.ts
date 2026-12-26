import { expect, it } from 'vitest';

import type { PresentationKeyAction } from './presentation-keymap';
import type { PresentationSnapshot } from './presentation-session-types';
import { presenterKeyPatch } from './presenter-view-keys';

const snapshot: PresentationSnapshot = {
	slideIndex: 1,
	buildStep: 0,
	sequence: 0,
	blackout: 'none',
	paused: false,
	elapsedMs: 0,
};
const patch = (key: PresentationKeyAction, more: Partial<PresentationSnapshot> = {}) =>
	presenterKeyPatch(key, { ...snapshot, ...more }, 1);

it('picks the pointer tool where it is, and the arrow for none', () => {
	const pointer = { tool: 'pen' as const, x: 0.2, y: 0.3, color: '#00ff00' };
	expect(patch({ action: 'pointerTool', tool: 'laser' }, { pointer })).toEqual({
		pointer: { ...pointer, tool: 'laser' },
	});
	expect(patch({ action: 'pointerTool', tool: 'arrow' })?.pointer?.tool).toBe('none');
});

it('switches the blank screen and the ink on and off', () => {
	expect(patch({ action: 'toggleBlackScreen' })).toEqual({ blackout: 'black' });
	expect(patch({ action: 'toggleWhiteScreen' }, { blackout: 'white' })).toEqual({
		blackout: 'none',
	});
	expect(patch({ action: 'toggleInkMarkup' })).toEqual({ inkMarkupVisible: false });
	expect(patch({ action: 'toggleInkMarkup' }, { inkMarkupVisible: false })).toEqual({
		inkMarkupVisible: true,
	});
});

it('erases the ink of the slide on screen only', () => {
	const stroke = { tool: 'pen' as const, color: '#ff0000', width: 2, points: [] };
	const inkStrokes = [
		{ ...stroke, id: 'a', slideIndex: 1 },
		{ ...stroke, id: 'b', slideIndex: 2 },
	];
	expect(patch({ action: 'eraseAnnotations' }, { inkStrokes })?.inkStrokes).toEqual([
		inkStrokes[1],
	]);
});

it('leaves the other keys to the show', () => {
	expect(patch({ action: 'next' })).toBeUndefined();
	expect(patch({ action: 'end' })).toBeUndefined();
});
