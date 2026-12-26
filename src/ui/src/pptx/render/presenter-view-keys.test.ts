// @vitest-environment happy-dom
import { afterEach, expect, it, vi } from 'vitest';

import type { PresentationKeyAction } from './presentation-keymap';
import type { PresentationSnapshot } from './presentation-session-types';
import {
	leavePresenterList,
	presenterKeyPatch,
	takePresenterControlKey,
} from './presenter-view-keys';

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

afterEach(() => document.body.replaceChildren());

/** Presses the keys in `target`; whether the console took the last one. */
function take(target: Element, ...keys: string[]): boolean {
	let isTaken = false;
	const listen = (event: KeyboardEvent) => (isTaken = takePresenterControlKey(event));
	document.addEventListener('keydown', listen);
	for (const key of keys)
		target.dispatchEvent(
			new KeyboardEvent('keydown', { key, bubbles: true, composed: true, cancelable: true }),
		);
	document.removeEventListener('keydown', listen);
	return isTaken;
}
function find(html: string, selector: string): Element {
	document.body.innerHTML = html;
	return document.body.querySelector(selector)!;
}

it('leaves Enter and Space to a button of the console that Tab moved to, not to a clicked one', () => {
	const html = '<button data-pptx-presenter-control="pen"></button>';
	const clicked = find(html, 'button');
	expect(take(document.body, 'b')).toBe(false);
	expect(take(clicked, ' ')).toBe(false);
	expect(take(clicked, 'Enter')).toBe(false);
	const reached = find(html, 'button');
	take(document.body, 'Tab', 'Shift');
	expect(take(reached, ' ')).toBe(true);
	expect(take(reached, 'Enter')).toBe(true);
	expect(take(reached, 'b')).toBe(false);
	expect(take(reached, 'ArrowRight')).toBe(false);
});

it('leaves every key but Escape to the notes while someone writes them', () => {
	const field = find(
		'<section data-pptx-presenter-notes><textarea></textarea></section>',
		'textarea',
	);
	for (const key of ['b', ' ', '3', 'ArrowRight', 'Enter'])
		expect(take(field, key), key).toBe(true);
	expect(take(field, 'Escape')).toBe(false);
});

it('goes on with the show when the focus stayed where the show was started', () => {
	const button = find('<button></button>', 'button');
	take(document.body, 'Tab');
	expect(take(button, ' ')).toBe(false);
	expect(take(find('<input />', 'input'), 'ArrowRight')).toBe(false);
});

it('closes the list of all slides with Escape before the show, and gives the focus back', () => {
	const list = find(
		'<div tabindex="-1"><div data-pptx-presenter-navigator><button></button><button></button></div></div>',
		'[data-pptx-presenter-navigator]',
	);
	const [close, tile] = list.querySelectorAll('button');
	const onClose = vi.fn(() => {
		leavePresenterList(list);
		list.remove();
	});
	close!.addEventListener('click', onClose);
	tile!.focus();
	expect(take(document.body, 'Escape')).toBe(true);
	expect(onClose).toHaveBeenCalledOnce();
	expect(document.activeElement).toBe(document.body.firstElementChild);
	expect(take(document.body, 'Escape')).toBe(false);
});
