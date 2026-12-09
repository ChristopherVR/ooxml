// @vitest-environment jsdom
import { describe, expect, it, vi } from 'vitest';
import { activityShortcut, activityShortcutLabel } from './activity-shortcuts';

const modifiers = { ctrlKey: true, altKey: true, bubbles: true, composed: true };

describe('the Activity keyboard shortcut contract', () => {
	it.each([
		['u', 'unread', 'Control+Alt+U'],
		['M', 'mentions', 'Control+Alt+M'],
		['k', 'readAll', 'Control+Alt+K'],
	] as const)('matches %s and advertises the same keys', (key, action, label) => {
		expect(activityShortcut(new KeyboardEvent('keydown', { ...modifiers, key }))).toBe(action);
		expect(activityShortcutLabel(action)).toBe(label);
	});

	it.each([
		{ key: 'k', ctrlKey: false },
		{ key: 'k', altKey: false },
		{ key: 'k', shiftKey: true },
		{ key: 'k', metaKey: true },
		{ key: 'k', repeat: true },
		{ key: 'k', isComposing: true },
		{ key: 'c' },
	])('leaves unrelated or ineligible key events alone: %j', (options) => {
		expect(
			activityShortcut(new KeyboardEvent('keydown', { ...modifiers, ...options })),
		).toBeUndefined();
	});

	it('leaves AltGr and already-consumed events alone', () => {
		const altGraph = new KeyboardEvent('keydown', {
			...modifiers,
			key: 'k',
			modifierAltGraph: true,
		});
		const consumed = new KeyboardEvent('keydown', { ...modifiers, key: 'k', cancelable: true });
		consumed.preventDefault();

		expect(activityShortcut(altGraph)).toBeUndefined();
		expect(activityShortcut(consumed)).toBeUndefined();
	});

	it.each(['input', 'dialog'] as const)('respects a shadow-local %s', (tag) => {
		const host = document.createElement('div');
		const shadow = host.attachShadow({ mode: 'open' });
		const blocked = document.createElement(tag);
		const listener = vi.fn();
		shadow.append(blocked);
		host.addEventListener('keydown', (event) => listener(activityShortcut(event)));

		blocked.dispatchEvent(new KeyboardEvent('keydown', { ...modifiers, key: 'k' }));

		expect(listener).toHaveBeenCalledExactlyOnceWith(undefined);
	});
});
