// @vitest-environment jsdom
import { describe, expect, it, vi } from 'vitest';
import { activityShortcut, activityShortcutLabel, allowsTeamsShortcut } from './activity-shortcuts';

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

	it.each([
		['textarea', true],
		['dialog', false],
	] as const)('keeps global search available from %s only when appropriate', (tag, expected) => {
		const element = document.createElement(tag);
		const listener = vi.fn();
		element.addEventListener('keydown', (event) => {
			if (event instanceof KeyboardEvent) listener(allowsTeamsShortcut(event, 'search'));
		});
		element.dispatchEvent(new KeyboardEvent('keydown', { ...modifiers, key: 'E', repeat: true }));

		expect(listener).toHaveBeenCalledExactlyOnceWith(expected);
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

describe('the Microsoft Teams web composer shortcut', () => {
	it.each([
		[{ key: 'R' }, true],
		[{ key: 'r' }, true],
		[{ key: 'e' }, false],
		[{ key: 'r', shiftKey: false }, false],
		[{ key: 'r', ctrlKey: true }, false],
		[{ key: 'r', metaKey: true }, false],
		[{ key: 'r', modifierAltGraph: true }, false],
		[{ key: 'r', isComposing: true }, false],
	] as const)('accepts only the compose navigation chord: %j', (input, expected) => {
		expect(
			allowsTeamsShortcut(
				new KeyboardEvent('keydown', { altKey: true, shiftKey: true, ...input }),
				'compose',
			),
		).toBe(expected);
	});

	it.each(['textarea', 'dialog'] as const)('does not steal focus from %s', (tag) => {
		const element = document.createElement(tag);
		const listener = vi.fn();
		element.addEventListener('keydown', (event) => {
			if (event instanceof KeyboardEvent) listener(allowsTeamsShortcut(event, 'compose'));
		});
		element.dispatchEvent(new KeyboardEvent('keydown', { key: 'r', altKey: true, shiftKey: true }));
		expect(listener).toHaveBeenCalledExactlyOnceWith(false);
	});
});
