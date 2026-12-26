// @vitest-environment happy-dom
/**
 * The slide-show shortcuts vanilla used to swallow.
 *
 * `mapPresentationKey` has resolved Ctrl+H (`toggleChrome`) and Ctrl+S
 * (`showAllSlides`) for as long as it has existed, and this module had no case
 * for either. That is not the same as "unbound": the handler `preventDefault()`s
 * every action the map claims, so both chords were taken off the browser AND
 * dropped, which is the one outcome worse than doing nothing.
 */
import { describe, expect, it, vi } from 'vitest';

import { attachKeyboardNavigation } from './keyboard';
import type { KeyboardHandlers } from './keyboard';

/** A root with the show shortcuts attached and every handler stubbed. */
function harness(overrides: Partial<KeyboardHandlers> = {}): {
	root: HTMLElement;
	handlers: KeyboardHandlers;
	detach: () => void;
} {
	const root = document.createElement('div');
	document.body.append(root);
	const handlers: KeyboardHandlers = {
		next: vi.fn(),
		prev: vi.fn(),
		first: vi.fn(),
		last: vi.fn(),
		escape: vi.fn(),
		isPresenting: () => true,
		toggleChrome: vi.fn(),
		showAllSlides: vi.fn(),
		...overrides,
	};
	return { root, handlers, detach: attachKeyboardNavigation(root, handlers) };
}

/** Dispatch one chord at the root and report whether it was consumed. */
function press(root: HTMLElement, key: string): boolean {
	const event = new KeyboardEvent('keydown', {
		key,
		ctrlKey: true,
		bubbles: true,
		cancelable: true,
	});
	root.dispatchEvent(event);
	return event.defaultPrevented;
}

/** Dispatch a bare or Shift-modified F5, optionally from a given target. */
function pressF5(
	root: HTMLElement,
	options: { shiftKey?: boolean; target?: HTMLElement } = {},
): boolean {
	const event = new KeyboardEvent('keydown', {
		key: 'F5',
		shiftKey: options.shiftKey ?? false,
		bubbles: true,
		cancelable: true,
	});
	(options.target ?? root).dispatchEvent(event);
	return event.defaultPrevented;
}

it('leaves Space to the button of Presenter View that Tab moved to', () => {
	const { root, handlers, detach } = harness();
	const button = root.appendChild(document.createElement('button'));
	button.dataset.pptxPresenterControl = 'pen';
	const press = (target: Element, key: string): void => {
		target.dispatchEvent(new KeyboardEvent('keydown', { key, bubbles: true, cancelable: true }));
	};
	try {
		press(root, 'Tab');
		press(button, ' ');
		expect(handlers.next).not.toHaveBeenCalled();
		press(root, ' ');
		// After a click it goes on with the show.
		press(button, ' ');
		expect(handlers.next).toHaveBeenCalledTimes(2);
	} finally {
		detach();
		root.remove();
	}
});

describe('the F5/Shift+F5 start-show keys', () => {
	it('a bare F5 starts the show from the beginning and prevents the reload', () => {
		const { root, handlers, detach } = harness({
			isPresenting: () => false,
			startFromBeginning: vi.fn(),
			startFromCurrent: vi.fn(),
		});
		try {
			expect(pressF5(root)).toBeTruthy();
			expect(handlers.startFromBeginning).toHaveBeenCalledOnce();
			expect(handlers.startFromCurrent).not.toHaveBeenCalled();
		} finally {
			detach();
			root.remove();
		}
	});

	it('shift+F5 starts the show from the current slide', () => {
		const { root, handlers, detach } = harness({
			isPresenting: () => false,
			startFromBeginning: vi.fn(),
			startFromCurrent: vi.fn(),
		});
		try {
			expect(pressF5(root, { shiftKey: true })).toBeTruthy();
			expect(handlers.startFromCurrent).toHaveBeenCalledOnce();
			expect(handlers.startFromBeginning).not.toHaveBeenCalled();
		} finally {
			detach();
			root.remove();
		}
	});

	it('does nothing and leaves the reload to the browser while a show is running', () => {
		const { root, handlers, detach } = harness({
			isPresenting: () => true,
			startFromBeginning: vi.fn(),
			startFromCurrent: vi.fn(),
		});
		try {
			expect(pressF5(root)).toBeFalsy();
			expect(handlers.startFromBeginning).not.toHaveBeenCalled();
		} finally {
			detach();
			root.remove();
		}
	});

	it('still starts the show when the caret is in a text field (read-only or mid-edit)', () => {
		const { root, handlers, detach } = harness({
			isPresenting: () => false,
			startFromBeginning: vi.fn(),
			startFromCurrent: vi.fn(),
		});
		const input = document.createElement('input');
		root.appendChild(input);
		try {
			// The form-field guard below exists for the paging shortcuts; F5 must not
			// sit behind it, matching PowerPoint starting a show with the caret in a
			// text box.
			expect(pressF5(root, { target: input })).toBeTruthy();
			expect(handlers.startFromBeginning).toHaveBeenCalledOnce();
		} finally {
			detach();
			root.remove();
		}
	});
});

describe('the macOS Command+period shortcut', () => {
	it.each([true, false])('is consumed only while presenting (%s)', (presenting) => {
		const toggleBlank = vi.fn();
		const { root, handlers, detach } = harness({ isPresenting: () => presenting, toggleBlank });
		try {
			const event = new KeyboardEvent('keydown', {
				key: '.',
				metaKey: true,
				bubbles: true,
				cancelable: true,
			});
			root.dispatchEvent(event);

			expect(event.defaultPrevented).toBe(presenting);
			expect(handlers.escape).toHaveBeenCalledTimes(presenting ? 1 : 0);
			expect(toggleBlank).not.toHaveBeenCalled();
		} finally {
			detach();
			root.remove();
		}
	});
});

describe('slide-show chrome shortcuts', () => {
	it('the Ctrl+H chord toggles the show chrome', () => {
		const { root, handlers, detach } = harness();
		try {
			expect(press(root, 'h'), 'the map claims Ctrl+H, so the show consumes it').toBeTruthy();
			expect(handlers.toggleChrome).toHaveBeenCalledOnce();
		} finally {
			detach();
			root.remove();
		}
	});

	it('the Ctrl+S chord raises the "See All Slides" navigator', () => {
		const { root, handlers, detach } = harness();
		try {
			expect(press(root, 's')).toBeTruthy();
			expect(handlers.showAllSlides).toHaveBeenCalledOnce();
		} finally {
			detach();
			root.remove();
		}
	});

	it('leaves both chords to the browser outside a running show', () => {
		const { root, handlers, detach } = harness({ isPresenting: () => false });
		try {
			expect(press(root, 's'), 'Ctrl+S is the browser save dialog in the editor').toBeFalsy();
			expect(handlers.showAllSlides).not.toHaveBeenCalled();
			expect(handlers.toggleChrome).not.toHaveBeenCalled();
		} finally {
			detach();
			root.remove();
		}
	});
});

/**
 * Keys typed into a field belong to it. The guard matched only `INPUT`, `TEXTAREA` and `SELECT`
 * by tag, so the rich speaker-notes editor (an editable region) sent Space, the arrows, Home, End
 * and the Page keys on to slide navigation instead of its caret.
 */
describe('keys typed into a text field', () => {
	const KEYS = [' ', 'ArrowDown', 'ArrowUp', 'Home', 'End', 'PageDown'];

	/** Press `key` on `target`; true when something prevented its default. */
	function pressOn(target: HTMLElement, key: string): boolean {
		const event = new KeyboardEvent('keydown', { key, bubbles: true, cancelable: true });
		target.dispatchEvent(event);
		return event.defaultPrevented;
	}

	it('leaves them to a textarea, an input and an editable region', () => {
		const { root, handlers, detach } = harness({ isPresenting: () => false });
		const editable = document.createElement('div');
		editable.contentEditable = 'true';
		const fields = [document.createElement('textarea'), document.createElement('input'), editable];
		root.append(...fields);
		try {
			for (const field of fields) {
				for (const key of KEYS) {
					expect(pressOn(field, key), `${field.tagName} ${JSON.stringify(key)}`).toBeFalsy();
				}
			}
			expect(handlers.next).not.toHaveBeenCalled();
			expect(handlers.prev).not.toHaveBeenCalled();
			expect(handlers.first).not.toHaveBeenCalled();
			expect(handlers.last).not.toHaveBeenCalled();
		} finally {
			detach();
			root.remove();
		}
	});

	it('still pages the slides from anywhere else', () => {
		const { root, handlers, detach } = harness({ isPresenting: () => false });
		const pane = document.createElement('div');
		root.append(pane);
		try {
			expect(pressOn(pane, ' ')).toBeTruthy();
			expect(handlers.next).toHaveBeenCalledOnce();
		} finally {
			detach();
			root.remove();
		}
	});

	it('leaves a Space the zoomed slide took to pan, and still pages on the other keys', () => {
		const { root, handlers, detach } = harness({ isPresenting: () => false });
		const pane = document.createElement('div');
		root.append(pane);
		// `attachViewportNavigation` claims Space at a document capture listener.
		const claim = (event: KeyboardEvent) => event.key === ' ' && event.preventDefault();
		document.addEventListener('keydown', claim, true);
		try {
			pressOn(pane, ' ');
			expect(handlers.next).not.toHaveBeenCalled();
			expect(pressOn(pane, 'ArrowDown')).toBeTruthy();
			expect(handlers.next).toHaveBeenCalledOnce();
		} finally {
			document.removeEventListener('keydown', claim, true);
			detach();
			root.remove();
		}
	});

	it('leaves ArrowDown to a context menu or the ribbon tab row instead of paging', () => {
		const { root, handlers, detach } = harness({ isPresenting: () => false });
		const menu = document.createElement('div');
		menu.setAttribute('role', 'menu');
		const item = document.createElement('button');
		item.setAttribute('role', 'menuitem');
		menu.append(item);
		const tabs = document.createElement('div');
		tabs.setAttribute('role', 'tablist');
		const tab = document.createElement('button');
		tab.setAttribute('role', 'tab');
		tabs.append(tab);
		root.append(menu, tabs);
		try {
			pressOn(item, 'ArrowDown');
			pressOn(tab, 'ArrowDown');
			expect(handlers.next).not.toHaveBeenCalled();
			// A menu that claimed the key keeps it even from outside a role.
			const claimed = new KeyboardEvent('keydown', {
				key: 'ArrowUp',
				bubbles: true,
				cancelable: true,
			});
			claimed.preventDefault();
			root.dispatchEvent(claimed);
			expect(handlers.prev).not.toHaveBeenCalled();
			pressOn(root, 'ArrowDown');
			expect(handlers.next).toHaveBeenCalledOnce();
		} finally {
			detach();
			root.remove();
		}
	});

	it('leaves the arrows unclaimed for the editor while an object is selected', () => {
		let selected = true;
		const { root, handlers, detach } = harness({
			isPresenting: () => false,
			hasEditorSelection: () => selected,
		});
		try {
			// The editor's listener runs next on this root and nudges or deselects.
			expect(pressOn(root, 'ArrowRight')).toBe(false);
			expect(pressOn(root, 'ArrowUp')).toBe(false);
			expect(handlers.next).not.toHaveBeenCalled();
			expect(handlers.prev).not.toHaveBeenCalled();
			expect(pressOn(root, 'PageDown')).toBe(true);
			expect(handlers.next).toHaveBeenCalledOnce();
			selected = false;
			expect(pressOn(root, 'ArrowRight')).toBe(true);
			expect(handlers.next).toHaveBeenCalledTimes(2);
			// Escape is the editor's outside a show (shortcut reference, format painter, selection).
			expect(pressOn(root, 'Escape')).toBe(false);
		} finally {
			detach();
			root.remove();
		}
	});
});
