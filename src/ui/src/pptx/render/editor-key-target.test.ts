// @vitest-environment jsdom
import { afterEach, describe, expect, it } from 'vitest';

import { isEditorTextInputTarget, isKeyOwnedByControl } from './editor-key-target';

function mount(html: string): HTMLElement {
	const host = document.createElement('div');
	host.innerHTML = html;
	document.body.appendChild(host);
	return host;
}

afterEach(() => {
	document.body.innerHTML = '';
});

describe('isEditorTextInputTarget across a shadow root', () => {
	it('sees the focused field inside a custom element host (SmartArt text pane Backspace)', () => {
		const host = mount('<div id="pane"></div>');
		const pane = host.querySelector('#pane') as HTMLElement;
		const root = pane.attachShadow({ mode: 'open' });
		root.innerHTML = '<input data-node="n1" />';
		(root.querySelector('input') as HTMLInputElement).focus();
		expect(isEditorTextInputTarget(pane)).toBe(true);
	});

	it('does not treat a shadow host without a focused field as text input', () => {
		const host = mount('<div id="pane"></div>');
		const pane = host.querySelector('#pane') as HTMLElement;
		pane.attachShadow({ mode: 'open' }).innerHTML = '<button>x</button>';
		expect(isEditorTextInputTarget(pane)).toBe(false);
	});
});

describe('isKeyOwnedByControl', () => {
	/** Ask while the event is dispatched, as a document listener does: `composedPath` is empty after. */
	function keydown(target: Element, key: string, init: KeyboardEventInit = {}): boolean {
		let owned = false;
		document.addEventListener('keydown', (event) => (owned = isKeyOwnedByControl(event)), {
			once: true,
		});
		target.dispatchEvent(
			new KeyboardEvent('keydown', { key, bubbles: true, composed: true, ...init }),
		);
		return owned;
	}

	it('gives the arrows to a menu, tab row or toolbar, even inside a shadow root', () => {
		const host = mount('<div id="host"></div><button id="plain">x</button>');
		const root = (host.querySelector('#host') as HTMLElement).attachShadow({ mode: 'open' });
		root.innerHTML = '<div role="menu"><button role="menuitem">Cut</button></div>';
		const item = root.querySelector('button') as HTMLElement;
		expect(keydown(item, 'ArrowDown')).toBe(true);
		expect(keydown(item, 'Delete')).toBe(true);
		expect(keydown(item, 'z', { ctrlKey: true })).toBe(false);
		expect(keydown(item, 'ArrowDown', { ctrlKey: true })).toBe(false);
		const plain = host.querySelector('#plain') as HTMLElement;
		expect(keydown(plain, 'ArrowDown')).toBe(false);
	});

	it('leaves Delete on a ribbon button to the editor, but not on a menu item', () => {
		const host = mount(
			'<div role="toolbar"><div role="tablist"><button role="tab">Home</button></div>' +
				'<button id="cmd">Bold</button><div role="menu"><button role="menuitem">Cut</button></div></div>',
		);
		const command = host.querySelector('#cmd') as HTMLElement;
		expect(keydown(command, 'Delete')).toBe(false);
		expect(keydown(command, 'Backspace')).toBe(false);
		expect(keydown(command, 'ArrowRight')).toBe(true);
		expect(keydown(host.querySelector('[role="tab"]') as HTMLElement, 'Delete')).toBe(false);
		expect(keydown(host.querySelector('[role="menuitem"]') as HTMLElement, 'Delete')).toBe(true);
	});

	it('honours a key another control already claimed', () => {
		expect(isKeyOwnedByControl({ key: 'ArrowDown', defaultPrevented: true })).toBe(true);
		expect(isKeyOwnedByControl({ key: 'Escape', defaultPrevented: true })).toBe(true);
		expect(isKeyOwnedByControl({ key: 'Escape' })).toBe(false);
		expect(isKeyOwnedByControl({ key: 'a', defaultPrevented: true })).toBe(false);
	});
});
