// @vitest-environment jsdom

import { afterEach, describe, expect, it, vi } from 'vitest';

import { activateModalFocus } from './modal-focus';

afterEach(() => {
	document.body.replaceChildren();
});

function setup(): {
	opener: HTMLButtonElement;
	panel: HTMLDivElement;
	controls: HTMLButtonElement[];
} {
	const opener = document.createElement('button');
	opener.textContent = 'Open';
	const panel = document.createElement('div');
	panel.tabIndex = -1;
	const first = document.createElement('button');
	const last = document.createElement('button');
	panel.append(first, last);
	document.body.append(opener, panel);
	opener.focus();
	return { opener, panel, controls: [first, last] };
}

describe('activateModalFocus', () => {
	it('restores an opener inside nested open shadow roots', async () => {
		const { panel } = setup();
		const host = document.createElement('div');
		const nested = document.createElement('div');
		const button = document.createElement('button');
		host.attachShadow({ mode: 'open' }).append(nested);
		nested.attachShadow({ mode: 'open' }).append(button);
		document.body.append(host);
		button.focus();
		const release = activateModalFocus(panel);
		await Promise.resolve();
		release();
		expect(nested.shadowRoot!.activeElement).toBe(button);
	});

	it('moves focus into the modal and restores the opener', async () => {
		const { opener, panel, controls } = setup();
		const release = activateModalFocus(panel);
		await Promise.resolve();
		expect(document.activeElement).toBe(controls[0]);
		release();
		expect(document.activeElement).toBe(opener);
	});

	it('leaves focus in a dialog the modal opened before it closed', async () => {
		const { opener, panel } = setup();
		const release = activateModalFocus(panel);
		await Promise.resolve();
		const dialogButton = document.createElement('button');
		document.body.append(dialogButton);
		dialogButton.focus();
		panel.remove();
		release();
		expect(document.activeElement).toBe(dialogButton);
		expect(document.activeElement).not.toBe(opener);
	});

	it('restores the opener when focus was lost with the removed modal', async () => {
		const { opener, panel } = setup();
		const release = activateModalFocus(panel);
		await Promise.resolve();
		panel.remove();
		release();
		expect(document.activeElement).toBe(opener);
	});

	it('takes the focus once the full screen that kept it is left', async () => {
		const { opener, panel, controls } = setup();
		// As a browser does while another element fills the screen.
		let full: Element | null = opener;
		Object.defineProperty(document, 'fullscreenElement', { configurable: true, get: () => full });
		const focus = vi.spyOn(controls[0]!, 'focus').mockImplementation(() => {
			if (!full) HTMLElement.prototype.focus.call(controls[0]);
		});
		try {
			const release = activateModalFocus(panel);
			await Promise.resolve();
			expect(document.activeElement).toBe(opener);
			full = null;
			document.dispatchEvent(new Event('fullscreenchange'));
			expect(document.activeElement).toBe(controls[0]);
			document.dispatchEvent(new Event('fullscreenchange'));
			expect(focus).toHaveBeenCalledTimes(2);
			release();
		} finally {
			Reflect.deleteProperty(document, 'fullscreenElement');
		}
	});

	it('consumes Escape and invokes the close callback', async () => {
		const { panel } = setup();
		const onEscape = vi.fn();
		const release = activateModalFocus(panel, { onEscape });
		await Promise.resolve();
		const event = new KeyboardEvent('keydown', { key: 'Escape', bubbles: true, cancelable: true });
		document.dispatchEvent(event);
		expect(event.defaultPrevented).toBeTruthy();
		expect(onEscape).toHaveBeenCalledOnce();
		release();
	});

	it('takes an Escape that is held down without closing for it', () => {
		const { panel } = setup();
		const onEscape = vi.fn();
		const release = activateModalFocus(panel, { onEscape });
		const held = new KeyboardEvent('keydown', {
			key: 'Escape',
			repeat: true,
			bubbles: true,
			cancelable: true,
		});
		document.dispatchEvent(held);
		expect(held.defaultPrevented).toBeTruthy();
		expect(onEscape).not.toHaveBeenCalled();
		release();
	});

	it('leaves Escape to an open select popup so the dialog stays open', () => {
		const { panel } = setup();
		const select = document.createElement('pptx-ui-select');
		panel.append(select);
		const onEscape = vi.fn();
		const release = activateModalFocus(panel, { onEscape });
		const press = (): KeyboardEvent => {
			const event = new KeyboardEvent('keydown', {
				key: 'Escape',
				bubbles: true,
				cancelable: true,
			});
			select.dispatchEvent(event);
			return event;
		};
		select.setAttribute('open', '');
		expect(press().defaultPrevented).toBeFalsy();
		expect(onEscape).not.toHaveBeenCalled();
		select.removeAttribute('open');
		expect(press().defaultPrevented).toBeTruthy();
		expect(onEscape).toHaveBeenCalledOnce();
		release();
	});
});
