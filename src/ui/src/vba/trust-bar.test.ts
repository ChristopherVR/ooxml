import { afterEach, beforeAll, describe, expect, it } from 'vitest';
import { defineVbaTrustBar, type OfficeUiVbaTrustBar } from './trust-bar';
import type { VbaTrustModel } from './types';

beforeAll(() => defineVbaTrustBar());
afterEach(() => document.body.replaceChildren());

function mount(model: VbaTrustModel, locale = '') {
	const bar = document.createElement('office-ui-vba-trust-bar') as OfficeUiVbaTrustBar;
	bar.model = model;
	if (locale) bar.locale = locale;
	document.body.append(bar);
	const inner = bar.shadowRoot!.querySelector('office-ui-message-bar')!;
	const events: string[] = [];
	for (const type of ['enable', 'dismiss', 'details'])
		bar.addEventListener(`office-vba-trust-${type}`, () => events.push(type));
	const text = () => inner.shadowRoot!.querySelector('.text')!.textContent;
	const action = () => inner.shadowRoot!.querySelector<HTMLButtonElement>('button.action');
	const close = () => inner.shadowRoot!.querySelector<HTMLButtonElement>('button.close')!;
	const details = () => bar.shadowRoot!.querySelector<HTMLButtonElement>('button.details')!;
	const panel = () => bar.shadowRoot!.querySelector<HTMLElement>('#details')!;
	return { bar, inner, events, text, action, close, details, panel };
}

describe('office-ui-vba-trust-bar', () => {
	it('warns that macros are disabled and offers Enable Content', () => {
		const { inner, text, action, close, events } = mount({ kind: 'disabled' });
		expect(inner.getAttribute('data-kind')).toBe('security');
		expect(text()).toBe('SECURITY WARNINGMacros have been disabled.');
		expect(action()?.textContent).toBe('Enable Content');
		action()!.click();
		close().click();
		expect(events).toEqual(['enable', 'dismiss']);
		expect(close().getAttribute('aria-label')).toBe('Dismiss macro warning');
	});

	it('names the file when the bar is not about the open document', () => {
		const { text, action } = mount({ kind: 'disabled', file: 'Tools.xlsm' });
		expect(text()).toContain('\u2068Tools.xlsm\u2069: Macros have been disabled.');
		expect(action()).not.toBeNull();
		const blocked = mount({ kind: 'internet', file: 'Tools.xlsm' }, 'fr');
		expect(blocked.text()).toContain('Tools.xlsm\u2069 : Les macros sont bloquées');
		expect(blocked.action()).toBeNull();
	});

	it('takes no key that is still held from the control that brought the focus here', () => {
		const { action } = mount({ kind: 'disabled' });
		const press = (key: string, repeat: boolean) => {
			const init = { key, repeat, bubbles: true, composed: true, cancelable: true };
			return action()!.dispatchEvent(new KeyboardEvent('keydown', init));
		};
		for (const key of ['Enter', ' ']) {
			expect(press(key, true)).toBe(false);
			expect(press(key, false)).toBe(true);
		}
		expect(press('Tab', true)).toBe(true);
	});

	it('names the publisher of a signed but untrusted project', () => {
		const { text, action } = mount({ kind: 'signed-untrusted', publisher: 'Contoso Ltd' });
		expect(text()).toContain('signed by Contoso Ltd');
		expect(action()).not.toBeNull();
	});

	it('never offers Enable for a suspicious project or a file from the internet', () => {
		const suspicious = mount({ kind: 'suspicious' });
		expect(suspicious.inner.getAttribute('data-kind')).toBe('risk');
		expect(suspicious.action()).toBeNull();
		expect(suspicious.text()).toBe(
			'SECURITY RISKThis VBA project looks unsafe, so its macros cannot be enabled.',
		);
		document.body.replaceChildren();
		const internet = mount({ kind: 'internet', message: 'Blocked by the host policy.' });
		expect(internet.action()).toBeNull();
		expect(internet.text()).toBe('SECURITY RISKBlocked by the host policy.');
	});

	it('lists what runs automatically in the details panel and closes it with Escape', () => {
		const { bar, details, panel, events } = mount({
			kind: 'disabled',
			autoExec: ['Workbook_Open', 'Auto_Open'],
		});
		expect(details().getAttribute('aria-expanded')).toBe('false');
		expect(panel().hidden).toBe(true);
		details().click();
		expect(details().getAttribute('aria-expanded')).toBe('true');
		expect(panel().hidden).toBe(false);
		// The panel is not part of the status message, so opening it is not announced as one.
		expect(panel().closest('[role="status"]')).toBeNull();
		expect(panel().parentElement?.closest('office-ui-message-bar')).toBeFalsy();
		expect([...panel().querySelectorAll('li')].map((li) => li.textContent)).toEqual([
			'Workbook_Open',
			'Auto_Open',
		]);
		expect(
			bar.shadowRoot!.getElementById(panel().getAttribute('aria-labelledby')!)?.textContent,
		).toBe('What runs automatically');
		details().focus();
		details().dispatchEvent(
			new KeyboardEvent('keydown', {
				key: 'Escape',
				bubbles: true,
				composed: true,
				cancelable: true,
			}),
		);
		expect(panel().hidden).toBe(true);
		expect(bar.shadowRoot!.activeElement).toBe(details());
		expect(events).toEqual(['details', 'details']);
	});

	it('says when nothing runs automatically, in the locale', () => {
		const { details, panel, text, action } = mount({ kind: 'disabled' }, 'ja');
		details().click();
		expect(panel().textContent).toContain('コンテンツを有効にしても');
		expect(text()).toContain('セキュリティの警告');
		expect(action()?.textContent).toBe('コンテンツの有効化');
	});
});
