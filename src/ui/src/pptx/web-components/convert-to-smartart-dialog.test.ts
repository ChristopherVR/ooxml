// @vitest-environment jsdom
import type { PptxElement } from 'ooxml-core/pptx';
import { afterEach, beforeAll, describe, expect, it, vi } from 'vitest';

import type { OfficeUiSmartArtPicker } from '../../smartart/smartart-picker';
import { translationsEn } from '../i18n/translations-en';
import { homeGalleryControls, paragraphHomeControls, withHomeGalleries } from '../render';
import { registerPptxWebControls } from './index';

const ID = 'home.paragraph.convertToSmartArt';
beforeAll(registerPptxWebControls);
afterEach(() => document.body.replaceChildren());

function mount(text: string, style: object = {}) {
	const element = {
		id: 't',
		type: 'text',
		x: 0,
		y: 0,
		width: 10,
		height: 10,
		textSegments: [{ text, style }],
	} as PptxElement;
	const host = document.createElement('pptx-ui-ribbon-home-paragraph');
	host.state = {
		controls: withHomeGalleries(
			paragraphHomeControls({ enabled: true }),
			homeGalleryControls('paragraph', { element }, true),
			true,
		),
		translate: (key) => translationsEn[key] ?? key,
	};
	document.body.append(host);
	const request = vi.fn();
	host.addEventListener('home-request', (event) => request((event as CustomEvent).detail));
	return {
		host,
		request,
		button: host.querySelector<HTMLButtonElement>(`button[data-ribbon-control="${ID}"]`)!,
	};
}
const picker = (host: HTMLElement) =>
	host.querySelector<OfficeUiSmartArtPicker>('office-ui-smartart-picker')!;
const footer = (host: HTMLElement) => host.querySelector('office-ui-dialog-footer')!;
const answer = (host: HTMLElement, id: string) =>
	footer(host).dispatchEvent(
		new CustomEvent('office-dialog-footer-request', { detail: { id }, bubbles: true }),
	);

describe('Convert to SmartArt button', () => {
	it('opens the shared picker over the built-in layouts and requests the chosen one', async () => {
		const { host, request, button } = mount('One');
		expect(button.disabled).toBe(false);
		button.click();
		await vi.waitFor(() => expect(picker(host).layouts.length).toBeGreaterThan(100), 20_000);
		expect(picker(host).itemsEditor).toBe(false);
		expect(picker(host).categories.map(({ id }) => id)).toContain('hierarchy');
		expect(picker(host).categories.map(({ label }) => label)).toEqual(
			expect.arrayContaining(['Picture', 'Text Card', 'Meet the Team']),
		);
		// Its items would be drawn as slivers, so it is not offered.
		expect(picker(host).layouts.map(({ label }) => label)).not.toContain('Vertical Chevron List');
		picker(host).category = 'hierarchy';
		const { layout } = picker(host).value;
		answer(host, 'insert');
		await vi.waitFor(() => expect(request).toHaveBeenCalledWith({ id: ID, value: layout }));
		expect(picker(host)).toBeNull();
		expect(button.getAttribute('aria-expanded')).toBe('false');
	});

	it('requests nothing when cancelled', async () => {
		const { host, request, button } = mount('One');
		button.click();
		await vi.waitFor(() => expect(picker(host)).not.toBeNull(), 20_000);
		answer(host, 'cancel');
		await vi.waitFor(() => expect(picker(host)).toBeNull());
		expect(request).not.toHaveBeenCalled();
	});

	it('says before the pick that the links of the text go', async () => {
		const { host, button } = mount('One', { hyperlink: 'https://example.com/' });
		button.click();
		await vi.waitFor(() => expect(picker(host).layouts.length).toBeGreaterThan(100), 20_000);
		expect(host.querySelector('[role="status"]')!.textContent).toContain('links');
		answer(host, 'cancel');
	});

	it('is disabled, with the reason, when the text box is empty', () => {
		const { button } = mount(' ');
		expect(button.disabled).toBe(true);
		expect(button.title).toContain('select a text box');
	});
});
