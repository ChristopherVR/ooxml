import { GALLERY_THEME_PRESETS } from 'ooxml-ui/pptx';
import { THEME_PRESETS } from 'pptx-viewer-core';
import { describe, expect, it, vi } from 'vitest';

import { createTranslator } from '../../../i18n';
import { createRibbonGalleryHub } from '../gallery/gallery-hub';
import { createDesignTab } from './design-tab';

/**
 * Design > Browse Themes and Edit Theme act on the PRESENTATION theme (as in
 * React, Vue and Angular), never the viewer chrome.
 */
function mountTab() {
	const handlers = { applyPresentationTheme: vi.fn(), applyThemeEdit: vi.fn() };
	const hub = createRibbonGalleryHub(vi.fn());
	const tab = createDesignTab(document, createTranslator(), handlers, vi.fn(), vi.fn(), hub);
	document.body.appendChild(tab.el);
	tab.setEditable(true);
	hub.sync(
		{
			element: null,
			theme: {
				name: 'Office Theme',
				colorScheme: THEME_PRESETS[0].colorScheme,
				fontScheme: THEME_PRESETS[0].fontScheme,
			},
		},
		true,
	);
	return { tab, handlers };
}

function button(root: HTMLElement, label: string): HTMLButtonElement {
	const match = [
		...root.querySelectorAll<HTMLButtonElement>('button'),
		...[...root.querySelectorAll('pptx-ui-ribbon-command')].map((node) =>
			node.shadowRoot!.querySelector<HTMLButtonElement>('button')!,
		),
	].find((node) => node.getAttribute('aria-label') === label || node.textContent?.trim() === label);
	if (!match) {
		throw new Error(`missing design control: ${label}`);
	}
	return match;
}

describe('createDesignTab', () => {
	it('opens Designer and shows that it is open', () => {
		let isOpen = false;
		let changed = (): void => {};
		const release = vi.fn();
		const designer = {
			getSnapshot: () => ({ isOpen }),
			subscribe: (listener: () => void) => {
				changed = listener;
				return release;
			},
			toggle: vi.fn(() => {
				isOpen = !isOpen;
				changed();
			}),
			close: vi.fn(),
			sync: vi.fn(),
			dispose: vi.fn(),
		};
		const handlers = { applyPresentationTheme: vi.fn(), applyThemeEdit: vi.fn(), designer };
		const hub = createRibbonGalleryHub(vi.fn());
		const tab = createDesignTab(document, createTranslator(), handlers, vi.fn(), vi.fn(), hub);
		document.body.appendChild(tab.el);
		tab.setEditable(true);
		const command = button(tab.el, 'Design Ideas');
		expect(command.disabled).toBe(false);
		command.click();
		expect(designer.toggle).toHaveBeenCalledTimes(1);
		expect(command.getAttribute('aria-expanded')).toBe('true');
		tab.setEditable(false);
		expect(command.disabled).toBe(true);
		tab.destroy();
		expect(release).toHaveBeenCalledTimes(1);
		tab.el.remove();
	});

	it('docks the editor below the ribbon and restores focus on close', () => {
		const { tab } = mountTab();
		const root = document.createElement('div');
		root.setAttribute('data-pptx-editor-chrome', '');
		const body = document.createElement('div');
		body.dataset.pptxChrome = 'body';
		root.append(tab.el, body);
		document.body.appendChild(root);
		const launcher = button(tab.el, 'Edit Theme');
		launcher.click();
		const panel = body.querySelector<HTMLElement>('[data-deck-theme-editor]');
		expect(panel?.hidden).toBeFalsy();
		expect(launcher.getAttribute('aria-expanded')).toBe('true');
		panel?.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }));
		expect(panel?.hidden).toBeTruthy();
		expect((document.activeElement as HTMLElement).shadowRoot?.activeElement).toBe(launcher);
		launcher.click();
		panel!
			.querySelector('pptx-ui-theme-editor')!
			.shadowRoot!.querySelector<HTMLButtonElement>('.close')!
			.click();
		expect(panel?.hidden).toBeTruthy();
		expect((document.activeElement as HTMLElement).shadowRoot?.activeElement).toBe(launcher);
		root.remove();
	});

	it('lists the shared gallery deck themes behind Browse Themes, the active one checked', () => {
		const { tab } = mountTab();
		const control = tab.el.querySelector<HTMLElement>(
			'[data-ribbon-control="design.themes.browseThemes"]',
		);
		const presets = [
			...(control?.parentElement?.querySelectorAll<HTMLElement>('[data-theme-preset]') ?? []),
		];
		expect(presets.map((node) => node.dataset.themePreset)).toStrictEqual(
			GALLERY_THEME_PRESETS.map((preset) => preset.id),
		);
		expect(tab.el.textContent).not.toContain('Vermilion');
		const checked = presets.filter((node) => node.getAttribute('aria-checked') === 'true');
		expect(checked.map((node) => node.dataset.themePreset)).toStrictEqual(['office']);
		tab.el.remove();
	});

	it('re-themes the presentation from a Browse Themes pick', () => {
		const { tab, handlers } = mountTab();
		button(tab.el, 'Browse Themes').click();
		tab.el.querySelector<HTMLButtonElement>('[data-theme-preset="berlin"]')?.click();
		expect(handlers.applyPresentationTheme).toHaveBeenCalledWith('berlin');
		tab.el.remove();
	});

	it('moves focus into Browse Themes when it opens and closes it on Escape', () => {
		const { tab } = mountTab();
		const trigger = button(tab.el, 'Browse Themes');
		trigger.click();
		const gallery = tab.el.querySelector<HTMLElement>('.pptxv-theme-gallery')!;
		expect(gallery.hidden).toBeFalsy();
		const active = document.activeElement as HTMLElement;
		expect(gallery.contains(active)).toBeTruthy();
		expect(active.dataset.themePreset).toBe('office');
		const down = new KeyboardEvent('keydown', {
			key: 'ArrowDown',
			bubbles: true,
			cancelable: true,
		});
		active.dispatchEvent(down);
		expect(down.defaultPrevented).toBeTruthy();
		expect(document.activeElement).not.toBe(active);
		(document.activeElement as HTMLElement).dispatchEvent(
			new KeyboardEvent('keydown', { key: 'Escape', bubbles: true, cancelable: true }),
		);
		expect(gallery.hidden).toBeTruthy();
		tab.el.remove();
	});

	it('opens the deck theme editor from Edit Theme and applies it to the presentation', async () => {
		const { tab, handlers } = mountTab();
		const panel = tab.el.querySelector<HTMLElement>('[data-deck-theme-editor]');
		expect(panel?.hidden).toBeTruthy();

		button(tab.el, 'Edit Theme').click();

		expect(panel?.hidden).toBeFalsy();
		const shared = panel!.querySelector('pptx-ui-theme-editor')!;
		const name = shared.shadowRoot!.querySelector<HTMLInputElement>('input[type="text"]');
		expect(name?.value).toBe('Office Theme');
		expect(name?.disabled).toBeFalsy();
		shared.shadowRoot!.querySelector<HTMLButtonElement>('.apply')!.click();
		await Promise.resolve();
		await Promise.resolve();
		expect(handlers.applyThemeEdit).toHaveBeenCalledWith(
			expect.objectContaining({
				name: 'Office Theme',
				colorScheme: expect.objectContaining({ accent1: THEME_PRESETS[0].colorScheme.accent1 }),
			}),
		);
		expect(panel?.hidden).toBeTruthy();
		tab.el.remove();
	});
});
