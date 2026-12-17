import { translationsDe } from 'pptx-viewer-locales';
import { flushSync, mount, unmount } from 'svelte';
import { afterEach, describe, expect, it, vi } from 'vitest';

import { I18N_CONTEXT_KEY } from '../../../i18n/context';
import { interpolate, translate } from '../../../i18n/translator';
import type { Translator } from '../../../i18n/translator';
import type { ExportUiState } from '../../export/export-ui.svelte';
import { ChromeUiState } from '../../state/chrome-ui.svelte';
import RibbonPrimaryRow from './RibbonPrimaryRow.svelte';

let cleanup: (() => void) | undefined;
afterEach(() => {
	cleanup?.();
	cleanup = undefined;
});

const german: Translator = (key, params) => {
	const message = (translationsDe as Record<string, string>)[key];
	return message === undefined ? translate('en', key, params) : interpolate(message, params);
};

function mountRow(props: Record<string, unknown>, t?: Translator): HTMLElement {
	const target = document.createElement('div');
	const instance = mount(RibbonPrimaryRow, {
		target,
		props: { onpresent: vi.fn(), ...props },
		...(t && { context: new Map([[I18N_CONTEXT_KEY, t]]) }),
	});
	cleanup = () => unmount(instance);
	return target;
}

describe('ribbonPrimaryRow', () => {
	it('shows the Read-only badge for a read-only deck and omits it when editable', () => {
		const readOnly = mountRow({ readOnly: true });
		const badge = readOnly.querySelector('[data-pptx-read-only-badge]');
		expect(badge?.textContent?.trim()).toBe('Read-only');
		expect(badge?.getAttribute('role')).toBe('status');
		cleanup?.();
		const editable = mountRow({ readOnly: false });
		expect(editable.querySelector('[data-pptx-read-only-badge]')).toBeNull();
	});

	it('renders the Present split button (main action + options chevron)', () => {
		const onpresent = vi.fn();
		const target = mountRow({ onpresent });

		const main = [...target.querySelectorAll('button')].find(
			(button) => button.textContent?.trim() === 'Present',
		);
		expect(main).toBeDefined();
		main?.click();
		expect(onpresent).toHaveBeenCalledOnce();
		expect(target.querySelector('[aria-label="Presentation options"]')).not.toBeNull();
	});

	it('opens the Present dropdown with presenter view / rehearse / broadcast entries', () => {
		const onbroadcast = vi.fn();
		const target = mountRow({
			onpresenter: vi.fn(),
			onrehearse: vi.fn(),
			onsetup: vi.fn(),
			onbroadcast,
			onsubtitles: vi.fn(),
		});

		target.querySelector<HTMLButtonElement>('[aria-label="Presentation options"]')?.click();
		flushSync();
		const items = [...target.querySelectorAll('[role="menuitem"]')].map((item) =>
			item.textContent?.trim(),
		);
		expect(items).toContain('Presenter View');
		expect(items).toContain('Rehearse Timings');
		expect(items).toContain('Present Online');
		const broadcastItem = [...target.querySelectorAll<HTMLButtonElement>('[role="menuitem"]')].find(
			(item) => item.textContent?.trim() === 'Present Online',
		);
		broadcastItem?.click();
		expect(onbroadcast).toHaveBeenCalledOnce();
	});

	it('wires the sidebar / inspector toggles to ChromeUiState; Comments is on the tab row', () => {
		const chromeUi = new ChromeUiState();
		const target = mountRow({ chromeUi });

		target.querySelector<HTMLButtonElement>('[aria-label="Toggle slides panel"]')?.click();
		expect(chromeUi.sidebarCollapsed).toBeTruthy();

		expect(target.querySelector('[aria-label="Comments"]')).toBeNull();

		const inspectorWasOpen = chromeUi.inspectorOpen;
		target.querySelector<HTMLButtonElement>('[aria-label="Toggle inspector panel"]')?.click();
		expect(chromeUi.inspectorOpen).toBe(!inspectorWasOpen);
	});

	it('renders the "+ Show" custom-shows button and the settings gear when wired', () => {
		const oncustomshows = vi.fn();
		const onsettings = vi.fn();
		const target = mountRow({ oncustomshows, onsettings });

		target.querySelector<HTMLButtonElement>('[title="Create custom show"]')?.click();
		expect(oncustomshows).toHaveBeenCalledOnce();
		target.querySelector<HTMLButtonElement>('[aria-label="Settings"]')?.click();
		expect(onsettings).toHaveBeenCalledOnce();
	});

	it('hides the AI assistant toggle when no `onai` handler is wired', () => {
		const target = mountRow({});
		expect(target.querySelector('[aria-label="Toggle AI assistant"]')).toBeNull();
	});

	it('shows the AI assistant toggle only when wired and fires `onai` on click', () => {
		const onai = vi.fn();
		const target = mountRow({ onai, aiActive: false });

		const toggle = target.querySelector<HTMLButtonElement>('[aria-label="Toggle AI assistant"]');
		expect(toggle).not.toBeNull();
		expect(toggle?.getAttribute('aria-pressed')).toBe('false');
		toggle?.click();
		expect(onai).toHaveBeenCalledOnce();
	});

	it('reflects the open panel state via aria-pressed on the AI toggle', () => {
		const target = mountRow({ onai: vi.fn(), aiActive: true });
		const toggle = target.querySelector<HTMLButtonElement>('[aria-label="Toggle AI assistant"]');
		expect(toggle?.getAttribute('aria-pressed')).toBe('true');
	});

	it('the overflow menu lists every File/Options action a handler was passed for', () => {
		const onsaveppsx = vi.fn();
		const onsaveppt = vi.fn();
		const onsignatures = vi.fn();
		const target = mountRow({
			exportUi: { exporting: false } as unknown as ExportUiState,
			onsaveppsx,
			onsavepptm: vi.fn(),
			onsaveppt,
			oninfo: vi.fn(),
			ona11y: vi.fn(),
			onshortcuts: vi.fn(),
			onversionhistory: vi.fn(),
			onprotect: vi.fn(),
			onfonts: vi.fn(),
			onsignatures,
			hasMacros: true,
		});

		target.querySelector<HTMLButtonElement>('[aria-label="More actions"]')?.click();
		flushSync();
		const items = [...target.querySelectorAll('[role="menuitem"]')].map((item) =>
			item.textContent?.trim(),
		);
		expect(items).toStrictEqual(
			expect.arrayContaining([
				'Save as Slide Show (.ppsx)',
				'Save as Macro-Enabled (.pptm)',
				'Save as PowerPoint 97-2003 (.ppt)',
				'Copy Slide as Image',
				'Document Properties',
				'Accessibility Check',
				'Keyboard Shortcuts',
				'Version History',
				'Protect Presentation',
				'Embed Fonts',
				'Digital Signatures',
			]),
		);

		const ppsxItem = [...target.querySelectorAll<HTMLButtonElement>('[role="menuitem"]')].find(
			(item) => item.textContent?.trim() === 'Save as Slide Show (.ppsx)',
		);
		ppsxItem?.click();
		expect(onsaveppsx).toHaveBeenCalledOnce();

		target.querySelector<HTMLButtonElement>('[aria-label="More actions"]')?.click();
		flushSync();
		const pptItem = [...target.querySelectorAll<HTMLButtonElement>('[role="menuitem"]')].find(
			(item) => item.textContent?.trim() === 'Save as PowerPoint 97-2003 (.ppt)',
		);
		pptItem?.click();
		expect(onsaveppt).toHaveBeenCalledOnce();

		target.querySelector<HTMLButtonElement>('[aria-label="More actions"]')?.click();
		flushSync();
		const signaturesItem = [
			...target.querySelectorAll<HTMLButtonElement>('[role="menuitem"]'),
		].find((item) => item.textContent?.trim() === 'Digital Signatures');
		signaturesItem?.click();
		expect(onsignatures).toHaveBeenCalledOnce();
	});

	it('keeps the overflow menu, without the export and Save As rows, when export is hidden', () => {
		const target = mountRow({
			exportUi: { exporting: false } as unknown as ExportUiState,
			hiddenActions: ['export'],
			onsaveppsx: vi.fn(),
			oninfo: vi.fn(),
			onsignatures: vi.fn(),
		});
		target.querySelector<HTMLButtonElement>('[aria-label="More actions"]')?.click();
		flushSync();
		const items = [...target.querySelectorAll('[role="menuitem"]')].map((item) =>
			item.textContent?.trim(),
		);
		expect(items).not.toContain('Save as Slide Show (.ppsx)');
		expect(items).not.toContain('PNG (current slide)');
		expect(items).toStrictEqual(
			expect.arrayContaining(['Document Properties', 'Digital Signatures']),
		);
	});

	it('omits overflow items whose handler was not passed', () => {
		const target = mountRow({ exportUi: { exporting: false } as unknown as ExportUiState });
		target.querySelector<HTMLButtonElement>('[aria-label="More actions"]')?.click();
		flushSync();
		const items = [...target.querySelectorAll('[role="menuitem"]')].map((item) =>
			item.textContent?.trim(),
		);
		expect(items).not.toContain('Digital Signatures');
		expect(items).not.toContain('Protect Presentation');
	});

	it.each(['More actions', 'Presentation options'])(
		'closes the %s menu on Escape and gives focus back to its button',
		(label) => {
			const target = mountRow({
				onpresenter: vi.fn(),
				exportUi: { exporting: false } as unknown as ExportUiState,
			});
			document.body.append(target);
			const trigger = target.querySelector<HTMLButtonElement>(`[aria-label="${label}"]`)!;
			trigger.click();
			flushSync();
			const item = target.querySelector<HTMLButtonElement>('[role="menuitem"]')!;
			item.focus();
			const escape = new KeyboardEvent('keydown', {
				key: 'Escape',
				bubbles: true,
				cancelable: true,
			});
			item.dispatchEvent(escape);
			flushSync();
			expect(escape.defaultPrevented).toBe(true);
			expect(target.querySelector('[role="menu"]')).toBeNull();
			expect(document.activeElement).toBe(trigger);
			target.remove();
		},
	);

	it.each([
		['en', undefined, '+ Show', 'Create custom show'],
		['de', german, '+ Präsentation', 'Benutzerdefinierte Bildschirmpräsentation erstellen'],
	] as const)('names the custom show button by its caption in %s', (_, t, caption, tip) => {
		const target = mountRow({ oncustomshows: vi.fn() }, t);
		const button = target.querySelector<HTMLButtonElement>('.pptx-svelte-ribbon-primary-shows')!;
		expect(button.textContent?.trim()).toBe(caption);
		// No aria-label: the caption is the name, and the tooltip stays the description.
		expect(button.hasAttribute('aria-label')).toBe(false);
		expect(button.title).toBe(tip);
	});
});
