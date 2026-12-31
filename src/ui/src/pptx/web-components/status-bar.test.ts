// @vitest-environment jsdom
import type { PptxSlide } from 'ooxml-core/pptx';
import { afterEach, beforeAll, beforeEach, describe, expect, it, vi } from 'vitest';

import {
	DEFAULT_VIEWER_OPTIONS,
	resolveStatusBarSave,
	slidesToCheck,
	statusBarViewMode,
} from '../render';
import type { StatusBarViewState } from '../render';
import { labelNameMismatches } from '../../test-support/label-in-name';
import { translationsEn } from '../i18n';
import { registerPptxWebControls } from './index';

beforeAll(registerPptxWebControls);
afterEach(() => document.body.replaceChildren());

const base: StatusBarViewState = {
	slideCount: 10,
	activeSlideIndex: 2,
	saveText: 'All saved',
	zoomPercent: 100,
	showNotes: true,
	viewMode: 'normal',
	translate: (key, params) =>
		key === 'pptx.statusBar.slideOf' ? `Slide ${params?.current} of ${params?.total}` : key,
};

function mount(state: Partial<StatusBarViewState> = {}) {
	const host = document.createElement('pptx-ui-status-bar');
	host.state = { ...base, ...state };
	document.body.append(host);
	return host;
}
const button = (host: HTMLElement, name: string) =>
	host.shadowRoot!.querySelector<HTMLButtonElement>(`button[aria-label="${name}"]`);

describe('pptx-ui-status-bar', () => {
	it('names every button with the text it shows, in English (WCAG 2.5.3)', () => {
		const english = (key: string) => (translationsEn as Record<string, string>)[key] ?? key;
		const host = mount({ translate: english, zoomPercent: 80 });
		expect(button(host, '80%, Zoom to fit')!.textContent).toBe('80%');
		expect(labelNameMismatches(host.shadowRoot!)).toEqual([]);
	});

	it('renders the counter, save text, names and pressed state', () => {
		const host = mount({ notesExpanded: true });
		const root = host.shadowRoot!;
		expect(root.querySelector('[data-item="counter"]')!.textContent).toBe('Slide 3 of 10');
		expect(root.querySelector('[data-item="save"]')!.textContent).toBe('All saved');
		expect(button(host, 'pptx.statusBar.toggleNotes')!.getAttribute('aria-pressed')).toBe('true');
		expect(button(host, 'pptx.statusBar.normalView')!.getAttribute('aria-pressed')).toBe('true');
		expect(button(host, 'pptx.statusBar.slideShow')!.getAttribute('aria-pressed')).toBe('false');
		expect(button(host, '100%, pptx.statusBar.zoomToFit')!.textContent).toBe('100%');
		expect(button(host, '100%, pptx.statusBar.zoomToFit')!.title).toBe('pptx.statusBar.zoomToFit');
	});

	it('gates notes, sorter, slide show, view modes and zoom', () => {
		const host = mount({
			showNotes: false,
			showSorter: false,
			showSlideShow: false,
			zoomPercent: undefined,
		});
		expect(button(host, 'pptx.statusBar.toggleNotes')!.hidden).toBeTruthy();
		expect(button(host, 'pptx.statusBar.slideSorter')!.hidden).toBeTruthy();
		expect(button(host, 'pptx.statusBar.slideShow')!.hidden).toBeTruthy();
		expect(host.shadowRoot!.querySelectorAll('.group')[1]).toHaveProperty('hidden', true);
		host.state = { ...host.state, showViewModes: false };
		expect(host.shadowRoot!.querySelectorAll('.group')[0]).toHaveProperty('hidden', true);
	});

	it('emits one typed intent per activation and none for programmatic updates', () => {
		const host = mount();
		const request = vi.fn();
		host.addEventListener('status-request', request);
		host.state = { ...host.state, zoomPercent: 150 };
		expect(request).not.toHaveBeenCalled();
		for (const [name, id] of [
			['pptx.statusBar.toggleNotes', 'notes'],
			['pptx.statusBar.normalView', 'normal'],
			['pptx.statusBar.slideSorter', 'sorter'],
			['pptx.statusBar.slideShow', 'slideShow'],
			['pptx.statusBar.zoomOut', 'zoomOut'],
			['150%, pptx.statusBar.zoomToFit', 'zoomFit'],
			['pptx.statusBar.zoomIn', 'zoomIn'],
		] as const) {
			button(host, name)!.click();
			expect(request.mock.calls.at(-1)![0].detail).toStrictEqual({ id });
		}
		expect(request).toHaveBeenCalledTimes(7);
	});

	it('keeps Enter and Space inside the control and survives remounting', () => {
		const host = mount();
		const outer = vi.fn();
		document.addEventListener('keydown', outer);
		button(host, 'pptx.statusBar.zoomIn')!.dispatchEvent(
			new KeyboardEvent('keydown', { key: ' ', bubbles: true, composed: true }),
		);
		expect(outer).not.toHaveBeenCalled();
		document.removeEventListener('keydown', outer);
		const request = vi.fn();
		host.addEventListener('status-request', request);
		for (let i = 0; i < 3; i++) {
			host.remove();
			document.body.append(host);
		}
		button(host, 'pptx.statusBar.zoomIn')!.click();
		expect(request).toHaveBeenCalledOnce();
	});

	it('isolates instances and clamps the counter', () => {
		const first = mount({ activeSlideIndex: 99 });
		const second = mount({ slideCount: 0 });
		expect(first.shadowRoot!.querySelector('[data-item="counter"]')!.textContent).toBe(
			'Slide 10 of 10',
		);
		expect(second.shadowRoot!.querySelector('[data-item="counter"]')!.textContent).toBe(
			'pptx.statusBar.noSlides',
		);
	});

	it('shows the font download item only while fonts download', () => {
		const host = mount();
		expect(host.shadowRoot!.querySelector('[data-item="fonts"]')).toBeNull();
		host.state = { ...host.state, fontText: 'Downloading fonts (0 of 2)', fontTitle: 'A, B' };
		const item = host.shadowRoot!.querySelector('[data-item="fonts"]')!;
		expect(item.textContent).toBe('Downloading fonts (0 of 2)');
		expect(item.getAttribute('title')).toBe('A, B');
		expect(item.classList.contains('saving')).toBeTruthy();
		const { fontText: _text, fontTitle: _title, ...rest } = host.state;
		host.state = rest;
		expect(host.shadowRoot!.querySelector('[data-item="fonts"]')).toBeNull();
	});

	it('marks saving and error kinds', () => {
		const host = mount({ saveKind: 'error', saveText: 'x' });
		expect(
			host.shadowRoot!.querySelector('[data-item="save"]')!.classList.contains('error'),
		).toBeTruthy();
		host.state = { ...host.state, saveKind: 'saving' };
		expect(
			host.shadowRoot!.querySelector('[data-item="save"]')!.classList.contains('saving'),
		).toBeTruthy();
	});
});

describe('accessibility status', () => {
	const slide = (title: string): PptxSlide =>
		({
			id: title || 'untitled',
			slideNumber: 1,
			elements: title
				? [
						{
							id: 't',
							type: 'text',
							x: 0,
							y: 0,
							width: 9,
							height: 9,
							text: title,
							placeholderType: 'title',
						},
					]
				: [{ id: 'p', type: 'image', x: 0, y: 0, width: 9, height: 9 }],
		}) as unknown as PptxSlide;
	const item = (host: HTMLElement) =>
		host.shadowRoot!.querySelector<HTMLButtonElement>('[data-item="accessibility"]');

	beforeEach(() => vi.useFakeTimers());
	afterEach(() => vi.useRealTimers());

	it('checks the slides once the work pauses, again after an edit, and opens the findings', async () => {
		const host = mount({ accessibilitySlides: [slide('')] });
		expect(item(host)).toBeNull();
		await vi.advanceTimersByTimeAsync(1100);
		expect(item(host)!.textContent).toBe('pptx.statusBar.accessibilityInvestigate');
		const request = vi.fn();
		host.addEventListener('status-request', request);
		item(host)!.click();
		expect(request.mock.calls[0]![0].detail).toStrictEqual({ id: 'accessibility' });
		host.state = { ...host.state, accessibilitySlides: [slide('Results')] };
		await vi.advanceTimersByTimeAsync(30_000);
		expect(item(host)!.textContent).toBe('pptx.statusBar.accessibilityGood');
	});

	it('shows nothing while the option is off, and stops with the bar', async () => {
		const host = mount({ accessibilitySlides: [slide('')] });
		await vi.advanceTimersByTimeAsync(1100);
		const { accessibilitySlides: _slides, ...off } = host.state;
		host.state = off;
		expect(item(host)).toBeNull();
		host.state = { ...off, accessibilitySlides: [slide('')] };
		host.remove();
		await vi.advanceTimersByTimeAsync(30_000);
		expect(item(host)).toBeNull();
		document.body.append(host);
		await vi.advanceTimersByTimeAsync(30_000);
		expect(item(host)).not.toBeNull();
	});

	it('leaves out the slides when the option is off or there is no pane', () => {
		const slides = [slide('')];
		const options = (showAccessibilityStatus: boolean) => ({
			accessibility: { ...DEFAULT_VIEWER_OPTIONS.accessibility, showAccessibilityStatus },
		});
		expect(slidesToCheck(slides, options(true), true)).toBe(slides);
		expect(slidesToCheck(slides, options(false), true)).toBeUndefined();
		expect(slidesToCheck(slides, options(true), false)).toBeUndefined();
		expect(slidesToCheck([], options(true), true)).toBeUndefined();
	});
});

describe('status bar state helpers', () => {
	const t = (key: string, params?: Record<string, string | number>) =>
		params ? `${key}:${JSON.stringify(params)}` : key;

	it('resolves the save indicator in one place', () => {
		expect(resolveStatusBarSave(t, { state: 'saving' }, true).kind).toBe('saving');
		expect(resolveStatusBarSave(t, { state: 'error' }, false).kind).toBe('error');
		expect(resolveStatusBarSave(t, undefined, true).text).toBe('pptx.statusBar.unsavedChanges');
		expect(resolveStatusBarSave(t, { state: 'saved' }, false).text).toBe('pptx.statusBar.allSaved');
		const saved = resolveStatusBarSave(t, { state: 'saved', timestamp: 0 }, false, 90_000);
		expect(saved.text).toContain('pptx.autosave.saved');
		expect(saved.text).toContain('pptx.autosave.oneMinAgo');
	});

	it('maps viewer modes to the pressed view', () => {
		expect(statusBarViewMode('edit')).toBe('normal');
		expect(statusBarViewMode('present')).toBe('slideShow');
		expect(statusBarViewMode('edit', true)).toBe('sorter');
		expect(statusBarViewMode('reading')).toBeUndefined();
	});
});
