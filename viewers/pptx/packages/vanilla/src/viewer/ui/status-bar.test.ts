import { createSaveProgressController } from 'ooxml-ui/pptx';
import type { DocumentSaveMeta } from 'ooxml-ui/pptx';
import type { PptxSlide } from 'pptx-viewer-core';
import { describe, expect, it, vi } from 'vitest';

import { createTranslator } from '../i18n';
import type { StatusBarHandlers } from './status-bar';
import { createStatusBar } from './status-bar';

function makeHandlers(): StatusBarHandlers {
	return {
		openAccessibility: vi.fn(),
		toggleNotes: vi.fn(),
		normalView: vi.fn(),
		openSlideSorter: vi.fn(),
		togglePresentation: vi.fn(),
		zoomIn: vi.fn(),
		zoomOut: vi.fn(),
		zoomToFit: vi.fn(),
	};
}

const t = createTranslator();
function open(handlers = makeHandlers(), hidden?: Parameters<typeof createStatusBar>[3]) {
	const bar = createStatusBar(document, t, handlers, hidden);
	document.body.append(bar.el);
	const root = bar.el.shadowRoot!;
	const button = (key: string) =>
		root.querySelector<HTMLButtonElement>(`button[aria-label="${t(key)}"]`)!;
	// The fit button is named by the percentage it shows, then what it does.
	const fit = () => root.querySelector<HTMLButtonElement>('button[data-id="zoomFit"]')!;
	return { bar, root, button, fit, handlers };
}

describe('createStatusBar', () => {
	it('omitting hiddenActions renders notes, slide show, and the zoom cluster (backward compatible default)', () => {
		const { button, fit } = open();
		expect(button('pptx.statusBar.toggleNotes').hidden).toBeFalsy();
		expect(button('pptx.statusBar.slideShow').hidden).toBeFalsy();
		expect(fit().closest('.group')).toHaveProperty('hidden', false);
	});

	it("hides the notes toggle on 'notes' without affecting zoom/fullscreen", () => {
		const { button, fit } = open(makeHandlers(), ['notes']);
		expect(button('pptx.statusBar.toggleNotes').hidden).toBeTruthy();
		expect(fit().closest('.group')).toHaveProperty('hidden', false);
		expect(button('pptx.statusBar.slideShow').hidden).toBeFalsy();
	});

	it("hides the slide-show toggle on 'fullscreen'", () => {
		expect(
			open(makeHandlers(), ['fullscreen']).button('pptx.statusBar.slideShow').hidden,
		).toBeTruthy();
	});

	it("hides the whole zoom cluster on 'zoom' and update() still works", () => {
		const { bar, fit } = open(makeHandlers(), ['zoom']);
		expect(fit().closest('.group')).toHaveProperty('hidden', true);
		expect(() => bar.update({ current: 0, total: 3, zoomPercent: 150 })).not.toThrow();
		expect(fit().closest('.group')).toHaveProperty('hidden', true);
	});

	it('reflects the slide counter and zoom percent', () => {
		const { bar, root, fit } = open();
		bar.update({ current: 1, total: 9, zoomPercent: 150 });
		expect(root.querySelector('[data-item="counter"]')!.textContent).toBe('Slide 2 of 9');
		expect(fit().textContent).toBe('150%');
		expect(fit().getAttribute('aria-label')).toBe(`150%, ${t('pptx.statusBar.zoomToFit')}`);
		bar.update({ current: 0, total: 0, zoomPercent: 100 });
		expect(root.querySelector('[data-item="counter"]')!.textContent).toBe('No slides');
	});

	it('routes every control to its handler', () => {
		const { button, fit, handlers } = open();
		for (const key of [
			'toggleNotes',
			'normalView',
			'slideSorter',
			'slideShow',
			'zoomOut',
			'zoomIn',
		]) {
			button(`pptx.statusBar.${key}`).click();
		}
		fit().click();
		const { openAccessibility, ...clicked } = handlers;
		for (const fn of Object.values(clicked)) {
			expect(fn).toHaveBeenCalledOnce();
		}
		expect(openAccessibility).not.toHaveBeenCalled();
	});

	it('keeps the Notes, Normal and Slide Show pressed state in sync', () => {
		const { bar, button } = open();
		expect(button('pptx.statusBar.toggleNotes').getAttribute('aria-pressed')).toBe('false');
		expect(button('pptx.statusBar.normalView').getAttribute('aria-pressed')).toBe('true');
		bar.setNotesExpanded(true);
		bar.setPresenting(true);
		expect(button('pptx.statusBar.toggleNotes').getAttribute('aria-pressed')).toBe('true');
		expect(button('pptx.statusBar.normalView').getAttribute('aria-pressed')).toBe('false');
		expect(button('pptx.statusBar.slideShow').getAttribute('aria-pressed')).toBe('true');
	});

	it('shows progress without letting recovery override unsaved edits', () => {
		const { bar, root } = open();
		const save = root.querySelector('[data-item="save"]')!;
		expect(save.textContent).toBe(t('pptx.statusBar.allSaved'));
		bar.setDirty(true);
		expect(save.textContent).toBe(t('pptx.statusBar.unsavedChanges'));
		bar.setAutosave({ state: 'saving' });
		expect(save.textContent).toBe(t('pptx.autosave.saving'));
		expect(save.classList.contains('saving')).toBeTruthy();
		bar.setAutosave({ state: 'saved', timestamp: Date.now() - 3 * 60_000 });
		expect(save.textContent).toBe(t('pptx.statusBar.unsavedChanges'));
		bar.setDirty(false);
		expect(save.textContent).toBe('Saved 3 min ago');
	});

	it('projects the collaboration element into the named slot', () => {
		const collab = document.createElement('span');
		const bar = createStatusBar(document, t, makeHandlers(), undefined, collab);
		expect(bar.el.contains(collab)).toBeTruthy();
		expect(collab.slot).toBe('collaboration');
	});
});

describe('createStatusBar accessibility status', () => {
	it('checks the slides while the user works and opens the findings', async () => {
		vi.useFakeTimers();
		try {
			const { bar, root, handlers } = open();
			bar.setAccessibilitySlides([{ id: 's1', elements: [] } as unknown as PptxSlide]);
			await vi.advanceTimersByTimeAsync(1100);
			root.querySelector<HTMLButtonElement>('[data-item="accessibility"]')!.click();
			expect(handlers.openAccessibility).toHaveBeenCalledOnce();
			bar.setAccessibilitySlides(undefined);
			expect(root.querySelector('[data-item="accessibility"]')).toBeNull();
		} finally {
			vi.useRealTimers();
		}
	});
});

describe('createStatusBar save progress', () => {
	it('shows each step of a save to the host storage, then All saved again', async () => {
		const { bar, root } = open();
		const controller = createSaveProgressController();
		controller.subscribe(() => bar.setSaveProgress(controller.getSnapshot()));
		const save = () => root.querySelector('[data-item="save"]')!.textContent;
		const seen: (string | null)[] = [];
		const storage = controller.wrap({
			async save(_bytes: Uint8Array, meta: DocumentSaveMeta) {
				meta.onProgress?.({ phase: 'uploading', loaded: 45, total: 100 });
				seen.push(save());
				meta.onProgress?.({ phase: 'merging' });
				seen.push(save());
			},
		});
		await storage.save(new Uint8Array(), { fileName: 'a.pptx', mimeType: 'x', reason: 'save' });
		expect(seen).toStrictEqual(['Saving… 45%', 'Combining edits…']);
		expect(save()).toBe('All saved');
	});
});
