import type { ReviewCommentsHost } from 'ooxml-ui/pptx';
import { describe, expect, it, vi } from 'vitest';

import { createTranslator } from '../../../i18n';
import type { RibbonNavHandlers } from '../ribbon-types';
import { createRecordTab } from './record-tab';
import { createReviewTab } from './review-tab';

function navHandlers(over: Partial<RibbonNavHandlers> = {}): RibbonNavHandlers {
	return {
		prev: vi.fn(),
		next: vi.fn(),
		zoomIn: vi.fn(),
		zoomOut: vi.fn(),
		zoomToFit: vi.fn(),
		togglePresentation: vi.fn(),
		normalView: vi.fn(),
		toggleNotes: vi.fn(),
		openAccessibility: vi.fn(),
		openSettings: vi.fn(),
		openHeaderFooter: vi.fn(),
		openCompare: vi.fn(),
		openSelectionPane: vi.fn(),
		openSlideSorter: vi.fn(),
		openReadingView: vi.fn(),
		openOutlineView: vi.fn(),
		openNotesPage: vi.fn(),
		openComments: vi.fn(),
		openHyperlink: vi.fn(),
		toggleViewOption: vi.fn(),
		addGuide: vi.fn(),
		activateEyedropper: vi.fn(),
		toggleSpellCheck: vi.fn(),
		...over,
	};
}

function button(el: HTMLElement, label: string): HTMLButtonElement {
	const controls = [...el.querySelectorAll('pptx-ui-ribbon-command')].map((host) =>
		host.shadowRoot!.querySelector<HTMLButtonElement>('button')!,
	);
	const match = [...el.querySelectorAll<HTMLButtonElement>('button'), ...controls].find(
		(item) => (item.getAttribute('aria-label') ?? item.textContent?.trim()) === label,
	);
	if (!match) {
		throw new Error(`missing command: ${label}`);
	}
	return match;
}

describe('createReviewTab', () => {
	it('offers Proofing, Accessibility, Language, Changes, Comments and Protect', () => {
		const t = createTranslator();
		const tab = createReviewTab(document, t, navHandlers());
		for (const label of [
			t('pptx.review.spelling'),
			t('pptx.review.thesaurus'),
			t('pptx.review.accessibilityCheck'),
			t('pptx.review.translate'),
			t('pptx.review.language'),
			t('pptx.review.markAllRead'),
			t('pptx.ribbon.compare'),
			t('pptx.review.newComment'),
			t('pptx.common.delete'),
			t('pptx.common.previous'),
			t('pptx.common.next'),
			t('pptx.review.showComments'),
			t('pptx.review.readOnly'),
			t('pptx.review.restrictPermission'),
			t('pptx.review.hideInk'),
		]) {
			expect(button(tab.el, label)).toBeTruthy();
		}
	});

	it('dispatches the commands that are implemented', () => {
		const t = createTranslator();
		const toggleSpellCheck = vi.fn();
		const openComments = vi.fn();
		const openSettings = vi.fn();
		const tab = createReviewTab(
			document,
			t,
			navHandlers({ toggleSpellCheck, openComments, openSettings }),
		);
		button(tab.el, t('pptx.review.spelling')).click();
		tab.setEditable(true);
		button(tab.el, t('pptx.review.newComment')).click();
		button(tab.el, t('pptx.review.showComments')).click();
		tab.setCommentsOpen(true);
		expect(button(tab.el, t('pptx.review.showComments')).getAttribute('aria-pressed')).toBe('true');
		button(tab.el, t('pptx.review.language')).click();
		expect(toggleSpellCheck).toHaveBeenCalledOnce();
		expect(openComments.mock.calls).toStrictEqual([[], [true]]);
		expect(openSettings).toHaveBeenCalledWith('general');
	});

	it('renders the unimplemented Protect and comment-navigation commands disabled', () => {
		const t = createTranslator();
		const tab = createReviewTab(document, t, navHandlers());
		tab.setEditable(true);
		for (const label of [
			t('pptx.review.thesaurus'),
			t('pptx.review.translate'),
			t('pptx.common.previous'),
			t('pptx.review.readOnly'),
		]) {
			expect(button(tab.el, label).disabled).toBeTruthy();
		}
	});

	it('does not duplicate Header & Footer, which belongs to the Insert tab', () => {
		const t = createTranslator();
		const tab = createReviewTab(document, t, navHandlers());
		expect(() => button(tab.el, t('pptx.headerFooter.title'))).toThrow();
	});
});

describe('createRecordTab', () => {
	it('offers the Camera, Record, Manage and Help commands React does', () => {
		const t = createTranslator();
		const el = createRecordTab(document, t, {
			startFromBeginning: vi.fn(),
			startFromCurrent: vi.fn(),
			openPresenterView: vi.fn(),
			openBroadcast: vi.fn(),
			openSetUp: vi.fn(),
			startRehearsal: vi.fn(),
			rehearseWithCoach: vi.fn(),
			openCustomShows: vi.fn(),
			toggleSubtitles: vi.fn(),
			openSubtitleSettings: vi.fn(),
			toggleHideSlide: vi.fn(),
			showOptions: () => ({}),
			updateShowOptions: vi.fn(),
		});
		for (const label of [
			t('pptx.record.cameo'),
			t('pptx.slideShow.fromBeginning'),
			t('pptx.slideShow.fromCurrent'),
			t('pptx.record.clearTimings'),
			t('pptx.record.resetToCameo'),
			t('pptx.record.learnMore'),
		]) {
			expect(button(el, label)).toBeTruthy();
		}
		expect(button(el, t('pptx.record.cameo')).disabled).toBeTruthy();
		expect(button(el, t('pptx.slideShow.fromBeginning')).disabled).toBeFalsy();
	});

	it('walks the deck comments and deletes the current one through the host', () => {
		const slides = [{ comments: [{ id: 'a', text: 'a' }] }, { comments: [{ id: 'b', text: 'b' }] }];
		const log: string[] = [];
		const reviewComments: ReviewCommentsHost = {
			slides: () => slides,
			currentSlide: () => 0,
			goToSlide: (index) => log.push(`go:${index}`),
			ensureCommentsOpen: () => log.push('open'),
			applyComments: (changes) => log.push(`apply:${changes.length}`),
		};
		const t = createTranslator();
		const tab = createReviewTab(document, t, navHandlers({ reviewComments }));
		tab.setEditable(true);
		document.body.append(tab.el);
		expect(button(tab.el, t('pptx.common.delete')).disabled).toBeTruthy();
		button(tab.el, t('pptx.common.next')).click();
		button(tab.el, t('pptx.common.next')).click();
		expect(log).toStrictEqual(['open', 'open', 'go:1']);
		expect(button(tab.el, t('pptx.common.delete')).disabled).toBeFalsy();
		button(tab.el, t('pptx.common.delete')).click();
		expect(log.at(-1)).toBe('apply:1');
		tab.destroy();
		tab.el.remove();
	});
});
