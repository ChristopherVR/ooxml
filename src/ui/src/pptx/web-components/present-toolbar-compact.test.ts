// @vitest-environment jsdom
import { afterEach, beforeAll, describe, expect, it, vi } from 'vitest';

import {
	PRESENT_TOOLBAR_COLLAPSIBLE,
	PRESENT_TOOLBAR_COMPACT_QUERY,
	PRESENT_TOOLBAR_CONTROLS,
	PRESENT_TOOLBAR_METRICS as m,
} from '../render';
import type { PresentToolbarViewState } from '../render';
import { registerPptxWebControls } from './index';
import { PRESENT_TOOLBAR_STYLES } from './present-toolbar-styles';

beforeAll(registerPptxWebControls);
afterEach(() => {
	document.body.replaceChildren();
});

const base: PresentToolbarViewState = {
	current: 1,
	total: 5,
	tool: 'none',
	penColor: '#ff0000',
	highlighterColor: '#ffff00',
	hasAnnotations: true,
	blackout: 'none',
	presenterViewVisible: true,
	autoAdvance: 'running',
	startTime: null,
	translate: (key: string) => key,
};

function mount() {
	const host = document.createElement('pptx-ui-present-toolbar');
	host.state = base;
	document.body.append(host);
	const root = host.shadowRoot!;
	const control = (id: string) =>
		root.querySelector<HTMLButtonElement>(`[data-pptx-present-control="${id}"]`)!;
	const more = root.querySelector<HTMLButtonElement>('[data-pptx-present-more]')!;
	const panel = root.querySelector<HTMLElement>('[data-pptx-present-more-panel]')!;
	return { host, root, control, more, panel };
}

/**
 * The bar's width from the shared metrics, for a set of slots and a target size:
 * what the browser lays out, so the compact thresholds can be checked against it.
 */
function barWidth(ids: readonly string[], target: number): number {
	const slots = PRESENT_TOOLBAR_CONTROLS.filter((control) => ids.includes(control.id));
	let width = 2 * m.paddingX + 2;
	let children = 0;
	for (const slot of slots) {
		if (slot.kind === 'divider') {
			width += m.dividerWidth + 2 * m.dividerMarginX;
		} else if (slot.kind === 'counter') {
			width += m.counterMinWidth + 12;
		} else if (slot.kind === 'timer') {
			// Icon, gap, "00:00" in 12px monospace and the side padding.
			width += m.timerIconSize + m.timerGap + 5 * 7.3 + 8;
		} else if (slot.kind === 'caret') {
			// Shares a group (one flex child) with its tool, pulled in by the overlap.
			width += Math.max(m.caretWidth, target) - m.caretOverlap;
			continue;
		} else {
			width += Math.max(m.buttonSize, target);
		}
		children += 1;
	}
	return width + (children - 1) * m.gap;
}

describe('pptx-ui-present-toolbar on a phone', () => {
	it('puts the secondary tools, in order, behind a More button that is not an inventory slot', () => {
		const { root, more, panel } = mount();
		const inPanel = [...panel.querySelectorAll('[data-pptx-present-control]')].map(
			(node) => (node as HTMLElement).dataset.pptxPresentControl,
		);
		expect(inPanel).toStrictEqual([...PRESENT_TOOLBAR_COLLAPSIBLE]);
		// More opens the panel that follows it; navigation, Presenter View and End stay on the bar.
		expect(more.nextElementSibling).toBe(panel);
		expect(more.hasAttribute('data-pptx-present-control')).toBeFalsy();
		expect(more.getAttribute('aria-controls')).toBe(panel.id);
		expect(root.getElementById(panel.id)).toBe(panel);
		expect(more.getAttribute('aria-label')).toBe('pptx.presentationToolbar.moreTools');
		const bar = root.querySelector('.bar')!;
		for (const id of ['previous', 'counter', 'next', 'presenter-view', 'end']) {
			expect(root.querySelector(`[data-pptx-present-control="${id}"]`)!.parentElement, id).toBe(
				bar,
			);
		}
	});

	it('toggles the panel from More and closes it on a tool choice', () => {
		const { host, control, more, panel } = mount();
		const spy = vi.fn();
		host.addEventListener('present-toolbar-request', (event) => spy((event as CustomEvent).detail));
		expect(more.getAttribute('aria-expanded')).toBe('false');
		expect(panel.classList.contains('open')).toBeFalsy();
		more.click();
		expect(more.getAttribute('aria-expanded')).toBe('true');
		expect(panel.classList.contains('open')).toBeTruthy();
		// A caret opens its palette inside the panel and keeps the panel open.
		control('pen-color').click();
		expect(panel.classList.contains('open')).toBeTruthy();
		expect(panel.querySelector<HTMLElement>('.palette')!.hidden).toBeFalsy();
		control('laser').click();
		expect(spy).toHaveBeenLastCalledWith({ id: 'tool', tool: 'laser' });
		expect(panel.classList.contains('open')).toBeFalsy();
		expect(more.getAttribute('aria-expanded')).toBe('false');
		more.click();
		more.click();
		expect(panel.classList.contains('open')).toBeFalsy();
		// More itself asks the host for nothing.
		expect(spy).toHaveBeenCalledTimes(1);
	});

	it('closes on Escape without ending the show, on an outside press and on closePalettes', () => {
		const { host, root, control, more, panel } = mount();
		// jsdom does not match the compact query, so draw More as a phone would.
		const phone = document.createElement('style');
		phone.textContent = 'button.more { display: flex !important; }';
		root.append(phone);
		const outer = vi.fn();
		document.addEventListener('keydown', outer);
		more.click();
		control('eraser').focus();
		control('eraser').dispatchEvent(
			new KeyboardEvent('keydown', { key: 'Escape', bubbles: true, composed: true }),
		);
		document.removeEventListener('keydown', outer);
		expect(outer).not.toHaveBeenCalled();
		expect(panel.classList.contains('open')).toBeFalsy();
		expect(host.shadowRoot!.activeElement).toBe(more);
		// Closed, Escape is the show's again.
		const later = vi.fn();
		document.addEventListener('keydown', later);
		more.dispatchEvent(
			new KeyboardEvent('keydown', { key: 'Escape', bubbles: true, composed: true }),
		);
		document.removeEventListener('keydown', later);
		expect(later).toHaveBeenCalledTimes(1);
		more.click();
		document.body.dispatchEvent(new MouseEvent('mousedown', { bubbles: true }));
		expect(panel.classList.contains('open')).toBeFalsy();
		more.click();
		host.closePalettes();
		expect(panel.classList.contains('open')).toBeFalsy();
	});

	it('draws More and the panel only under the compact query', () => {
		expect(PRESENT_TOOLBAR_STYLES).toContain(`@media ${PRESENT_TOOLBAR_COMPACT_QUERY} {`);
		const [wide, compact] = PRESENT_TOOLBAR_STYLES.split(`@media ${PRESENT_TOOLBAR_COMPACT_QUERY}`);
		expect(wide).toContain('button.more { display: none; }');
		expect(wide).toContain('.secondary { display: contents; }');
		expect(compact).toContain('button.more { display: flex; }');
		expect(compact).toContain('.secondary.open { display: flex; }');
		expect(compact).toContain('max-width: calc(100vw - 16px)');
	});

	it('folds whenever the full bar would not fit, and the folded bar fits a 360px phone', () => {
		const all = PRESENT_TOOLBAR_CONTROLS.map((control) => control.id);
		const kept = all.filter((id) => !PRESENT_TOOLBAR_COLLAPSIBLE.includes(id));
		// The full bar, with a margin, is narrower than the first width that keeps it.
		expect(barWidth(all, m.buttonSize) + 32).toBeLessThanOrEqual(m.compactMaxWidth + 1);
		expect(barWidth(all, 44) + 32).toBeLessThanOrEqual(m.compactMaxWidthCoarse + 1);
		// The folded bar (with More, a 44px touch target) fits the narrowest common phone.
		expect(barWidth(kept, 44) + 44 + m.gap).toBeLessThanOrEqual(360 - 16);
		expect(PRESENT_TOOLBAR_COMPACT_QUERY).toBe(
			'(max-width: 739px), (pointer: coarse) and (max-width: 847px)',
		);
	});
});
