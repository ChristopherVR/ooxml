// @vitest-environment happy-dom
import { describe, expect, it, vi } from 'vitest';

import { buildReviewRibbon } from '../render';
import { registerPptxWebControls } from './index';
import { runRibbonControl } from './ribbon-command-run';

registerPptxWebControls();
describe('shared keyed command sections', () => {
	it('preserves focus and controlled state across remounts and independent instances', () => {
		const first = document.createElement('pptx-ui-ribbon-section');
		const second = document.createElement('pptx-ui-ribbon-section');
		const initial = buildReviewRibbon((key) => key, { editable: true, spellCheck: false });
		first.groups = initial;
		second.groups = initial;
		document.body.append(first, second);
		const command = first.querySelector('[data-ribbon-control="review.proofing.spelling"]')!;
		const button = command.shadowRoot!.querySelector<HTMLButtonElement>('button')!;
		button.focus();
		first.groups = buildReviewRibbon((key) => key, { editable: false, spellCheck: true });
		expect(document.activeElement).toBe(command);
		expect(button.getAttribute('aria-pressed')).toBe('true');
		expect(
			second
				.querySelector('[data-ribbon-control="review.proofing.spelling"]')
				?.hasAttribute('active'),
		).toBeFalsy();
		first.remove();
		document.body.append(first);
		expect(first.querySelector('[data-ribbon-control="review.proofing.spelling"]')).toBe(command);
		first.groups = [];
		expect(first.childElementCount).toBe(0);
		first.remove();
		second.remove();
	});

	it('runs Hide Ink itself, for the editor it is in and until the Draw tab is used', () => {
		const root = document.createElement('div');
		root.setAttribute('data-pptx-editor-chrome', '');
		const section = document.createElement('pptx-ui-ribbon-section');
		const draw = document.createElement('button');
		draw.dataset.ribbonGroup = 'draw.tools';
		root.append(section, draw);
		document.body.append(root);
		const requested: unknown[] = [];
		section.addEventListener('command-request', (event) => requested.push(event));
		const groups = () => buildReviewRibbon((key) => key, { editable: true, spellCheck: false });
		section.groups = groups();
		const command = section.querySelector('[data-ribbon-control="review.ink.hideInk"]')!;
		const press = () => command.shadowRoot!.querySelector<HTMLButtonElement>('button')!.click();
		press();
		expect(root.hasAttribute('data-pptx-hide-ink')).toBe(true);
		// A new render of the binding keeps the state.
		section.groups = groups();
		expect(command.getAttribute('pressed')).toBe('true');
		draw.click();
		expect(root.hasAttribute('data-pptx-hide-ink')).toBe(false);
		expect(command.getAttribute('pressed')).toBe('false');
		expect(requested).toEqual([]);
		root.remove();
	});

	describe('the menu of Hide Ink', () => {
		function mount(ink?: { onSlide: boolean; inDeck: boolean }) {
			const root = document.createElement('div');
			root.setAttribute('data-pptx-editor-chrome', '');
			const section = document.createElement('pptx-ui-ribbon-section');
			root.append(section);
			document.body.append(root);
			const requested: string[] = [];
			section.addEventListener('command-request', (event) =>
				requested.push((event as CustomEvent<{ id: string }>).detail.id),
			);
			const draw = (state = ink) => {
				section.groups = buildReviewRibbon((key) => key, {
					editable: true,
					spellCheck: false,
					...(state ? { ink: state } : {}),
				});
			};
			draw();
			const arrow = () => section.querySelector('[data-ribbon-control="review.ink.hideInk#menu"]');
			const press = () => arrow()!.shadowRoot!.querySelector<HTMLButtonElement>('button')!.click();
			const menu = () => root.querySelector('pptx-ui-context-menu');
			return { root, section, requested, draw, arrow, press, menu };
		}

		it('is absent until the binding runs its commands', () => {
			const { root, arrow } = mount();
			expect(arrow()).toBeNull();
			root.remove();
		});

		it('opens from a named arrow and sends the chosen row, leaving Hide Ink alone', async () => {
			const { root, requested, draw, arrow, press, menu } = mount({ onSlide: false, inDeck: true });
			const button = arrow()!.shadowRoot!.querySelector('button')!;
			expect(button.getAttribute('aria-label')).toBe('Delete ink');
			expect(button.getAttribute('aria-expanded')).toBe('false');
			expect(button.querySelector('svg.glyph')).not.toBeNull();
			press();
			draw();
			await (menu() as unknown as { updateComplete: Promise<unknown> }).updateComplete;
			await (arrow() as unknown as { updateComplete: Promise<unknown> }).updateComplete;
			expect(button.getAttribute('aria-expanded')).toBe('true');
			const rows = [...menu()!.shadowRoot!.querySelectorAll<HTMLButtonElement>('.item')];
			expect(rows.map(({ textContent, disabled }) => [textContent, disabled])).toEqual([
				['Delete All Ink on This Slide', true],
				['Delete All Ink in This Presentation', false],
			]);
			rows[1]!.click();
			expect(requested).toEqual(['review.ink.deleteAll']);
			expect(menu()).toBeNull();
			expect(root.hasAttribute('data-pptx-hide-ink')).toBe(false);
			root.remove();
		});

		it('runs a row for command search, or opens the menu when the row is disabled', async () => {
			const { root, section, requested, menu } = mount({ onSlide: false, inDeck: true });
			expect(runRibbonControl(root, 'ribbon:review.ink.deleteAll')).toBe(true);
			await vi.waitFor(() => expect(requested).toEqual(['review.ink.deleteAll']));
			expect(menu()).toBeNull();
			section.runMenuRow('review.ink.deleteSlide');
			expect(requested).toEqual(['review.ink.deleteAll']);
			expect(menu()).not.toBeNull();
			root.remove();
		});

		it('closes on a second press of the arrow, a press elsewhere and when it goes away', async () => {
			const { root, arrow, press, menu } = mount({ onSlide: true, inDeck: true });
			const pointer = (target: EventTarget) =>
				target.dispatchEvent(new Event('pointerdown', { bubbles: true, composed: true }));
			const later = () => new Promise((resolve) => setTimeout(resolve));
			const open = async () => {
				press();
				await (menu() as unknown as { updateComplete: Promise<unknown> }).updateComplete;
			};
			await open();
			pointer(arrow()!);
			await later();
			press();
			expect(menu()).toBeNull();
			await open();
			pointer(document.body);
			await later();
			expect(menu()).toBeNull();
			await open();
			root.querySelector('pptx-ui-ribbon-section')!.groups = [];
			expect(menu()).toBeNull();
			root.remove();
		});
	});
});
