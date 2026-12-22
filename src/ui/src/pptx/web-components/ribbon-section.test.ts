// @vitest-environment happy-dom
import { describe, expect, it } from 'vitest';

import { buildReviewRibbon } from '../render';
import { registerPptxWebControls } from './index';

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
});
