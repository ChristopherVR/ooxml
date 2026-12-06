import { afterEach, describe, expect, it } from 'vitest';
import { defineSelect, type OfficeUiSelect } from './select';

afterEach(() => document.body.replaceChildren());

function rect(top: number, bottom: number): DOMRect {
	return { top, bottom, left: 0, right: 100, width: 100, height: bottom - top } as DOMRect;
}

/** A select inside a scrolling pane, opened, with layout faked (jsdom has none). */
function openInPane(triggerTop: number): { select: OfficeUiSelect; pane: HTMLElement } {
	defineSelect(customElements);
	const pane = document.createElement('div');
	const select = document.createElement('office-ui-select') as OfficeUiSelect;
	select.innerHTML = '<option value="a">A</option><option value="b">B</option>';
	pane.append(select);
	document.body.append(pane);
	pane.getBoundingClientRect = () => rect(100, 400);
	const trigger = select.shadowRoot!.querySelector<HTMLElement>('button[role="combobox"]')!;
	trigger.getBoundingClientRect = () => rect(triggerTop, triggerTop + 24);
	trigger.click();
	return { select, pane };
}

describe('office-ui-select in a scrolled pane', () => {
	it('closes when the pane scrolls its trigger out of view', () => {
		const { select, pane } = openInPane(200);
		expect(select.open).toBe(true);
		const trigger = select.shadowRoot!.querySelector<HTMLElement>('button[role="combobox"]')!;
		trigger.getBoundingClientRect = () => rect(60, 84);
		pane.dispatchEvent(new Event('scroll'));
		expect(select.open).toBe(false);
	});

	it('stays open while the trigger is still in view', () => {
		const { select, pane } = openInPane(200);
		pane.dispatchEvent(new Event('scroll'));
		expect(select.open).toBe(true);
	});
});
