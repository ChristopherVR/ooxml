import { afterEach, describe, expect, it } from 'vitest';
import { defineSelect, type OfficeUiSelect } from './select';

afterEach(() => document.body.replaceChildren());

function mount(...values: string[]): { select: OfficeUiSelect; changes: string[] } {
	defineSelect(customElements);
	const select = document.createElement('office-ui-select') as OfficeUiSelect;
	for (const value of values) {
		const option = document.createElement('option');
		option.value = value;
		option.textContent = `Option ${value}`;
		select.append(option);
	}
	select.setAttribute('data-mixed', '');
	select.setAttribute('aria-description', 'Mixed');
	select.value = '';
	document.body.append(select);
	const changes: string[] = [];
	select.addEventListener('change', () => changes.push(select.value));
	return { select, changes };
}
const part = (select: OfficeUiSelect, selector: string) =>
	select.shadowRoot!.querySelector<HTMLElement>(selector)!;
const choose = (select: OfficeUiSelect, index: number) => {
	part(select, 'button[role="combobox"]').click();
	part(select, `[data-index="${index}"]`).click();
};
const shown = (select: OfficeUiSelect) => part(select, '.value').textContent;

describe('office-ui-select standing for several values', () => {
	it('shows no choice, says so, and marks none of them selected', () => {
		const { select } = mount('a', 'b');
		expect(select.value).toBe('');
		expect(select.selectedIndex).toBe(-1);
		expect(shown(select)).toBe('');
		const trigger = part(select, 'button[role="combobox"]');
		expect(trigger.getAttribute('aria-description')).toBe('Mixed');
		trigger.click();
		expect(select.shadowRoot!.querySelectorAll('[aria-selected="true"]')).toHaveLength(0);
	});

	it('reports the first choice, which a select without a value would already show', () => {
		const { select, changes } = mount('a', 'b');
		choose(select, 0);
		expect(changes).toStrictEqual(['a']);
	});

	it('reports a choice whose value is empty', () => {
		const { select, changes } = mount('', 'b');
		choose(select, 0);
		expect(changes).toStrictEqual(['']);
	});

	it('shows the choice once the host says that the values agree', () => {
		const { select } = mount('a', 'b');
		select.addEventListener('change', () => {
			select.value = 'b';
			select.removeAttribute('data-mixed');
		});
		choose(select, 1);
		expect(shown(select)).toBe('Option b');
		expect(select.selectedIndex).toBe(1);
	});

	it('is empty again when the values still differ after a choice', () => {
		const { select, changes } = mount('a', 'b');
		choose(select, 1);
		expect(changes).toStrictEqual(['b']);
		expect(select.value).toBe('');
		expect(shown(select)).toBe('');
		choose(select, 1);
		expect(changes).toStrictEqual(['b', 'b']);
	});
});
