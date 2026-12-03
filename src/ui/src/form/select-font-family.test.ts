import { afterEach, describe, expect, it } from 'vitest';
import { defineSelect } from './select';

afterEach(() => document.body.replaceChildren());

describe('office-ui-select font rows', () => {
	it('shows a row in its own font as one font-family value', () => {
		defineSelect(customElements);
		const select = document.createElement('office-ui-select');
		for (const [value, family] of [
			['a', 'Calibri'],
			['b', '"Source Sans 3", sans-serif'],
		] as const) {
			const option = document.createElement('option');
			option.value = value;
			option.textContent = value;
			option.style.fontFamily = family;
			select.append(option);
		}
		document.body.append(select);
		(select as unknown as { opened: boolean }).opened = true;
		const rows = [...(select.shadowRoot?.querySelectorAll<HTMLElement>('.option') ?? [])];
		expect(rows.length).toBeGreaterThan(0);
		for (const row of rows) expect(row.style.backgroundImage).toBe('');
		expect(rows[0]?.style.fontFamily).toContain('Calibri');
		expect(rows[1]?.style.fontFamily).toContain('Source Sans 3');
	});
});
