// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from 'vitest';

import { OfficeUiCheckbox } from './checkbox';

if (!customElements.get('office-ui-checkbox')) {
	customElements.define('office-ui-checkbox', OfficeUiCheckbox);
}

let box: OfficeUiCheckbox | undefined;
afterEach(() => {
	box?.remove();
	box = undefined;
});

async function mount(checked: boolean): Promise<OfficeUiCheckbox> {
	box = document.createElement('office-ui-checkbox') as OfficeUiCheckbox;
	box.checked = checked;
	box.indeterminate = true;
	document.body.append(box);
	await box.updateComplete;
	return box;
}

describe('an indeterminate checkbox', () => {
	it('is announced as mixed whatever it holds', async () => {
		const element = await mount(true);
		expect(element.getAttribute('aria-checked')).toBe('mixed');
		element.indeterminate = false;
		await element.updateComplete;
		expect(element.getAttribute('aria-checked')).toBe('true');
	});

	it('ends with a click, which switches an unchecked one on', async () => {
		const element = await mount(false);
		const change = vi.fn();
		element.addEventListener('change', change);
		element.click();
		await element.updateComplete;
		expect(change).toHaveBeenCalledOnce();
		expect([element.checked, element.indeterminate]).toEqual([true, false]);
		expect(element.getAttribute('aria-checked')).toBe('true');
	});
});
