// @vitest-environment jsdom
import { definePeoplePicker, type OfficeUiPeoplePicker } from './people-picker';

beforeAll(() => definePeoplePicker());
afterEach(() => document.body.replaceChildren());

it('continues in the search field after activating a removal chip', async () => {
	const picker = document.createElement('office-ui-people-picker') as OfficeUiPeoplePicker;
	picker.contacts = [{ id: 'bob', name: 'Bob', availability: 'available' }];
	picker.selected = ['bob'];
	picker.addEventListener('office-people-change', (event) => {
		picker.selected = (event as CustomEvent<{ selected: string[] }>).detail.selected;
	});
	document.body.append(picker);
	await picker.updateComplete;
	const chip = picker.shadowRoot!.querySelector('button')!;
	chip.focus();
	chip.click();
	await picker.updateComplete;

	expect(picker.shadowRoot!.querySelector('button')).toBeNull();
	expect(picker.shadowRoot!.activeElement).toBe(
		picker.shadowRoot!.querySelector('input[type="search"]'),
	);
	expect(
		picker.shadowRoot!.querySelector<HTMLInputElement>('input[type="checkbox"]')!.checked,
	).toBe(false);
});
