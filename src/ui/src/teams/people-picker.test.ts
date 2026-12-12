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

it('matches canonically equivalent roster names without dropping accents', async () => {
	const picker = document.createElement('office-ui-people-picker') as OfficeUiPeoplePicker;
	picker.contacts = [
		{ id: 'jose', name: 'José', availability: 'available' },
		{ id: 'zoe', name: 'Zoe\u0308', availability: 'available' },
	];
	document.body.append(picker);
	await picker.updateComplete;
	const input = picker.shadowRoot!.querySelector<HTMLInputElement>('input[type="search"]')!;
	const search = async (query: string) => {
		input.value = query;
		input.dispatchEvent(new Event('input', { bubbles: true }));
		await picker.updateComplete;
		return [...picker.shadowRoot!.querySelectorAll('.name')].map((name) => name.textContent);
	};
	expect(await search(' JOSE\u0301 ')).toEqual(['José']);
	expect(await search('Zoë')).toEqual(['Zoe\u0308']);
	expect(await search('Jose')).toEqual([]);
});
