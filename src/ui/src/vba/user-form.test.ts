import type { VbaUserFormControlDesign, VbaUserFormDesign } from 'ooxml-core/vba';
import {
	bindVbaUserForm,
	VbaHostObjects,
	type VbaUserFormControl,
	type VbaUserFormState,
} from 'ooxml-core/vba/run';
import { afterEach, expect, it, vi } from 'vitest';
import { defineVbaUserForm, type FormAction, type OfficeUiVbaUserForm } from './user-form';

afterEach(() => document.body.replaceChildren());

type Item = VbaUserFormControl & Partial<VbaUserFormControlDesign>;

/** The element with controls a design holds, and the actions it asks for. */
async function mount(items: readonly Item[], change: Partial<VbaUserFormState> = {}) {
	defineVbaUserForm();
	const module = { name: 'Panel', kind: 'form', source: '' } as const;
	const state = bindVbaUserForm(new VbaHostObjects(), module, {
		controls: items,
		onChange: () => undefined,
	}).snapshot();
	const actions: FormAction[] = [];
	const element = document.createElement('office-ui-vba-user-form') as OfficeUiVbaUserForm;
	element.design = {
		name: 'Panel',
		caption: 'Panel',
		showModal: true,
		width: 100,
		height: 100,
		controls: items.map((item, tabIndex) => ({
			...{ left: 0, top: 0, width: 50, height: 20, tabIndex, visible: true, enabled: true },
			...item,
		})),
	} as VbaUserFormDesign;
	element.model = { ...state, visible: true, modal: true, ...change };
	element.action = async (action) => {
		actions.push(action);
	};
	document.body.append(element);
	await element.updateComplete;
	const root = element.shadowRoot!;
	const at = (index: number) => root.querySelector<HTMLElement>(`[data-control="${index}"]`)!;
	const key = (target: HTMLElement, name: string) => {
		const event = new KeyboardEvent('keydown', { key: name, bubbles: true, cancelable: true });
		target.dispatchEvent(event);
		return event.defaultPrevented;
	};
	return { element, root, at, key, actions };
}

const press = (name: string) => ({ kind: 'act', name, action: { kind: 'press' } });

it('presses the Default and Cancel buttons from another control', async () => {
	const { at, key, actions } = await mount([
		{ name: 'Entry', kind: 'TextBox' },
		{ name: 'Ok', kind: 'CommandButton', default: true },
		{ name: 'No', kind: 'CommandButton', cancel: true },
		{ name: 'Pick', kind: 'ComboBox', style: 2 },
	]);
	expect(key(at(0), 'Enter')).toBe(true);
	expect(key(at(0), 'Escape')).toBe(true);
	// A focused command button and a drop-down list keep Enter for themselves.
	expect(key(at(2), 'Enter')).toBe(false);
	expect(key(at(3), 'Enter')).toBe(false);
	expect(actions).toEqual([press('Ok'), press('No')]);
});

it('closes on Escape when the Cancel button is disabled', async () => {
	const { at, key, actions } = await mount([
		{ name: 'Entry', kind: 'TextBox' },
		{ name: 'No', kind: 'CommandButton', cancel: true, enabled: false },
	]);
	key(at(0), 'Escape');
	expect(actions).toEqual([{ kind: 'hide' }]);
});

it('treats an option group as one Tab stop when it wraps the focus', async () => {
	const { root, at, key } = await mount([
		{ name: 'Entry', kind: 'TextBox' },
		{ name: 'A', kind: 'OptionButton', value: true },
		{ name: 'B', kind: 'OptionButton' },
		{ name: 'Skipped', kind: 'CommandButton', tabStop: false },
	]);
	at(1).focus();
	expect(key(at(1), 'Tab')).toBe(true);
	expect(root.activeElement?.className).toBe('close');
});

it('selects several rows and marks the ones the macro selected', async () => {
	const { element, at, actions } = await mount([
		{ name: 'Tags', kind: 'ListBox', multiSelect: 1, list: ['a', 'b', 'c'] },
	]);
	const list = at(0) as HTMLSelectElement;
	expect(list.multiple).toBe(true);
	list.options[0]!.selected = true;
	list.options[2]!.selected = true;
	list.dispatchEvent(new Event('change'));
	expect(actions).toEqual([
		{ kind: 'act', name: 'Tags', action: { kind: 'select', rows: [0, 2] } },
	]);
	const { model } = element;
	element.model = { ...model!, controls: [{ ...model!.controls[0]!, selected: [1] }] };
	await element.updateComplete;
	expect(Array.from(list.options, (o) => o.selected)).toEqual([false, true, false]);
});

it('sends only the latest scroll position while a handler runs', async () => {
	const { element, at, actions } = await mount([{ name: 'Bar', kind: 'ScrollBar', max: 100 }]);
	const waiting: (() => void)[] = [];
	element.action = (action) => {
		actions.push(action);
		return new Promise((resolve) => waiting.push(resolve));
	};
	const bar = at(0) as HTMLInputElement;
	for (let value = 1; value <= 90; value++) {
		bar.value = String(value);
		bar.dispatchEvent(new Event('input'));
	}
	bar.dispatchEvent(new Event('change'));
	waiting[0]!();
	await expect.poll(() => waiting.length).toBe(2);
	waiting[1]!();
	await element.updateComplete;
	const scroll = (value: number, done: boolean) => ({
		kind: 'act',
		name: 'Bar',
		action: { kind: 'scroll', value, done },
	});
	expect(actions).toEqual([scroll(1, false), scroll(90, true)]);
});

it('does not draw a slow list again for each of its new rows', async () => {
	// Each update seems to take 50 ms.
	let now = 0;
	const clock = vi.spyOn(performance, 'now').mockImplementation(() => (now += 50));
	try {
		const { element, root } = await mount([{ name: 'Rows', kind: 'ListBox' }]);
		const drawn = new Set<number>();
		for (let count = 1; count <= 20; count++) {
			const [item] = element.model!.controls;
			const list = Array.from({ length: count }, String);
			element.model = { ...element.model!, controls: [{ ...item!, list }] };
			await new Promise((resolve) => setTimeout(resolve));
			drawn.add(root.querySelectorAll('option').length);
		}
		expect(drawn.size).toBeLessThan(10);
		await element.updateComplete;
		expect(root.querySelectorAll('option')).toHaveLength(20);
	} finally {
		clock.mockRestore();
	}
});

it('disables every kind of control with the form', async () => {
	const kinds = ['CheckBox', 'OptionButton', 'ToggleButton', 'ListBox', 'ComboBox'] as const;
	const { root, at, key, actions } = await mount(
		[...kinds, 'ScrollBar', 'SpinButton'].map(
			(kind, i) => ({ name: `C${i}`, kind }) as VbaUserFormControl,
		),
		{ enabled: false },
	);
	expect(root.querySelectorAll('.body :is(input, select, button):enabled')).toHaveLength(0);
	key(at(6), 'ArrowUp');
	expect(at(6).tabIndex).toBe(-1);
	expect(actions).toEqual([]);
});
