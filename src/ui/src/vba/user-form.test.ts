import type { VbaUserFormControlDesign, VbaUserFormDesign } from 'ooxml-core/vba';
import {
	bindVbaUserForm,
	VbaHostObjects,
	type VbaUserFormControl,
	type VbaUserFormState,
} from 'ooxml-core/vba/run';
import { afterEach, describe, expect, it, vi } from 'vitest';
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
		{ name: 'Tags', kind: 'ListBox', multiSelect: 2, list: ['a', 'b', 'c'] },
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
	await expect
		.poll(() => Array.from(list.options, (o) => o.selected))
		.toEqual([false, true, false]);
});

describe('typing in a list that toggles rows', () => {
	const mounted = async (matchEntry?: 0 | 1 | 2) => {
		const page = await mount([
			{
				name: 'Tags',
				kind: 'ListBox',
				multiSelect: 1,
				list: ['Bern', 'Basel', 'Aarau', 'baden'],
				...(matchEntry !== undefined && { matchEntry }),
			},
		]);
		const { element } = page;
		const { model } = element;
		element.model = { ...model!, controls: [{ ...model!.controls[0]!, selected: [2] }] };
		await element.updateComplete;
		element.action = (action) => {
			page.actions.push(action);
			return new Promise(() => {});
		};
		const active = async () => {
			await element.updateComplete;
			return page.at(0).getAttribute('aria-activedescendant')?.split('-').at(-1);
		};
		return { ...page, active };
	};

	it('moves to the next row that starts with the letter, and selects nothing', async () => {
		const { at, key, active } = await mounted();
		for (const row of ['0', '1', '3', '0']) {
			expect(key(at(0), 'b')).toBe(true);
			expect(await active()).toBe(row);
		}
		const selected = [...at(0).querySelectorAll('[aria-selected=true]')];
		expect(selected.map((row) => row.textContent)).toEqual(['Aarau']);
		expect(key(at(0), 'z')).toBe(false);
		expect(key(at(0), 'Enter')).toBe(false);
	});

	it('matches all that was typed with fmMatchEntryComplete', async () => {
		const { at, key, active } = await mounted(1);
		key(at(0), 'b');
		expect(await active()).toBe('0');
		key(at(0), 'A');
		expect(await active()).toBe('1');
		key(at(0), 'd');
		expect(await active()).toBe('3');
	});

	it('moves nowhere with fmMatchEntryNone', async () => {
		const { at, key } = await mounted(2);
		expect(key(at(0), 'b')).toBe(false);
	});
});

describe('typing in a list of the browser', () => {
	const mounted = async (item: Partial<Item>) => {
		const page = await mount([
			{
				...{ name: 'City', kind: 'ListBox' },
				...{ list: ['Bern', 'New Delhi', 'Aarau', 'New York', 'baden'] },
				...item,
			} as Item,
		]);
		page.element.action = (action) => {
			page.actions.push(action);
			return new Promise(() => {});
		};
		const rows = async () => {
			await page.element.updateComplete;
			const { options } = page.at(0) as HTMLSelectElement;
			return Array.from(options)
				.filter((option) => option.selected && !option.hidden)
				.map((option) => option.text);
		};
		return { ...page, rows };
	};
	const lists = [
		['a list box', {}],
		['a drop-down list', { kind: 'ComboBox', style: 2 }],
		['an extended list', { multiSelect: 2 }],
	] as const;

	it.each(lists)('selects the next row that starts with the letter in %s', async (_, item) => {
		const { at, key, rows, actions } = await mounted({ ...item, matchEntry: 0 });
		for (const row of ['Bern', 'baden', 'Bern']) {
			expect(key(at(0), 'b')).toBe(true);
			expect(await rows()).toEqual([row]);
		}
		expect(actions).toHaveLength(3);
		// The browser would look for it itself.
		expect(key(at(0), 'z')).toBe(true);
		expect(key(at(0), 'ArrowDown')).toBe(false);
		expect(key(at(0), ' ')).toBe(false);
		expect(actions).toHaveLength(3);
	});

	it.each(lists)('matches all that was typed in %s', async (_, item) => {
		const { at, key, rows, actions } = await mounted({ ...item, matchEntry: 1 });
		expect(key(at(0), ' ')).toBe(false);
		for (const letter of 'new') key(at(0), letter);
		expect(await rows()).toEqual(['New Delhi']);
		// A row that is selected already is not chosen again.
		expect(actions).toHaveLength(1);
		if ('multiSelect' in item) return expect(key(at(0), ' ')).toBe(false);
		expect(key(at(0), ' ')).toBe(true);
		key(at(0), 'y');
		expect(await rows()).toEqual(['New York']);
	});

	it.each(lists)('selects nothing with fmMatchEntryNone in %s', async (_, item) => {
		const { at, key, rows, actions } = await mounted({ ...item, matchEntry: 2 });
		expect(key(at(0), 'b')).toBe(true);
		expect(await rows()).toEqual([]);
		expect(actions).toEqual([]);
	});

	it('leaves shortcuts to the browser', async () => {
		const { at, actions } = await mounted({});
		const event = new KeyboardEvent('keydown', { key: 'b', ctrlKey: true, cancelable: true });
		at(0).dispatchEvent(event);
		expect(event.defaultPrevented).toBe(false);
		expect(actions).toEqual([]);
	});
});

it('toggles rows with a click and Space where the list selects single rows', async () => {
	const { element, root, at, key, actions } = await mount([
		{
			name: 'Tags',
			kind: 'ListBox',
			multiSelect: 1,
			list: ['a', 'b', 'c'],
			controlTipText: 'Pick',
		},
	]);
	const waiting: (() => void)[] = [];
	element.action = (action) => {
		actions.push(action);
		return new Promise((resolve) => waiting.push(resolve));
	};
	const list = at(0);
	const rows = () => [...list.querySelectorAll('[role=option]')];
	const selected = () => rows().map((row) => row.getAttribute('aria-selected'));
	expect(list.getAttribute('role')).toBe('listbox');
	expect(list.getAttribute('aria-multiselectable')).toBe('true');
	expect(list.getAttribute('aria-label')).toBe('Pick');
	const active = () => root.getElementById(list.getAttribute('aria-activedescendant')!);
	(rows()[0] as HTMLElement).click();
	(rows()[2] as HTMLElement).click();
	await element.updateComplete;
	// Both clicks show before the macro has answered the first.
	expect(selected()).toEqual(['true', 'false', 'true']);
	expect(active()).toBe(rows()[2]);
	expect(key(list, 'ArrowUp')).toBe(true);
	await element.updateComplete;
	expect(active()).toBe(rows()[1]);
	expect(key(list, ' ')).toBe(true);
	key(list, 'Home');
	expect(key(list, 'End')).toBe(true);
	expect(key(list, 'x')).toBe(false);
	const pick = (rows: number[], active: number) => ({
		kind: 'act',
		name: 'Tags',
		action: { kind: 'select', rows, active },
	});
	expect(actions).toEqual([
		pick([0], 0),
		pick([0, 2], 2),
		pick([0, 2], 1),
		pick([0, 1, 2], 1),
		pick([0, 1, 2], 0),
		pick([0, 1, 2], 2),
	]);
	for (const done of waiting) done();
	const { model } = element;
	element.model = { ...model!, controls: [{ ...model!.controls[0]!, selected: [1] }] };
	await expect.poll(selected).toEqual(['false', 'true', 'false']);
});

it('keeps a choice the macro has not answered when another control changes', async () => {
	const { element, at } = await mount([
		{ name: 'City', kind: 'ListBox', list: ['a', 'b'] },
		{ name: 'Tags', kind: 'ListBox', multiSelect: 2, list: ['a', 'b'] },
		{ name: 'Country', kind: 'ComboBox', style: 2, list: ['a', 'b'] },
	]);
	const waiting: (() => void)[] = [];
	element.action = () => new Promise((resolve) => waiting.push(resolve));
	const lists = [0, 1, 2].map((index) => at(index) as HTMLSelectElement);
	for (const list of lists) {
		list.selectedIndex = list.options.length - 1;
		list.dispatchEvent(new Event('change'));
	}
	element.model = { ...element.model!, caption: 'Working' };
	await element.updateComplete;
	expect(lists.map((list) => list.selectedIndex)).toEqual([1, 1, 2]);
	for (const done of waiting) done();
	// The macro refused them.
	const chosen = () => lists.map((list) => [...list.options].findIndex((o) => o.selected));
	await expect.poll(chosen).toEqual([-1, -1, 0]);
});

it('drops a choice when its rows are replaced, and keeps it when rows are added', async () => {
	const { element, at, actions } = await mount([
		{ name: 'Tags', kind: 'ListBox', multiSelect: 1, list: ['a', 'b', 'c'] },
		{ name: 'City', kind: 'ListBox', list: ['a', 'b', 'c'] },
	]);
	element.action = (action) => {
		actions.push(action);
		return new Promise(() => {});
	};
	const [tags, city] = [at(0), at(1) as HTMLSelectElement];
	const row = (index: number) => tags.querySelectorAll<HTMLElement>('[role=option]')[index]!;
	const selected = () =>
		[...tags.querySelectorAll('[aria-selected=true]')].map((option) => option.textContent);
	const show = (list: string[]) => {
		const { model } = element;
		element.model = { ...model!, controls: model!.controls.map((c) => ({ ...c, list })) };
	};
	row(1).click();
	city.selectedIndex = 1;
	city.dispatchEvent(new Event('change'));
	show(['a', 'b', 'c', 'd']);
	await element.updateComplete;
	expect(selected()).toEqual(['b']);
	expect(city.selectedIndex).toBe(1);
	show(['x', 'y']);
	// The page still shows the old rows, so a click now would mean another one.
	const sent = actions.length;
	row(0).click();
	expect(actions).toHaveLength(sent);
	await element.updateComplete;
	expect(selected()).toEqual([]);
	expect(city.selectedIndex).toBe(-1);
	row(0).click();
	expect(actions.at(-1)).toMatchObject({ action: { rows: [0], active: 0 } });
});

it('changes only the rows a key or click affects', async () => {
	let reads = 0;
	const list = new Proxy(
		Array.from({ length: 50 }, (_, row) => `row ${row}`),
		{
			get(rows, member) {
				if (typeof member === 'string' && /^\d+$/.test(member)) reads++;
				return Reflect.get(rows, member);
			},
		},
	);
	const { element, at, key } = await mount([
		{ name: 'Tags', kind: 'ListBox', multiSelect: 1, list },
	]);
	element.model = {
		...element.model!,
		controls: [{ ...element.model!.controls[0]!, list }],
	};
	await element.updateComplete;
	reads = 0;
	const { model } = element;
	element.action = async (asked) => {
		if (asked.kind !== 'act' || asked.action.kind !== 'select') return;
		const { rows, active = -1 } = asked.action;
		const control = { ...model!.controls[0]!, selected: rows, listIndex: active };
		element.model = { ...model!, controls: [control] };
	};
	const box = at(0);
	key(box, 'ArrowDown');
	await element.updateComplete;
	const changed = new Set<Node>();
	const watch = new MutationObserver((records) => records.forEach((r) => changed.add(r.target)));
	watch.observe(box, { subtree: true, childList: true, attributes: true, characterData: true });
	const settle = async () => {
		await new Promise((resolve) => setTimeout(resolve));
		await element.updateComplete;
		changed.delete(box);
		const rows = [...changed].map((node) => (node as HTMLElement).dataset.row);
		changed.clear();
		return rows.sort();
	};
	key(box, 'ArrowDown');
	expect(await settle()).toEqual(['0', '1']);
	key(box, ' ');
	expect(await settle()).toEqual(['1']);
	expect(box.querySelectorAll('.active')).toHaveLength(1);
	expect(reads).toBe(0);
	watch.disconnect();
});

it('scrolls only while the scroll box is held', async () => {
	const { element, at, actions } = await mount([
		{ name: 'Bar', kind: 'ScrollBar', max: 100, value: 50, largeChange: 20, orientation: 1 },
	]);
	const bar = at(0) as HTMLInputElement;
	bar.getBoundingClientRect = () => new DOMRect(0, 0, 216, 20);
	const down = (type: string, clientX: number) => {
		const event = new MouseEvent(type, { clientX, clientY: 10, cancelable: true, bubbles: true });
		bar.dispatchEvent(event);
		return event.defaultPrevented;
	};
	const settled = () => new Promise((resolve) => setTimeout(resolve));
	const move = async (value: number, type = 'input') => {
		bar.value = String(value);
		bar.dispatchEvent(new Event(type));
		await settled();
	};
	// Beside the scroll box, a mouse moves it by LargeChange toward the pointer.
	down('pointerdown', 200);
	expect(down('mousedown', 200)).toBe(true);
	await settled();
	// A finger on the track moves the box natively; it is not a drag either.
	await move(90);
	await move(90, 'change');
	// The box itself, in the middle.
	down('pointerdown', 108);
	expect(down('mousedown', 108)).toBe(false);
	await move(55);
	bar.value = '60';
	bar.dispatchEvent(new Event('blur'));
	await expect
		.poll(() => actions.map((a) => a.kind === 'act' && a.action))
		.toEqual([
			{ kind: 'scroll', value: 70, done: true },
			{ kind: 'scroll', value: 90, done: true },
			{ kind: 'scroll', value: 55, done: false },
			{ kind: 'scroll', value: 60, done: true },
		]);
	await element.updateComplete;
});

it('sends only the latest scroll position while a handler runs', async () => {
	const { element, at, actions } = await mount([{ name: 'Bar', kind: 'ScrollBar', max: 100 }]);
	const waiting: (() => void)[] = [];
	element.action = (action) => {
		actions.push(action);
		return new Promise((resolve) => waiting.push(resolve));
	};
	const bar = at(0) as HTMLInputElement;
	bar.dispatchEvent(new MouseEvent('pointerdown', { clientX: 8 }));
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

it('leaves the focus alone when it is closed before its update runs', async () => {
	const { element, at } = await mount([{ name: 'Entry', kind: 'TextBox' }]);
	const focus = vi.spyOn(at(0), 'focus');
	element.model = { ...element.model!, focus: { name: 'Entry', request: 1 } };
	element.remove();
	await element.updateComplete;
	expect(focus).not.toHaveBeenCalled();
});

describe('a multi-line text box', () => {
	const texts = (actions: readonly FormAction[]) =>
		actions.map((a) => a.kind === 'act' && (a.action.kind === 'text' ? a.action.value : a.name));
	const page = async (box: Partial<Item> = {}, ok = true) => {
		const mounted = await mount([
			{ name: 'Notes', kind: 'TextBox', multiLine: true, value: 'a\r\nb', ...box },
			{ name: 'Ok', kind: 'CommandButton', default: ok },
		]);
		return { ...mounted, box: mounted.at(0) as HTMLTextAreaElement };
	};

	it('shows the lines of the macro and wraps as WordWrap says', async () => {
		const { box } = await page();
		expect([box.localName, box.value, box.getAttribute('wrap')]).toEqual([
			'textarea',
			'a\nb',
			'soft',
		]);
		expect((await page({ wordWrap: false })).box.getAttribute('wrap')).toBe('off');
	});

	it('leaves Enter to the Default button unless EnterKeyBehavior keeps it', async () => {
		const plain = await page();
		expect(plain.key(plain.box, 'Enter')).toBe(true);
		expect(texts(plain.actions)).toEqual(['Ok']);
		const lines = await page({ enterKeyBehavior: true });
		expect(lines.key(lines.box, 'Enter')).toBe(false);
		expect(lines.actions).toEqual([]);
	});

	it('moves on with Enter when the form has no Default button', async () => {
		const { root, at, box, key } = await page({}, false);
		expect(key(box, 'Enter')).toBe(true);
		expect(root.activeElement).toBe(at(1));
	});

	it('starts a line with Ctrl+Enter', async () => {
		const { box, actions } = await page();
		box.setSelectionRange(1, 1);
		box.dispatchEvent(
			new KeyboardEvent('keydown', {
				key: 'Enter',
				ctrlKey: true,
				bubbles: true,
				cancelable: true,
			}),
		);
		expect(texts(actions)).toEqual(['a\n\nb']);
	});

	it('types a tab only with TabKeyBehavior, and lets Shift+Tab out', async () => {
		const plain = await page();
		expect(plain.key(plain.box, 'Tab')).toBe(false);
		const { box, key, actions } = await page({ tabKeyBehavior: true });
		box.setSelectionRange(3, 3);
		expect(key(box, 'Tab')).toBe(true);
		expect(texts(actions)).toEqual(['a\nb\t']);
		const back = new KeyboardEvent('keydown', { key: 'Tab', shiftKey: true, bubbles: true });
		box.dispatchEvent(back);
		expect(actions).toHaveLength(1);
	});

	it('cuts what was added past MaxLength, a line break counting as two', async () => {
		const { box, actions } = await page({ maxLength: 6 });
		const enter = (value: string, caret: number, composing = false) => {
			box.value = value;
			box.setSelectionRange(caret, caret);
			box.dispatchEvent(new InputEvent('input', { isComposing: composing }));
		};
		enter('a\n\nb', 2);
		enter('aXYZ\nb', 4);
		// The end of a composition cuts it, not a step of it.
		enter('aXYZ\nb', 4, true);
		expect(actions).toHaveLength(2);
		box.dispatchEvent(new CompositionEvent('compositionend'));
		expect(texts(actions)).toEqual(['a\n\nb', 'aXY\nb', 'aXY\nb']);
	});
});
