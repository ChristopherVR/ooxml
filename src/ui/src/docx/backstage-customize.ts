import { interpolate } from 'ooxml-core/i18n';
import { panelsOf } from './ribbon-tab-api';
import { ribbonControlId } from './ribbon-visibility';
import {
	arrangeRibbon,
	commandUnits,
	EMPTY_RIBBON_LAYOUT,
	groupKey,
	groupsOf,
	LISTED_CONTROLS,
	moveKey,
	readRibbonLayout,
	writeRibbonLayout,
	type RibbonLayout,
} from './ribbon-layout';
import type { BackstageHandlers } from './backstage-pages';

type T = (text: string) => string;

/** A Move up or Move down button for `name`; disabled at the end it cannot pass. */
function moveButton(t: T, name: string, by: -1 | 1, disabled: boolean, run: () => void) {
	const button = document.createElement('button');
	button.type = 'button';
	button.className = 'dve-customize-move';
	button.dataset.move = by < 0 ? 'up' : 'down';
	const label = interpolate(t(by < 0 ? 'Move {command} up' : 'Move {command} down'), {
		command: name,
	});
	button.setAttribute('aria-label', label);
	button.title = label;
	button.textContent = by < 0 ? '↑' : '↓';
	button.disabled = disabled;
	button.addEventListener('click', run);
	return button;
}

/**
 * Word's Customize Ribbon: every tab, group and command with a checkbox, and Move up and Move
 * down buttons that reorder the groups of a tab and the commands of a group. Unchecked commands go
 * into `hiddenActions`; groups and tabs left empty disappear. The choices are kept on this device
 * (`ooxml.docx.ribbonLayout`) and Reset puts Word's layout back. Drawn into `host`, the pane the
 * File > Options dialog shows for the Customize Ribbon category.
 */
export function renderCustomizeRibbon(host: HTMLElement, handlers: BackstageHandlers, t: T): void {
	const ribbon = handlers.ribbon();
	const layout = readRibbonLayout();
	const hidden = new Set([...handlers.hiddenActions(), ...layout.hidden]);
	// A control a host capability removed is not the user's to bring back, so it is not listed.
	const policy = new Set<string>(handlers.customization().hiddenActions);
	const seen = new Set<string>();
	const boxes: Array<{ id: string; input: HTMLInputElement }> = [];
	const commit = () => {
		const unchecked = boxes.filter((b) => !b.input.checked).map((b) => b.id);
		writeRibbonLayout({ ...readRibbonLayout(), hidden: unchecked });
		handlers.setHiddenActions(unchecked);
	};
	const redraw = (focus: string) => {
		renderCustomizeRibbon(host, handlers, t);
		// At the top or bottom the pressed button turns off; its partner keeps the focus nearby.
		const [base, by] = [
			focus.slice(0, focus.lastIndexOf('|')),
			focus.slice(focus.lastIndexOf('|') + 1),
		];
		const find = (key: string) =>
			host.querySelector<HTMLButtonElement>(`[data-focus-key="${CSS.escape(key)}"]`);
		const pressed = find(focus);
		(pressed && !pressed.disabled ? pressed : find(`${base}|${by === '1' ? -1 : 1}`))?.focus();
	};
	const move = (update: (current: RibbonLayout) => RibbonLayout, focus: string) => {
		if (!ribbon) return;
		arrangeRibbon(ribbon, update(readRibbonLayout()));
		redraw(focus);
	};
	const sections: HTMLElement[] = [];
	for (const panel of ribbon ? panelsOf(ribbon) : []) {
		const tab = panel.dataset.ribbonTab ?? '';
		const tabSection = document.createElement('section');
		tabSection.className = 'dve-customize-tab';
		const title = document.createElement('h3');
		title.textContent = panel.dataset.label ?? '';
		tabSection.append(title);
		const listed: Array<{ key: string; list: HTMLFieldSetElement; name: string }> = [];
		for (const group of groupsOf(panel)) {
			const key = groupKey(panel, group);
			const name = group.dataset.caption ?? group.dataset.label ?? '';
			const list = document.createElement('fieldset');
			list.className = 'dve-customize-group';
			list.dataset.group = key;
			const legend = document.createElement('legend');
			const caption = document.createElement('span');
			caption.textContent = name;
			legend.append(caption);
			list.append(legend);
			// One list read down each column, so Move up is always the command above.
			const column = document.createElement('div');
			column.className = 'dve-customize-list';
			const entries: Array<{ id: string; items: HTMLElement[] }> = [];
			for (const { id, unit } of commandUnits(group)) {
				if (policy.has(id) || seen.has(id)) continue;
				const items: HTMLElement[] = [];
				for (const control of unit.matches(LISTED_CONTROLS)
					? [unit]
					: unit.querySelectorAll<HTMLElement>(LISTED_CONTROLS)) {
					const controlId = ribbonControlId(control);
					if (!controlId || seen.has(controlId) || policy.has(controlId)) continue;
					seen.add(controlId);
					const row = document.createElement('label');
					row.className = 'dve-customize-row';
					const input = document.createElement('input');
					input.type = 'checkbox';
					input.checked = !hidden.has(controlId);
					input.addEventListener('change', commit);
					const text = document.createElement('span');
					text.textContent = control.getAttribute('aria-label') ?? controlId;
					row.append(input, text);
					boxes.push({ id: controlId, input });
					const item = document.createElement('div');
					item.className = 'dve-customize-item';
					item.append(row);
					items.push(item);
				}
				if (items.length) entries.push({ id, items });
			}
			// A piece made of several commands (a button with its menu) moves as one, from its first row.
			const order = entries.map(({ id }) => id);
			entries.forEach(({ id, items }, index) => {
				const first = items[0]!;
				const label = first.querySelector('span')!.textContent ?? id;
				for (const by of [-1, 1] as const) {
					const focusKey = `${key}|${id}|${by}`;
					const button = moveButton(
						t,
						label,
						by,
						by < 0 ? index === 0 : index === order.length - 1,
						() =>
							move(
								(current) => ({
									...current,
									commands: { ...current.commands, [key]: moveKey(order, id, by) },
								}),
								focusKey,
							),
					);
					button.dataset.focusKey = focusKey;
					first.append(button);
				}
				column.append(...items);
			});
			if (entries.length) {
				list.append(column);
				listed.push({ key, list, name });
			}
		}
		const keys = listed.map(({ key }) => key);
		listed.forEach(({ key, list, name }, index) => {
			const legend = list.querySelector('legend')!;
			for (const by of [-1, 1] as const) {
				const button = moveButton(
					t,
					name,
					by,
					by < 0 ? index === 0 : index === keys.length - 1,
					() =>
						move(
							(current) => ({
								...current,
								groups: { ...current.groups, [tab]: moveKey(keys, key, by) },
							}),
							`${key}|${by}`,
						),
				);
				button.dataset.focusKey = `${key}|${by}`;
				legend.append(button);
			}
			tabSection.append(list);
		});
		if (tabSection.children.length > 1) sections.push(tabSection);
	}
	const note = document.createElement('p');
	note.className = 'dve-options-note';
	note.textContent = t('Choose which commands the ribbon shows.');
	const reset = document.createElement('button');
	reset.type = 'button';
	reset.className = 'dve-options-action';
	reset.textContent = t('Reset all customizations');
	reset.addEventListener('click', () => {
		for (const box of boxes) box.input.checked = true;
		if (ribbon) arrangeRibbon(ribbon, EMPTY_RIBBON_LAYOUT);
		else writeRibbonLayout(EMPTY_RIBBON_LAYOUT);
		handlers.setHiddenActions([]);
		renderCustomizeRibbon(host, handlers, t);
		host.querySelector<HTMLElement>('.dve-options-action')?.focus();
	});
	host.replaceChildren(note, reset, ...sections);
}
