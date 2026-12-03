// Excel's docked PivotTable Fields pane: a searchable field checklist and the Filters, Columns,
// Rows and Values areas. Every change is a pure move on a layout (`ooxml-core/xlsx` field areas)
// that becomes one `updatePivotTable` call, so it is one undo step and the model validates it.
import {
	PIVOT_AREAS,
	checkPivotField,
	movePivotField,
	pivotAreaItems,
	pivotChecklistFields,
	pivotFieldChecked,
	pivotFieldLayout,
	pivotGroupableDateFields,
	pivotLayoutPatch,
	pivotLayoutsEqual,
	removePivotField,
	removePivotItem,
	type PivotArea,
	type PivotAreaItem,
	type PivotFieldLayout,
	type PivotFieldResult,
} from 'ooxml-core/xlsx';
import { unavailableReason, type EditorContext } from 'ooxml-core/xlsx/ui';
import { openContextMenu } from './context-menu/menu';
import { pivotItemMenu } from './pivot-fields-menu';
import { selectedPivot } from './commands/pivot-availability';

const AREA_LABEL: Record<PivotArea, string> = {
	filters: 'Filters',
	columns: 'Columns',
	rows: 'Rows',
	values: 'Values',
};
const DRAG = 'application/x-xve-pivot-field';

type Dragged = Pick<PivotAreaItem, 'area' | 'index' | 'kind' | 'field'>;

export function createPivotFieldsPane(ctx: EditorContext, element: HTMLElement) {
	const doc = element.ownerDocument;
	const make = <K extends keyof HTMLElementTagNameMap>(tag: K, className?: string) => {
		const node = doc.createElement(tag);
		if (className) node.className = className;
		return node;
	};
	const heading = make('h2');
	const close = make('button', 'xve-icon-button');
	close.type = 'button';
	close.textContent = '×';
	const header = make('header');
	header.append(heading, close);
	const note = make('p', 'xve-pivot-pane-note');
	note.hidden = true;
	const search = make('input');
	search.type = 'search';
	const list = make('ul', 'xve-pivot-pane-fields');
	const areas = make('div', 'xve-pivot-pane-areas');
	const defer = make('input');
	defer.type = 'checkbox';
	const deferLabel = make('label', 'xve-pivot-pane-defer');
	const deferText = make('span');
	deferLabel.append(defer, deferText);
	const update = make('button', 'xve-pivot-pane-update');
	update.type = 'button';
	const footer = make('div', 'xve-pivot-pane-footer');
	footer.append(deferLabel, update);
	const live = make('div', 'xve-pivot-pane-live');
	live.setAttribute('role', 'status');
	live.setAttribute('aria-live', 'polite');
	element.append(header, note, search, list, areas, footer, live);

	let pending: PivotFieldLayout | undefined;
	let dragged: Dragged | undefined;
	let focusAt: { area: PivotArea; index: number } | undefined;
	let signature = '';
	let focusCheck: string | undefined;
	let opener: Element | null = null;
	let onDismiss: () => void = () => {};

	const say = (message: string) => {
		live.textContent = '';
		live.textContent = message;
	};
	const areaName = (area: PivotArea) => ctx.t(AREA_LABEL[area]);
	const disabledReason = (): string | undefined => {
		const command = ctx.commands.get('pivot.show-headers');
		if (command && ctx.commands.isEnabled('pivot.show-headers')) return undefined;
		return ctx.readOnly()
			? ctx.t('Read-only')
			: (command && unavailableReason(ctx, command)) || ctx.t('Select an editable PivotTable.');
	};

	const state = () => {
		const selected = selectedPivot(ctx);
		if (!selected) return undefined;
		const layout = pending ?? pivotFieldLayout(selected.pivot);
		// Date detection reads the source cells, so only a check or move that needs it asks.
		let dates: Set<string> | undefined;
		const context = {
			pivot: selected.pivot,
			get dates() {
				dates ??= new Set(
					pivotGroupableDateFields(selected.t.workbook, selected.t.sheet, selected.pivot),
				);
				return dates;
			},
		};
		return { ...selected, layout, context };
	};

	const commit = (result: PivotFieldResult, message: string, then?: Dragged) => {
		const current = state();
		if (!current || disabledReason()) return;
		if ('error' in result) return say(ctx.t(result.error));
		if (then) focusAt = { area: then.area, index: then.index };
		if (defer.checked) {
			pending = pivotLayoutsEqual(result.layout, pivotFieldLayout(current.pivot))
				? undefined
				: result.layout;
			say(message);
			return render(true);
		}
		try {
			current.t.session.updatePivotTable(
				current.t.sheet,
				current.pivot.name,
				pivotLayoutPatch(current.pivot, result.layout),
			);
		} catch (error) {
			focusAt = undefined;
			say(ctx.t(error instanceof Error ? error.message : String(error)));
			return render(true);
		}
		keepActiveCell(current.pivot.name, current.t.sheet);
		say(message);
		render(true);
	};

	/** The report may shrink or move; the active cell stays inside it so the pane stays open. */
	const keepActiveCell = (name: string, sheet: number) => {
		const pivot = ctx.workbook()?.sheets[sheet]?.pivotTables?.find((entry) => entry.name === name);
		if (!pivot || selectedPivot(ctx)?.pivot.name === name) return;
		const at = pivot.location.start;
		ctx.selection.set({ active: at, anchor: at, ranges: [{ start: at, end: at }] });
	};

	const moveTo = (item: Dragged, to: PivotArea, at?: number) => {
		const current = state();
		if (!current) return;
		const name = item.kind === 'axis-values' ? ctx.t('Values') : item.field;
		const result = movePivotField(current.context, current.layout, item, to, at);
		const after =
			'layout' in result
				? pivotAreaItems(result.layout, current.pivot.calculatedField)[to].findIndex((entry) =>
						item.kind === 'axis-values' ? entry.kind === 'axis-values' : entry.field === item.field,
					)
				: -1;
		const position = after < 0 ? 0 : after;
		const total = 'layout' in result ? pivotAreaItems(result.layout)[to].length : 0;
		commit(
			result,
			ctx.t('{field} is in {area}, position {position} of {count}.', {
				field: name,
				area: areaName(to),
				position: position + 1,
				count: total,
			}),
			{ ...item, area: to, index: position },
		);
	};
	const removeItem = (item: PivotAreaItem) => {
		const current = state();
		if (current)
			commit(
				removePivotItem(current.layout, item),
				ctx.t('{field} removed.', { field: item.field || ctx.t('Values') }),
			);
	};
	const settings = (item: PivotAreaItem) => {
		const current = state();
		if (!current) return;
		if (item.kind === 'measure')
			void import('./dialogs/pivots').then(({ openPivotTable }) =>
				openPivotTable(ctx, {
					kind: 'settings',
					binding: { sheet: current.t.sheet, pivot: current.pivot, role: 'value' },
				}),
			);
		else void ctx.dialogs.open('pivot-field-settings', { field: item.field });
	};

	const menuAt = (item: PivotAreaItem, x: number, y: number, restore: HTMLElement | null) => {
		const current = state();
		if (!current) return;
		const items = pivotAreaItems(current.layout, current.pivot.calculatedField);
		openContextMenu(
			ctx,
			pivotItemMenu(
				current.pivot,
				item,
				{
					move: (entry, to, at) => moveTo(entry, to, at),
					remove: removeItem,
					settings,
					count: (area) => items[area].length,
				},
				!!disabledReason(),
			),
			x,
			y,
			{ restoreFocus: () => restore?.focus() },
		);
	};

	const areaFocus = (area: PivotArea, index: number) => {
		const options = [
			...areas.querySelectorAll<HTMLElement>(`[data-area="${area}"] [role="option"]`),
		];
		const target = options[Math.min(index, options.length - 1)];
		if (target) target.focus();
		else areas.querySelector<HTMLElement>(`[data-area="${area}"]`)?.focus();
	};

	const optionKeydown = (event: KeyboardEvent, item: PivotAreaItem, node: HTMLElement) => {
		const options = [
			...(node.parentElement?.querySelectorAll<HTMLElement>('[role="option"]') ?? []),
		];
		const at = options.indexOf(node);
		const key = event.key;
		const handled = () => {
			event.preventDefault();
			event.stopPropagation();
		};
		const step =
			key === 'ArrowUp' || key === 'ArrowLeft'
				? -1
				: key === 'ArrowDown' || key === 'ArrowRight'
					? 1
					: 0;
		if (event.altKey && (key === 'ArrowUp' || key === 'ArrowDown')) {
			handled();
			if (!disabledReason()) moveTo(item, item.area, item.index + step);
		} else if (event.altKey && (key === 'Home' || key === 'End')) {
			handled();
			if (!disabledReason()) moveTo(item, item.area, key === 'Home' ? 0 : options.length);
		} else if (step) {
			handled();
			options[Math.min(Math.max(at + step, 0), options.length - 1)]?.focus();
		} else if (key === 'Home' || key === 'End') {
			handled();
			options[key === 'Home' ? 0 : options.length - 1]?.focus();
		} else if (key === 'Delete' && !disabledReason()) {
			handled();
			removeItem(item);
		} else if (key === 'Enter' || key === 'ContextMenu' || (key === 'F10' && event.shiftKey)) {
			handled();
			const box = node.getBoundingClientRect();
			menuAt(item, box.left + 8, box.bottom, node);
		}
	};

	const dropIndex = (listbox: HTMLElement, y: number): number => {
		const options = [...listbox.querySelectorAll<HTMLElement>('[role="option"]')];
		const before = options.findIndex((node) => {
			const box = node.getBoundingClientRect();
			return y < box.top + box.height / 2;
		});
		return before < 0 ? options.length : before;
	};

	const optionNode = (item: PivotAreaItem, total: number, locked: boolean) => {
		const node = make('li', 'xve-pivot-pane-item');
		node.setAttribute('role', 'option');
		node.setAttribute('aria-selected', 'false');
		node.tabIndex = item.index === 0 ? 0 : -1;
		const name = item.kind === 'axis-values' ? ctx.t('Values') : item.caption;
		node.dataset.index = String(item.index);
		node.dataset.field = item.field;
		node.setAttribute(
			'aria-label',
			ctx.t('{field}, position {position} of {count}', {
				field: name,
				position: item.index + 1,
				count: total,
			}),
		);
		const label = make('span', 'xve-pivot-pane-item-name');
		label.textContent = (item.kind === 'axis-values' ? 'Σ ' : '') + name;
		const arrow = make('span', 'xve-pivot-pane-item-menu');
		arrow.setAttribute('aria-hidden', 'true');
		arrow.textContent = '▾';
		arrow.addEventListener('click', (event) => {
			event.stopPropagation();
			menuAt(item, event.clientX, event.clientY, node);
		});
		node.append(label, arrow);
		node.title = locked ? (disabledReason() ?? '') : '';
		node.draggable = !locked && item.kind !== 'calculated';
		node.addEventListener('dragstart', (event) => {
			dragged = item;
			event.dataTransfer?.setData(DRAG, item.field);
			if (event.dataTransfer) event.dataTransfer.effectAllowed = 'move';
		});
		node.addEventListener('dragend', () => (dragged = undefined));
		node.addEventListener('keydown', (event) => optionKeydown(event, item, node));
		node.addEventListener('contextmenu', (event) => {
			event.preventDefault();
			menuAt(item, event.clientX, event.clientY, node);
		});
		return node;
	};

	const drop = (area: PivotArea, listbox: HTMLElement, event: DragEvent) => {
		event.preventDefault();
		listbox.classList.remove('xve-pivot-pane-over');
		const item = dragged;
		dragged = undefined;
		if (item && !disabledReason()) moveTo(item, area, dropIndex(listbox, event.clientY));
	};

	const render = (force = false) => {
		const current = state();
		const reason = disabledReason();
		const labelKey = ctx.locale();
		const next = JSON.stringify([
			current?.layout,
			current?.pivot.calculatedField,
			current?.pivot.fields,
			search.value,
			reason,
			labelKey,
			!!pending,
		]);
		if (!force && next === signature) return;
		signature = next;
		heading.textContent = ctx.t('PivotTable Fields');
		element.setAttribute('aria-label', heading.textContent);
		close.setAttribute('aria-label', ctx.t('Close'));
		close.title = ctx.t('Close');
		search.setAttribute('aria-label', ctx.t('Search fields'));
		search.placeholder = ctx.t('Search');
		deferText.textContent = ctx.t('Defer Layout Update');
		update.textContent = ctx.t('Update');
		note.hidden = !reason;
		note.textContent = reason ?? '';
		defer.disabled = !!reason;
		update.disabled = !!reason || !pending;
		list.replaceChildren();
		areas.replaceChildren();
		if (!current) return;
		const { layout, pivot } = current;
		list.setAttribute('role', 'group');
		list.setAttribute('aria-label', ctx.t('Choose fields to add to report'));
		const needle = search.value.trim().toLowerCase();
		const names = pivotChecklistFields(pivot).filter((name) => name.toLowerCase().includes(needle));
		for (const name of names) {
			const row = make('li', 'xve-pivot-pane-field');
			row.dataset.field = name;
			const box = make('input');
			box.type = 'checkbox';
			box.checked = pivotFieldChecked(layout, name);
			box.disabled = !!reason;
			const text = make('span');
			text.textContent = name;
			const wrap = make('label');
			wrap.append(box, text);
			row.append(wrap);
			row.draggable = !reason;
			row.addEventListener('dragstart', (event) => {
				dragged = { area: 'rows', index: -1, kind: 'field', field: name };
				event.dataTransfer?.setData(DRAG, name);
				if (event.dataTransfer) event.dataTransfer.effectAllowed = 'move';
			});
			row.addEventListener('dragend', () => (dragged = undefined));
			box.addEventListener('change', () => {
				focusCheck = name;
				const result = box.checked
					? checkPivotField(current.context, layout, name)
					: removePivotField(layout, name);
				const target = box.checked
					? pivotAreaItems('layout' in result ? result.layout : layout, pivot.calculatedField)
					: undefined;
				const area = target && PIVOT_AREAS.find((a) => target[a].some((i) => i.field === name));
				commit(
					result,
					box.checked
						? ctx.t('{field} added to {area}.', { field: name, area: areaName(area ?? 'rows') })
						: ctx.t('{field} removed.', { field: name }),
				);
				if (!('layout' in result)) box.checked = !box.checked;
			});
			list.append(row);
		}
		if (!names.length) {
			const empty = make('li', 'xve-pivot-pane-empty');
			empty.textContent = ctx.t('No fields match.');
			list.append(empty);
		}
		const items = pivotAreaItems(layout, pivot.calculatedField);
		for (const area of PIVOT_AREAS) {
			const section = make('section', 'xve-pivot-pane-area');
			const title = make('h3');
			title.textContent = areaName(area);
			const listbox = make('ul');
			listbox.setAttribute('role', 'listbox');
			listbox.setAttribute('aria-label', areaName(area));
			listbox.dataset.area = area;
			listbox.tabIndex = items[area].length ? -1 : 0;
			listbox.append(...items[area].map((item) => optionNode(item, items[area].length, !!reason)));
			listbox.addEventListener('dragover', (event) => {
				if (!dragged || reason) return;
				event.preventDefault();
				listbox.classList.add('xve-pivot-pane-over');
			});
			listbox.addEventListener('dragleave', () => listbox.classList.remove('xve-pivot-pane-over'));
			listbox.addEventListener('drop', (event) => drop(area, listbox, event));
			section.append(title, listbox);
			areas.append(section);
		}
		if (focusCheck) {
			const row = [...list.children].find(
				(node) => (node as HTMLElement).dataset.field === focusCheck,
			);
			row?.querySelector('input')?.focus();
			focusCheck = undefined;
		}
		if (focusAt) {
			areaFocus(focusAt.area, focusAt.index);
			focusAt = undefined;
		}
	};

	search.addEventListener('input', () => render());
	defer.addEventListener('change', () => {
		if (!defer.checked && pending) applyPending();
		else render(true);
	});
	const applyPending = () => {
		const current = state();
		const layout = pending;
		if (!current || !layout) return;
		pending = undefined;
		commit({ layout }, ctx.t('Layout updated.'));
	};
	update.addEventListener('click', () => {
		const wasDeferred = defer.checked;
		defer.checked = false;
		applyPending();
		defer.checked = wasDeferred;
		render(true);
	});
	close.addEventListener('click', () => onDismiss());
	element.addEventListener('keydown', (event) => {
		if (event.key !== 'Escape' || event.defaultPrevented) return;
		event.preventDefault();
		event.stopPropagation();
		onDismiss();
	});
	return {
		refresh: () => render(),
		/** Drops the deferred layout (the report was left or changed under it). */
		reset() {
			pending = undefined;
			defer.checked = false;
			render(true);
		},
		onDismiss(handler: () => void) {
			onDismiss = handler;
		},
		focus(trigger: Element | null) {
			opener = trigger;
			render(true);
			search.focus();
		},
		restoreFocus() {
			if (opener instanceof HTMLElement && opener.isConnected)
				opener.focus({ preventScroll: true });
			else ctx.grid()?.focus();
			opener = null;
		},
	};
}
