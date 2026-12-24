/** One template for each kind of control on a running VBA form. Captions, list rows and tips are
 * document text: they reach the page only as text and attribute values. */
import { html, nothing, type TemplateResult } from 'lit';
import { guard } from 'lit/directives/guard.js';
import { live } from 'lit/directives/live.js';
import { styleMap } from 'lit/directives/style-map.js';
import type { VbaUserFormControlDesign } from 'ooxml-core/vba';
import type { VbaUserFormAction, VbaUserFormControlState } from 'ooxml-core/vba/run';

export interface FormControlView {
	readonly site: VbaUserFormControlDesign;
	readonly item: VbaUserFormControlState;
	/** The control's place in the design, which its element carries as `data-control`. */
	readonly index: number;
	/** What names a control that shows no caption of its own. */
	readonly label: string;
	/** Tells option groups apart in the page. */
	readonly group: number;
	readonly disabled: boolean;
	/** Text or a scroll position the macro has not answered yet. */
	readonly pending: string | undefined;
	/** The control as it is now: an event can come before the form is drawn again. */
	readonly current: () => Pick<FormControlView, 'item' | 'pending'>;
	readonly act: (action: VbaUserFormAction) => void;
	/** The rows selected now, and in a multi-select list the one moved to. */
	readonly pick: (rows: readonly number[], active?: number) => void;
	readonly type: (value: string) => void;
	readonly scroll: (value: number, done: boolean) => void;
}

/** -1 lets the shape decide, as in the designer. */
const horizontal = ({ site, item }: FormControlView) =>
	item.orientation === -1 ? site.width > site.height : item.orientation === 1;

const bounds = ({ left, top, width, height }: VbaUserFormControlDesign) =>
	styleMap({ left: `${left}pt`, top: `${top}pt`, width: `${width}pt`, height: `${height}pt` });

export function formControl(view: FormControlView): TemplateResult {
	const { site, item, index, disabled, label, act } = view;
	const press = () => act({ kind: 'press' });
	const style = bounds(site);
	const title = item.controlTipText || nothing;
	const tab = item.tabStop ? nothing : '-1';
	const caption = item.caption || label;
	switch (item.kind) {
		case 'Label':
			return html`<span
				class="label"
				style=${style}
				title=${title}
				aria-disabled=${String(disabled)}
				>${item.caption}</span
			>`;
		case 'TextBox':
			return item.multiLine ? textArea(view) : textInput(view);
		case 'CommandButton':
		case 'ToggleButton': {
			const pressed = item.kind === 'ToggleButton' ? String(item.value ?? 'mixed') : nothing;
			return html`<button
				type="button"
				data-control=${index}
				style=${style}
				title=${title}
				tabindex=${tab}
				?disabled=${disabled}
				aria-label=${caption}
				aria-pressed=${pressed}
				@click=${press}
				>${item.caption}</button
			>`;
		}
		case 'CheckBox':
		case 'OptionButton':
			return html`<label style=${style} title=${title}
				><input
					type=${item.kind === 'CheckBox' ? 'checkbox' : 'radio'}
					name=${item.kind === 'CheckBox' ? nothing : `group-${view.group}`}
					data-control=${index}
					tabindex=${tab}
					aria-label=${caption}
					?disabled=${disabled}
					.checked=${live(item.value === true)}
					.indeterminate=${item.value === null}
					@change=${press}
				/>${item.caption}</label
			>`;
		case 'ListBox':
			return item.multiSelect === 1 ? toggleList(view) : listBox(view);
		case 'ComboBox':
			return item.style === 2 ? listBox(view) : html`${textInput(view)}${suggestions(view)}`;
		case 'SpinButton':
			return spinButton(view);
		case 'ScrollBar':
			return scrollBar(view);
	}
}

function textInput({ site, item, index, disabled, label, pending, type }: FormControlView) {
	const combo = item.kind === 'ComboBox';
	const text = pending ?? String(item.value);
	const unmatched = combo && item.matchRequired && text !== '' && item.listIndex < 0;
	return html`<input
		type="text"
		data-control=${index}
		list=${combo ? `rows-${index}` : nothing}
		aria-label=${label}
		aria-invalid=${unmatched ? 'true' : nothing}
		style=${bounds(site)}
		title=${item.controlTipText || nothing}
		tabindex=${item.tabStop ? nothing : '-1'}
		?disabled=${disabled}
		maxlength=${item.maxLength || 32767}
		autocomplete="off"
		spellcheck="false"
		.value=${live(text)}
		@input=${(event: Event) => type((event.currentTarget as HTMLInputElement).value)}
	/>`;
}

/** The length a macro sees: a line break is `vbCrLf`, two characters. */
const macroLength = (text: string) => text.replace(/\r\n?|\n/g, '\r\n').length;

function textArea({ site, item, index, disabled, label, pending, current, type }: FormControlView) {
	const input = (event: Event) => {
		const box = event.currentTarget as HTMLTextAreaElement;
		const now = current();
		const limit = Math.max(
			now.item.maxLength || 32767,
			macroLength(now.pending ?? String(now.item.value)),
		);
		if (macroLength(box.value) > limit) {
			// Text that is still being composed cannot be cut; `compositionend` follows.
			if ((event as InputEvent).isComposing) return;
			// `maxlength` would count a line break once. What was added last ends at the caret.
			const { value, selectionEnd: end } = box;
			let start = end;
			for (let excess = macroLength(value) - limit; start > 0 && excess > 0; start--)
				excess -= value[start - 1] === '\n' ? 2 : 1;
			box.setRangeText('', start, end, 'end');
		}
		type(box.value);
	};
	return html`<textarea
		data-control=${index}
		aria-label=${label}
		style=${bounds(site)}
		title=${item.controlTipText || nothing}
		tabindex=${item.tabStop ? nothing : '-1'}
		wrap=${item.wordWrap ? 'soft' : 'off'}
		?disabled=${disabled}
		autocomplete="off"
		spellcheck="false"
		.value=${live((pending ?? String(item.value)).replace(/\r\n?/g, '\n'))}
		@input=${input}
		@compositionend=${input}
	></textarea>`;
}

/** Types into a text box as the keyboard would, so that the browser can undo it. */
export function typeInto(box: HTMLTextAreaElement, text: string): void {
	if (box.ownerDocument.execCommand?.('insertText', false, text)) return;
	box.setRangeText(text, box.selectionStart, box.selectionEnd, 'end');
	box.dispatchEvent(new Event('input', { bubbles: true }));
}

function suggestions({ item, index }: FormControlView) {
	return html`<datalist id=${`rows-${index}`}
		>${guard([item.list], () => item.list.map((row) => html`<option value=${row}></option>`))}</datalist
	>`;
}

/** A list box, or a combo box whose user may only choose. `syncLists` sets the selected rows. */
function listBox({ site, item, index, disabled, label, current, pick }: FormControlView) {
	const combo = item.kind === 'ComboBox';
	const choose = (event: Event) => {
		const { selectedOptions } = event.currentTarget as HTMLSelectElement;
		const rows = Array.from(selectedOptions, (option) => option.index - Number(combo));
		pick(rows.filter((row) => row >= 0));
	};
	/** `MatchEntry` decides what a typed character does; the browser's own type-ahead does not. */
	const key = (event: KeyboardEvent) => {
		const { list, listIndex, matchEntry, multiSelect, selected } = current().item;
		if (!types(event)) return;
		// Space opens a drop-down and selects a row, unless it is part of what is being typed.
		if (event.key === ' ' && (multiSelect || matchEntry !== 1 || !recent(event))) return;
		event.preventDefault();
		const row = typedRow(event, { list, listIndex }, matchEntry);
		if (row === undefined) return;
		if (!multiSelect) {
			if (row !== listIndex) pick([row]);
		} else if (row !== listIndex || selected.length !== 1 || selected[0] !== row) pick([row], row);
	};
	return html`<select
		data-control=${index}
		aria-label=${label}
		style=${bounds(site)}
		title=${item.controlTipText || nothing}
		tabindex=${item.tabStop ? nothing : '-1'}
		size=${combo ? nothing : 2}
		?multiple=${item.multiSelect !== 0}
		?disabled=${disabled}
		@change=${choose}
		@keydown=${key}
		>${
			// What a closed combo box shows while no row is selected.
			combo ? html`<option hidden>${item.value}</option>` : nothing
		}${guard([item.list], () => item.list.map((row) => html`<option>${row}</option>`))}</select
	>`;
}

/** Characters typed further apart than this start a new search. */
const TYPING_MS = 1000;
/** What was typed last in a list that matches all of it, and when. */
const typing = new WeakMap<EventTarget, { text: string; at: number }>();

/** The search that a character typed now continues. */
function recent({ currentTarget, timeStamp }: KeyboardEvent): string | undefined {
	const prior = typing.get(currentTarget!);
	return prior && timeStamp - prior.at < TYPING_MS ? prior.text : undefined;
}

/** Whether a key types a character. A named key, such as Enter, is longer than one. */
const types = (event: KeyboardEvent) =>
	!(event.ctrlKey || event.altKey || event.metaKey || event.isComposing) &&
	Array.from(event.key).length === 1;

/**
 * The row a typed character moves to, by the list's `MatchEntry`: the next one that starts with it
 * (`fmMatchEntryFirstLetter`, 0), the first one that starts with all that was typed
 * (`fmMatchEntryComplete`, 1) or none (`fmMatchEntryNone`, 2).
 */
function typedRow(
	event: KeyboardEvent,
	{ list, listIndex }: Pick<VbaUserFormControlState, 'list' | 'listIndex'>,
	matchEntry: 0 | 1 | 2,
): number | undefined {
	const { key, currentTarget, timeStamp } = event;
	if (matchEntry === 2 || !types(event)) return undefined;
	let text = key;
	let start = listIndex + 1;
	if (matchEntry === 1) {
		text = (recent(event) ?? '') + key;
		typing.set(currentTarget!, { text, at: timeStamp });
		start = 0;
	}
	text = text.toLowerCase();
	for (let step = 0; step < list.length; step++) {
		const row = (start + step) % list.length;
		if (list[row]!.toLowerCase().startsWith(text)) return row;
	}
	return undefined;
}

/** A list whose rows each turn on and off with a click or Space, as `fmMultiSelectMulti` asks. A
 * native list needs Ctrl held for that, which is `fmMultiSelectExtended`. */
function toggleList({ site, item, index, disabled, label, current, pick }: FormControlView) {
	const toggle = (row: number) => {
		const { selected } = current().item;
		const rows = selected.includes(row) ? selected.filter((r) => r !== row) : [...selected, row];
		pick(
			rows.sort((a, b) => a - b),
			row,
		);
	};
	const click = (event: Event) => {
		const row = (event.target as HTMLElement).closest<HTMLElement>('[data-row]')?.dataset.row;
		if (row !== undefined && !disabled) toggle(Number(row));
	};
	const key = (event: KeyboardEvent) => {
		const { list, listIndex, matchEntry, selected } = current().item;
		const active = Math.max(listIndex, 0);
		const last = list.length - 1;
		if (disabled || last < 0) return;
		const page = Math.max(1, Math.floor(site.height / 15) - 1);
		const moves: Readonly<Record<string, number>> = {
			ArrowUp: active - 1,
			// The first key only shows where the list starts.
			ArrowDown: listIndex + 1,
			PageUp: active - page,
			PageDown: active + page,
			Home: 0,
			End: last,
		};
		if (event.key === ' ') toggle(active);
		else if (Object.hasOwn(moves, event.key))
			pick(selected, Math.min(last, Math.max(0, moves[event.key]!)));
		else {
			const row = typedRow(event, { list, listIndex }, matchEntry);
			if (row === undefined) return;
			pick(selected, row);
		}
		event.preventDefault();
	};
	return html`<div
		class="rows"
		role="listbox"
		aria-multiselectable="true"
		data-control=${index}
		style=${bounds(site)}
		title=${item.controlTipText || nothing}
		tabindex=${disabled ? nothing : item.tabStop ? '0' : '-1'}
		aria-label=${label}
		aria-disabled=${String(disabled)}
		aria-activedescendant=${item.listIndex < 0 ? nothing : `row-${index}-${item.listIndex}`}
		@click=${click}
		@keydown=${key}
		>${
			// `syncLists` marks the selected rows and the active one.
			guard([item.list], () =>
				item.list.map(
					(text, row) =>
						html`<div
							role="option"
							id=${`row-${index}-${row}`}
							data-row=${row}
							aria-selected="false"
							>${text}</div
						>`,
				),
			)
		}</div
	>`;
}

type Marks = Pick<VbaUserFormControlState, 'selected' | 'listIndex'>;
/** What the rows of a toggle list show, so that a key changes only the rows it affects. */
const marks = new WeakMap<Element, Marks>();

function markRows(list: Element, { selected, listIndex }: Marks): void {
	const prior = marks.get(list) ?? { selected: [], listIndex: -1 };
	marks.set(list, { selected, listIndex });
	if (prior.listIndex !== listIndex) {
		list.children[prior.listIndex]?.classList.remove('active');
		list.children[listIndex]?.classList.add('active');
	}
	if (prior.selected === selected) return;
	const [was, now] = [new Set(prior.selected), new Set(selected)];
	for (const row of was)
		if (!now.has(row)) list.children[row]?.setAttribute('aria-selected', 'false');
	for (const row of now)
		if (!was.has(row)) list.children[row]?.setAttribute('aria-selected', 'true');
}

/** Selects in the page what the macro has selected; done once the rows are in place. */
export function syncLists(root: ParentNode, items: readonly VbaUserFormControlState[]): void {
	for (const list of root.querySelectorAll<HTMLElement>('.rows')) {
		const item = items[Number(list.dataset.control)];
		if (item) markRows(list, item);
	}
	for (const list of root.querySelectorAll<HTMLSelectElement>('select')) {
		const item = items[Number(list.dataset.control)];
		if (!item) continue;
		if (item.multiSelect) {
			const selected = new Set(item.selected);
			for (const { index } of list.options) {
				const option = list.options[index]!;
				if (option.selected !== selected.has(index)) option.selected = selected.has(index);
			}
		} else {
			const row = item.listIndex + Number(item.kind === 'ComboBox');
			if (list.selectedIndex !== row) list.selectedIndex = row;
		}
	}
}

function spinButton(view: FormControlView) {
	const { site, item, index, disabled, label, act } = view;
	const across = horizontal(view);
	const spin = (up: boolean) => act({ kind: 'spin', up });
	const key = (event: KeyboardEvent) => {
		const up = event.key === 'ArrowUp' || event.key === 'ArrowRight';
		if (disabled || (!up && event.key !== 'ArrowDown' && event.key !== 'ArrowLeft')) return;
		event.preventDefault();
		spin(up);
	};
	// The arrows are for the pointer; the spin button itself keeps the focus.
	const hold = (event: MouseEvent) => {
		event.preventDefault();
		if (!disabled) (event.currentTarget as HTMLElement).parentElement?.focus();
	};
	const arrow = (up: boolean) =>
		html`<button
			type="button"
			tabindex="-1"
			aria-hidden="true"
			?disabled=${disabled}
			@mousedown=${hold}
			@click=${() => spin(up)}
			>${across ? (up ? '▸' : '◂') : up ? '▴' : '▾'}</button
		>`;
	return html`<div
		class=${across ? 'spin across' : 'spin'}
		role="spinbutton"
		data-control=${index}
		style=${bounds(site)}
		title=${item.controlTipText || nothing}
		tabindex=${disabled ? nothing : item.tabStop ? '0' : '-1'}
		aria-label=${label}
		aria-disabled=${String(disabled)}
		aria-valuenow=${item.value}
		aria-valuemin=${Math.min(item.min, item.max)}
		aria-valuemax=${Math.max(item.min, item.max)}
		@keydown=${key}
		>${arrow(!across)}${arrow(across)}</div
	>`;
}

/** Scroll bars whose scroll box the user holds: only that movement raises Scroll. */
const held = new WeakSet<EventTarget>();
/** About the size browsers give the scroll box of a range input. */
const THUMB = 16;

/** The scroll box's distance from Min, which is at the top or left even when Min is the larger. */
function scrollBar(view: FormControlView) {
	const { site, item, index, disabled, label, scroll } = view;
	const span = Math.abs(item.max - item.min);
	const at = (distance: number) => item.min + (item.max < item.min ? -distance : distance);
	const from = ({ item: { value, min }, pending }: ReturnType<FormControlView['current']>) =>
		pending === undefined ? Math.abs(Number(value) - min) : Number(pending);
	const distance = from(view);
	const step = (by: number) => {
		const now = from(view.current());
		const next = Math.max(0, Math.min(span, now + by));
		if (next !== now) scroll(at(next), true);
	};
	const moves: Readonly<Record<string, number>> = {
		ArrowUp: -item.smallChange,
		ArrowLeft: -item.smallChange,
		ArrowDown: item.smallChange,
		ArrowRight: item.smallChange,
		PageUp: -item.largeChange,
		PageDown: item.largeChange,
		Home: -span,
		End: span,
	};
	const key = (event: KeyboardEvent) => {
		if (!Object.hasOwn(moves, event.key)) return;
		event.preventDefault();
		step(moves[event.key]!);
	};
	const across = horizontal(view);
	const settle = (event: Event) => {
		held.delete(event.currentTarget!);
		scroll(at(Number((event.currentTarget as HTMLInputElement).value)), true);
	};
	const move = (event: Event) => {
		if (held.has(event.currentTarget!))
			scroll(at(Number((event.currentTarget as HTMLInputElement).value)), false);
	};
	/** A drag that ends without a `change`, when the pointer or the focus is taken away. */
	const lose = (event: Event) => {
		if (held.has(event.currentTarget!)) settle(event);
	};
	/** Where the pointer is from the middle of the scroll box: before it, on it or after it. */
	const side = (event: MouseEvent) => {
		const box = (event.currentTarget as HTMLElement).getBoundingClientRect();
		const [point, length] = across
			? [event.clientX - box.left, box.width]
			: [event.clientY - box.top, box.height];
		const now = from(view.current());
		const middle = THUMB / 2 + (span ? now / span : 0) * (length - THUMB);
		return Math.abs(point - middle) <= THUMB / 2 + 2 ? 0 : Math.sign(point - middle);
	};
	const hold = (event: PointerEvent) => {
		if (disabled || event.button) return;
		if (side(event)) held.delete(event.currentTarget!);
		else held.add(event.currentTarget!);
	};
	/** A click beside the scroll box moves it by LargeChange. */
	const page = (event: MouseEvent) => {
		const toward = side(event);
		if (disabled || event.button || !toward) return;
		event.preventDefault();
		(event.currentTarget as HTMLElement).focus();
		step(toward * item.largeChange);
	};
	return html`<input
		type="range"
		class=${across ? 'scroll' : 'scroll upright'}
		data-control=${index}
		style=${bounds(site)}
		title=${item.controlTipText || nothing}
		tabindex=${item.tabStop ? nothing : '-1'}
		aria-label=${label}
		aria-orientation=${across ? 'horizontal' : 'vertical'}
		aria-valuetext=${at(distance)}
		?disabled=${disabled}
		min="0"
		max=${span}
		step="1"
		.value=${live(String(distance))}
		@pointerdown=${hold}
		@pointercancel=${lose}
		@mousedown=${page}
		@blur=${lose}
		@input=${move}
		@change=${settle}
		@keydown=${key}
	/>`;
}
