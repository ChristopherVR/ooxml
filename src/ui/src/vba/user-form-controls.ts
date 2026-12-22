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
	readonly act: (action: VbaUserFormAction) => void;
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
			return textInput(view);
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
			return listBox(view);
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

function suggestions({ item, index }: FormControlView) {
	return html`<datalist id=${`rows-${index}`}
		>${guard([item.list], () => item.list.map((row) => html`<option value=${row}></option>`))}</datalist
	>`;
}

/** A list box, or a combo box whose user may only choose. `syncLists` sets the selected rows. */
function listBox({ site, item, index, disabled, label, act }: FormControlView) {
	const combo = item.kind === 'ComboBox';
	const choose = (event: Event) => {
		const { selectedOptions } = event.currentTarget as HTMLSelectElement;
		const rows = Array.from(selectedOptions, (option) => option.index - Number(combo));
		act({ kind: 'select', rows: rows.filter((row) => row >= 0) });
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
		>${
			// What a closed combo box shows while no row is selected.
			combo ? html`<option hidden>${item.value}</option>` : nothing
		}${guard([item.list], () => item.list.map((row) => html`<option>${row}</option>`))}</select
	>`;
}

/** Selects in the page what the macro has selected; done once the rows are in place. */
export function syncLists(root: ParentNode, items: readonly VbaUserFormControlState[]): void {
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

/** The scroll box's distance from Min, which is at the top or left even when Min is the larger. */
function scrollBar(view: FormControlView) {
	const { site, item, index, disabled, label, pending, scroll } = view;
	const span = Math.abs(item.max - item.min);
	const at = (distance: number) => item.min + (item.max < item.min ? -distance : distance);
	const distance =
		pending === undefined ? Math.abs(Number(item.value) - item.min) : Number(pending);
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
		const next = Math.max(0, Math.min(span, distance + moves[event.key]!));
		if (next !== distance) scroll(at(next), true);
	};
	const move = (done: boolean) => (event: Event) =>
		scroll(at(Number((event.currentTarget as HTMLInputElement).value)), done);
	const across = horizontal(view);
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
		@input=${move(false)}
		@change=${move(true)}
		@keydown=${key}
	/>`;
}
