import { html, nothing } from 'lit';
import { styleMap } from 'lit/directives/style-map.js';
import type { VbaUserFormControlDesign, VbaUserFormDesign } from 'ooxml-core/vba';
import type {
	VbaUserFormAction,
	VbaUserFormControlState,
	VbaUserFormState,
} from 'ooxml-core/vba/run';
import {
	OfficeElement,
	controlStyles,
	definer,
	modalActiveElement,
	modalFocusableElements,
} from '../controls';
import { vbaUiStrings } from './strings/index';
import { formControl, syncLists, typeInto } from './user-form-controls';
import { keepsRows } from './user-form-rows';
import css from './user-form.css?raw';

export type FormAction =
	| { kind: 'act'; name: string; action: VbaUserFormAction }
	| { kind: 'hide' };

interface Site {
	readonly site: VbaUserFormControlDesign;
	/** Its place in the design, which the model follows. */
	readonly index: number;
}

/** Where Tab stops: a group of option buttons is one stop, at the selected one if any. */
function tabStops(panel: HTMLElement): HTMLElement[] {
	return modalFocusableElements(panel).filter((stop) => {
		if (stop.tabIndex < 0) return false;
		if (!(stop instanceof HTMLInputElement) || stop.type !== 'radio' || stop.checked) return true;
		return !panel.querySelector(`input[name="${stop.name}"]:checked`);
	});
}

/** A document's own form, with a fixed application heading above the supplied
 * caption. The macro can change text and visibility, never the dialog chrome. */
export class OfficeUiVbaUserForm extends OfficeElement {
	/** A macro can change a form many times in a row; `scheduleUpdate` spaces the drawing. */
	static override syncUpdates = false;
	static override styles = controlStyles(css);
	static override properties = {
		design: { attribute: false },
		model: { attribute: false },
		locale: { type: String },
		action: { attribute: false },
	};
	declare design: VbaUserFormDesign | null;
	declare model: VbaUserFormState | null;
	declare locale: string;
	declare action: ((action: FormAction) => Promise<void>) | null;
	#prior: HTMLElement | null = null;
	/** Typed text and scroll positions shown until the macro has answered them. */
	readonly #edits = new Map<string, string>();
	readonly #scrolls = new Map<string, { value: number; done: boolean }>();
	readonly #picks = new Map<
		string,
		{ list: readonly string[]; rows: readonly number[]; active?: number }
	>();
	#focused = 0;
	/** Milliseconds the last update took. */
	#drawing = 0;

	constructor() {
		super();
		this.design = null;
		this.model = null;
		this.locale = '';
		this.action = null;
	}

	override connectedCallback() {
		const focused = modalActiveElement(this.ownerDocument);
		this.#prior = focused instanceof HTMLElement ? focused : null;
		super.connectedCallback();
	}

	override disconnectedCallback() {
		this.#edits.clear();
		this.#scrolls.clear();
		this.#picks.clear();
		super.disconnectedCallback();
		if (this.#prior?.isConnected) this.#prior.focus();
		this.#prior = null;
	}

	protected override async scheduleUpdate() {
		// Thousands of rows added one at a time must not draw a long list each time.
		if (this.#drawing > 8)
			await new Promise((resolve) => setTimeout(resolve, Math.min(500, this.#drawing * 4)));
		const start = performance.now();
		super.scheduleUpdate();
		this.#drawing = performance.now() - start;
	}

	protected override updated() {
		// A form that was closed while its update waited has nothing to open or focus.
		if (!this.isConnected) return;
		const dialog = this.renderRoot.querySelector('dialog');
		if (!dialog) return;
		syncLists(dialog, this.model?.controls.map((item) => this.#shown(item)) ?? []);
		const opening = !dialog.open;
		if (opening) {
			if (this.model?.modal && dialog.showModal) dialog.showModal();
			else if (dialog.show) dialog.show();
			else dialog.open = true;
			(tabStops(dialog.querySelector('.body')!)[0] ?? dialog.querySelector('button'))?.focus();
		}
		const list = (this.renderRoot as ShadowRoot).activeElement;
		const row = list?.getAttribute('aria-activedescendant');
		if (row)
			(this.renderRoot as ShadowRoot).getElementById(row)?.scrollIntoView?.({ block: 'nearest' });
		// SetFocus, which a macro may also call before the form is on screen.
		const { focus, controls } = this.model ?? {};
		if (!focus || !controls || focus.request === this.#focused) return;
		this.#focused = focus.request;
		const index = controls.findIndex((c) => c.name === focus.name);
		dialog.querySelector<HTMLElement>(`[data-control="${index}"]`)?.focus();
	}

	#dismiss(event: Event) {
		event.preventDefault();
		event.stopPropagation();
		void this.action?.({ kind: 'hide' });
	}

	/** Escape presses the form's Cancel button, or closes a form without one. Enter presses its
	 * Default button unless a command button or a drop-down list has the focus. */
	#press(role: 'default' | 'cancel', event: KeyboardEvent): boolean {
		const target = event.target as HTMLElement;
		const from = target.closest<HTMLElement>('[data-control]')?.dataset.control;
		const kind = from && this.design?.controls[Number(from)]?.kind;
		if (role === 'default')
			if (!kind || kind === 'CommandButton' || target.matches('select:not([size])')) return false;
		const index = this.design?.controls.findIndex((c) => c[role]) ?? -1;
		const item = this.model?.controls[index];
		if (!item?.visible || !item.enabled || !this.model?.enabled) return false;
		event.preventDefault();
		void this.#act(item.name, { kind: 'press' });
		return true;
	}

	/** Enter and Tab that belong to the text of a multi-line text box. */
	#typeKey(event: KeyboardEvent): boolean {
		const box = event.target;
		if (!(box instanceof HTMLTextAreaElement)) return false;
		const item = this.model?.controls[Number(box.dataset.control)];
		const { key, ctrlKey, shiftKey, altKey, metaKey } = event;
		if (key === 'Enter') {
			// The browser itself adds the line, except with Ctrl.
			if (!ctrlKey) return !!item?.enterKeyBehavior;
			typeInto(box, '\n');
		} else {
			// Shift+Tab always leaves the box, so that the keyboard is never caught in it.
			if (!item?.tabKeyBehavior || ctrlKey || shiftKey || altKey || metaKey) return false;
			typeInto(box, '\t');
		}
		event.preventDefault();
		return true;
	}

	/** Enter moves on from a text box when no Default button takes it. */
	#leaveText(event: KeyboardEvent) {
		const box = event.target as HTMLElement;
		if (this.design?.controls[Number(box.dataset.control ?? -1)]?.kind !== 'TextBox') return;
		event.preventDefault();
		if (event.ctrlKey) return;
		const stops = tabStops(this.renderRoot.querySelector<HTMLElement>('.body')!);
		stops[(stops.indexOf(box) + 1) % stops.length]?.focus();
	}

	#onKey(event: KeyboardEvent) {
		// Keep the document's shortcuts out of text fields. A modeless
		// form deliberately lets Tab continue back to the document.
		event.stopPropagation();
		if (event.isComposing || event.defaultPrevented) return;
		if (event.key === 'Escape' && !this.#press('cancel', event)) this.#dismiss(event);
		if (event.key === 'Enter' || event.key === 'Tab') {
			if (this.#typeKey(event)) return;
			if (event.key === 'Enter' && !this.#press('default', event)) this.#leaveText(event);
		}
		if (event.key !== 'Tab' || !this.model?.modal) return;
		const stops = tabStops(event.currentTarget as HTMLElement);
		const active = modalActiveElement(this.ownerDocument);
		if (active === (event.shiftKey ? stops[0] : stops.at(-1))) {
			event.preventDefault();
			(event.shiftKey ? stops.at(-1) : stops[0])?.focus();
		}
	}

	#act(name: string, action: VbaUserFormAction): Promise<void> {
		return this.action?.({ kind: 'act', name, action }) ?? Promise.resolve();
	}

	async #type(name: string, value: string) {
		this.#edits.set(name, value);
		try {
			await this.#act(name, { kind: 'text', value });
		} finally {
			// An earlier Change reply must not move the caret over later typing.
			if (this.#edits.get(name) === value) this.#settle(name);
		}
	}

	/** While a scroll handler runs, only the latest position waits: a drag reports many. */
	async #scroll(name: string, distance: string, value: number, done: boolean) {
		this.#edits.set(name, distance);
		const waiting = this.#scrolls.has(name);
		this.#scrolls.set(name, { value, done });
		if (waiting) return;
		try {
			// Closing the form forgets the position.
			for (let sent, next; (next = this.#scrolls.get(name)) && next !== sent; sent = next)
				await this.#act(name, { kind: 'scroll', ...next });
		} finally {
			this.#scrolls.delete(name);
			this.#settle(name);
		}
	}

	/** Later choices start from this one, whether or not the macro has answered it. */
	async #pick(name: string, drawn: readonly string[], rows: readonly number[], active?: number) {
		const list = this.model?.controls.find((c) => c.name === name)?.list;
		// Rows a macro replaced may still be on screen: the choice was not among the new ones.
		if (!list || !keepsRows(list, drawn)) return this.requestUpdate();
		const chosen = active === undefined ? { rows } : { rows, active };
		const pick = { list, ...chosen };
		this.#picks.set(name, pick);
		this.requestUpdate();
		try {
			await this.#act(name, { kind: 'select', ...chosen });
		} finally {
			if (this.#picks.get(name) === pick) {
				this.#picks.delete(name);
				this.#settle(name);
			}
		}
	}

	/** A list with the user's latest choice, which the macro may not have answered yet. */
	#shown(item: VbaUserFormControlState): VbaUserFormControlState {
		const pick = this.#picks.get(item.name);
		if (!pick || !keepsRows(item.list, pick.list)) return item;
		const { rows, active = item.listIndex } = pick;
		return item.multiSelect
			? { ...item, selected: rows, listIndex: active }
			: { ...item, listIndex: rows[0] ?? -1 };
	}

	#settle(name: string) {
		this.#edits.delete(name);
		if (this.isConnected) this.requestUpdate();
	}

	/** A field has no caption of its own. The label before it in the tab order names it. */
	#labelOf(sites: readonly Site[], position: number): string {
		const { site, index } = sites[position]!;
		const before = sites[position - 1];
		const label = before?.site.kind === 'Label' && this.model?.controls[before.index];
		return (
			(label && label.visible && label.caption) ||
			this.model?.controls[index]?.controlTipText ||
			site.name
		);
	}

	#control(sites: readonly Site[], position: number) {
		const { site, index } = sites[position]!;
		const controls = this.model!.controls;
		const item = this.#shown(controls[index]!);
		if (!item.visible) return nothing;
		const { name, groupName } = item;
		return formControl({
			site,
			item,
			index,
			label: this.#labelOf(sites, position),
			group: controls.findIndex(
				(c) => c.kind === 'OptionButton' && c.groupName.toLowerCase() === groupName.toLowerCase(),
			),
			disabled: !this.model?.enabled || !item.enabled,
			pending: this.#edits.get(name),
			current: () => ({
				item: this.#shown(this.model?.controls[index] ?? item),
				pending: this.#edits.get(name),
			}),
			act: (action) => void this.#act(name, action),
			pick: (rows, active) => void this.#pick(name, item.list, rows, active),
			type: (value) => void this.#type(name, value),
			scroll: (value, done) =>
				void this.#scroll(name, String(Math.abs(value - item.min)), value, done),
		});
	}

	protected override render() {
		const { design, model } = this;
		if (!design || !model?.visible) return nothing;
		const strings = vbaUiStrings(this.locale);
		// In tab order, which is also the order a screen reader meets them in.
		const sites = design.controls.map((site, index) => ({ site, index }));
		sites.sort((a, b) => (a.site.tabIndex ?? 32768) - (b.site.tabIndex ?? 32768));
		return html`<dialog
			aria-labelledby="kind caption"
			aria-modal=${String(model.modal)}
			@cancel=${this.#dismiss}
			@keydown=${this.#onKey}
		>
			<header>
				<div>
					<span id="kind">VBA · ${strings.kindForm}</span>
					<h2 id="caption"><bdi>${model.caption || model.name}</bdi></h2>
				</div>
				<button
					type="button"
					class="close"
					aria-label=${strings.close}
					title=${strings.close}
					@click=${this.#dismiss}
					>×</button
				>
			</header>
			<div class="viewport">
				<div
					class="body"
					style=${styleMap({ width: design.width + 'pt', height: design.height + 'pt' })}
				>
					${sites.map((_, position) => this.#control(sites, position))}
				</div>
			</div>
		</dialog>`;
	}
}

export const defineVbaUserForm = definer('office-ui-vba-user-form', () => OfficeUiVbaUserForm);
