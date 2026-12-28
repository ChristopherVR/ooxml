type Dialog = HTMLElement & { open: boolean; show(): void; close(): void };
type Button = HTMLElement & { disabled: boolean };
export interface FieldSpec {
	name: string;
	label: string;
	/** A select lists choices; a text field accepts at most `maxLength` characters. */
	choices?: boolean;
	maxLength?: number;
	placeholder?: string;
	multiline?: boolean;
	/** A checkbox (read with `checked`) or a number field instead of text. */
	input?: 'checkbox' | 'number';
}

/**
 * A small form on the shared `office-ui-dialog` shell: labelled fields, an alert line and footer
 * buttons. Enter in a text field presses the first button. Document semantics stay with callers.
 */
export class InsertDialog {
	readonly dialog: Dialog;
	readonly error: HTMLElement;
	readonly fields = new Map<string, HTMLInputElement | HTMLSelectElement | HTMLTextAreaElement>();
	readonly buttons = new Map<string, Button>();
	readonly #filled = new Map<string, { text: string; shown: string }>();
	constructor(
		root: ShadowRoot,
		className: string,
		private readonly heading: string,
		private readonly specs: readonly FieldSpec[],
		buttons: readonly string[],
		press: (button: string) => void,
	) {
		const doc = root.ownerDocument;
		this.dialog = doc.createElement('office-ui-dialog') as Dialog;
		this.dialog.className = className;
		this.dialog.setAttribute('heading', heading);
		for (const spec of specs) {
			const label = doc.createElement('label');
			label.textContent = spec.label;
			const field = doc.createElement(
				spec.choices ? 'select' : spec.multiline ? 'textarea' : 'input',
			) as HTMLInputElement | HTMLTextAreaElement | HTMLSelectElement;
			field.name = spec.name;
			field.setAttribute('aria-label', spec.label);
			if (field instanceof HTMLTextAreaElement) {
				field.maxLength = spec.maxLength ?? 4096;
				field.rows = 5;
			}
			if (field instanceof HTMLInputElement) {
				field.type = spec.input ?? 'text';
				if (spec.input === 'number') field.step = 'any';
				if (!spec.input) field.maxLength = spec.maxLength ?? 4096;
				if (spec.placeholder) field.placeholder = spec.placeholder;
				field.addEventListener('keydown', (event) => {
					if (event.key !== 'Enter') return;
					event.preventDefault();
					press(buttons[0]!);
				});
			}
			if (spec.input === 'checkbox') label.prepend(field);
			else label.append(field);
			this.fields.set(spec.name, field);
			this.dialog.append(label);
		}
		this.error = doc.createElement('p');
		this.error.setAttribute('role', 'alert');
		this.dialog.append(this.error);
		for (const name of buttons) {
			const button = doc.createElement('office-ui-button') as Button;
			button.slot = 'footer';
			button.setAttribute('label', name);
			button.setAttribute('command', `${className}-${name.toLowerCase().replace(/\s+/g, '-')}`);
			button.addEventListener('office-command', () => {
				if (!button.disabled) press(name);
			});
			this.buttons.set(name, button);
			this.dialog.append(button);
		}
		root.append(this.dialog);
	}
	/** Words the dialog in another language; what `press` gets stays the English name of a button. */
	translate(text: (english: string) => string): void {
		this.dialog.setAttribute('heading', text(this.heading));
		for (const { name, label } of this.specs) {
			const field = this.fields.get(name)!;
			field.setAttribute('aria-label', text(label));
			for (const node of field.parentElement!.childNodes)
				if (node.nodeType === 3) node.nodeValue = text(label);
		}
		for (const [name, button] of this.buttons) button.setAttribute('label', text(name));
	}
	/** Shows `text` in a field. A one-line field leaves line breaks out; `value` still has them. */
	fill(name: string, text: string): void {
		const field = this.fields.get(name)!;
		field.value = text;
		this.#filled.set(name, { text, shown: field.value });
	}
	/** What a field holds: the text it was filled with, unless that was changed. */
	value(name: string): string {
		const shown = this.fields.get(name)?.value ?? '';
		const filled = this.#filled.get(name);
		return filled?.shown === shown ? filled.text : shown;
	}
	checked(name: string): boolean {
		const field = this.fields.get(name);
		return field instanceof HTMLInputElement && field.checked;
	}
	/**
	 * Replace a select's choices; the current value is kept as an extra choice when unknown.
	 * `labels` names each value; `none: false` drops the leading empty choice.
	 */
	choices(
		name: string,
		values: readonly string[],
		current: string,
		options: { labels?: readonly string[]; none?: boolean; noneLabel?: string } = {},
	): void {
		const select = this.fields.get(name);
		if (!(select instanceof HTMLSelectElement)) return;
		const doc = select.ownerDocument;
		const list = options.none === false ? [...values] : ['', ...values];
		if (!list.includes(current)) list.push(current);
		select.replaceChildren(
			...list.map((value) => {
				const option = doc.createElement('option');
				option.value = value;
				const index = values.indexOf(value);
				option.textContent =
					(index >= 0 ? options.labels?.[index] : undefined) ??
					(value || options.noneLabel || '(none)');
				return option;
			}),
		);
		select.value = current;
	}
	busy(value: boolean): void {
		for (const field of this.fields.values()) field.disabled = value;
		for (const button of this.buttons.values()) button.disabled = value;
	}
}
