import type { ThemeColorReference } from 'ooxml-core/docx';
import { labelled } from './dialog-fields';
import { openColorGridPopover } from './ribbon-color-grid';

/** A dialog colour: the colour input and, beside it, Word's colour menu with the Theme Colors. */
export interface DialogColorField {
	/** The labelled field: the label, the colour input and the menu button. */
	readonly element: HTMLLabelElement;
	readonly input: HTMLInputElement;
	/** Opens the shared colour menu (Theme Colors, Standard Colors, More Colors). */
	readonly menu: HTMLButtonElement;
	/** The theme reference of the shown colour; cleared when the colour is changed another way. */
	theme: ThemeColorReference | undefined;
	disabled: boolean;
	/** Shows `hex` and its theme reference without reporting a change. */
	set(hex: string, theme?: ThemeColorReference): void;
}

/**
 * A labelled colour field for the Font, Borders and Shading and Page Borders dialogs. The input
 * keeps its label (and the browser's colour dialog); the menu button opens the same colour menu as
 * the ribbon, whose Theme Colors show the document theme. A Theme Colors pick sets the input,
 * reports `input` and `change` like a typed colour, and keeps the reference Word stores
 * (`w:themeColor` with its tint or shade), so the colour follows a later theme change.
 */
export function dialogColorField(label: string): DialogColorField {
	const input = Object.assign(document.createElement('input'), { type: 'color' });
	const element = labelled(label, input);
	const box = document.createElement('span');
	box.className = 'dve-color-field';
	const menu = document.createElement('button');
	menu.type = 'button';
	menu.className = 'dve-color-field-menu';
	menu.setAttribute('aria-label', 'Theme Colors');
	menu.setAttribute('aria-haspopup', 'true');
	menu.setAttribute('aria-expanded', 'false');
	menu.textContent = '▾';
	input.replaceWith(box);
	box.append(input, menu);
	let picking = false;
	const field: DialogColorField = {
		element,
		input,
		menu,
		theme: undefined,
		get disabled() {
			return input.disabled;
		},
		set disabled(value) {
			input.disabled = value;
			menu.disabled = value;
		},
		set(hex, theme) {
			input.value = hex;
			field.theme = theme;
		},
	};
	input.addEventListener('input', () => {
		if (!picking) field.theme = undefined;
	});
	menu.addEventListener('click', () =>
		openColorGridPopover(menu, (value, theme) => {
			if (!/^#[0-9a-f]{6}$/i.test(value)) return;
			picking = true;
			input.value = value.toLowerCase();
			input.dispatchEvent(new Event('input', { bubbles: true }));
			input.dispatchEvent(new Event('change', { bubbles: true }));
			picking = false;
			field.theme = theme;
			menu.focus();
		}),
	);
	return field;
}
