// @vitest-environment jsdom
import { EditorState, TextSelection } from 'prosemirror-state';
import { EditorView } from 'prosemirror-view';
import { afterEach, describe, expect, it } from 'vitest';
import { createDocument, type PageBorders, type SectionProperties } from 'ooxml-core/docx';
import { createBordersDialog } from './borders-dialog';
import { createFontDialog } from './font-dialog';
import { docToModel } from './model-adapter';
import { createPageBordersDialog } from './page-borders-dialog';
import { schema } from './schema';
import { at, paragraphAt } from './test-support';

function editor() {
	const doc = schema.node('doc', null, [
		schema.nodes.paragraph!.create({ id: 'p' }, schema.text('text')),
	]);
	const view = new EditorView(document.createElement('div'), {
		state: EditorState.create({ doc, schema }),
	});
	view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, 1, 5)));
	return view;
}

/** Opens the colour menu beside the field labelled `label` and picks a Theme Colors swatch. */
function pickTheme(dialog: HTMLElement, label: string, column: number, row: number) {
	const input = dialog.querySelector<HTMLInputElement>(`input[aria-label="${label}"]`)!;
	input
		.parentElement!.querySelector<HTMLButtonElement>('button[aria-label="Theme Colors"]')!
		.click();
	const pop = dialog.querySelector('.color-grid')!;
	const swatches = pop
		.querySelector('office-ui-color-grid')!
		.shadowRoot!.querySelectorAll<HTMLButtonElement>(
			`[data-source="theme"][data-column="${column}"]`,
		);
	swatches[row]!.click();
	return input;
}
const ok = (dialog: HTMLElement) =>
	[...dialog.querySelectorAll('button')].find((button) => button.textContent === 'OK')!.click();

afterEach(() => document.body.replaceChildren());

describe('dialog colour fields', () => {
	it('stores theme references from the Font dialog font and underline colours', () => {
		const view = editor();
		const dialog = createFontDialog(() => view);
		document.body.append(dialog.element);
		dialog.open();
		// Accent 1 and Accent 2, Darker 25%: the popover opens inside the dialog.
		expect(pickTheme(dialog.element, 'Font color', 4, 0).value).toBe('#4472c4');
		pickTheme(dialog.element, 'Underline color', 5, 4);
		ok(dialog.element);
		const run = at(paragraphAt(docToModel(view.state.doc, createDocument()).blocks, 0).runs, 0);
		expect(run).toMatchObject({
			color: '#4472c4',
			colorTheme: { token: 'accent1' },
			underlineColorTheme: { token: 'accent2', shade: 0xbf / 255 },
		});
	});

	it('drops the theme reference when the colour is then typed', () => {
		const view = editor();
		const dialog = createFontDialog(() => view);
		document.body.append(dialog.element);
		dialog.open();
		const input = pickTheme(dialog.element, 'Font color', 4, 0);
		input.value = '#123456';
		input.dispatchEvent(new Event('input', { bubbles: true }));
		ok(dialog.element);
		const run = at(paragraphAt(docToModel(view.state.doc, createDocument()).blocks, 0).runs, 0);
		expect(run.color).toBe('#123456');
		expect(run.colorTheme).toBeUndefined();
	});

	it('closes only the colour menu on Escape', () => {
		const view = editor();
		const dialog = createFontDialog(() => view);
		document.body.append(dialog.element);
		dialog.open();
		const input = dialog.element.querySelector<HTMLInputElement>('input[aria-label="Font color"]')!;
		const menu = input.parentElement!.querySelector<HTMLButtonElement>('button')!;
		menu.click();
		expect(menu.getAttribute('aria-expanded')).toBe('true');
		menu.dispatchEvent(
			new KeyboardEvent('keydown', { key: 'Escape', bubbles: true, cancelable: true }),
		);
		expect(dialog.element.querySelector('.color-grid')).toBeNull();
		expect(dialog.isOpen).toBe(true);
		dialog.close();
	});

	it('stores theme references for the Borders and Shading pen and fill', () => {
		const view = editor();
		const dialog = createBordersDialog(() => view);
		document.body.append(dialog.element);
		dialog.open();
		dialog.element.querySelector<HTMLInputElement>('input[aria-label="Top"]')!.checked = true;
		for (const name of ['Automatic', 'No Color']) {
			const box = dialog.element.querySelector<HTMLInputElement>(`input[aria-label="${name}"]`)!;
			box.checked = false;
			box.dispatchEvent(new Event('change'));
		}
		pickTheme(dialog.element, 'Color', 4, 4);
		pickTheme(dialog.element, 'Fill', 9, 1);
		ok(dialog.element);
		const attrs = view.state.doc.firstChild!.attrs;
		expect(attrs.borders.top).toMatchObject({
			color: '#2f5496',
			themeColor: 'accent1',
			themeShade: 0xbf / 255,
		});
		expect(attrs.shadingThemeFill).toEqual({ token: 'accent6', tint: 0x33 / 255 });
		// Opening again shows the same references, so OK keeps them.
		dialog.open();
		ok(dialog.element);
		expect(view.state.doc.firstChild!.attrs.borders.top.themeColor).toBe('accent1');
		expect(view.state.doc.firstChild!.attrs.shadingThemeFill).toEqual({
			token: 'accent6',
			tint: 0x33 / 255,
		});
	});

	it('stores a theme reference for the page border colour', () => {
		let applied: PageBorders | undefined;
		const dialog = createPageBordersDialog({
			section: () => ({}) as SectionProperties,
			canEdit: () => true,
			apply: (borders) => (applied = borders),
			restoreFocus: () => {},
		});
		document.body.append(dialog.element);
		dialog.open();
		const setting = dialog.element.querySelector<HTMLSelectElement>('select')!;
		setting.value = 'box';
		setting.dispatchEvent(new Event('change'));
		const automatic = dialog.element.querySelector<HTMLInputElement>(
			'input[aria-label="Automatic"]',
		)!;
		automatic.checked = false;
		automatic.dispatchEvent(new Event('change'));
		pickTheme(dialog.element, 'Color', 5, 2);
		ok(dialog.element);
		expect(applied?.top).toMatchObject({
			color: '#F7CAAC',
			themeColor: 'accent2',
			themeTint: 0x66 / 255,
		});
	});
});
