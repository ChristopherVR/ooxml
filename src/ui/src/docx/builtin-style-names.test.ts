// @vitest-environment jsdom
import { afterEach, describe, expect, it } from 'vitest';
import { createDocument, type StyleEdit } from 'ooxml-core/docx';
import { EditorState } from 'prosemirror-state';
import { EditorView } from 'prosemirror-view';
import { localizedStyleName } from './builtin-style-names';
import { DocxEditorElement, registerDocxEditor } from './index';
import { createStyleDialog } from './style-dialog';
import { createRibbon } from './ribbon';
import { schema } from './schema';
import { resetStylePicker, syncStylePicker } from './styles-group';

registerDocxEditor();
afterEach(() => document.body.replaceChildren());

describe('localized built-in style names', () => {
	it('shows a built-in style under the name Word gives it in the interface language', () => {
		expect(localizedStyleName({ id: 'Heading1', name: 'heading 1' }, 'fr')).toBe('Titre 1');
		expect(localizedStyleName({ id: 'Heading1', name: 'heading 1' }, 'de')).toBe('Überschrift 1');
		expect(localizedStyleName({ id: 'Quote', name: 'Quote' }, 'es')).toBe('Cita');
		expect(localizedStyleName({ id: 'Strong', name: 'Strong' }, 'zh-CN')).toBe('要点');
		expect(localizedStyleName({ id: 'Heading1', name: 'heading 1' }, 'ja')).toBe('見出し 1');
		expect(localizedStyleName({ id: 'Heading1', name: 'heading 1' }, 'ko')).toBe('제목 1');
		expect(localizedStyleName({ id: 'TOCHeading', name: 'TOC Heading' }, 'ja')).toBe(
			'目次の見出し',
		);
		expect(localizedStyleName({ id: 'TOCHeading', name: 'TOC Heading' }, 'ko')).toBe('목차 제목');
		expect(localizedStyleName({ id: 'TOC2', name: 'toc 2' }, 'fr')).toBe('TM 2');
		expect(localizedStyleName({ id: 'FootnoteText', name: 'footnote text' }, 'de')).toBe(
			'Fußnotentext',
		);
		expect(localizedStyleName({ id: 'Heading1', name: 'heading 1', aliases: 'H1' }, 'fr')).toBe(
			'Titre 1,H1',
		);
	});

	it('keeps English, custom styles and unknown names as Word lists them', () => {
		expect(localizedStyleName({ id: 'Heading1', name: 'heading 1' }, 'en')).toBe('Heading 1');
		expect(localizedStyleName({ id: 'Quote', name: 'Quote', customStyle: true }, 'fr')).toBe(
			'Quote',
		);
		expect(localizedStyleName({ id: 'Article', name: 'Article' }, 'fr')).toBe('Article');
	});

	it('names the gallery tiles and the style list in French without changing the style ids', () => {
		const model = createDocument();
		const ribbon = createRibbon();
		const body = document.createElement('div');
		body.className = 'dve-body';
		document.body.append(ribbon, body);
		const doc = schema.node('doc', null, [
			schema.nodes.paragraph!.create({ id: 'p', style: 'Heading1' }, schema.text('Objet')),
		]);
		const view = new EditorView(document.createElement('div'), {
			state: EditorState.create({ doc, schema }),
		});
		syncStylePicker(ribbon, view, model, 'fr');
		const tile = ribbon.querySelector<HTMLButtonElement>('.style-tile[data-style-id="Heading1"]')!;
		expect(tile.getAttribute('aria-label')).toBe('Titre 1');
		expect(tile.querySelector('.style-name')!.textContent).toBe('Titre 1');
		const select = ribbon.querySelector<HTMLSelectElement>('[data-paragraph-styles]')!;
		expect(select.selectedOptions[0]!.textContent).toBe('Titre 1');
		expect(select.value).toBe('Heading1');
		// The gallery's rules still read the stored names: technical styles stay out in French.
		expect(ribbon.querySelector('.style-tile[data-style-id="TOC1"]')).toBeNull();
		syncStylePicker(ribbon, view, model, 'en');
		expect(
			ribbon.querySelector('.style-tile[data-style-id="Heading1"]')!.getAttribute('aria-label'),
		).toBe('Heading 1');
		resetStylePicker(ribbon);
	});
});

describe('localized built-in style names in dialogs and Tell me', () => {
	const selection = {
		runFormatting: {},
		paragraphFormatting: {},
		paragraphId: 'Heading1',
		characterId: '',
		tableId: '',
	};
	const modifyDialog = (edits: StyleEdit[]) => {
		const model = createDocument();
		const dialog = createStyleDialog({
			model,
			locale: 'fr',
			modify: true,
			selection,
			submit: (edit) => Boolean(edits.push(edit)),
		});
		document.body.append(dialog.element);
		dialog.open();
		const root = dialog.element;
		return {
			name: root.querySelector<HTMLInputElement>('[data-localearialabel="Style name"]')!,
			ok: () =>
				[...root.querySelectorAll('button')].find((button) => button.textContent === 'OK')!.click(),
		};
	};

	it('shows a built-in style’s localized name in Modify Style and keeps the stored one', () => {
		const edits: StyleEdit[] = [];
		const { name, ok } = modifyDialog(edits);
		expect(name.value).toBe('Titre 1');
		ok();
		expect(edits[0]).toMatchObject({ id: 'Heading1', name: 'heading 1' });
	});

	it('renames the style when the localized name is changed', () => {
		const edits: StyleEdit[] = [];
		const { name, ok } = modifyDialog(edits);
		name.value = 'Titre principal';
		ok();
		expect(edits[0]).toMatchObject({ id: 'Heading1', name: 'Titre principal' });
	});

	it('finds a built-in style under its localized name in Tell me', async () => {
		const editor = document.createElement('docx-editor') as DocxEditorElement;
		editor.locale = 'fr';
		editor.documentModel = createDocument();
		document.body.append(editor);
		const bar = editor.shadowRoot!.querySelector('office-ui-title-bar') as HTMLElement & {
			updateComplete: Promise<unknown>;
		};
		await bar.updateComplete;
		const inner = bar.shadowRoot ?? bar;
		const search = inner.querySelector<HTMLElement & { value: string }>('office-ui-search')!;
		const options = async (text: string) => {
			search.value = text;
			search.dispatchEvent(new Event('input', { bubbles: true, composed: true }));
			await bar.updateComplete;
			return [...inner.querySelectorAll('[role=option]')].map((o) => o.textContent?.trim());
		};
		expect(await options('titre 1')).toContain('Titre 1');
		expect(await options('heading 1')).not.toContain('Heading 1');
	});
});
