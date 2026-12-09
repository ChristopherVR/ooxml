// @vitest-environment jsdom
import { afterEach, describe, expect, it } from 'vitest';
import { createDocument } from 'ooxml-core/docx';
import { EditorState } from 'prosemirror-state';
import { EditorView } from 'prosemirror-view';
import { localizedStyleName } from './builtin-style-names';
import { createRibbon } from './ribbon';
import { schema } from './schema';
import { resetStylePicker, syncStylePicker } from './styles-group';

afterEach(() => document.body.replaceChildren());

describe('localized built-in style names', () => {
	it('shows a built-in style under the name Word gives it in the interface language', () => {
		expect(localizedStyleName({ id: 'Heading1', name: 'heading 1' }, 'fr')).toBe('Titre 1');
		expect(localizedStyleName({ id: 'Heading1', name: 'heading 1' }, 'de')).toBe('Überschrift 1');
		expect(localizedStyleName({ id: 'Quote', name: 'Quote' }, 'es')).toBe('Cita');
		expect(localizedStyleName({ id: 'Strong', name: 'Strong' }, 'zh-CN')).toBe('要点');
		expect(localizedStyleName({ id: 'TOC2', name: 'toc 2' }, 'fr')).toBe('TM 2');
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
