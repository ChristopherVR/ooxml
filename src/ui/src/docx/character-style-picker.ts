import { emit } from './events';
import type { EditorView } from 'prosemirror-view';
import {
	allowedCharacterStyles,
	styleCatalogsOf,
	stylesForApply,
	type DocumentModel,
} from 'ooxml-core/docx';
import { translate, type EditorLocale } from './localization';
import { schema } from './schema';

/** The character style (`w:rStyle`) at the start of the selection, or '' when none applies. */
export function characterStyleAtSelection(view: EditorView): string {
	const { $from, from, empty } = view.state.selection;
	const marks = empty
		? (view.state.storedMarks ?? $from.marks())
		: (view.state.doc.nodeAt(from)?.marks ?? $from.marks());
	const mark = marks.find((item) => item.type === schema.marks.characterStyle);
	return mark ? String(mark.attrs.id) : '';
}

/** Applies (or with '' removes) a character style on the selection, or for the next typed text. */
export function applyCharacterStyle(
	view: EditorView,
	styleId: string,
	model?: DocumentModel,
): boolean {
	const type = schema.marks.characterStyle;
	const { empty, ranges } = view.state.selection;
	const tr = view.state.tr;
	// Word creates a latent built-in style, or unhides an unhideWhenUsed one, when it is applied.
	const catalogs =
		model && styleId
			? stylesForApply(styleCatalogsOf(model), model.latentStyles, styleId)
			: undefined;
	if (catalogs) tr.setDocAttribute('styleCatalogs', catalogs);
	if (empty) {
		tr.removeStoredMark(type);
		if (styleId) tr.addStoredMark(type.create({ id: styleId }));
	} else {
		for (const { $from, $to } of ranges) {
			tr.removeMark($from.pos, $to.pos, type);
			if (styleId) tr.addMark($from.pos, $to.pos, type.create({ id: styleId }));
		}
	}
	view.dispatch(tr.scrollIntoView());
	return true;
}

/**
 * Keeps a "Character style" select beside the paragraph style picker. Changes are raised as a
 * `characterStyle` ribbon action so the editor applies them to its current view.
 */
export function syncCharacterStylePicker(
	toolbar: HTMLElement,
	view: EditorView,
	model: DocumentModel,
	locale: EditorLocale,
) {
	const group = toolbar.querySelector('[data-paragraph-styles]')?.closest('.ribbon-group');
	if (!group) return;
	let select = group.querySelector<HTMLSelectElement>('[data-character-styles]');
	if (!select) {
		select = document.createElement('select');
		select.dataset.characterStyles = '';
		select.dataset.action = 'select';
		select.addEventListener('change', () =>
			emit(select!, 'ribbon-action', { type: 'characterStyle', value: select!.value }),
		);
		group.querySelector('[data-style-state]')?.append(select);
	}
	select.setAttribute('aria-label', translate(locale, 'Character style'));
	const definitions = allowedCharacterStyles(model);
	const selected = characterStyleAtSelection(view);
	const options = [
		{ id: '', name: translate(locale, 'No character style') },
		...definitions.map((style) => ({ id: style.id, name: style.name || style.id })),
	];
	if (selected && !definitions.some((style) => style.id === selected))
		options.push({ id: selected, name: selected });
	select.replaceChildren(...options.map((style) => new Option(style.name, style.id)));
	select.value = selected;
	select.disabled = !view.editable || !definitions.length;
}
