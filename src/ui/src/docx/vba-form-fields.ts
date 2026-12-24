// The legacy form fields of the body, for ActiveDocument.FormFields in a macro.
import {
	formFieldOfNode,
	formTextResults,
	replaceFormText,
	withFormField,
	type FormTextResult,
} from 'ooxml-core/docx/ui';
import {
	formCheckboxChecked,
	formDropDownIndex,
	selectFormDropDownEntry,
	setFormCheckbox,
	type FormField,
} from 'ooxml-core/docx';
import { VbaHostError, type WordFormField, type WordStoryPort } from 'ooxml-core/vba/run';
import { closeHistory } from 'prosemirror-history';
import type { Node } from 'prosemirror-model';
import type { EditorView } from 'prosemirror-view';
import { MACRO_EDIT_META } from './form-field-macros';
import type { bodyStory } from './vba-story';

interface Site {
	readonly begin: number;
	/** After the end marker. */
	readonly end: number;
	readonly field: FormField;
	readonly text?: FormTextResult;
}

/** Every complete form field, in the order the fields begin. */
function sites(doc: Node): Site[] {
	const texts = new Map(formTextResults(doc).map((result) => [result.begin, result]));
	const found: Site[] = [];
	const open: { begin: number; field: FormField | undefined }[] = [];
	doc.descendants((node, pos) => {
		if (node.type.name !== 'fieldMarker') return;
		if (node.attrs.kind === 'begin') open.push({ begin: pos, field: formFieldOfNode(node) });
		else if (node.attrs.kind === 'end') {
			const top = open.pop();
			if (!top?.field) return;
			const text = texts.get(top.begin);
			found.push({
				begin: top.begin,
				end: pos + node.nodeSize,
				field: top.field,
				...(text && { text }),
			});
		}
	});
	return found.sort((a, b) => a.begin - b.begin);
}

function describe(doc: Node, { field, text }: Site) {
	const base = { kind: field.kind, name: field.name ?? '', enabled: field.enabled !== false };
	if (field.kind === 'checkbox') {
		const checked = formCheckboxChecked(field);
		return { ...base, checked, result: checked ? '1' : '0' };
	}
	if (field.kind === 'dropDown') {
		const list = field.dropDown?.entries;
		const entries = Array.isArray(list) ? list.map((entry) => String(entry)) : [];
		const selected = formDropDownIndex(field);
		return {
			...base,
			entries,
			...(selected !== undefined && { selected }),
			result: selected === undefined ? '' : entries[selected]!,
		};
	}
	const result = text
		? doc.textBetween(text.from, text.to, '\r', (leaf) =>
				leaf.type.name === 'hardBreak' ? '\v' : leaf.type.name === 'fieldMarker' ? '' : '\uFFFC',
			)
		: '';
	return { ...base, result };
}

export function documentFormFields(
	live: () => EditorView,
	story: (doc: Node) => ReturnType<typeof bodyStory>,
	writable: () => EditorView,
): Required<Pick<WordStoryPort, 'formFields' | 'setFormField'>> {
	let read: { doc: Node; items: { site: Site; field: WordFormField }[] } | undefined;
	const list = (doc: Node) => {
		if (read?.doc !== doc)
			read = {
				doc,
				items: sites(doc).map((site) => {
					const span = story(doc).span(site.begin, site.end);
					if (!span) throw new VbaHostError(4605);
					return { site, field: { ...describe(doc, site), ...span } };
				}),
			};
		return read.items;
	};
	return {
		formFields: () => list(live().state.doc).map(({ field }) => field),
		setFormField({ start }, change) {
			const view = writable();
			const { state } = view;
			const site = list(state.doc).find(({ field }) => field.start === start)?.site;
			if (!site) throw new VbaHostError(5825);
			const { field, begin, text } = site;
			let tr;
			if ('result' in change) {
				const { result } = change;
				if (/[\p{Cs}\u0000-\u0008\u000a-\u001f\ufffc\ufffe\uffff]/u.test(result))
					throw new VbaHostError(4605, 'A form field takes one line of plain text.');
				const max = field.textInput?.maxLength;
				if (max && result.length > max)
					throw new VbaHostError(4609, 'The text is longer than the form field allows.');
				tr = text && replaceFormText(state, text, result);
			} else {
				const next =
					'checked' in change
						? setFormCheckbox(field, change.checked)
						: selectFormDropDownEntry(field, change.selected);
				tr = next && withFormField(state, begin, next);
			}
			if (!tr) throw new VbaHostError(4605, 'The value of this form field cannot be set.');
			if (tr.doc.eq(state.doc)) return;
			view.dispatch(closeHistory(tr.setMeta(MACRO_EDIT_META, true)));
			if (view.state.doc === state.doc)
				throw new VbaHostError(4605, 'This form field is protected.');
		},
	};
}
