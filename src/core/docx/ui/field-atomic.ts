// Atomic fields, an opt-in of the body editor: each field is one unit, as a field whose result the
// reader must not change. The caret never rests inside a field: a click in it selects the whole
// field, a range grows to cover the fields it cuts, Backspace or Delete next to a field selects it
// first and over it removes it whole, and typed text replaces it whole. Also reports which field
// the selection is on. DOM-free.
import type { Mark, Node as ProseMirrorNode, Schema } from 'prosemirror-model';
import { Plugin, TextSelection, type EditorState, type Transaction } from 'prosemirror-state';
import type { TextRun } from '../model';
import { editorFields, type EditorField } from './editor-fields';
import { appendInlineNode, inlineNodeRun } from './run-adapter';

const outer = new WeakMap<ProseMirrorNode, EditorField[]>();
/** The fields of `doc` no other field holds, computed once per document. */
function outerFields(doc: ProseMirrorNode): EditorField[] {
	let fields = outer.get(doc);
	if (!fields) outer.set(doc, (fields = editorFields(doc).filter((f) => f.parent === undefined)));
	return fields;
}

const touches = (doc: ProseMirrorNode, from: number, to: number): boolean =>
	outerFields(doc).some((field) => field.from < to && from < field.to);

/** The selection grown so that neither end is inside a field; null when neither is. */
export function atomicFieldSelection(state: EditorState): Transaction | null {
	const { selection } = state;
	if (!(selection instanceof TextSelection)) return null;
	let { from, to } = selection;
	for (const field of outerFields(state.doc)) {
		if (field.from < from && from < field.to) from = field.from;
		if (field.from < to && to < field.to) to = field.to;
	}
	if (from === selection.from && to === selection.to) return null;
	const backward = selection.anchor > selection.head;
	return state.tr.setSelection(
		TextSelection.create(state.doc, backward ? to : from, backward ? from : to),
	);
}

/** Backspace or Delete: beside a field it selects the field; over fields it deletes the selection. */
export function atomicFieldDelete(state: EditorState, backward: boolean): Transaction | null {
	const { selection, doc } = state;
	if (!selection.empty)
		return touches(doc, selection.from, selection.to) ? state.tr.deleteSelection() : null;
	const field = outerFields(doc).find((f) => (backward ? f.to : f.from) === selection.from);
	return field ? state.tr.setSelection(TextSelection.create(doc, field.from, field.to)) : null;
}

/** A plain Left or Right arrow over a selection that holds a field collapses it beside the field. */
export function atomicFieldArrow(state: EditorState, backward: boolean): Transaction | null {
	const { selection, doc } = state;
	if (selection.empty || !touches(doc, selection.from, selection.to)) return null;
	return state.tr.setSelection(TextSelection.create(doc, backward ? selection.from : selection.to));
}

/** Text typed over fields replaces them whole; it takes the formatting before them, not a field's. */
export function atomicFieldText(
	state: EditorState,
	from: number,
	to: number,
	text: string,
): Transaction | null {
	if (from === to || !touches(state.doc, from, to)) return null;
	const marks = withoutField(state.doc.resolve(from).marks(), state.schema);
	const tr = state.tr.replaceRangeWith(from, to, state.schema.text(text, marks));
	return tr.setSelection(TextSelection.create(tr.doc, tr.mapping.map(to)));
}

function withoutField(marks: readonly Mark[], schema: Schema): readonly Mark[] {
	let next = schema.marks.field?.removeFromSet(marks) ?? marks;
	const type = schema.marks.runProperties;
	const old = type?.isInSet(next);
	const props = old?.attrs.props as Partial<TextRun> | undefined;
	if (!type || !old || !props || !('fieldInstanceId' in props || 'fieldFlags' in props))
		return next;
	const { fieldInstanceId: _identity, fieldFlags: _flags, ...rest } = props;
	next = type.removeFromSet(next);
	return Object.keys(rest).length
		? type.create({ ...old.attrs, props: rest }).addToSet(next)
		: next;
}

/** The field a selection is on, as a host identifies it in the document model. */
export interface FieldSelection {
	/** The field's instruction, trimmed, such as `MERGEFIELD FirstName`. */
	instruction: string;
	/** The id of the paragraph the field starts in. */
	paragraphId: string;
	/**
	 * Index, in that paragraph's runs in the editor's model, of the field's first run: its `begin`
	 * marker, or a simple field's first result run.
	 */
	runIndex: number;
	/**
	 * The field's identity (`TextRun.fieldInstanceId`), for `reveal`: the outer field's for a
	 * nested one. A complex field pasted in the editor has none.
	 */
	fieldInstanceId?: string;
}

/** The field the selection is on: a caret inside it, or a range within it. Nested fields count as their outer one. */
export function selectedField(state: EditorState): FieldSelection | undefined {
	const { from, to, empty } = state.selection;
	const field = outerFields(state.doc).find(
		(f) => f.from <= from && to <= f.to && (!empty || (f.from < from && from < f.to)),
	);
	if (!field) return undefined;
	const $start = state.doc.resolve(field.from);
	const paragraph = $start.parent;
	const runs: TextRun[] = [];
	for (let index = 0; index < $start.index(); index++)
		appendInlineNode(runs, paragraph.child(index));
	const first = paragraph.maybeChild($start.index());
	const id = first && inlineNodeRun(first)?.fieldInstanceId;
	return {
		instruction: field.instr,
		paragraphId: String(paragraph.attrs.id ?? ''),
		runIndex: runs.length,
		...(id && { fieldInstanceId: id }),
	};
}

/** Calls `onSelect` each time the selection comes onto another field. */
export function fieldSelectPlugin(onSelect: (field: FieldSelection) => void): Plugin {
	return new Plugin({
		view: () => {
			let last = '';
			return {
				update(view, previous) {
					if (view.state.selection.eq(previous.selection) && view.state.doc === previous.doc)
						return;
					const field = selectedField(view.state);
					const key = field ? JSON.stringify(field) : '';
					if (field && key !== last) onSelect(field);
					last = key;
				},
			};
		},
	});
}
