import type { Node } from 'prosemirror-model';
import type { EditorState, Selection, Transaction } from 'prosemirror-state';
import { formatTypedFormText } from '../form-fill-values';
import { formFieldLocked, formTextResults, type FormTextResult } from './form-field-commands';
import { inlineRunProperties } from './inline-run-properties';
import { inlineNodeRun } from './run-adapter';

export const FORM_BLUR = 'dve-form-field-blur';
const FORM_FORMAT = 'dve-form-field-format';

export interface TypedField {
	result: FormTextResult;
	original: string;
	leaving: boolean;
}

function inside(selection: Selection, result: FormTextResult) {
	return selection.from >= result.from && selection.to <= result.to;
}

function value(doc: Node, range: FormTextResult) {
	return doc.textBetween(range.from, range.to, '\n', '\uFFFC');
}

/** Remember the result the user typed into, never infer an edit just from
 * focus. The marker must survive the change, even when a paste replaces
 * the entire value. Forget pending work on history and remote changes. */
export function typedField(
	tr: Transaction,
	old: EditorState,
	pending: TypedField | undefined,
): TypedField | undefined {
	if (tr.getMeta(FORM_FORMAT)) return;
	if (pending?.leaving) pending = undefined;
	if (!tr.docChanged) {
		if (!pending) return;
		return tr.getMeta(FORM_BLUR) || !inside(tr.selection, pending.result)
			? { ...pending, leaving: true }
			: pending;
	}
	const before =
		pending?.result ??
		formTextResults(old.doc).find(
			(range) =>
				range.field.enabled !== false &&
				range.field.textInput?.format &&
				inside(old.selection, range),
		);
	if (!before) return;
	const marker = tr.mapping.mapResult(before.begin);
	if (marker.deleted || old.doc.nodeAt(before.begin) !== tr.doc.nodeAt(marker.pos)) return;
	const result = formTextResults(tr.doc).find((range) => range.begin === marker.pos);
	if (!result) return;
	const original = pending?.original ?? value(old.doc, before);
	if (value(tr.doc, result) === original) return;
	return { result, original, leaving: !inside(tr.selection, result) };
}

/** A single plain result can keep all its marks. Never flatten a nested
 * field, an object, a tracked revision or differently formatted runs. */
export function formatLeavingField(state: EditorState, edit: TypedField): Transaction | null {
	const { begin, field, from, to } = edit.result;
	const input = field.textInput;
	const marker = state.doc.nodeAt(begin);
	const node = state.doc.nodeAt(from);
	if (
		!input ||
		!marker ||
		!node?.isText ||
		node.nodeSize !== to - from ||
		field.enabled === false ||
		formFieldLocked(state, begin)
	)
		return null;
	const properties = inlineRunProperties(marker);
	const run = inlineNodeRun(node);
	if (properties.fieldFlags?.locked || run?.fieldFlags?.locked || run?.revision) return null;
	const shown = formatTypedFormText(input, node.text!, run?.language ?? properties.language);
	if (!shown) return null;
	return state.tr
		.replaceWith(from, to, state.schema.text(shown, node.marks))
		.setMeta(FORM_FORMAT, true);
}
