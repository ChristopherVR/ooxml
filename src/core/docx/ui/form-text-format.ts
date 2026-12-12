import type { Node } from 'prosemirror-model';
import type { EditorState, Selection, Transaction } from 'prosemirror-state';
import { calculateFormText, type FormOperand } from '../form-calculation';
import { formatTypedFormText } from '../form-fill-values';
import {
	formFieldLocked,
	formFieldOfNode,
	formTextResults,
	type FormTextResult,
} from './form-field-commands';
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
				(range.field.textInput?.format || range.field.calcOnExit) &&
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
function plainResult(state: EditorState, result: FormTextResult) {
	const { begin, from, to } = result;
	const marker = state.doc.nodeAt(begin);
	const node = state.doc.nodeAt(from);
	if (!marker || !node?.isText || node.nodeSize !== to - from) return;
	const properties = inlineRunProperties(marker);
	const run = inlineNodeRun(node);
	if (properties.fieldFlags?.locked || run?.fieldFlags?.locked || run?.revision) return;
	return { text: node.text!, locale: run?.language ?? properties.language };
}

interface Operand extends FormOperand {
	result?: FormTextResult;
}

/** Apply the typed value and dependent results in one history transaction.
 * Do not let an earlier replacement move a later field. */
export function finishFormEdit(
	state: EditorState,
	leaving: FormTextResult | undefined,
	recalculate: boolean,
): Transaction | null {
	const changes = new Map<FormTextResult, string>();
	let formatted: string | undefined;
	if (leaving) {
		const plain = plainResult(state, leaving);
		if (!plain || leaving.field.enabled === false || formFieldLocked(state, leaving.begin))
			return null;
		const input = leaving.field.textInput;
		if (input) formatted = formatTypedFormText(input, plain.text, plain.locale);
		if (formatted) changes.set(leaving, formatted);
	}
	if (recalculate || leaving?.field.calcOnExit) {
		const fields: Operand[] = formTextResults(state.doc).map((result) => {
			const { field, begin } = result;
			const plain = plainResult(state, result);
			if (!plain || (field.textInput?.type === 'calculated' && formFieldLocked(state, begin)))
				return { field };
			const text = begin === leaving?.begin && formatted ? formatted : plain.text;
			return { field, result, text, locale: plain.locale };
		});
		state.doc.descendants((node) => {
			const field = formFieldOfNode(node);
			if (field && field.kind !== 'text') fields.push({ field });
		});
		for (const [{ result }, text] of calculateFormText(fields))
			if (result) changes.set(result, text);
	}
	if (!changes.size) return null;
	const tr = state.tr;
	for (const [{ from, to }, text] of [...changes].sort(([a], [b]) => b.from - a.from)) {
		const node = state.doc.nodeAt(from)!;
		tr.replaceWith(from, to, state.schema.text(text, node.marks));
	}
	return tr.setMeta(FORM_FORMAT, true);
}
