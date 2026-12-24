import type { Node } from 'prosemirror-model';
import type { EditorState, Selection, Transaction } from 'prosemirror-state';
import {
	bookmarkNumbers,
	calculateFormText,
	type BookmarkedText,
	type FormOperand,
} from '../form-calculation';
import { formatTypedFormText } from '../form-fill-values';
import { storedAnchors } from '../text-anchors';
import {
	FORM_FIELD_EDIT_META,
	formFieldLocked,
	formFieldOfNode,
	formTextResults,
	type FormTextResult,
} from './form-field-commands';
import { isBlankFormText } from './form-text-blank';
import { inlineRunProperties } from './inline-run-properties';
import { inlineNodeRun, runToInlineNodes } from './run-adapter';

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

function value(doc: Node, range: Pick<FormTextResult, 'from' | 'to'>) {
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

/** What Word writes in a text field without text, which keeps the field visible. */
const BLANK = '\u2002'.repeat(5);

/**
 * `text` as the whole value of a text form field, in the formatting its value has; undefined for a
 * value that is more than text in one format. An empty text leaves Word's blank.
 */
export function replaceFormText(
	state: EditorState,
	result: FormTextResult,
	text: string,
): Transaction | undefined {
	const { begin, from, to } = result;
	const { doc, schema } = state;
	const marker = inlineRunProperties(doc.nodeAt(begin)!);
	const vacant = from === to || isBlankFormText(doc, result);
	if (
		formFieldLocked(state, begin) ||
		marker.fieldFlags?.locked ||
		marker.revision ||
		(!vacant && !plainResult(state, result))
	)
		return;
	// An empty value takes its formatting from the field's begin mark, without its field data.
	const { formField: _field, fieldFlags: _flags, ...format } = marker;
	const marks =
		from === to
			? runToInlineNodes({ ...format, text: BLANK }, schema)[0]!.marks
			: doc.nodeAt(from)!.marks;
	return state.tr
		.replaceWith(from, to, schema.text(text || BLANK, marks))
		.setMeta(FORM_FIELD_EDIT_META, true);
}

/** The text a calculation reads: a result in several formats is one value, but it is only read,
 * never rewritten. A nested field, an object or a tracked change has no one value. */
function operandText(state: EditorState, { from, to }: FormTextResult) {
	const start = state.doc.resolve(from);
	if (from === to || start.parent !== state.doc.resolve(to).parent) return;
	let language: string | undefined;
	let plain = true;
	state.doc.nodesBetween(from, to, (node) => {
		if (node === start.parent || !node.isInline) return;
		const run = node.isText ? inlineNodeRun(node) : undefined;
		if (!run || run.revision) plain = false;
		language ??= run?.language;
	});
	return plain ? { text: value(state.doc, { from, to }), locale: language } : undefined;
}

/** The paragraphs of `doc` that hold edges of bookmarks. */
function bookmarkedParagraphs(doc: Node): BookmarkedText[] {
	const paragraphs: BookmarkedText[] = [];
	doc.descendants((node) => {
		if (!node.isTextblock) return true;
		const anchors = storedAnchors(node.attrs.bookmarkAnchors);
		const text = (from: number, to: number) => {
			if (to > node.content.size) return undefined;
			let plain = true;
			node.nodesBetween(from, to, (child) => {
				if (!child.isText || inlineNodeRun(child)?.revision) plain = false;
			});
			return plain ? node.textBetween(from, to) : undefined;
		};
		if (anchors.length) paragraphs.push({ anchors, text });
		return false;
	});
	return paragraphs;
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
			const calculated = field.textInput?.type === 'calculated';
			if (!plain && !calculated) return { field, ...operandText(state, result) };
			if (!plain || (calculated && formFieldLocked(state, begin))) return { field };
			const text = begin === leaving?.begin && formatted ? formatted : plain.text;
			return { field, result, text, locale: plain.locale };
		});
		state.doc.descendants((node) => {
			const field = formFieldOfNode(node);
			if (field && field.kind !== 'text') fields.push({ field });
		});
		const bookmark = bookmarkNumbers(() => bookmarkedParagraphs(state.doc));
		for (const [{ result }, text] of calculateFormText(fields, bookmark))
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
