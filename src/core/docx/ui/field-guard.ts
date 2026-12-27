import type { Node as ProseMirrorNode } from 'prosemirror-model';
import { Plugin, TextSelection, type EditorState, type Transaction } from 'prosemirror-state';
import {
	atomicFieldArrow,
	atomicFieldDelete,
	atomicFieldSelection,
	atomicFieldText,
} from './field-atomic';
import { AttrStep } from 'prosemirror-transform';
import { changedRanges, type ChangedRange } from './changed-ranges';
import {
	CopiedFields,
	copiedFieldSlice,
	fieldClipboardSlice,
	pastedFieldSlice,
} from './field-clipboard';
import { inlineNodeRun } from './run-adapter';
import type { ExtraRunProperties } from './run-extra-mark';
import {
	deleteSimpleFieldResult,
	replaceSimpleFieldResult,
	simpleFieldPasteSlice,
} from './simple-field-input';
import { subtreeSome } from './subtree-some';

/** Derived field metadata repairs are not user formatting edits. */
export const FIELD_RESULT_REPAIR_META = 'dve-field-result-repair';

/** Field marker kinds in document order. */
function markerKinds(doc: ProseMirrorNode): string[] {
	const kinds: string[] = [];
	doc.descendants((node) => {
		if (node.type.name === 'fieldMarker') kinds.push(String(node.attrs.kind));
	});
	return kinds;
}

const hasFieldMarker = subtreeSome((node) => node.type.name === 'fieldMarker');

/**
 * Whether complex-field markers nest like Word expects: each `begin` is followed by its code, an
 * optional `separate` and a matching `end`. Fields may nest and may span paragraphs.
 */
export function fieldsBalanced(doc: ProseMirrorNode): boolean {
	const stack: ('code' | 'result')[] = [];
	for (const kind of markerKinds(doc)) {
		if (kind === 'begin') stack.push('code');
		else if (kind === 'code') {
			if (stack.at(-1) !== 'code') return false;
		} else if (kind === 'separate') {
			if (stack.at(-1) !== 'code') return false;
			stack[stack.length - 1] = 'result';
		} else if (kind === 'end') {
			if (!stack.length) return false;
			stack.pop();
		}
	}
	return stack.length === 0;
}

/**
 * Refuses pasted and dropped fields that reach outside the document (`pastedFieldSlice`), for the
 * editors without `fieldGuardPlugin`: headers, footers and notes. Those copied, cut or dragged in the
 * same editor stay.
 */
export function pastedFieldsPlugin(): Plugin {
	const copied = new CopiedFields();
	return new Plugin({
		props: {
			transformCopied: (slice) => copied.remember(slice),
			transformPasted: (slice) => pastedFieldSlice(slice, copied),
		},
	});
}

/**
 * Keeps complex fields structurally intact: an edit that would delete only part of a field (its
 * begin, separator or end marker) is rejected, while editing the result text or deleting a whole
 * field is allowed. Documents that arrive unbalanced are left alone. With `atomic` returning true,
 * every field is one unit instead (`field-atomic.ts`): its result cannot be edited.
 */
export function fieldGuardPlugin(atomic: () => boolean = () => false): Plugin {
	// Kept with the plugin, which a document gets when it is opened: another one starts without.
	const own = new CopiedFields();
	return new Plugin({
		props: {
			handleDOMEvents: {
				cut: (view, event) => {
					// Atomic fields leave the cut to ProseMirror, which deletes the whole selection.
					if (!view.editable || !event.clipboardData || atomic()) return false;
					const tr = deleteFieldSelection(view.state);
					if (!tr) return false;
					const { dom, text } = view.serializeForClipboard(view.state.selection.content());
					event.clipboardData.clearData();
					event.clipboardData.setData('text/html', dom.innerHTML);
					event.clipboardData.setData('text/plain', text);
					event.preventDefault();
					view.dispatch(tr.scrollIntoView().setMeta('uiEvent', 'cut'));
					return true;
				},
			},
			transformCopied: (slice, view) => own.remember(copiedFieldSlice(slice, view.state)),
			transformPasted: (slice, view) => {
				const copied = fieldClipboardSlice(pastedFieldSlice(slice, own), () => true);
				return atomic() ? copied : simpleFieldPasteSlice(copied, view?.state);
			},
			handleTextInput: (view, from, to, text) => {
				// `from` and `to` are the first of several ranges: ordinary typing replaces them all.
				if (view.state.selection.ranges.length > 1) return false;
				const transaction =
					(atomic() ? atomicFieldText(view.state, from, to, text) : null) ??
					replaceAroundMarkers(view.state, from, to, text) ??
					replaceSimpleFieldResult(view.state, from, to, text);
				if (transaction) view.dispatch(transaction);
				return Boolean(transaction);
			},
			handleKeyDown: (view, event) => {
				const plain = !event.shiftKey && !event.altKey && !event.ctrlKey && !event.metaKey;
				if (atomic() && plain && (event.key === 'ArrowLeft' || event.key === 'ArrowRight')) {
					const transaction = atomicFieldArrow(view.state, event.key === 'ArrowLeft');
					if (transaction) view.dispatch(transaction);
					return Boolean(transaction);
				}
				if (event.key !== 'Backspace' && event.key !== 'Delete') return false;
				const transaction =
					(atomic() ? atomicFieldDelete(view.state, event.key === 'Backspace') : null) ??
					deleteAroundMarkers(view.state, event.key === 'Backspace') ??
					deleteSimpleFieldResult(view.state, event.key === 'Backspace');
				if (transaction) view.dispatch(transaction);
				return Boolean(transaction);
			},
		},
		appendTransaction: (transactions, _old, state) => {
			if (transactions.some((transaction) => transaction.docChanged)) {
				const repair = markFieldResults(state, fieldEdits(transactions, state.doc));
				if (repair) return repair;
				if (
					transactions.some(
						(transaction) =>
							(transaction.getMeta('history$') as { redo?: boolean } | undefined)?.redo,
					)
				) {
					const caret = enterEmptyFieldResult(state);
					if (caret) return caret;
				}
				if (!atomic()) return null;
			} else if (!transactions.some((transaction) => transaction.selectionSet)) return null;
			return atomic() ? atomicFieldSelection(state) : trimSelection(state);
		},
		filterTransaction(transaction, state) {
			if (!transaction.docChanged) return true;
			if (!hasFieldMarker(state.doc) || !fieldsBalanced(state.doc)) return true;
			return fieldsBalanced(transaction.doc);
		},
	});
}

/** Field-aware selection deletion for clipboard hosts; null delegates ordinary deletion. */
export function deleteFieldSelection(state: EditorState): Transaction | null {
	const { from, to, empty, ranges } = state.selection;
	// Several ranges (every match of a search, a column) go together, in an ordinary deletion.
	return empty || ranges.length > 1
		? null
		: (replaceAroundMarkers(state, from, to, '') ?? replaceSimpleFieldResult(state, from, to, ''));
}

/** What `transactions` changed in `doc`, the document after them. */
interface FieldEdits {
	/** The ranges content was inserted or replaced in, and the nodes whose attributes changed. */
	exact: ChangedRange[];
	/** `exact` widened to the textblocks around each range. */
	textblocks: ChangedRange[];
}

/**
 * The ranges of `doc` (the document after `transactions`) the transactions changed. An edit that
 * changes only document attributes (a header, footer or note, which the body keeps there) edits
 * no range.
 */
function fieldEdits(transactions: readonly Transaction[], doc: ProseMirrorNode): FieldEdits {
	const maps = transactions.flatMap((transaction) => transaction.mapping.maps);
	// A node's attributes (a field marker's lock state) change without a step map.
	const points: { step: number; from: number; to: number }[] = [];
	let step = 0;
	for (const transaction of transactions)
		for (const each of transaction.steps) {
			if (each instanceof AttrStep) points.push({ step, from: each.pos, to: each.pos + 1 });
			step++;
		}
	const exact = changedRanges(maps, points);
	const textblocks = exact.map(({ from, to }) => {
		const $from = doc.resolve(Math.min(from, doc.content.size));
		const $to = doc.resolve(Math.min(to, doc.content.size));
		return {
			from: $from.parent.isTextblock ? $from.start() : from,
			to: $to.parent.isTextblock ? $to.end() : to,
		};
	});
	return { exact, textblocks };
}

/**
 * Tags text typed into a complex field's result (between its separator and end) with the field
 * mark, so replacing a whole result keeps it a field result as it does in Word. The innermost
 * begin marker owns the result's lock state; cached run formatting remains independent. Only the
 * textblocks an edit touched are repaired: the results it did not touch (the entries of a table
 * of contents after the paragraph its field begins in) keep their runs, which saving would
 * otherwise rewrite.
 */
function markFieldResults(state: EditorState, edited: FieldEdits): Transaction | null {
	if (!edited.exact.length) return null;
	const fieldMark = state.schema.marks.field;
	if (!fieldMark) return null;
	const overlaps = (ranges: readonly ChangedRange[], from: number, to: number) =>
		ranges.some((range) => from < range.to && to > range.from);
	// A field whose begin marker itself an edit changed (inserted, or its lock state) has its whole
	// result repaired; text typed beside the marker, in the same paragraph, does not change it.
	const stack: {
		code: string;
		inResult: boolean;
		locked: boolean | undefined;
		touched: boolean;
	}[] = [];
	const transaction = state.tr;
	state.doc.descendants((node, pos) => {
		if (node.type.name === 'fieldMarker') {
			const kind = node.attrs.kind;
			if (kind === 'begin')
				stack.push({
					code: '',
					inResult: false,
					locked: inlineNodeRun(node)?.fieldFlags?.locked,
					touched: overlaps(edited.exact, pos, pos + node.nodeSize),
				});
			else if (kind === 'code' && stack.length) {
				const open = stack[stack.length - 1];
				if (open) open.code += node.attrs.code ?? '';
			} else if (kind === 'separate' && stack.length) {
				const open = stack[stack.length - 1];
				if (open) open.inResult = true;
			} else if (kind === 'end') stack.pop();
			return false;
		}
		const top = stack.at(-1);
		if (
			node.isText &&
			top?.inResult &&
			(top.touched || overlaps(edited.textblocks, pos, pos + node.nodeSize))
		) {
			const end = pos + node.nodeSize;
			if (!fieldMark.isInSet(node.marks))
				transaction.addMark(pos, end, fieldMark.create({ instr: top.code.trim(), simple: false }));
			const type = state.schema.marks.runProperties;
			const current = type?.isInSet(node.marks);
			const props = (current?.attrs.props ?? {}) as ExtraRunProperties;
			if (type && props.fieldFlags?.locked !== top.locked) {
				const next = { ...props };
				const flags = { ...props.fieldFlags };
				if (top.locked === undefined) delete flags.locked;
				else flags.locked = top.locked;
				if (Object.keys(flags).length) next.fieldFlags = flags;
				else delete next.fieldFlags;
				if (current) transaction.removeMark(pos, end, current);
				if (Object.keys(next).length)
					transaction.addMark(pos, end, type.create({ ...current?.attrs, props: next }));
			}
		}
		return true;
	});
	return transaction.docChanged ? transaction.setMeta(FIELD_RESULT_REPAIR_META, true) : null;
}

const isMarker = (node: ProseMirrorNode | null | undefined) => node?.type.name === 'fieldMarker';

/**
 * When history redo places a collapsed caret right after an empty complex field's `end` marker
 * (`[separate][end]|`), step inside to `[separate]|[end]` so subsequent typing fills the field.
 */
function enterEmptyFieldResult(state: EditorState): Transaction | null {
	const { selection, doc } = state;
	if (!(selection instanceof TextSelection) || !selection.empty || selection.from < 2) return null;
	const end = doc.resolve(selection.from).nodeBefore;
	if (!isMarker(end) || end?.attrs.kind !== 'end') return null;
	const inside = selection.from - end.nodeSize;
	const separate = doc.resolve(inside).nodeBefore;
	if (!isMarker(separate) || separate?.attrs.kind !== 'separate') return null;
	return state.tr.setSelection(TextSelection.create(doc, inside));
}

/** Drops hidden field markers from a text selection's edges, so a selected result is just its text. */
function trimSelection(state: EditorState): Transaction | null {
	const { selection, doc } = state;
	if (!(selection instanceof TextSelection) || selection.empty) return null;
	let { from, to } = selection;
	while (from < to && isMarker(doc.resolve(from).nodeAfter)) from++;
	while (to > from && isMarker(doc.resolve(to).nodeBefore)) to--;
	if (from === selection.from && to === selection.to) return null;
	const reversed = selection.anchor > selection.head;
	return state.tr.setSelection(
		TextSelection.create(doc, reversed ? to : from, reversed ? from : to),
	);
}

function markersIn(
	doc: ProseMirrorNode,
	from: number,
	to: number,
): { pos: number; size: number }[] {
	const markers: { pos: number; size: number }[] = [];
	doc.nodesBetween(from, to, (node, pos) => {
		if (isMarker(node) && pos >= from && pos + node.nodeSize <= to)
			markers.push({ pos, size: node.nodeSize });
	});
	return markers;
}

/**
 * Replaces `from..to` with `text` but keeps any field markers inside the range when removing them
 * would break a field, as Word does when a selection crosses a field boundary.
 */
export function replaceAroundMarkers(
	state: EditorState,
	from: number,
	to: number,
	text: string,
): Transaction | null {
	if (from === to) return null;
	const markers = markersIn(state.doc, from, to);
	if (!markers.length) return null;
	const whole = state.tr.delete(from, to);
	if (fieldsBalanced(whole.doc) || !fieldsBalanced(state.doc)) return null;
	const marks = state.doc.resolve(from).marksAcross(state.doc.resolve(to)) ?? [];
	const transaction = state.tr;
	let end = to;
	for (const marker of [...markers].reverse()) {
		const after = marker.pos + marker.size;
		if (after < end) transaction.delete(after, end);
		end = marker.pos;
	}
	if (from < end) transaction.delete(from, end);
	if (text) transaction.insert(from, state.schema.text(text, marks));
	return transaction.setSelection(TextSelection.create(transaction.doc, from + text.length));
}

/** Backspace/Delete that steps over hidden field markers instead of deleting them. */
export function deleteAroundMarkers(state: EditorState, backward: boolean): Transaction | null {
	const { selection, doc } = state;
	if (!(selection instanceof TextSelection)) return null;
	if (!selection.empty) return replaceAroundMarkers(state, selection.from, selection.to, '');
	let pos = selection.from;
	const step = () => (backward ? doc.resolve(pos).nodeBefore : doc.resolve(pos).nodeAfter);
	if (!isMarker(step())) return null;
	while (isMarker(step())) pos += backward ? -doc.resolve(pos).nodeBefore!.nodeSize : 1;
	const neighbor = step();
	if (!neighbor?.isText) return state.tr.setSelection(TextSelection.create(doc, pos));
	const transaction = backward ? state.tr.delete(pos - 1, pos) : state.tr.delete(pos, pos + 1);
	const caret = backward ? pos - 1 : pos;
	return transaction.setSelection(TextSelection.create(transaction.doc, caret));
}
